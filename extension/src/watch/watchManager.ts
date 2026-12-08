// Theo dõi file Excel (P10): lưu file thì tự gọi convert incremental (chỉ xử lý lại sheet đổi).
// Danh sách file lưu trong workspaceState, khôi phục khi mở lại VS Code.
import * as fs from "node:fs/promises";
import * as path from "node:path";
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import { buildConvertParams, isSupported } from "../commands/convert";
import { ConvertResult, RpcErrorCode } from "../python/protocol";
import { errorMessage, PythonServer, ServerStartError } from "../python/pythonServer";
import { Debouncer, DEBOUNCE_MS, isTempFile, pathKey, RETRY_DELAYS_MS, withRetry } from "./watchUtils";

/** Khóa workspaceState chứa danh sách file theo dõi. */
export const WATCH_STATE_KEY = "excelmind.watchedFiles";

export interface WatchedFile {
  path: string;
  /** Thời điểm đồng bộ thành công gần nhất (ms từ epoch). */
  lastSync?: number;
}

export interface SyncOutcome {
  path: string;
  result?: ConvertResult;
  error?: string;
}

export interface WatchManagerOptions {
  debounceMs?: number;
  retryDelays?: readonly number[];
}

/** Lỗi tạm thời đáng thử lại: file đang bị Excel khóa/ghi dở (-32002) hoặc đang đổi tên (-32001). */
export function isTransientError(e: unknown): boolean {
  return (
    e instanceof ResponseError &&
    (e.code === RpcErrorCode.FileUnreadable || e.code === RpcErrorCode.FileNotFound)
  );
}

interface DirWatcher {
  watcher: vscode.FileSystemWatcher;
  files: Set<string>;
}

export class WatchManager implements vscode.Disposable {
  private readonly files = new Map<string, WatchedFile>();
  private readonly dirs = new Map<string, DirWatcher>();
  private readonly debouncer: Debouncer<string>;
  private readonly running = new Map<string, Promise<SyncOutcome>>();
  private readonly dirty = new Set<string>();
  private readonly retryDelays: readonly number[];
  private readonly changeEmitter = new vscode.EventEmitter<void>();
  private readonly syncEmitter = new vscode.EventEmitter<SyncOutcome>();
  private lastSyncValue: number | undefined;

  /** Danh sách file hoặc giờ đồng bộ đổi (cho thanh trạng thái). */
  readonly onDidChange = this.changeEmitter.event;
  /** Sau mỗi lần đồng bộ (thành công hoặc lỗi). */
  readonly onDidSync = this.syncEmitter.event;

  constructor(
    private readonly server: PythonServer,
    private readonly output: vscode.OutputChannel,
    private readonly memento: vscode.Memento,
    opts: WatchManagerOptions = {},
  ) {
    this.debouncer = new Debouncer(opts.debounceMs ?? DEBOUNCE_MS, (key) => void this.sync(key));
    this.retryDelays = opts.retryDelays ?? RETRY_DELAYS_MS;
  }

  get count(): number {
    return this.files.size;
  }

  get lastSync(): Date | undefined {
    return this.lastSyncValue === undefined ? undefined : new Date(this.lastSyncValue);
  }

  get watchedPaths(): string[] {
    return [...this.files.values()].map((f) => f.path);
  }

  isWatched(fsPath: string): boolean {
    return this.files.has(pathKey(fsPath));
  }

  /** Khôi phục danh sách từ workspaceState; file đổi khi VS Code tắt thì đồng bộ lại. */
  async restore(): Promise<void> {
    const saved = this.memento.get<WatchedFile[]>(WATCH_STATE_KEY, []);
    let dropped = 0;
    for (const item of saved) {
      if (typeof item?.path !== "string") {
        continue;
      }
      let st: Awaited<ReturnType<typeof fs.stat>> | undefined;
      try {
        st = await fs.stat(item.path);
      } catch (e) {
        if ((e as NodeJS.ErrnoException).code === "ENOENT") {
          // File đã bị xóa: bỏ khỏi danh sách để thanh trạng thái đếm đúng
          dropped++;
          this.log(`File đang theo dõi đã bị xóa, bỏ theo dõi: ${item.path}`);
          continue;
        }
        // Lỗi khác (ổ mạng chưa kết nối, không có quyền…): vẫn giữ trong danh sách
        this.log(`Không đọc được file đang theo dõi: ${item.path} (vẫn giữ trong danh sách).`);
      }
      const key = this.add({ path: item.path, lastSync: item.lastSync });
      if (item.lastSync && (this.lastSyncValue ?? 0) < item.lastSync) {
        this.lastSyncValue = item.lastSync;
      }
      if (st && (!item.lastSync || st.mtimeMs > item.lastSync)) {
        this.debouncer.trigger(key);
      }
    }
    if (dropped) {
      await this.persist();
    }
    if (this.files.size) {
      this.log(`Khôi phục theo dõi ${this.files.size} file.`);
      this.changeEmitter.fire();
    }
  }

  /** Bật/tắt theo dõi một file; trả true nếu sau đó đang theo dõi. Bật thì đồng bộ ngay. */
  async toggle(fsPath: string): Promise<boolean> {
    const key = pathKey(fsPath);
    if (this.files.has(key)) {
      this.remove(key);
      await this.persist();
      this.log(`Tắt theo dõi: ${fsPath}`);
      this.changeEmitter.fire();
      return false;
    }
    this.add({ path: fsPath });
    await this.persist();
    this.log(`Bật theo dõi: ${fsPath}`);
    this.changeEmitter.fire();
    await this.sync(key);
    return true;
  }

  /** Đồng bộ một file đang theo dõi (convert incremental, thử lại khi file bị khóa). */
  sync(key: string): Promise<SyncOutcome> {
    const current = this.running.get(key);
    if (current) {
      // Đang đồng bộ: chạy thêm một lần sau khi xong để không bỏ sót lần lưu mới
      this.dirty.add(key);
      return current;
    }
    const run = this.runSync(key).finally(() => {
      this.running.delete(key);
      if (this.dirty.delete(key) && this.files.has(key)) {
        void this.sync(key);
      }
    });
    this.running.set(key, run);
    return run;
  }

  private async runSync(key: string): Promise<SyncOutcome> {
    const file = this.files.get(key);
    if (!file) {
      return { path: key, error: "không còn theo dõi" };
    }
    const name = path.basename(file.path);
    try {
      const result = await withRetry(
        async (attempt) => {
          if (attempt > 0) {
            this.log(`Thử lại lần ${attempt}: ${name}`);
          }
          const params = await buildConvertParams(file.path);
          params.incremental = true;
          return this.server.request<ConvertResult>("convert", params);
        },
        isTransientError,
        this.retryDelays,
      );
      file.lastSync = Date.now();
      this.lastSyncValue = file.lastSync;
      await this.persist();
      this.report(file.path, result);
      this.changeEmitter.fire();
      const outcome = { path: file.path, result };
      this.syncEmitter.fire(outcome);
      return outcome;
    } catch (e) {
      const msg = errorMessage(e);
      if (!(e instanceof ServerStartError)) {
        // Lỗi khởi động máy chủ đã được thông báo, không hiện thêm
        this.log(`Lỗi đồng bộ ${file.path}: ${msg}`);
        void vscode.window.showWarningMessage(`ExcelMind: không cập nhật được ${name}: ${msg}`);
      }
      const outcome = { path: file.path, error: msg };
      this.syncEmitter.fire(outcome);
      return outcome;
    }
  }

  private report(source: string, result: ConvertResult): void {
    const changes = result.changes;
    const name = path.basename(source);
    const rebuilt = result.rebuilt_sheets.length ? result.rebuilt_sheets.join(", ") : "không có";
    this.log(`[watch] ${name}: xử lý lại sheet ${rebuilt}; ${(changes?.summary ?? []).join("; ")}`);
    for (const w of result.warnings) {
      this.output.appendLine(`  Cảnh báo: ${w}`);
    }
    if (!changes?.has_changes) {
      return;
    }
    const log = result.changelog_path;
    const actions = log ? ["Nhật ký thay đổi"] : [];
    void vscode.window
      .showInformationMessage(`Đã cập nhật ${name}: ${changes.summary.join("; ")}`, ...actions)
      .then(async (choice) => {
        if (choice && log) {
          await vscode.window.showTextDocument(vscode.Uri.file(log), { preview: true });
        }
      });
  }

  // ------------------------------------------------------------------ watcher

  private add(file: WatchedFile): string {
    const key = pathKey(file.path);
    this.files.set(key, file);
    const dir = path.dirname(file.path);
    const dirKey = pathKey(dir);
    let entry = this.dirs.get(dirKey);
    if (!entry) {
      // RelativePattern theo thư mục chứa file: theo dõi được cả file ngoài workspace.
      // Excel lưu bằng file tạm rồi đổi tên nên phải nghe cả onDidCreate.
      const watcher = vscode.workspace.createFileSystemWatcher(
        new vscode.RelativePattern(vscode.Uri.file(dir), "*"),
        false,
        false,
        true,
      );
      watcher.onDidChange((uri) => this.onFileEvent(uri));
      watcher.onDidCreate((uri) => this.onFileEvent(uri));
      entry = { watcher, files: new Set() };
      this.dirs.set(dirKey, entry);
    }
    entry.files.add(key);
    return key;
  }

  private remove(key: string): void {
    const file = this.files.get(key);
    this.files.delete(key);
    this.debouncer.cancel(key);
    this.dirty.delete(key);
    if (!file) {
      return;
    }
    const dirKey = pathKey(path.dirname(file.path));
    const entry = this.dirs.get(dirKey);
    if (entry) {
      entry.files.delete(key);
      if (!entry.files.size) {
        entry.watcher.dispose();
        this.dirs.delete(dirKey);
      }
    }
  }

  /** Sự kiện từ watcher: bỏ file tạm ~$*, chỉ nhận file đang theo dõi, debounce theo file. */
  onFileEvent(uri: vscode.Uri): void {
    if (uri.scheme !== "file" || isTempFile(uri.fsPath)) {
      return;
    }
    const key = pathKey(uri.fsPath);
    if (this.files.has(key)) {
      this.debouncer.trigger(key);
    }
  }

  /** Có lần đồng bộ đang chờ debounce (dùng cho test). */
  isPending(fsPath: string): boolean {
    return this.debouncer.isPending(pathKey(fsPath));
  }

  private persist(): Thenable<void> {
    return this.memento.update(WATCH_STATE_KEY, [...this.files.values()]);
  }

  private log(message: string): void {
    this.output.appendLine(`[watch] ${message}`);
  }

  dispose(): void {
    this.debouncer.dispose();
    for (const entry of this.dirs.values()) {
      entry.watcher.dispose();
    }
    this.dirs.clear();
    this.changeEmitter.dispose();
    this.syncEmitter.dispose();
  }
}

/** Lệnh "Bật/tắt theo dõi file này". */
export async function toggleWatchCommand(
  manager: WatchManager,
  uri?: vscode.Uri,
): Promise<boolean | undefined> {
  let target = uri instanceof vscode.Uri ? uri : undefined;
  if (!target) {
    const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input as { uri?: unknown } | undefined;
    target = input?.uri instanceof vscode.Uri ? input.uri : undefined;
  }
  if (!target) {
    const picked = await vscode.window.showOpenDialog({
      canSelectMany: false,
      openLabel: "Bật/tắt theo dõi",
      filters: { "Excel/CSV": ["xlsx", "xls", "csv"] },
    });
    target = picked?.[0];
  }
  if (!target) {
    return undefined;
  }
  if (!isSupported(target)) {
    void vscode.window.showErrorMessage(
      `ExcelMind chỉ theo dõi được file .xlsx, .xls, .csv trên máy: ${path.basename(target.fsPath)}`,
    );
    return undefined;
  }
  const watching = await manager.toggle(target.fsPath);
  const name = path.basename(target.fsPath);
  void vscode.window.setStatusBarMessage(
    watching ? `ExcelMind: đang theo dõi ${name}` : `ExcelMind: đã tắt theo dõi ${name}`,
    4_000,
  );
  return watching;
}
