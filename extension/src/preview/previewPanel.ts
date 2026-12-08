// Lệnh "ExcelMind: Xem trước" (P11a): panel webview bên trái hiện lưới ô gốc (get_sheet_grid),
// Markdown Preview của file .md bên phải. Nhận reveal {sheet, row} (dẫn nguồn từ chat, P11b) và tự
// làm mới khi máy chủ báo document/changed cho file đang xem.
import * as crypto from "node:crypto";
import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import { buildConvertParams, isSupported, SUPPORTED_EXTENSIONS } from "../commands/convert";
import {
  ConvertResult,
  DocumentChangedParams,
  RpcErrorCode,
  SheetGridParams,
  SheetGridResult,
} from "../python/protocol";
import { errorMessage, PythonServer, ServerStartError } from "../python/pythonServer";
import type { WatchManager } from "../watch/watchManager";
import { pathKey } from "../watch/watchUtils";
import {
  ExtensionToWebview,
  PREVIEW_MAX_COLS,
  PREVIEW_WINDOW_ROWS,
  WebviewToExtension,
} from "./messages";

export const PREVIEW_VIEW_TYPE = "excelmind.preview";

/** Phần WatchManager mà preview cần (file đang theo dõi thì đồng bộ incremental thay cho convert thường). */
export type PreviewWatch = Pick<WatchManager, "isWatched" | "sync">;

/** Thông tin mỗi lần webview vẽ xong một lưới. */
export interface PreviewRendered {
  file: string;
  sheet: string;
  startRow: number;
  highlightRow: number | null;
}

export interface OpenOptions {
  /** Mở Markdown Preview của file .md bên phải (chuyển đổi nếu cần). Mặc định true. */
  markdown?: boolean;
}

/** Thư mục chứa bản build của webview (extension/webview/dist). */
export function webviewDistUri(extensionUri: vscode.Uri): vscode.Uri {
  return vscode.Uri.joinPath(extensionUri, "webview", "dist");
}

/** HTML của trang webview: CSP chặt, chỉ nạp script/style của extension, script có nonce. */
export function buildWebviewHtml(webview: vscode.Webview, dist: vscode.Uri, page: string, title: string): string {
  const nonce = crypto.randomBytes(16).toString("base64");
  const script = webview.asWebviewUri(vscode.Uri.joinPath(dist, `${page}.js`));
  const css = webview.asWebviewUri(vscode.Uri.joinPath(dist, `${page}.css`));
  const hasCss = fs.existsSync(vscode.Uri.joinPath(dist, `${page}.css`).fsPath);
  const src = webview.cspSource;
  const csp = [
    "default-src 'none'",
    `img-src ${src} data:`,
    `font-src ${src}`,
    `style-src ${src} 'nonce-${nonce}'`,
    // cspSource cho phép module chunk (import tương đối) của chính extension.
    `script-src 'nonce-${nonce}' ${src}`,
  ].join("; ");
  return `<!DOCTYPE html>
<html lang="vi">
<head>
<meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy" content="${csp}">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
${hasCss ? `<link rel="stylesheet" nonce="${nonce}" href="${css}">` : ""}
<title>${escapeHtml(title)}</title>
</head>
<body>
<div id="root"></div>
<script type="module" nonce="${nonce}" src="${script}"></script>
</body>
</html>`;
}

function missingBuildHtml(): string {
  return `<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'"></head>
<body><p>Chưa build webview ExcelMind. Chạy <code>npm run build</code> trong thư mục extension/.</p></body></html>`;
}

/**
 * Khóa so sánh file: đường dẫn thật (mở rộng tên 8.3 như LUONGV~1, giống `Path.resolve()` của máy
 * chủ) rồi pathKey (không phân biệt hoa thường trên Windows). File không còn thì dùng đường dẫn gốc.
 */
export function fileKey(file: string): string {
  let real = path.resolve(file);
  try {
    real = fs.realpathSync.native(real);
  } catch {
    // file đã bị xóa/đổi tên
  }
  return pathKey(real);
}

function escapeHtml(s: string): string {
  return s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]!);
}

export class PreviewManager implements vscode.Disposable {
  private panel: vscode.WebviewPanel | undefined;
  private file: string | undefined;
  private key: string | undefined;
  private ready = false;
  private queue: ExtensionToWebview[] = [];
  private readonly renderEmitter = new vscode.EventEmitter<PreviewRendered>();
  private readonly disposables: vscode.Disposable[] = [];

  /** Mỗi lần webview vẽ xong lưới (test dùng để chờ). */
  readonly onDidRender = this.renderEmitter.event;

  constructor(
    private readonly server: PythonServer,
    private readonly output: vscode.OutputChannel,
    private readonly extensionUri: vscode.Uri,
    private readonly watch?: PreviewWatch,
  ) {
    this.disposables.push(
      this.renderEmitter,
      server.onNotification<DocumentChangedParams>("document/changed", (p) => {
        if (this.file && this.panel && fileKey(p.path) === this.key) {
          this.output.appendLine(`[preview] ${path.basename(this.file)} đã đổi: làm mới lưới.`);
          this.post({ type: "refresh" });
        }
      }),
    );
  }

  /** File đang xem (đường dẫn tuyệt đối) hoặc undefined nếu panel đóng. */
  get currentFile(): string | undefined {
    return this.panel ? this.file : undefined;
  }

  /** Mở (hoặc chuyển) panel xem trước cho file. */
  async open(uri: vscode.Uri, options: OpenOptions = {}): Promise<void> {
    const file = path.resolve(uri.fsPath);
    const name = path.basename(file);
    if (!this.panel) {
      this.createPanel(name);
    }
    const panel = this.panel!;
    panel.title = `Xem trước: ${name}`;
    const key = fileKey(file);
    if (this.key !== key) {
      this.file = file;
      this.key = key;
      this.post({ type: "file", name });
    }
    panel.reveal(panel.viewColumn ?? vscode.ViewColumn.One, false);
    if (options.markdown ?? true) {
      await this.openMarkdown(file);
    }
  }

  /** Cuộn tới và tô sáng một dòng (số dòng Excel) của sheet; mở panel nếu đang xem file khác. */
  async reveal(file: string, sheet: string, row: number): Promise<void> {
    if (!this.panel || this.key !== fileKey(file)) {
      await this.open(vscode.Uri.file(file), { markdown: false });
    } else {
      this.panel.reveal(this.panel.viewColumn, true);
    }
    this.post({ type: "reveal", sheet, row });
  }

  private createPanel(name: string): void {
    const dist = webviewDistUri(this.extensionUri);
    const panel = vscode.window.createWebviewPanel(
      PREVIEW_VIEW_TYPE,
      `Xem trước: ${name}`,
      { viewColumn: vscode.ViewColumn.One, preserveFocus: false },
      { enableScripts: true, retainContextWhenHidden: true, localResourceRoots: [dist] },
    );
    this.panel = panel;
    this.ready = false;
    this.queue = [];
    const built = fs.existsSync(vscode.Uri.joinPath(dist, "preview.js").fsPath);
    panel.webview.html = built
      ? buildWebviewHtml(panel.webview, dist, "preview", "ExcelMind: Xem trước")
      : missingBuildHtml();
    if (!built) {
      this.output.appendLine(`[preview] Không thấy ${dist.fsPath}\\preview.js: chạy npm run build trong extension/.`);
    }
    panel.webview.onDidReceiveMessage((m: WebviewToExtension) => this.onMessage(m), undefined, this.disposables);
    panel.onDidDispose(
      () => {
        if (this.panel === panel) {
          this.panel = undefined;
          this.file = undefined;
          this.key = undefined;
          this.ready = false;
          this.queue = [];
        }
      },
      undefined,
      this.disposables,
    );
  }

  private post(message: ExtensionToWebview): void {
    if (!this.panel) {
      return;
    }
    if (!this.ready) {
      this.queue.push(message);
      return;
    }
    void this.panel.webview.postMessage(message);
  }

  private onMessage(msg: WebviewToExtension): void {
    switch (msg.type) {
      case "ready": {
        this.ready = true;
        const queued = this.queue;
        this.queue = [];
        for (const m of queued) {
          this.post(m);
        }
        break;
      }
      case "getGrid":
        void this.sendGrid(msg.id, msg.sheet, msg.startRow);
        break;
      case "rendered":
        if (this.file) {
          this.renderEmitter.fire({ file: this.file, sheet: msg.sheet, startRow: msg.startRow, highlightRow: msg.highlightRow });
        }
        break;
    }
  }

  private async sendGrid(id: number, sheet: string | null, startRow: number): Promise<void> {
    const file = this.file;
    if (!file) {
      return;
    }
    const params: SheetGridParams = {
      path: file,
      start_row: Math.max(1, Math.floor(startRow)),
      max_rows: PREVIEW_WINDOW_ROWS,
      max_cols: PREVIEW_MAX_COLS,
    };
    if (sheet !== null) {
      params.sheet = sheet;
    }
    let reply: ExtensionToWebview;
    try {
      const grid = await this.server.request<SheetGridResult>("get_sheet_grid", params);
      reply = { type: "grid", id, grid };
    } catch (e) {
      if (e instanceof ServerStartError) {
        reply = { type: "gridError", id, message: "Không khởi động được máy chủ ExcelMind (xem nhật ký)." };
      } else if (e instanceof ResponseError) {
        reply = { type: "gridError", id, message: e.message, code: e.code };
      } else {
        reply = { type: "gridError", id, message: errorMessage(e) };
      }
      this.output.appendLine(`[preview] Lỗi đọc lưới ${file}: ${reply.message}`);
    }
    if (this.file === file) {
      this.post(reply); // bỏ kết quả của file cũ nếu người dùng đã chuyển file
    }
  }

  /**
   * Chuyển đổi (dùng cache của máy chủ) rồi mở Markdown Preview của file .md bên phải. File đang
   * theo dõi thì đồng bộ qua WatchManager (convert incremental): convert thường sẽ ghi đè mốc so sánh
   * và làm mất nhật ký/thông báo của thay đổi chưa kịp đồng bộ.
   */
  private async openMarkdown(file: string): Promise<void> {
    let result: ConvertResult;
    if (this.watch?.isWatched(file)) {
      const outcome = await this.watch.sync(pathKey(file));
      if (!outcome.result) {
        return; // WatchManager đã báo lỗi
      }
      await this.showMarkdown(outcome.result.markdown_path);
      return;
    }
    try {
      const params = await buildConvertParams(file);
      result = await vscode.window.withProgress(
        { location: vscode.ProgressLocation.Window, title: `ExcelMind: chuyển ${path.basename(file)}…` },
        () => this.server.request<ConvertResult>("convert", params),
      );
    } catch (e) {
      if (e instanceof ServerStartError) {
        return;
      }
      if (e instanceof ResponseError && e.code === RpcErrorCode.RequestCancelled) {
        return;
      }
      const msg = errorMessage(e);
      this.output.appendLine(`[preview] Không chuyển được ${file}: ${msg}`);
      void vscode.window.showErrorMessage(`Không tạo được Markdown cho ${path.basename(file)}: ${msg}`);
      return;
    }
    await this.showMarkdown(result.markdown_path);
  }

  private async showMarkdown(markdownPath: string): Promise<void> {
    const md = vscode.Uri.file(markdownPath);
    try {
      await vscode.commands.executeCommand("markdown.showPreviewToSide", md);
    } catch {
      const doc = await vscode.workspace.openTextDocument(md);
      await vscode.window.showTextDocument(doc, vscode.ViewColumn.Beside);
    }
  }

  dispose(): void {
    this.panel?.dispose();
    for (const d of this.disposables) {
      d.dispose();
    }
  }
}

/** File cần xem: file bấm chuột phải -> tab đang mở -> hộp thoại chọn file. */
async function pickTarget(uri?: vscode.Uri): Promise<vscode.Uri | undefined> {
  if (uri instanceof vscode.Uri) {
    return uri;
  }
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input as { uri?: unknown } | undefined;
  if (input?.uri instanceof vscode.Uri && isSupported(input.uri)) {
    return input.uri;
  }
  const picked = await vscode.window.showOpenDialog({
    canSelectMany: false,
    openLabel: "Xem trước",
    filters: { "Excel/CSV": SUPPORTED_EXTENSIONS.map((e) => e.slice(1)) },
  });
  return picked?.[0];
}

/** Lệnh "ExcelMind: Xem trước". */
export async function previewCommand(preview: PreviewManager, uri?: vscode.Uri): Promise<void> {
  const target = await pickTarget(uri);
  if (!target) {
    return;
  }
  if (!isSupported(target)) {
    void vscode.window.showErrorMessage(
      `ExcelMind chỉ xem trước được file ${SUPPORTED_EXTENSIONS.join(", ")} trên máy: ${path.basename(target.fsPath)}`,
    );
    return;
  }
  await preview.open(target);
}
