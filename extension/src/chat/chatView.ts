// Khung chat ExcelMind (P11b): WebviewView "excelmind.chat" trong Activity Bar riêng "ExcelMind".
// Chọn file đang hỏi (mặc định file đang mở hoặc vừa chuyển đổi/xem trước), chuyển câu hỏi tới
// ChatSession, dẫn nguồn -> preview.reveal, kiểm tra API key (SecretStorage + ai_status).
import * as fs from "node:fs";
import * as path from "node:path";
import * as vscode from "vscode";
import { isSupported, SUPPORTED_EXTENSIONS } from "../commands/convert";
import { apiKeyEnvVar, providerOf, secretKeyFor } from "../python/apiKeys";
import { AiStatusResult } from "../python/protocol";
import { errorMessage } from "../python/pythonServer";
import { buildWebviewHtml, fileKey, webviewDistUri } from "../preview/previewPanel";
import { ChatSession, RpcClient } from "./chatSession";
import { CHAT_SAVED_TURNS, ChatFile, ChatToExtension, ChatToWebview } from "./messages";

export const CHAT_VIEW_ID = "excelmind.chat";
/** Danh sách file gần đây của khung chat trong workspaceState. */
export const CHAT_FILES_KEY = "excelmind.chatFiles";
/** Hội thoại của khung chat trong workspaceState (còn sau khi tải lại cửa sổ/mở lại VS Code). */
export const CHAT_HISTORY_KEY = "excelmind.chatHistory";
/** Giới hạn số mục lưu (lượt + ghi chú), phòng webview gửi quá nhiều. */
const MAX_SAVED_ITEMS = 2 * CHAT_SAVED_TURNS + 50;

/** Hội thoại đã lưu (mảng rỗng nếu chưa có hoặc hỏng). Extension không đọc nội dung từng mục. */
export function loadChatHistory(state: vscode.Memento): unknown[] {
  const items = state.get<unknown>(CHAT_HISTORY_KEY);
  return Array.isArray(items) ? items : [];
}

/** Lưu hội thoại; mảng rỗng (Xóa hội thoại) thì xóa khóa. Chỉ giữ MAX_SAVED_ITEMS mục cuối. */
export async function saveChatHistory(state: vscode.Memento, items: unknown): Promise<void> {
  const list = Array.isArray(items) ? items.slice(-MAX_SAVED_ITEMS) : [];
  await state.update(CHAT_HISTORY_KEY, list.length ? list : undefined);
}
const MAX_RECENT_FILES = 8;

/** Phần PreviewManager mà chat cần. */
export interface ChatPreview {
  reveal(file: string, sheet: string, row: number): Promise<void>;
}

function settings() {
  const cfg = vscode.workspace.getConfiguration("excelmind");
  return {
    model: cfg.get<string>("model", "").trim(),
    useTools: cfg.get<boolean>("useTools", true),
  };
}

export class ChatViewProvider implements vscode.WebviewViewProvider, vscode.Disposable {
  private view: vscode.WebviewView | undefined;
  private ready = false;
  private queue: ChatToWebview[] = [];
  private recent: string[];
  private selected: string | undefined;
  private readonly session: ChatSession;
  private readonly readyEmitter = new vscode.EventEmitter<void>();
  private readonly disposables: vscode.Disposable[] = [];

  /** Webview khung chat đã nạp xong (dùng cho test). */
  readonly onDidReady = this.readyEmitter.event;

  constructor(
    private readonly server: RpcClient,
    private readonly output: vscode.OutputChannel,
    private readonly extensionUri: vscode.Uri,
    private readonly secrets: vscode.SecretStorage,
    private readonly state: vscode.Memento,
    private readonly preview: ChatPreview,
  ) {
    this.recent = (state.get<string[]>(CHAT_FILES_KEY) ?? []).filter((f) => fs.existsSync(f));
    this.selected = this.recent[0];
    this.session = new ChatSession(
      server,
      (m) => this.post(m),
      (a, b) => fileKey(a) === fileKey(b),
      () => this.selected,
    );
    this.disposables.push(
      this.session,
      this.readyEmitter,
      vscode.window.tabGroups.onDidChangeTabs(() => this.followActiveTab()),
      vscode.workspace.onDidChangeConfiguration((e) => {
        if (e.affectsConfiguration("excelmind.model")) {
          void this.checkApiKey();
        }
      }),
    );
    this.followActiveTab();
  }

  /** File đang chọn để hỏi. */
  get currentFile(): string | undefined {
    return this.selected;
  }

  /** Lượt đang chạy (test). */
  get activeTurn(): string | undefined {
    return this.session.activeTurn;
  }

  resolveWebviewView(view: vscode.WebviewView): void {
    const dist = webviewDistUri(this.extensionUri);
    this.view = view;
    this.ready = false;
    view.webview.options = { enableScripts: true, localResourceRoots: [dist] };
    const built = fs.existsSync(vscode.Uri.joinPath(dist, "chat.js").fsPath);
    view.webview.html = built
      ? buildWebviewHtml(view.webview, dist, "chat", "ExcelMind: Hỏi đáp")
      : `<!DOCTYPE html><html lang="vi"><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="default-src 'none'"></head><body><p>Chưa build webview ExcelMind. Chạy <code>npm run build</code> trong thư mục extension/.</p></body></html>`;
    view.webview.onDidReceiveMessage((m: ChatToExtension) => this.onMessage(m), undefined, this.disposables);
    // Ẩn khung chat thì nội dung webview bị hủy (hội thoại giữ bằng getState/setState): xếp hàng
    // message tới khi webview nạp lại và gửi ready.
    view.onDidChangeVisibility(() => {
      if (!view.visible) {
        this.ready = false;
      }
    }, undefined, this.disposables);
    view.onDidDispose(() => {
      if (this.view === view) {
        this.view = undefined;
        this.ready = false;
      }
    }, undefined, this.disposables);
  }

  /** Ghi nhận file vừa chuyển đổi/xem trước/mở: đưa lên đầu danh sách và chọn nó. */
  noteFile(file: string): void {
    const full = path.resolve(file);
    const key = fileKey(full);
    this.recent = [full, ...this.recent.filter((f) => fileKey(f) !== key)].slice(0, MAX_RECENT_FILES);
    void this.state.update(CHAT_FILES_KEY, this.recent);
    if (!this.session.activeTurn) {
      this.selected = full;
    }
    this.sendFiles();
  }

  private followActiveTab(): void {
    const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input as { uri?: unknown } | undefined;
    if (input?.uri instanceof vscode.Uri && isSupported(input.uri)) {
      const file = path.resolve(input.uri.fsPath);
      if (!this.selected || fileKey(file) !== fileKey(this.selected)) {
        this.noteFile(file);
      }
    }
  }

  private files(): ChatFile[] {
    return this.recent.map((p) => ({ path: p, name: path.basename(p) }));
  }

  private sendFiles(): void {
    this.post({ type: "files", files: this.files(), selected: this.selected ?? null });
  }

  private post(message: ChatToWebview): void {
    if (!this.view || !this.ready) {
      if (message.type === "files" || message.type === "keyStatus") {
        // chỉ cần trạng thái mới nhất; gửi lại khi ready
        this.queue = this.queue.filter((m) => m.type !== message.type);
      }
      this.queue.push(message);
      return;
    }
    void this.view.webview.postMessage(message);
  }

  private onMessage(msg: ChatToExtension): void {
    switch (msg.type) {
      case "ready": {
        this.ready = true;
        const queued = this.queue;
        this.queue = [];
        this.sendFiles();
        for (const m of queued) {
          if (m.type !== "files") {
            this.post(m);
          }
        }
        this.post({ type: "restore", items: loadChatHistory(this.state) });
        this.post({ type: "active", turnId: this.session.activeTurn ?? null });
        void this.checkApiKey();
        this.readyEmitter.fire();
        break;
      }
      case "ask": {
        const { model, useTools } = settings();
        this.selected = msg.file;
        void this.session.ask(msg.turnId, msg.file, msg.question, msg.history, {
          tools: useTools,
          model: model || undefined,
        });
        break;
      }
      case "cancel":
        this.session.cancel(msg.turnId);
        break;
      case "selectFile":
        this.noteFile(msg.path);
        break;
      case "pickFile":
        void this.pickFile();
        break;
      case "reveal":
        this.preview.reveal(msg.file, msg.sheet, msg.row).catch((e) => {
          this.output.appendLine(`[chat] Không mở được nguồn ${msg.sheet}, dòng ${msg.row}: ${errorMessage(e)}`);
        });
        break;
      case "persist":
        saveChatHistory(this.state, msg.items).catch((e) =>
          this.output.appendLine(`[chat] Không lưu được hội thoại: ${errorMessage(e)}`),
        );
        break;
      case "setApiKey":
        void vscode.commands.executeCommand("excelmind.setApiKey").then(() => this.checkApiKey());
        break;
    }
  }

  private async pickFile(): Promise<void> {
    const picked = await vscode.window.showOpenDialog({
      canSelectMany: false,
      openLabel: "Hỏi về file này",
      filters: { "Excel/CSV": SUPPORTED_EXTENSIONS.map((e) => e.slice(1)) },
    });
    if (picked?.[0]) {
      this.noteFile(picked[0].fsPath);
    }
  }

  /**
   * Báo webview có thiếu API key không: có key trong SecretStorage thì đủ (máy chủ nhận qua biến
   * môi trường); không thì hỏi máy chủ (ai_status, đọc cả .env). Chỉ báo thiếu khi chắc chắn
   * (has_key false và nhà cung cấp có trong bảng PROVIDER_KEY_ENV); lỗi hoặc không biết = không báo.
   */
  async checkApiKey(): Promise<void> {
    const { model } = settings();
    const envVar = apiKeyEnvVar(model);
    let missing = false;
    let shownModel: string | null = model || null;
    try {
      if (envVar && !(await this.secrets.get(secretKeyFor(providerOf(model))))) {
        const status = await this.server.request<AiStatusResult>("ai_status", model ? { model } : {});
        shownModel = status.model;
        // model lấy từ .env có thể khác nhà cung cấp của cài đặt
        const statusEnv = status.model ? apiKeyEnvVar(status.model) : envVar;
        missing = status.has_key === false && Boolean(statusEnv);
      }
    } catch (e) {
      this.output.appendLine(`[chat] Không kiểm tra được API key: ${errorMessage(e)}`);
    }
    this.post({ type: "keyStatus", missing, model: shownModel });
  }

  dispose(): void {
    for (const d of this.disposables) {
      d.dispose();
    }
  }
}
