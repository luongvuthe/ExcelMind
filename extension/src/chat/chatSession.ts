// Logic khung chat phía extension (P11b), tách khỏi webview để test bằng client RPC giả:
// gửi ask (tools theo cài đặt, kèm history), chuyển ask/progress và ask/chunk thành message cho
// webview, hủy bằng CancellationToken ($/cancelRequest), báo document/changed của file đang hỏi.
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import {
  AiErrorData,
  AskChunkParams,
  AskParams,
  AskProgressParams,
  AskResult,
  DocumentChangedParams,
  HistoryTurn,
  RpcErrorCode,
} from "../python/protocol";
import { errorMessage, ServerStartError } from "../python/pythonServer";
import { CHAT_HISTORY_TURNS, ChatToWebview } from "./messages";

/** Phần của PythonServer mà chat cần (test thay bằng client giả). */
export interface RpcClient {
  request<R>(method: string, params?: object, token?: vscode.CancellationToken): Promise<R>;
  onNotification<P>(method: string, handler: (params: P) => void): vscode.Disposable;
}

export interface AskOptions {
  tools: boolean;
  /** Model theo cài đặt; trống thì không gửi (máy chủ dùng EXCEL2MD_MODEL). */
  model?: string;
}

interface ActiveAsk {
  turnId: string;
  file: string;
  cts: vscode.CancellationTokenSource;
  /** id request JSON-RPC, biết được từ notification đầu tiên (vscode-jsonrpc không trả id). */
  requestId: number | string | undefined;
  done: boolean;
}

/** Chỉ giữ n lượt cuối, bỏ lượt thiếu câu hỏi/câu trả lời. */
export function trimHistory(history: HistoryTurn[], n = CHAT_HISTORY_TURNS): HistoryTurn[] {
  return history.filter((h) => h.question.trim() && h.answer.trim()).slice(-n);
}

export class ChatSession implements vscode.Disposable {
  private active: ActiveAsk | undefined;
  private readonly disposables: vscode.Disposable[] = [];

  constructor(
    private readonly client: RpcClient,
    private readonly post: (message: ChatToWebview) => void,
    /** So hai đường dẫn file (máy chủ trả realpath): mặc định so chuỗi. */
    private readonly sameFile: (a: string, b: string) => boolean = (a, b) => a === b,
    /** File đang chọn trong khung chat (để báo document/changed). */
    private readonly currentFile: () => string | undefined = () => undefined,
  ) {
    this.disposables.push(
      client.onNotification<AskProgressParams>("ask/progress", (p) => {
        const a = this.match(p.request_id);
        if (a) {
          this.post({ type: "progress", turnId: a.turnId, toolCall: p.tool_call });
        }
      }),
      client.onNotification<AskChunkParams>("ask/chunk", (p) => {
        const a = this.match(p.request_id);
        if (a) {
          this.post({ type: "chunk", turnId: a.turnId, text: p.text });
        }
      }),
      client.onNotification<DocumentChangedParams>("document/changed", (p) => {
        const file = this.currentFile() ?? this.active?.file;
        if (file && this.sameFile(p.path, file)) {
          this.post({
            type: "dataChanged",
            file,
            at: new Date().toISOString(),
            summary: p.changes?.summary ?? [],
          });
        }
      }),
    );
  }

  /** Lượt đang chạy (undefined: rảnh). */
  get activeTurn(): string | undefined {
    return this.active && !this.active.done ? this.active.turnId : undefined;
  }

  /**
   * Notification thuộc request đang chạy? Chat chỉ chạy một ask mỗi lúc: id của notification đầu
   * tiên được ghi nhớ, notification mang id khác (ask của nơi khác) bị bỏ.
   */
  private match(requestId: number | string): ActiveAsk | undefined {
    const a = this.active;
    if (!a || a.done) {
      return undefined;
    }
    if (a.requestId === undefined) {
      a.requestId = requestId;
    }
    return a.requestId === requestId ? a : undefined;
  }

  /** Gửi câu hỏi; kết quả/lỗi/hủy được báo qua post. Đang có lượt khác chạy thì báo lỗi. */
  async ask(turnId: string, file: string, question: string, history: HistoryTurn[], opts: AskOptions): Promise<void> {
    if (this.activeTurn) {
      this.post({ type: "error", turnId, message: "Đang trả lời câu hỏi trước, hãy chờ hoặc bấm Dừng.", auth: false });
      return;
    }
    const a: ActiveAsk = { turnId, file, cts: new vscode.CancellationTokenSource(), requestId: undefined, done: false };
    this.active = a;
    const params: AskParams = { path: file, question, tools: opts.tools, history: trimHistory(history) };
    if (opts.model) {
      params.model = opts.model;
    }
    this.post({ type: "started", turnId, tools: opts.tools });
    try {
      const result = await this.client.request<AskResult>("ask", params, a.cts.token);
      if (!a.done) {
        this.post({ type: "answer", turnId, result });
      }
    } catch (e) {
      if (!a.done) {
        this.post(this.errorMessage(turnId, e, a));
      }
    } finally {
      a.done = true;
      a.cts.dispose();
      if (this.active === a) {
        this.active = undefined;
      }
    }
  }

  private errorMessage(turnId: string, e: unknown, a: ActiveAsk): ChatToWebview {
    if (a.cts.token.isCancellationRequested || (e instanceof ResponseError && e.code === RpcErrorCode.RequestCancelled)) {
      return { type: "cancelled", turnId };
    }
    if (e instanceof ServerStartError) {
      return { type: "error", turnId, message: "Không khởi động được máy chủ ExcelMind (xem nhật ký).", auth: false };
    }
    if (e instanceof ResponseError) {
      const data = e.data as AiErrorData | undefined;
      const auth = e.code === RpcErrorCode.AiError && data?.kind === "auth";
      return { type: "error", turnId, message: e.message, auth };
    }
    return { type: "error", turnId, message: errorMessage(e), auth: false };
  }

  /**
   * Dừng lượt đang chạy: gửi $/cancelRequest (qua CancellationToken) và báo webview NGAY; phản hồi
   * muộn của máy chủ bị bỏ.
   */
  cancel(turnId?: string): void {
    const a = this.active;
    if (!a || a.done || (turnId !== undefined && a.turnId !== turnId)) {
      return;
    }
    a.done = true;
    a.cts.cancel();
    this.active = undefined;
    this.post({ type: "cancelled", turnId: a.turnId });
  }

  dispose(): void {
    this.cancel();
    for (const d of this.disposables) {
      d.dispose();
    }
  }
}
