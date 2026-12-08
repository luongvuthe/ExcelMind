// Message giữa extension và webview khung chat (P11b). Chỉ có kiểu + hằng: webview import file này
// (type-only) nên không được import "vscode" hay module Node.
import type { AskResult, HistoryTurn, ToolCall } from "../python/protocol";

/** Số lượt hỏi đáp gần nhất gửi kèm câu hỏi mới. */
export const CHAT_HISTORY_TURNS = 3;
/** Số lượt hỏi đáp tối đa lưu lại qua các lần mở VS Code (workspaceState). */
export const CHAT_SAVED_TURNS = 50;

/** Một file có thể hỏi. */
export interface ChatFile {
  /** Đường dẫn tuyệt đối. */
  path: string;
  /** Tên file (hiển thị). */
  name: string;
}

/** Webview -> extension. */
export type ChatToExtension =
  | { type: "ready" }
  | { type: "ask"; turnId: string; file: string; question: string; history: HistoryTurn[] }
  | { type: "cancel"; turnId: string }
  /** Chọn file trong danh sách. */
  | { type: "selectFile"; path: string }
  /** Mở hộp thoại chọn file khác. */
  | { type: "pickFile" }
  /** Bấm liên kết nguồn: mở panel xem trước và tô dòng. */
  | { type: "reveal"; file: string; sheet: string; row: number }
  | { type: "setApiKey" }
  /** Lưu hội thoại (đã cắt còn CHAT_SAVED_TURNS lượt) vào workspaceState; extension không đọc nội dung. */
  | { type: "persist"; items: unknown[] };

/** Extension -> webview. */
export type ChatToWebview =
  | { type: "files"; files: ChatFile[]; selected: string | null }
  /** Request ask đã gửi; tools=false thì câu trả lời đến từng phần qua chunk. */
  | { type: "started"; turnId: string; tools: boolean }
  | { type: "progress"; turnId: string; toolCall: ToolCall }
  | { type: "chunk"; turnId: string; text: string }
  | { type: "answer"; turnId: string; result: AskResult }
  /** auth: lỗi xác thực API key (hiện nút Đặt API key). */
  | { type: "error"; turnId: string; message: string; auth: boolean }
  | { type: "cancelled"; turnId: string }
  /** Request đang chạy (null: không có) — gửi sau ready để webview biết lượt dở dang còn chạy không. */
  | { type: "active"; turnId: string | null }
  /** File đang hỏi vừa được cập nhật (document/changed). at: ISO. */
  | { type: "dataChanged"; file: string; at: string; summary: string[] }
  /** missing: không có API key ở SecretStorage lẫn môi trường máy chủ. */
  | { type: "keyStatus"; missing: boolean; model: string | null }
  /** Hội thoại đã lưu (gửi khi ready, trước "active"): webview chỉ dùng nếu chưa có hội thoại trong state. */
  | { type: "restore"; items: unknown[] };
