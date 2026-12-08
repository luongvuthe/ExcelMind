// Message giữa extension và webview xem trước (P11a). Chỉ có kiểu: webview import file này
// (type-only) nên không được import "vscode" hay module Node.
import type { SheetGridResult } from "../python/protocol";

/** Số dòng tối đa mỗi lần tải lưới. */
export const PREVIEW_WINDOW_ROWS = 500;
/** Số cột tối đa mỗi lần tải lưới. */
export const PREVIEW_MAX_COLS = 50;

/** Webview -> extension. */
export type WebviewToExtension =
  | { type: "ready" }
  /** sheet null: sheet đầu tiên. */
  | { type: "getGrid"; id: number; sheet: string | null; startRow: number }
  /** Đã vẽ xong một lưới (dùng cho test và nhật ký). */
  | { type: "rendered"; sheet: string; startRow: number; highlightRow: number | null };

/** Extension -> webview. */
export type ExtensionToWebview =
  | { type: "file"; name: string }
  | { type: "grid"; id: number; grid: SheetGridResult }
  | { type: "gridError"; id: number; message: string; code?: number }
  | { type: "reveal"; sheet: string; row: number }
  | { type: "refresh" };
