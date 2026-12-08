// Kiểu dữ liệu của giao thức JSON-RPC với lõi Python (xem docs/RPC.md).

/** Phiên bản lõi excel2md mà extension cần; ping trả khác thì cảnh báo. */
export const EXPECTED_SERVER_VERSION = "0.1.0";

export interface PingResult {
  name: string;
  version: string;
}

export interface ConvertOptions {
  max_rows?: number;
  include_formulas?: boolean;
  include_hidden?: boolean;
}

export interface ConvertParams {
  path: string;
  options?: ConvertOptions;
  /** File .md đích hoặc thư mục. */
  out?: string;
  /** Chỉ xử lý lại sheet đổi, trả về tóm tắt thay đổi (P10). */
  incremental?: boolean;
}

/** Thay đổi số dòng dữ liệu của một bảng (null: bảng mới thêm / đã bị xóa). */
export interface TableChange {
  table: number;
  ref: string;
  title: string | null;
  rows_before: number | null;
  rows_after: number | null;
  rows_added: number;
  rows_removed: number;
}

export interface SheetChange {
  name: string;
  hidden_before: boolean;
  hidden: boolean;
  n_tables: number;
  cells_changed: number;
  rows_added: number;
  rows_removed: number;
  tables: TableChange[];
}

/** Tóm tắt thay đổi của convert incremental và notification document/changed. */
export interface DocumentChanges {
  /** previous: so với lần trước; none: lần đầu; version/options: xử lý lại toàn bộ. */
  baseline: "previous" | "none" | "version" | "options";
  has_changes: boolean;
  added_sheets: string[];
  removed_sheets: string[];
  changed_sheets: SheetChange[];
  unchanged_sheets: string[];
  /** Các dòng tiếng Việt, ví dụ "Sheet Doanh thu, thêm 3 dòng". */
  summary: string[];
}

export interface DocumentChangedParams {
  path: string;
  changes: DocumentChanges;
}

export interface ConvertResult {
  markdown_path: string;
  warnings: string[];
  summary: { sheets: number; tables: number; rows: number };
  cached: boolean;
  /** Sheet vừa được xử lý lại (sheet không đổi dùng lại kết quả trong bộ nhớ máy chủ). */
  rebuilt_sheets: string[];
  /** Chỉ có khi incremental. */
  changes?: DocumentChanges;
  changelog_path?: string;
}

/** Mã lỗi riêng của máy chủ (ngoài mã chuẩn JSON-RPC). */
export const RpcErrorCode = {
  FileNotFound: -32001,
  FileUnreadable: -32002,
  AiError: -32003,
  ServerShuttingDown: -32004,
  FileWriteError: -32005,
  RequestCancelled: -32800,
} as const;

/** Một lượt hỏi đáp trước (chỉ phần chữ) gửi kèm ask (P11b). */
export interface HistoryTurn {
  question: string;
  answer: string;
}

export interface AskParams {
  path: string;
  question: string;
  /** Bỏ trống: máy chủ dùng EXCEL2MD_MODEL. */
  model?: string;
  /** Mặc định true (công cụ query_table, không streaming). */
  tools?: boolean;
  history?: HistoryTurn[];
}

/** Một lần AI gọi query_table: args là truy vấn JSON (hoặc chuỗi nếu không parse được), result đã rút gọn. */
export interface ToolCall {
  args: unknown;
  result: Record<string, unknown>;
}

export interface AskResult {
  text: string;
  model: string;
  input_tokens: number;
  output_tokens: number;
  /** Giây, tính từ lúc gọi model. */
  elapsed: number;
  tool_calls: ToolCall[];
  context: { truncated: boolean; tokens: number };
}

export interface AskProgressParams {
  request_id: number | string;
  tool_call: ToolCall;
}

export interface AskChunkParams {
  request_id: number | string;
  text: string;
}

/** Dữ liệu kèm lỗi -32003: kind "auth" = API key sai/thiếu (P11b). */
export interface AiErrorData {
  kind?: "auth";
}

/** Kết quả ai_status (P11b). has_key null = không biết/không cần key. */
export interface AiStatusResult {
  model: string | null;
  has_key: boolean | null;
  missing_keys: string[];
  message?: string;
}

/** Tham số get_sheet_grid (P8, start_row thêm ở P11a). */
export interface SheetGridParams {
  path: string;
  /** Tên sheet hoặc chỉ số (0 là sheet đầu); bỏ trống là sheet đầu. */
  sheet?: string | number;
  start_row?: number;
  max_rows?: number;
  max_cols?: number;
}

export interface GridCell {
  row: number;
  col: number;
  ref: string;
  value: string | number | boolean | null;
  /** Chữ hiển thị gần đúng kiểu VN. */
  text: string;
  type: "string" | "number" | "bool" | "date" | "error" | "unknown";
  formula?: string;
  number_format?: string;
}

export interface GridRange {
  ref: string;
  min_row: number;
  min_col: number;
  max_row: number;
  max_col: number;
}

export interface GridRegion extends GridRange {
  kind: "TABLE" | "DESCRIPTION";
}

export interface SheetGridResult {
  sheet: string;
  hidden: boolean;
  sheets: { name: string; hidden: boolean }[];
  n_rows: number;
  n_cols: number;
  start_row: number;
  max_rows: number;
  max_cols: number;
  truncated: boolean;
  cells: GridCell[];
  merged: GridRange[];
  regions: GridRegion[];
}
