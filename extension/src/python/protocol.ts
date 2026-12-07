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
}

export interface ConvertResult {
  markdown_path: string;
  warnings: string[];
  summary: { sheets: number; tables: number; rows: number };
  cached: boolean;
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
