// Mô hình hội thoại của khung chat (P11b): lượt hỏi đáp, ghi chú, áp message từ extension, ghép
// history, mô tả truy vấn query_table. Logic thuần (không React), test bằng node --test.
import type { ChatToWebview } from "../../../src/chat/messages";
import type { AskResult, HistoryTurn, ToolCall } from "../../../src/python/protocol";
import { sheetFromTableLabel } from "./sourceLinks.ts";

/** pending: đang chờ; interrupted: dở dang khi extension/VS Code tải lại. */
export type TurnStatus = "pending" | "done" | "error" | "cancelled" | "interrupted";

export interface ChatTurn {
  kind: "turn";
  id: string;
  file: string;
  fileName: string;
  question: string;
  status: TurnStatus;
  /** null: chưa biết (chưa nhận started). */
  tools: boolean | null;
  /** Các lần gọi query_table nhận qua ask/progress (trong lúc chạy). */
  steps: ToolCall[];
  /** Câu trả lời (ghép dần từ ask/chunk khi tools=false). */
  text: string;
  result?: Omit<AskResult, "text">;
  error?: string;
  authError?: boolean;
}

export interface ChatNote {
  kind: "note";
  id: string;
  text: string;
}

export type ChatItem = ChatTurn | ChatNote;

/** Trạng thái lưu bằng vscode.setState (giữ hội thoại khi ẩn/hiện khung chat). */
export interface SavedState {
  items: ChatItem[];
  selected: string | null;
}

let noteSeq = 0;

function updateTurn(items: ChatItem[], id: string, f: (t: ChatTurn) => ChatTurn): ChatItem[] {
  return items.map((it) => (it.kind === "turn" && it.id === id ? f(it) : it));
}

/** "2026-12-08T09:05:03Z" -> "16:05:03" (giờ máy). */
export function formatTime(iso: string): string {
  const d = new Date(iso);
  const p = (n: number) => String(n).padStart(2, "0");
  return `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

/** Áp một message của extension vào danh sách hội thoại (hàm thuần). */
export function applyMessage(items: ChatItem[], msg: ChatToWebview): ChatItem[] {
  switch (msg.type) {
    case "started":
      return updateTurn(items, msg.turnId, (t) => ({ ...t, tools: msg.tools }));
    case "progress":
      return updateTurn(items, msg.turnId, (t) =>
        t.status === "pending" ? { ...t, steps: [...t.steps, msg.toolCall] } : t,
      );
    case "chunk":
      return updateTurn(items, msg.turnId, (t) => (t.status === "pending" ? { ...t, text: t.text + msg.text } : t));
    case "answer": {
      const { text, ...rest } = msg.result;
      return updateTurn(items, msg.turnId, (t) => ({ ...t, status: "done", text, result: rest }));
    }
    case "error":
      return updateTurn(items, msg.turnId, (t) => ({
        ...t,
        status: "error",
        error: msg.message,
        authError: msg.auth,
      }));
    case "cancelled":
      return updateTurn(items, msg.turnId, (t) => (t.status === "pending" ? { ...t, status: "cancelled" } : t));
    case "active":
      // Lượt còn "pending" mà extension không còn chạy: bị gián đoạn (tải lại cửa sổ…)
      return items.map((it) =>
        it.kind === "turn" && it.status === "pending" && it.id !== msg.turnId ? { ...it, status: "interrupted" } : it,
      );
    case "dataChanged": {
      const name = msg.file.split(/[\\/]/).pop() ?? msg.file;
      const detail = msg.summary.length ? `: ${msg.summary.join("; ")}` : "";
      const note: ChatNote = {
        kind: "note",
        id: `note-${Date.now()}-${++noteSeq}`,
        text: `Dữ liệu đã cập nhật lúc ${formatTime(msg.at)} (${name})${detail}. Câu hỏi tiếp theo dùng dữ liệu mới.`,
      };
      return [...items, note];
    }
    default:
      return items;
  }
}

/** History gửi kèm câu hỏi mới: n lượt đã trả lời xong gần nhất của CÙNG file (chỉ phần chữ). */
export function buildHistory(items: ChatItem[], file: string, n: number): HistoryTurn[] {
  const key = file.toLowerCase();
  return items
    .filter((it): it is ChatTurn => it.kind === "turn" && it.status === "done" && it.file.toLowerCase() === key)
    .filter((t) => t.text.trim() !== "")
    .slice(-n)
    .map((t) => ({ question: t.question, answer: t.text }));
}

/** Số kiểu VN: 1234567.5 -> "1.234.567,5". */
export function formatNumber(n: number): string {
  if (!Number.isFinite(n)) {
    return String(n);
  }
  const [int, frac] = String(Math.round(n * 1e4) / 1e4).split(".");
  const sign = int.startsWith("-") ? "-" : "";
  const digits = int.replace("-", "").replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return sign + digits + (frac ? `,${frac}` : "");
}

/** Dòng số liệu dưới câu trả lời: token vào/ra, số lượt truy vấn, thời gian. */
export function formatMetrics(r: Pick<AskResult, "input_tokens" | "output_tokens" | "elapsed" | "tool_calls">): string {
  const secs = r.elapsed.toFixed(1).replace(".", ",");
  return (
    `${formatNumber(r.input_tokens)} token vào · ${formatNumber(r.output_tokens)} token ra · ` +
    `${r.tool_calls.length} lượt truy vấn · ${secs} giây`
  );
}

const AGG_NAMES: Record<string, string> = {
  count: "đếm",
  sum: "tổng",
  mean: "trung bình",
  min: "nhỏ nhất",
  max: "lớn nhất",
  median: "trung vị",
};

function obj(v: unknown): Record<string, unknown> | null {
  return v !== null && typeof v === "object" && !Array.isArray(v) ? (v as Record<string, unknown>) : null;
}

function show(v: unknown): string {
  if (typeof v === "number") {
    return formatNumber(v);
  }
  if (typeof v === "string") {
    return `"${v}"`;
  }
  if (Array.isArray(v)) {
    return `[${v.map(show).join(", ")}]`;
  }
  return JSON.stringify(v);
}

/** Mô tả truy vấn query_table bằng tiếng Việt, ví dụ "Sheet Lương, bảng 1 · lọc Phòng = "Kế toán" · tổng(Lương)". */
export function describeQuery(args: unknown): string {
  const a = obj(args);
  if (!a) {
    return typeof args === "string" ? args : JSON.stringify(args);
  }
  const parts: string[] = [];
  const where = [a.sheet ? `Sheet ${a.sheet}` : "", a.table !== undefined ? `bảng ${a.table}` : ""].filter(Boolean);
  if (where.length) {
    parts.push(where.join(", "));
  }
  const filters = Array.isArray(a.filters) ? a.filters : [];
  const conds = filters
    .map(obj)
    .filter((f): f is Record<string, unknown> => f !== null)
    .map((f) => `${f.column} ${f.op ?? "="} ${show(f.value)}`);
  if (conds.length) {
    parts.push(`lọc ${conds.join(" và ")}`);
  }
  if (a.group_by) {
    parts.push(`nhóm theo ${a.group_by}`);
  }
  const agg = obj(a.aggregate);
  if (agg) {
    const op = String(agg.op ?? "");
    parts.push(`${AGG_NAMES[op] ?? op}${agg.column ? `(${agg.column})` : ""}`);
  }
  const sort = obj(a.sort);
  if (sort) {
    parts.push(`sắp xếp theo ${sort.column ?? "kết quả"} ${sort.desc ? "giảm dần" : "tăng dần"}`);
  }
  if (typeof a.limit === "number") {
    parts.push(`lấy ${a.limit} dòng đầu`);
  }
  if (Array.isArray(a.columns) && a.columns.length) {
    parts.push(`cột ${a.columns.join(", ")}`);
  }
  return parts.join(" · ") || "Truy vấn toàn bảng";
}

/** Tóm tắt kết quả: lỗi, số dòng khớp, giá trị, số nhóm/dòng trả về. */
export function describeResult(result: Record<string, unknown>): string {
  if (typeof result.error === "string") {
    return `Lỗi truy vấn (AI sẽ sửa lại): ${result.error}`;
  }
  const parts: string[] = [];
  if (typeof result.matched_rows === "number") {
    parts.push(`${formatNumber(result.matched_rows)} dòng khớp`);
  }
  if ("value" in result) {
    parts.push(`kết quả ${result.value === null ? "trống" : show(result.value)}`);
  }
  const nGroups = typeof result.n_groups === "number" ? result.n_groups : Array.isArray(result.groups) ? result.groups.length : null;
  if (nGroups !== null) {
    parts.push(`${formatNumber(nGroups)} nhóm`);
  }
  if (Array.isArray(result.rows)) {
    const n = typeof result.n_rows === "number" ? result.n_rows : result.rows.filter((r) => r !== "…").length;
    parts.push(`trả ${formatNumber(n)} dòng`);
  }
  return parts.join(", ") || "xong";
}

/** Dòng nguồn của một lần truy vấn (để gắn liên kết): source_rows, hoặc cột "Dòng" của rows. */
export function sourceRowsOf(call: ToolCall): { sheet: string | null; rows: number[]; total: number } {
  const r = call.result;
  const sheet = sheetFromTableLabel(r.table) ?? (typeof obj(call.args)?.sheet === "string" ? (obj(call.args)!.sheet as string) : null);
  let rows: number[] = [];
  let total = 0;
  if (Array.isArray(r.source_rows)) {
    rows = r.source_rows.filter((x): x is number => typeof x === "number");
    total = typeof r.n_source_rows === "number" ? r.n_source_rows : rows.length;
  } else if (Array.isArray(r.rows)) {
    rows = r.rows
      .map((x) => obj(x)?.["Dòng"])
      .filter((x): x is number => typeof x === "number");
    total = typeof r.n_rows === "number" ? r.n_rows : rows.length;
  }
  return { sheet, rows, total };
}

/** Giữ maxTurns lượt hỏi đáp cuối, bắt đầu từ lượt đầu tiên được giữ (ghi chú trước đó bị bỏ). */
export function trimItems(items: ChatItem[], maxTurns: number): ChatItem[] {
  let turns = 0;
  let start = items.length;
  for (let i = items.length - 1; i >= 0; i--) {
    if (items[i].kind !== "turn") {
      continue;
    }
    if (turns === maxTurns) {
      return items.slice(start);
    }
    turns++;
    start = i;
  }
  return items;
}

/** Đổi state đã lưu (có thể cũ/hỏng) thành SavedState hợp lệ. */
export function restoreState(raw: unknown): SavedState {
  const s = obj(raw);
  const items = Array.isArray(s?.items) ? (s!.items as ChatItem[]).filter((it) => obj(it) && (it.kind === "turn" || it.kind === "note")) : [];
  return { items, selected: typeof s?.selected === "string" ? s.selected : null };
}
