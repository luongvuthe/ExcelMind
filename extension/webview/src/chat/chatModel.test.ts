// Test mô hình hội thoại (P11b): ghép history, áp message, mô tả truy vấn. Chạy bằng `npm test`.
import assert from "node:assert/strict";
import { test } from "node:test";
import type { AskResult, ToolCall } from "../../../src/python/protocol";
import {
  applyMessage,
  buildHistory,
  describeQuery,
  describeResult,
  formatMetrics,
  formatNumber,
  restoreState,
  sourceRowsOf,
  trimItems,
  type ChatItem,
  type ChatTurn,
} from "./chatModel.ts";

function turn(id: string, over: Partial<ChatTurn> = {}): ChatTurn {
  return {
    kind: "turn",
    id,
    file: "D:\\a.xlsx",
    fileName: "a.xlsx",
    question: `Hỏi ${id}?`,
    status: "done",
    tools: true,
    steps: [],
    text: `Đáp ${id}`,
    ...over,
  };
}

const call: ToolCall = {
  args: { sheet: "Lương", table: 1, filters: [{ column: "Phòng", op: "=", value: "Kế toán" }], aggregate: { op: "sum", column: "Lương" } },
  result: { table: "Sheet Lương / vùng A1:E9", matched_rows: 7, aggregate: "sum(Lương)", value: 55000000, source_rows: [2, 3, 4, 5, 6, "…"], n_source_rows: 7 },
};

const result: AskResult = {
  text: "Tổng 55.000.000 (Sheet Lương, dòng 2-8).",
  model: "m",
  input_tokens: 3370,
  output_tokens: 85,
  elapsed: 4.86,
  tool_calls: [call],
  context: { truncated: false, tokens: 500 },
};

test("buildHistory: n lượt xong gần nhất của cùng file, chỉ phần chữ", () => {
  const items: ChatItem[] = [
    turn("1"),
    turn("2", { file: "D:\\khac.xlsx" }),
    { kind: "note", id: "n", text: "ghi chú" },
    turn("3", { status: "error", text: "" }),
    turn("4", { status: "cancelled" }),
    turn("5"),
    turn("6", { file: "d:\\A.XLSX" }),
    turn("7"),
    turn("8", { status: "pending" }),
  ];
  assert.deepEqual(buildHistory(items, "D:\\a.xlsx", 3), [
    { question: "Hỏi 5?", answer: "Đáp 5" },
    { question: "Hỏi 6?", answer: "Đáp 6" },
    { question: "Hỏi 7?", answer: "Đáp 7" },
  ]);
  assert.deepEqual(buildHistory(items, "D:\\khac.xlsx", 3), [{ question: "Hỏi 2?", answer: "Đáp 2" }]);
  assert.deepEqual(buildHistory([], "D:\\a.xlsx", 3), []);
});

test("applyMessage: started, progress, answer", () => {
  let items: ChatItem[] = [turn("t", { status: "pending", text: "", tools: null })];
  items = applyMessage(items, { type: "started", turnId: "t", tools: true });
  items = applyMessage(items, { type: "progress", turnId: "t", toolCall: call });
  items = applyMessage(items, { type: "progress", turnId: "khác", toolCall: call });
  const pending = items[0] as ChatTurn;
  assert.equal(pending.tools, true);
  assert.equal(pending.steps.length, 1);
  items = applyMessage(items, { type: "answer", turnId: "t", result });
  const done = items[0] as ChatTurn;
  assert.equal(done.status, "done");
  assert.equal(done.text, result.text);
  assert.equal(done.result?.tool_calls.length, 1);
  assert.equal((done.result as Record<string, unknown>).text, undefined);
});

test("applyMessage: chunk ghép dần; cancelled giữ phần đã nhận; chunk sau khi dừng bị bỏ", () => {
  let items: ChatItem[] = [turn("t", { status: "pending", text: "", tools: false })];
  items = applyMessage(items, { type: "chunk", turnId: "t", text: "Tổng " });
  items = applyMessage(items, { type: "chunk", turnId: "t", text: "là 5" });
  assert.equal((items[0] as ChatTurn).text, "Tổng là 5");
  items = applyMessage(items, { type: "cancelled", turnId: "t" });
  items = applyMessage(items, { type: "chunk", turnId: "t", text: " muộn" });
  const t = items[0] as ChatTurn;
  assert.equal(t.status, "cancelled");
  assert.equal(t.text, "Tổng là 5");
});

test("applyMessage: error auth, active đánh dấu gián đoạn, dataChanged thêm ghi chú", () => {
  let items: ChatItem[] = [turn("a", { status: "pending" }), turn("b", { status: "pending" })];
  items = applyMessage(items, { type: "error", turnId: "a", message: "API key không hợp lệ", auth: true });
  assert.equal((items[0] as ChatTurn).authError, true);
  items = applyMessage(items, { type: "active", turnId: null });
  assert.equal((items[1] as ChatTurn).status, "interrupted");
  assert.equal((items[0] as ChatTurn).status, "error");
  items = applyMessage(items, {
    type: "dataChanged",
    file: "D:\\data\\a.xlsx",
    at: new Date(2026, 11, 8, 9, 5, 3).toISOString(),
    summary: ["Sheet Lương, thêm 3 dòng"],
  });
  const note = items[2];
  assert.equal(note.kind, "note");
  assert.match(note.kind === "note" ? note.text : "", /^Dữ liệu đã cập nhật lúc 09:05:03 \(a\.xlsx\): Sheet Lương, thêm 3 dòng/);
});

test("describeQuery / describeResult / sourceRowsOf", () => {
  assert.equal(describeQuery(call.args), 'Sheet Lương, bảng 1 · lọc Phòng = "Kế toán" · tổng(Lương)');
  assert.equal(
    describeQuery({ group_by: "Phòng", aggregate: { op: "count" }, sort: { column: "value", desc: true }, limit: 3 }),
    "nhóm theo Phòng · đếm · sắp xếp theo value giảm dần · lấy 3 dòng đầu",
  );
  assert.equal(describeQuery("{hỏng"), "{hỏng");
  assert.equal(describeResult(call.result), "7 dòng khớp, kết quả 55.000.000");
  assert.match(describeResult({ error: "Không có cột X" }), /^Lỗi truy vấn/);
  assert.equal(describeResult({ matched_rows: 9, groups: [1, 2, "…"], n_groups: 4 }), "9 dòng khớp, 4 nhóm");
  assert.deepEqual(sourceRowsOf(call), { sheet: "Lương", rows: [2, 3, 4, 5, 6], total: 7 });
  assert.deepEqual(
    sourceRowsOf({ args: { sheet: "S" }, result: { rows: [{ "Dòng": 4 }, { "Dòng": 9 }, "…"], n_rows: 12 } }),
    { sheet: "S", rows: [4, 9], total: 12 },
  );
});

test("trimItems giữ n lượt cuối kèm ghi chú phía sau", () => {
  const note = (id: string): ChatItem => ({ kind: "note", id, text: id });
  const items: ChatItem[] = [turn("1"), note("a"), turn("2"), note("b"), turn("3"), note("c")];
  assert.deepEqual(trimItems(items, 2).map((it) => it.id), ["2", "b", "3", "c"]);
  assert.equal(trimItems(items, 5), items);
  assert.deepEqual(trimItems(items, 0), []);
  assert.deepEqual(trimItems([], 3), []);
});

test("formatNumber / formatMetrics / restoreState", () => {
  assert.equal(formatNumber(1234567.5), "1.234.567,5");
  assert.equal(formatNumber(-1000), "-1.000");
  assert.equal(formatNumber(12), "12");
  assert.equal(formatMetrics(result), "3.370 token vào · 85 token ra · 1 lượt truy vấn · 4,9 giây");
  assert.deepEqual(restoreState(undefined), { items: [], selected: null });
  assert.deepEqual(restoreState({ items: [turn("x"), 5, { kind: "lạ" }], selected: "f" }).items.length, 1);
});
