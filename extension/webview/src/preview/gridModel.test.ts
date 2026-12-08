// Test logic lưới: chạy bằng `npm test` (node --test, Node tự bỏ kiểu TypeScript).
import assert from "node:assert/strict";
import { test } from "node:test";
import type { SheetGridResult } from "../../../src/python/protocol";
import {
  buildLayout,
  columnLetter,
  truncationNote,
  windowContains,
  windowStartFor,
} from "./gridModel.ts";

function grid(over: Partial<SheetGridResult>): SheetGridResult {
  return {
    sheet: "S",
    hidden: false,
    sheets: [{ name: "S", hidden: false }],
    n_rows: 4,
    n_cols: 3,
    start_row: 1,
    max_rows: 500,
    max_cols: 50,
    truncated: false,
    cells: [],
    merged: [],
    regions: [],
    ...over,
  };
}

const cell = (row: number, col: number, text: string) => ({
  row,
  col,
  ref: `${columnLetter(col)}${row}`,
  value: text,
  text,
  type: "string" as const,
});

test("columnLetter", () => {
  assert.equal(columnLetter(1), "A");
  assert.equal(columnLetter(26), "Z");
  assert.equal(columnLetter(27), "AA");
  assert.equal(columnLetter(703), "AAA");
});

test("ô gộp thành colspan/rowspan, ô bị che bị bỏ", () => {
  const layout = buildLayout(
    grid({
      cells: [cell(1, 1, "Tiêu đề"), cell(2, 1, "x")],
      merged: [{ ref: "A1:C1", min_row: 1, min_col: 1, max_row: 1, max_col: 3 },
        { ref: "A2:A4", min_row: 2, min_col: 1, max_row: 4, max_col: 1 }],
      regions: [{ kind: "DESCRIPTION", ref: "A1:C1", min_row: 1, min_col: 1, max_row: 1, max_col: 3 },
        { kind: "TABLE", ref: "A2:C4", min_row: 2, min_col: 1, max_row: 4, max_col: 3 }],
    }),
  );
  assert.equal(layout.rows.length, 4);
  assert.deepEqual(layout.rows[0].cells.map((c) => [c.colSpan, c.rowSpan]), [[3, 1]]);
  assert.equal(layout.rows[0].cells[0].cell?.text, "Tiêu đề");
  assert.equal(layout.rows[0].cells[0].region, "DESCRIPTION");
  assert.equal(layout.rows[1].cells[0].rowSpan, 3);
  // dòng 3, 4: cột A bị che, còn B và C
  assert.deepEqual(layout.rows[2].cells.map((c) => c.col), [2, 3]);
  assert.equal(layout.rows[2].cells[0].region, "TABLE");
  assert.equal(layout.rows[2].cells[0].cell, undefined);
});

test("ô gộp bắt đầu phía trên cửa sổ bị cắt nhưng giữ giá trị ô góc", () => {
  const layout = buildLayout(
    grid({
      n_rows: 10,
      start_row: 3,
      max_rows: 4,
      cells: [cell(2, 1, "Nhóm 1"), cell(3, 2, "b")],
      merged: [{ ref: "A2:A8", min_row: 2, min_col: 1, max_row: 8, max_col: 1 }],
    }),
  );
  assert.deepEqual(layout.rows.map((r) => r.row), [3, 4, 5, 6]);
  const anchor = layout.rows[0].cells[0];
  assert.equal(anchor.cell?.text, "Nhóm 1");
  assert.equal(anchor.rowSpan, 4);
  assert.equal(anchor.clipped, true);
});

test("ô gộp vượt số cột hiện bị cắt theo cột", () => {
  const layout = buildLayout(
    grid({ n_cols: 60, max_cols: 50, n_rows: 1,
      merged: [{ ref: "AV1:BB1", min_row: 1, min_col: 48, max_row: 1, max_col: 54 }] }),
  );
  const last = layout.rows[0].cells.at(-1)!;
  assert.equal(last.col, 48);
  assert.equal(last.colSpan, 3);
  assert.equal(layout.rows[0].cells.length, 48);
});

test("cửa sổ và câu báo cắt", () => {
  const g = grid({ n_rows: 1200, start_row: 501, max_rows: 500 });
  assert.ok(windowContains(g, 501) && windowContains(g, 1000));
  assert.ok(!windowContains(g, 500) && !windowContains(g, 1001));
  assert.equal(windowStartFor(50, 500), 1);
  assert.equal(windowStartFor(1100, 500), 1000);
  assert.match(truncationNote(g)!, /dòng 501–1\.000 trên 1\.200 dòng/);
  assert.equal(truncationNote(grid({})), null);
  assert.match(truncationNote(grid({ n_cols: 80 }))!, /cột A–AX trên 80 cột/);
  assert.match(truncationNote(grid({ start_row: 9 }))!, /Không có dòng nào/);
});
