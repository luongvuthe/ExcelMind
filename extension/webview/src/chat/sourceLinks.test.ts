// Test tách liên kết nguồn (P11b): chạy bằng `npm test` (node --test).
import assert from "node:assert/strict";
import { test } from "node:test";
import MarkdownIt from "markdown-it";
import {
  prepareSourceMarkup,
  sheetFromTableLabel,
  sourceLinkPlugin,
  splitSources,
  type Segment,
} from "./sourceLinks.ts";

const links = (segs: Segment[]) =>
  segs.filter((s) => s.kind === "link").map((s) => (s.kind === "link" ? [s.sheet, s.row, s.text] : null));
const joined = (segs: Segment[]) => segs.map((s) => s.text).join("");

test("một nguồn một dòng", () => {
  const text = "Lương cao nhất là 20.000.000 (Sheet Lương tháng 11, dòng 5).";
  const segs = splitSources(text);
  assert.deepEqual(links(segs), [["Lương tháng 11", 5, "5"]]);
  assert.equal(joined(segs), text);
});

test("nhiều dòng, khoảng, 'các dòng', 'và'", () => {
  assert.deepEqual(links(splitSources("(Sheet A, các dòng 2, 3, 4)")), [
    ["A", 2, "2"],
    ["A", 3, "3"],
    ["A", 4, "4"],
  ]);
  assert.deepEqual(links(splitSources("(Sheet A, dòng 5-9)")), [["A", 5, "5-9"]]);
  assert.deepEqual(links(splitSources("(sheet A, Dòng 5 – 9 và 12)")), [
    ["A", 5, "5 – 9"],
    ["A", 12, "12"],
  ]);
});

test("nhiều nguồn trong một ngoặc và nhiều ngoặc", () => {
  const text = "x (Sheet A, dòng 2; Sheet B, dòng 7) và y (Sheet 'C D', dòng 3)";
  const segs = splitSources(text);
  assert.deepEqual(links(segs), [
    ["A", 2, "2"],
    ["B", 7, "7"],
    ["C D", 3, "3"],
  ]);
  assert.equal(joined(segs), text);
});

test("không phải nguồn thì giữ nguyên", () => {
  for (const text of [
    "Không có nguồn",
    "(ghi chú, dòng 5)",
    "(Sheet A, dòng năm)",
    "(Sheet A)",
    "(Sheet A, dòng 2; ghi chú)",
    "",
  ]) {
    const segs = splitSources(text);
    assert.deepEqual(links(segs), [], text);
    assert.equal(joined(segs), text);
  }
});

test("plugin markdown-it sinh thẻ a.src-link, không đụng code/liên kết, không cho HTML thô", () => {
  const md = new MarkdownIt({ html: false }).use(sourceLinkPlugin);
  const html = md.render(
    "Tổng **55.000.000** (Sheet Lương, dòng 2-5).\n\n`(Sheet A, dòng 1)` [x](https://a.vn) <b>đậm</b>",
  );
  assert.match(html, /<a href="#" class="src-link" data-sheet="Lương" data-row="2" title="[^"]+">2-5<\/a>/);
  assert.equal((html.match(/src-link/g) ?? []).length, 1); // trong code không thành liên kết
  assert.match(html, /<code>\(Sheet A, dòng 1\)<\/code>/);
  assert.match(html, /&lt;b&gt;đậm&lt;\/b&gt;/);
});

test("tên sheet có ký tự đặc biệt được thoát trong thuộc tính", () => {
  const md = new MarkdownIt({ html: false }).use(sourceLinkPlugin);
  const html = md.render('(Sheet A"<x>, dòng 3)');
  assert.match(html, /data-sheet="A&quot;&lt;x&gt;"/);
});

test("biến thể: dấu hai chấm, tên sheet có ngoặc, nguồn nằm trong ngoặc khác", () => {
  assert.deepEqual(links(splitSources("(Sheet Lương: dòng 5)")), [["Lương", 5, "5"]]);
  const nested = "Tổng (Sheet Lương (T11), các dòng 2, 3).";
  const segs = splitSources(nested);
  assert.deepEqual(links(segs), [
    ["Lương (T11)", 2, "2"],
    ["Lương (T11)", 3, "3"],
  ]);
  assert.equal(joined(segs), nested);
  const inner = "x (xem (Sheet A, dòng 4)) y";
  assert.deepEqual(links(splitSources(inner)), [["A", 4, "4"]]);
  assert.equal(joined(splitSources(inner)), inner);
  // "dòng 5" đứng riêng, ngoặc không có chữ Sheet: vẫn không thành liên kết
  assert.deepEqual(links(splitSources("ở dòng 5 (xem dòng 7)")), []);
});

test("prepareSourceMarkup bỏ in đậm/nghiêng trong ngoặc nguồn, giữ nguyên chỗ khác", () => {
  assert.equal(prepareSourceMarkup("A (Sheet **Lương**, dòng *5*)."), "A (Sheet Lương, dòng 5).");
  assert.equal(prepareSourceMarkup("(__Sheet A__, dòng 3)"), "(Sheet A, dòng 3)");
  assert.equal(prepareSourceMarkup("(Sheet Kho_1, dòng 3)"), "(Sheet Kho_1, dòng 3)");
  for (const keep of ["**đậm** (ghi chú *nghiêng*)", "(`Sheet **A**, dòng 1`)", "không có ngoặc **x**"]) {
    assert.equal(prepareSourceMarkup(keep), keep);
  }
  const md = new MarkdownIt({ html: false }).use(sourceLinkPlugin);
  const html = md.render(prepareSourceMarkup("Tổng **55.000.000** (Sheet **Lương**, dòng 2 và 4)."));
  assert.match(html, /<strong>55\.000\.000<\/strong>/);
  assert.equal((html.match(/class="src-link" data-sheet="Lương"/g) ?? []).length, 2);
});

test("sheetFromTableLabel", () => {
  assert.equal(sheetFromTableLabel("Sheet Lương tháng 11 / vùng A1:E6"), "Lương tháng 11");
  assert.equal(sheetFromTableLabel("khác"), null);
  assert.equal(sheetFromTableLabel(3), null);
});
