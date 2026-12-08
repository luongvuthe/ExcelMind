// Logic thuần của lưới xem trước: dựng ma trận ô (colspan/rowspan cho ô gộp, cắt theo cửa sổ),
// tô vùng, tính cửa sổ chứa một dòng. Không đụng DOM để test được bằng node --test.
import type { GridCell, GridRegion, SheetGridResult } from "../../../src/python/protocol";

export type RegionKind = GridRegion["kind"];

export interface LayoutCell {
  row: number;
  col: number;
  /** Ô có dữ liệu (ô góc nếu là ô gộp); undefined là ô trống. */
  cell?: GridCell;
  rowSpan: number;
  colSpan: number;
  /** Ô gộp bị cửa sổ cắt (bắt đầu phía trên hoặc kéo dài quá cửa sổ). */
  clipped: boolean;
  region?: RegionKind;
}

export interface LayoutRow {
  row: number;
  cells: LayoutCell[];
}

export interface GridLayout {
  sheet: string;
  startRow: number;
  /** Dòng cuối đang hiện (< startRow nếu cửa sổ trống). */
  endRow: number;
  nCols: number;
  rows: LayoutRow[];
}

/** Chữ cái cột Excel: 1 -> A, 27 -> AA. */
export function columnLetter(col: number): string {
  let s = "";
  for (let n = col; n > 0; n = Math.floor((n - 1) / 26)) {
    s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  }
  return s;
}

/** Dòng cuối của cửa sổ đang hiện. */
export function windowEnd(grid: SheetGridResult): number {
  return Math.min(grid.n_rows, grid.start_row + grid.max_rows - 1);
}

/** Dòng có nằm trong phần lưới đang hiện không. */
export function windowContains(grid: SheetGridResult, row: number): boolean {
  return row >= grid.start_row && row <= windowEnd(grid);
}

/** Dòng đầu của cửa sổ `size` dòng chứa `row`: dòng đó nằm gần đầu (sau 1/5 cửa sổ) để còn ngữ cảnh phía trên. */
export function windowStartFor(row: number, size: number): number {
  return Math.max(1, row - Math.floor(size / 5));
}

function regionAt(regions: GridRegion[], row: number, col: number): RegionKind | undefined {
  for (const r of regions) {
    if (row >= r.min_row && row <= r.max_row && col >= r.min_col && col <= r.max_col) {
      return r.kind;
    }
  }
  return undefined;
}

/** Dựng ma trận hiển thị từ kết quả get_sheet_grid. */
export function buildLayout(grid: SheetGridResult): GridLayout {
  const startRow = grid.start_row;
  const endRow = windowEnd(grid);
  const nCols = Math.min(grid.n_cols, grid.max_cols);
  const key = (r: number, c: number) => `${r}:${c}`;
  const cells = new Map<string, GridCell>();
  for (const c of grid.cells) {
    cells.set(key(c.row, c.col), c);
  }

  // Ô gộp: ô neo là góc trên-trái của phần nằm trong cửa sổ; các ô còn lại bị che.
  const anchors = new Map<string, LayoutCell>();
  const covered = new Set<string>();
  for (const m of grid.merged) {
    const r0 = Math.max(m.min_row, startRow);
    const r1 = Math.min(m.max_row, endRow);
    const c0 = m.min_col;
    const c1 = Math.min(m.max_col, nCols);
    if (r0 > r1 || c0 > c1) {
      continue;
    }
    anchors.set(key(r0, c0), {
      row: r0,
      col: c0,
      cell: cells.get(key(m.min_row, m.min_col)),
      rowSpan: r1 - r0 + 1,
      colSpan: c1 - c0 + 1,
      clipped: r0 !== m.min_row || r1 !== m.max_row || c1 !== m.max_col,
      region: regionAt(grid.regions, m.min_row, m.min_col),
    });
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        if (r !== r0 || c !== c0) {
          covered.add(key(r, c));
        }
      }
    }
  }

  const rows: LayoutRow[] = [];
  for (let r = startRow; r <= endRow; r++) {
    const rowCells: LayoutCell[] = [];
    for (let c = 1; c <= nCols; c++) {
      const k = key(r, c);
      if (covered.has(k)) {
        continue;
      }
      rowCells.push(
        anchors.get(k) ?? {
          row: r,
          col: c,
          cell: cells.get(k),
          rowSpan: 1,
          colSpan: 1,
          clipped: false,
          region: regionAt(grid.regions, r, c),
        },
      );
    }
    rows.push({ row: r, cells: rowCells });
  }
  return { sheet: grid.sheet, startRow, endRow, nCols, rows };
}

const fmt = (n: number) => n.toLocaleString("vi-VN");

/** Câu báo lưới bị cắt (null nếu đang hiện đủ). */
export function truncationNote(grid: SheetGridResult): string | null {
  const parts: string[] = [];
  const end = windowEnd(grid);
  if (grid.n_rows === 0) {
    return null;
  }
  if (grid.start_row > grid.n_rows) {
    return `Không có dòng nào từ dòng ${fmt(grid.start_row)} (sheet có ${fmt(grid.n_rows)} dòng).`;
  }
  if (grid.start_row > 1 || end < grid.n_rows) {
    parts.push(`dòng ${fmt(grid.start_row)}–${fmt(end)} trên ${fmt(grid.n_rows)} dòng`);
  }
  if (grid.n_cols > grid.max_cols) {
    parts.push(`cột A–${columnLetter(grid.max_cols)} trên ${fmt(grid.n_cols)} cột`);
  }
  return parts.length ? `Lưới bị cắt: đang hiện ${parts.join(", ")}.` : null;
}
