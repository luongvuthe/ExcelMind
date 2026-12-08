// Lưới ô gốc của file Excel: chọn sheet, tô vùng bảng/mô tả, tải theo đoạn 500 dòng,
// nhận message reveal {sheet, row} để cuộn tới và tô sáng một dòng.
import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import type { SheetGridResult } from "../../../src/python/protocol";
import {
  PREVIEW_WINDOW_ROWS,
  type ExtensionToWebview,
  type WebviewToExtension,
} from "../../../src/preview/messages";
import { vscodeApi } from "../shared/vscodeApi";
import {
  buildLayout,
  columnLetter,
  type LayoutCell,
  truncationNote,
  windowContains,
  windowEnd,
  windowStartFor,
} from "./gridModel";

const INVALID_PARAMS = -32602;
const vscode = vscodeApi<WebviewToExtension>();

interface Highlight {
  sheet: string;
  row: number;
}

interface Pending {
  id: number;
  sheet: string | null;
  /** Dòng cần cuộn tới sau khi tải xong. */
  scrollTo: number | null;
}

export function App() {
  const [fileName, setFileName] = useState("");
  const [grid, setGrid] = useState<SheetGridResult | null>(null);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [highlight, setHighlight] = useState<Highlight | null>(null);
  // Tăng mỗi lần cần cuộn lại (reveal trong phần đang hiện).
  const [scrollTick, setScrollTick] = useState(0);

  const gridRef = useRef<SheetGridResult | null>(null);
  const nextId = useRef(0);
  const pending = useRef<Pending | null>(null);
  const scrollTarget = useRef<number | null>(null);
  const selectRef = useRef<HTMLElement & { value: string }>(null);
  gridRef.current = grid;

  const requestGrid = useCallback((sheet: string | null, startRow: number, scrollTo: number | null = null) => {
    const id = ++nextId.current;
    pending.current = { id, sheet, scrollTo };
    setLoading(true);
    vscode.postMessage({ type: "getGrid", id, sheet, startRow });
  }, []);

  useEffect(() => {
    const onMessage = (event: MessageEvent<ExtensionToWebview>) => {
      const msg = event.data;
      const current = gridRef.current;
      switch (msg.type) {
        case "file":
          setFileName(msg.name);
          setGrid(null);
          setHighlight(null);
          setError(null);
          requestGrid(null, 1);
          break;
        case "grid": {
          const p = pending.current;
          if (!p || p.id !== msg.id) {
            return; // phản hồi cũ
          }
          pending.current = null;
          scrollTarget.current = p.scrollTo;
          setLoading(false);
          setError(null);
          setGrid(msg.grid);
          break;
        }
        case "gridError": {
          const p = pending.current;
          if (!p || p.id !== msg.id) {
            return;
          }
          pending.current = null;
          setLoading(false);
          if (msg.code === INVALID_PARAMS && p.sheet !== null) {
            // Sheet không còn (bị xóa/đổi tên): quay về sheet đầu.
            setError(msg.message);
            requestGrid(null, 1);
            return;
          }
          setError(msg.message);
          break;
        }
        case "reveal":
          setHighlight({ sheet: msg.sheet, row: msg.row });
          if (current && current.sheet === msg.sheet && windowContains(current, msg.row)) {
            scrollTarget.current = msg.row;
            setScrollTick((t) => t + 1);
          } else {
            requestGrid(msg.sheet, windowStartFor(msg.row, PREVIEW_WINDOW_ROWS), msg.row);
          }
          break;
        case "refresh":
          requestGrid(current?.sheet ?? null, current?.start_row ?? 1, null);
          break;
      }
    };
    window.addEventListener("message", onMessage);
    vscode.postMessage({ type: "ready" });
    return () => window.removeEventListener("message", onMessage);
  }, [requestGrid]);

  // Chọn sheet bằng dropdown (sự kiện "change" của web component).
  useEffect(() => {
    const el = selectRef.current;
    if (!el) {
      return;
    }
    const onChange = () => {
      if (el.value && el.value !== gridRef.current?.sheet) {
        requestGrid(el.value, 1);
      }
    };
    el.addEventListener("change", onChange);
    return () => el.removeEventListener("change", onChange);
  }, [requestGrid, grid !== null]);

  // Sau khi vẽ: cuộn tới dòng cần xem rồi báo extension.
  useEffect(() => {
    if (!grid) {
      return;
    }
    const target = scrollTarget.current;
    scrollTarget.current = null;
    if (target !== null) {
      document.getElementById(`r-${target}`)?.scrollIntoView({ block: "center" });
    } else {
      document.querySelector(".grid-wrap")?.scrollTo({ top: 0 });
    }
    const hl = highlight && highlight.sheet === grid.sheet ? highlight.row : null;
    vscode.postMessage({ type: "rendered", sheet: grid.sheet, startRow: grid.start_row, highlightRow: hl });
  }, [grid, scrollTick]);

  const layout = useMemo(() => (grid ? buildLayout(grid) : null), [grid]);
  const note = grid ? truncationNote(grid) : null;
  const hlRow = grid && highlight && highlight.sheet === grid.sheet ? highlight.row : null;
  const canPrev = Boolean(grid && grid.start_row > 1);
  const canNext = Boolean(grid && windowEnd(grid) < grid.n_rows);

  const page = (dir: -1 | 1) => {
    if (!grid) {
      return;
    }
    const start = Math.max(1, grid.start_row + dir * PREVIEW_WINDOW_ROWS);
    requestGrid(grid.sheet, start);
  };

  return (
    <div className="app">
      <header className="toolbar">
        <span className="file" title={fileName}>
          {fileName}
        </span>
        {grid && (
          <vscode-single-select ref={selectRef} value={grid.sheet} className="sheet-select" aria-label="Chọn sheet">
            {grid.sheets.map((s) => (
              <vscode-option key={s.name} value={s.name} selected={s.name === grid.sheet}>
                {s.hidden ? `${s.name} (ẩn)` : s.name}
              </vscode-option>
            ))}
          </vscode-single-select>
        )}
        <vscode-button secondary disabled={!canPrev || loading} onClick={() => page(-1)}>
          Đoạn trước
        </vscode-button>
        <vscode-button secondary disabled={!canNext || loading} onClick={() => page(1)}>
          Đoạn sau
        </vscode-button>
        <vscode-button
          secondary
          disabled={loading}
          onClick={() => requestGrid(grid?.sheet ?? null, grid?.start_row ?? 1)}
        >
          Làm mới
        </vscode-button>
        {loading && <vscode-progress-ring className="spinner" />}
        <span className="legend">
          <span className="swatch region-table" /> Vùng bảng
          <span className="swatch region-desc" /> Vùng mô tả
          {hlRow !== null && (
            <>
              <span className="swatch hl-swatch" /> Dòng {hlRow}
            </>
          )}
        </span>
      </header>
      {error && <div className="note error">{error}</div>}
      {note && <div className="note warn">{note}</div>}
      {grid?.hidden && <div className="note">Sheet này đang bị ẩn trong Excel.</div>}
      {layout && layout.rows.length === 0 && grid && grid.n_rows === 0 && <div className="note">Sheet trống.</div>}
      {layout && layout.rows.length > 0 && (
        <div className="grid-wrap">
          <table className="grid">
            <thead>
              <tr>
                <th className="corner" />
                {Array.from({ length: layout.nCols }, (_, i) => (
                  <th key={i} className="colhead">
                    {columnLetter(i + 1)}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {layout.rows.map((r) => (
                <tr key={r.row} id={`r-${r.row}`} className={r.row === hlRow ? "hl" : undefined}>
                  <th className="rowhead">{r.row}</th>
                  {r.cells.map((c) => (
                    <GridTd key={c.col} c={c} />
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

function GridTd({ c }: { c: LayoutCell }) {
  const classes = [
    c.region === "TABLE" ? "region-table" : c.region === "DESCRIPTION" ? "region-desc" : "",
    c.cell && (c.cell.type === "number" || c.cell.type === "date") ? "num" : "",
    c.cell?.type === "error" ? "err" : "",
    c.rowSpan > 1 || c.colSpan > 1 ? "merged" : "",
    c.clipped ? "clipped" : "",
  ].filter(Boolean);
  let title: string | undefined;
  if (c.cell) {
    // Địa chỉ + toàn văn (ô dài bị cắt "…") + công thức
    title = `${c.cell.ref}: ${c.cell.text}` + (c.cell.formula ? `
${c.cell.formula}` : "");
    if (c.clipped) {
      title += " (ô gộp, phần còn lại nằm ngoài đoạn đang hiện)";
    }
  }
  return (
    <td rowSpan={c.rowSpan} colSpan={c.colSpan} className={classes.join(" ") || undefined} title={title}>
      {c.cell?.text}
    </td>
  );
}
