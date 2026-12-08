// Tách nguồn dạng "(Sheet X, dòng Y)" trong câu trả lời thành liên kết (P11b), và plugin markdown-it
// biến chúng thành thẻ <a class="src-link" data-sheet data-row>. Logic thuần, test bằng node --test.
import type MarkdownIt from "markdown-it";

/** Đối tượng markdown-it (kiểu lấy từ hàm khởi tạo: @types/markdown-it bản CJS/ESM khác nhau). */
type Md = InstanceType<typeof MarkdownIt>;

export type Segment =
  | { kind: "text"; text: string }
  /** text: phần chữ được gắn liên kết ("5" hoặc "5-9"); row: dòng mở khi bấm (dòng đầu của khoảng). */
  | { kind: "link"; text: string; sheet: string; row: number };

/** Nội dung trong một cặp ngoặc đơn, cho phép lồng MỘT tầng ("Sheet Lương (T11), dòng 5"); không xuống dòng. */
const PAREN_RE = /\(((?:[^()\n]|\([^()\n]*\))+)\)/g;
/** Độ dài nội dung ngoặc được xét. */
const MIN_PAREN = 3;
const MAX_PAREN = 400;
/**
 * Một nguồn trong ngoặc: "Sheet <tên>, [các] dòng <danh sách>" hoặc "Sheet <tên>: dòng …" (Excel không cho
 * ":" trong tên sheet nên tách được an toàn); nhiều nguồn ngăn bằng ";".
 */
const PART_RE = /^\s*sheet\s+(.+?)\s*[,:]\s*(?:các\s+)?dòng\s+(.+?)\s*$/diu;
/** Ký hiệu nhấn mạnh Markdown bị bỏ trong ngoặc nguồn: "*", "**", "***", "__", "___" ("_" đơn giữ: có trong tên sheet). */
const EMPHASIS_RE = /\*{1,3}|_{2,3}/g;
/** Danh sách dòng hợp lệ: số, khoảng "5-9", ngăn bằng ",", "và", "đến", "tới". */
const ROWS_RE = /^\d+(?:\s*(?:[-–]|,|và|đến|tới)\s*\d+)*$/u;
/** Một số dòng hoặc một khoảng. */
const ROW_TOKEN_RE = /\d+(?:\s*[-–]\s*\d+)?/gu;
const QUOTES = /^["'“”‘’«»]+|["'“”‘’«»]+$/gu;

interface Link {
  start: number;
  end: number;
  sheet: string;
  row: number;
}

/** Liên kết trong nội dung một cặp ngoặc (null nếu không phải nguồn hợp lệ). base = vị trí đầu nội dung. */
function parseParen(content: string, base: number): Link[] | null {
  const links: Link[] = [];
  let offset = 0;
  for (const part of content.split(";")) {
    const m = PART_RE.exec(part);
    if (!m || !m.indices) {
      return null;
    }
    const sheet = m[1].replace(QUOTES, "").trim();
    const rows = m[2];
    if (!sheet || !ROWS_RE.test(rows)) {
      return null;
    }
    const rowsStart = base + offset + m.indices[2]![0];
    for (const t of rows.matchAll(ROW_TOKEN_RE)) {
      const start = rowsStart + t.index;
      links.push({ start, end: start + t[0].length, sheet, row: parseInt(t[0], 10) });
    }
    offset += part.length + 1;
  }
  return links;
}

/**
 * Liên kết nguồn trong text (base = vị trí của text trong chuỗi gốc). Ngoặc ngoài không phải nguồn thì
 * xét các ngoặc con bên trong ("(xem (Sheet A, dòng 5))").
 */
function collectLinks(text: string, base: number, depth = 0): Link[] {
  const links: Link[] = [];
  for (const m of text.matchAll(PAREN_RE)) {
    const content = m[1];
    const start = base + m.index + 1;
    const found = content.length >= MIN_PAREN && content.length <= MAX_PAREN ? parseParen(content, start) : null;
    if (found) {
      links.push(...found);
    } else if (depth === 0 && content.includes("(")) {
      links.push(...collectLinks(content, start, depth + 1));
    }
  }
  return links;
}

/** Tách chuỗi thành đoạn chữ thường và liên kết nguồn (giữ nguyên toàn văn khi ghép lại). */
export function splitSources(text: string): Segment[] {
  const out: Segment[] = [];
  let last = 0;
  for (const l of collectLinks(text, 0)) {
    if (l.start > last) {
      out.push({ kind: "text", text: text.slice(last, l.start) });
    }
    out.push({ kind: "link", text: text.slice(l.start, l.end), sheet: l.sheet, row: l.row });
    last = l.end;
  }
  if (last < text.length || out.length === 0) {
    out.push({ kind: "text", text: text.slice(last) });
  }
  return out;
}

/**
 * Chuẩn bị Markdown trước khi render: trong ngoặc là nguồn mà AI lỡ in đậm/nghiêng một phần
 * ("(Sheet **Lương**, dòng 5)") thì bỏ ký hiệu nhấn mạnh, để markdown-it không cắt nguồn thành nhiều
 * token. Ngoặc có dấu ` (code) hoặc không phải nguồn thì giữ nguyên.
 */
export function prepareSourceMarkup(markdown: string): string {
  return markdown.replace(PAREN_RE, (whole: string, content: string) => {
    if (content.includes("`") || !/\*|__/.test(content)) {
      return whole;
    }
    const plain = content.replace(EMPHASIS_RE, "");
    return parseParen(plain, 0) ? `(${plain})` : whole;
  });
}

/** "Sheet Lương / vùng A1:E6" (trường table của kết quả query_table) -> "Lương". */
export function sheetFromTableLabel(label: unknown): string | null {
  if (typeof label !== "string") {
    return null;
  }
  const m = /^Sheet\s+(.+?)\s+\/\s+vùng\s+\S+$/u.exec(label.trim());
  return m ? m[1] : null;
}

/**
 * Plugin markdown-it: nguồn trong chữ thường (không nằm trong liên kết/code) thành
 * <a href="#" class="src-link" data-sheet="…" data-row="…">. Chạy sau text_join nên "5-9" không bị tách.
 */
export const sourceLinkPlugin = (md: Md): void => {
  md.core.ruler.push("excelmind_sources", (state) => {
    for (const block of state.tokens) {
      if (block.type !== "inline" || !block.children) {
        continue;
      }
      const children: typeof block.children = [];
      let inLink = 0;
      for (const tok of block.children) {
        if (tok.type === "link_open") {
          inLink++;
        } else if (tok.type === "link_close") {
          inLink--;
        }
        const segments = tok.type === "text" && inLink === 0 ? splitSources(tok.content) : null;
        if (!segments || (segments.length === 1 && segments[0].kind === "text")) {
          children.push(tok);
          continue;
        }
        for (const s of segments) {
          if (s.kind === "text") {
            const t = new state.Token("text", "", 0);
            t.content = s.text;
            children.push(t);
            continue;
          }
          const open = new state.Token("link_open", "a", 1);
          open.attrs = [
            ["href", "#"],
            ["class", "src-link"],
            ["data-sheet", s.sheet],
            ["data-row", String(s.row)],
            ["title", `Xem Sheet ${s.sheet}, dòng ${s.row}`],
          ];
          const t = new state.Token("text", "", 0);
          t.content = s.text;
          children.push(open, t, new state.Token("link_close", "a", -1));
        }
      }
      block.children = children;
    }
  });
};
