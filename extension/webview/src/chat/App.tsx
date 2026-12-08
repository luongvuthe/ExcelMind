// Khung chat ExcelMind (P11b): chọn file, hỏi đáp (các bước truy vấn hoặc streaming), dẫn nguồn bấm được,
// "Cách tính", số liệu token/thời gian, dừng, xóa hội thoại, ghi chú dữ liệu cập nhật, nút Đặt API key.
// Hội thoại lưu bằng vscode.getState/setState nên còn nguyên khi ẩn/hiện khung chat.
import MarkdownIt from "markdown-it";
import { useEffect, useMemo, useRef, useState, type KeyboardEvent, type MouseEvent } from "react";
import { CHAT_HISTORY_TURNS, CHAT_SAVED_TURNS, type ChatFile, type ChatToExtension, type ChatToWebview } from "../../../src/chat/messages";
import type { ToolCall } from "../../../src/python/protocol";
import { vscodeApi } from "../shared/vscodeApi";
import {
  applyMessage,
  buildHistory,
  describeQuery,
  describeResult,
  formatMetrics,
  restoreState,
  sourceRowsOf,
  trimItems,
  type ChatItem,
  type ChatTurn,
  type SavedState,
} from "./chatModel.ts";
import { prepareSourceMarkup, sourceLinkPlugin } from "./sourceLinks.ts";

const vscode = vscodeApi<ChatToExtension>();
// Tắt HTML thô: câu trả lời của AI không được chèn thẻ HTML vào webview.
const md = new MarkdownIt({ html: false, linkify: false, breaks: true }).use(sourceLinkPlugin);

let seq = 0;
const newTurnId = () => `t-${Date.now().toString(36)}-${++seq}`;
const baseName = (p: string) => p.split(/[\\/]/).pop() ?? p;
/** Chờ bao lâu sau thay đổi cuối mới lưu hội thoại vào workspaceState (streaming đổi liên tục). */
const PERSIST_DELAY_MS = 500;

export function App() {
  const initial = useMemo(() => restoreState(vscode.getState()), []);
  const [items, setItems] = useState<ChatItem[]>(initial.items);
  const [selected, setSelected] = useState<string | null>(initial.selected);
  const [files, setFiles] = useState<ChatFile[]>([]);
  const [keyMissing, setKeyMissing] = useState<{ model: string | null } | null>(null);
  const [input, setInput] = useState("");
  const selectRef = useRef<HTMLElement & { value: string }>(null);
  const listRef = useRef<HTMLDivElement>(null);
  // Hội thoại lưu ở extension chỉ dùng khi webview mở mà state trống (sau tải lại cửa sổ/mở lại VS Code).
  const canRestore = useRef(initial.items.length === 0);
  // Bỏ qua lần lưu ứng với lần render đầu / dữ liệu vừa khôi phục (không có gì mới để ghi).
  const skipPersist = useRef(true);

  const busyTurn = items.find((it): it is ChatTurn => it.kind === "turn" && it.status === "pending");

  // Lưu hội thoại để còn nguyên khi khung chat bị ẩn rồi hiện lại.
  useEffect(() => {
    const state: SavedState = { items, selected };
    vscode.setState(state);
  }, [items, selected]);

  // Lưu bền qua extension (workspaceState) để còn sau khi tải lại cửa sổ hoặc mở lại VS Code.
  useEffect(() => {
    if (skipPersist.current) {
      skipPersist.current = false;
      return;
    }
    canRestore.current = false;
    const timer = setTimeout(
      () => vscode.postMessage({ type: "persist", items: trimItems(items, CHAT_SAVED_TURNS) }),
      PERSIST_DELAY_MS,
    );
    return () => clearTimeout(timer);
  }, [items]);

  useEffect(() => {
    const onMessage = (event: MessageEvent<ChatToWebview>) => {
      const msg = event.data;
      switch (msg.type) {
        case "files":
          setFiles(msg.files);
          setSelected(msg.selected);
          break;
        case "keyStatus":
          setKeyMissing(msg.missing ? { model: msg.model } : null);
          break;
        case "restore":
          if (canRestore.current) {
            canRestore.current = false;
            const restored = restoreState({ items: msg.items }).items;
            if (restored.length) {
              skipPersist.current = true;
              setItems(restored);
            }
          }
          break;
        default:
          setItems((prev) => applyMessage(prev, msg));
      }
    };
    window.addEventListener("message", onMessage);
    vscode.postMessage({ type: "ready" });
    return () => window.removeEventListener("message", onMessage);
  }, []);

  // Chọn file bằng dropdown (sự kiện "change" của web component).
  useEffect(() => {
    const el = selectRef.current;
    if (!el) {
      return;
    }
    const onChange = () => {
      if (el.value) {
        vscode.postMessage({ type: "selectFile", path: el.value });
      }
    };
    el.addEventListener("change", onChange);
    return () => el.removeEventListener("change", onChange);
  }, [files.length > 0]);

  // Cuộn xuống cuối khi có nội dung mới.
  useEffect(() => {
    const el = listRef.current;
    el?.scrollTo({ top: el.scrollHeight });
  }, [items]);

  const send = () => {
    const question = input.trim();
    if (!question || !selected || busyTurn) {
      return;
    }
    const turn: ChatTurn = {
      kind: "turn",
      id: newTurnId(),
      file: selected,
      fileName: baseName(selected),
      question,
      status: "pending",
      tools: null,
      steps: [],
      text: "",
    };
    const history = buildHistory(items, selected, CHAT_HISTORY_TURNS);
    setItems((prev) => [...prev, turn]);
    setInput("");
    vscode.postMessage({ type: "ask", turnId: turn.id, file: selected, question, history });
  };

  const stop = () => {
    if (busyTurn) {
      vscode.postMessage({ type: "cancel", turnId: busyTurn.id });
    }
  };

  const clear = () => {
    stop();
    setItems([]);
  };

  const onKeyDown = (e: KeyboardEvent<HTMLTextAreaElement>) => {
    if (e.key === "Enter" && !e.shiftKey && !e.nativeEvent.isComposing) {
      e.preventDefault();
      send();
    }
  };

  const fileOptions = selected && !files.some((f) => f.path === selected) ? [{ path: selected, name: baseName(selected) }, ...files] : files;

  return (
    <div className="chat">
      <header className="toolbar">
        {fileOptions.length > 0 ? (
          <vscode-single-select ref={selectRef} value={selected ?? ""} className="file-select" aria-label="File đang hỏi">
            {fileOptions.map((f) => (
              <vscode-option key={f.path} value={f.path} selected={f.path === selected} description={f.path}>
                {f.name}
              </vscode-option>
            ))}
          </vscode-single-select>
        ) : (
          <span className="muted">Chưa chọn file</span>
        )}
        <vscode-button secondary title="Chọn file Excel/CSV khác" onClick={() => vscode.postMessage({ type: "pickFile" })}>
          Chọn file…
        </vscode-button>
        <vscode-button secondary title="Xóa toàn bộ hội thoại" disabled={items.length === 0} onClick={clear}>
          Xóa hội thoại
        </vscode-button>
      </header>

      {keyMissing && (
        <div className="banner">
          Chưa có API key cho {keyMissing.model ?? "model AI"} (SecretStorage hoặc file .env).
          <vscode-button onClick={() => vscode.postMessage({ type: "setApiKey" })}>Đặt API key</vscode-button>
        </div>
      )}

      <div className="messages" ref={listRef}>
        {items.length === 0 && (
          <div className="empty">
            Hỏi về dữ liệu trong file Excel, ví dụ "Tổng lương phòng Kế toán là bao nhiêu?". Câu trả lời có dẫn nguồn
            (Sheet, dòng): bấm vào để xem ô gốc.
          </div>
        )}
        {items.map((it) =>
          it.kind === "note" ? (
            <div key={it.id} className="note">
              {it.text}
            </div>
          ) : (
            <Turn key={it.id} turn={it} />
          ),
        )}
      </div>

      <footer className="composer">
        <textarea
          value={input}
          rows={3}
          placeholder={selected ? `Hỏi về ${baseName(selected)} (Enter để gửi, Shift+Enter xuống dòng)` : "Chọn file Excel trước"}
          disabled={!selected}
          onChange={(e) => setInput(e.target.value)}
          onKeyDown={onKeyDown}
        />
        {busyTurn ? (
          <vscode-button onClick={stop}>Dừng</vscode-button>
        ) : (
          <vscode-button disabled={!input.trim() || !selected} onClick={send}>
            Gửi
          </vscode-button>
        )}
      </footer>
    </div>
  );
}

function reveal(file: string, sheet: string, row: number) {
  vscode.postMessage({ type: "reveal", file, sheet, row });
}

/** Bấm liên kết nguồn trong câu trả lời (thẻ <a class="src-link"> do plugin markdown-it sinh). */
function onAnswerClick(turn: ChatTurn, e: MouseEvent<HTMLDivElement>) {
  const a = (e.target as HTMLElement).closest("a.src-link") as HTMLAnchorElement | null;
  if (!a) {
    return;
  }
  e.preventDefault();
  const sheet = a.dataset.sheet;
  const row = Number(a.dataset.row);
  if (sheet && Number.isInteger(row) && row > 0) {
    reveal(turn.file, sheet, row);
  }
}

function Turn({ turn }: { turn: ChatTurn }) {
  const html = useMemo(() => (turn.text ? md.render(prepareSourceMarkup(turn.text)) : ""), [turn.text]);
  const calls = turn.result?.tool_calls ?? turn.steps;
  return (
    <div className="turn">
      <div className="question">
        <span className="file-tag">{turn.fileName}</span>
        {turn.question}
      </div>
      <div className="answer">
        {turn.status === "pending" && (
          <div className="status">
            <vscode-progress-ring className="spinner" />
            {turn.tools === false ? "Đang trả lời…" : turn.steps.length ? "Đang truy vấn dữ liệu…" : "Đang hỏi AI…"}
          </div>
        )}
        {turn.status === "pending" && turn.tools !== false && turn.steps.length > 0 && (
          <ol className="steps">
            {turn.steps.map((c, i) => (
              <li key={i}>
                <StepText call={c} />
              </li>
            ))}
          </ol>
        )}
        {html && (turn.status !== "pending" || turn.tools === false) && (
          <div className="md" onClick={(e) => onAnswerClick(turn, e)} dangerouslySetInnerHTML={{ __html: html }} />
        )}
        {turn.status === "done" && !turn.text.trim() && <div className="muted">(AI không trả lời nội dung.)</div>}
        {turn.status === "error" && (
          <div className="error">
            {turn.error}
            {turn.authError && (
              <vscode-button onClick={() => vscode.postMessage({ type: "setApiKey" })}>Đặt API key</vscode-button>
            )}
          </div>
        )}
        {turn.status === "cancelled" && <div className="muted">Đã dừng.</div>}
        {turn.status === "interrupted" && <div className="muted">Bị gián đoạn (cửa sổ được tải lại). Hãy hỏi lại.</div>}
        {turn.status === "done" && calls.length > 0 && (
          <details className="howto">
            <summary>Cách tính ({calls.length} lượt truy vấn)</summary>
            <ol>
              {calls.map((c, i) => (
                <li key={i}>
                  <StepText call={c} />
                  <SourceRows call={c} file={turn.file} />
                </li>
              ))}
            </ol>
          </details>
        )}
        {turn.status === "done" && turn.result && <div className="metrics">{formatMetrics(turn.result)}</div>}
      </div>
    </div>
  );
}

function StepText({ call }: { call: ToolCall }) {
  return (
    <>
      <span className="query">{describeQuery(call.args)}</span>
      <span className={typeof call.result.error === "string" ? "result error" : "result"}> → {describeResult(call.result)}</span>
    </>
  );
}

function SourceRows({ call, file }: { call: ToolCall; file: string }) {
  const { sheet, rows, total } = sourceRowsOf(call);
  if (!sheet || rows.length === 0) {
    return null;
  }
  return (
    <div className="sources">
      Dòng nguồn ({sheet}):{" "}
      {rows.map((r, i) => (
        <span key={r}>
          {i > 0 && ", "}
          <a
            href="#"
            className="src-link"
            title={`Xem Sheet ${sheet}, dòng ${r}`}
            onClick={(e) => {
              e.preventDefault();
              reveal(file, sheet, r);
            }}
          >
            {r}
          </a>
        </span>
      ))}
      {total > rows.length && ` … (${total} dòng)`}
    </div>
  );
}
