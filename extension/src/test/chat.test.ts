// Test khung chat (P11b): ChatSession với client RPC giả (ask/progress, ask/chunk, hủy, lỗi xác thực,
// document/changed, history) và khung chat thật trong Activity Bar (webview nạp xong, chọn file).
import * as assert from "node:assert";
import * as path from "node:path";
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import { ChatSession, RpcClient, trimHistory } from "../chat/chatSession";
import { CHAT_HISTORY_KEY, loadChatHistory, saveChatHistory } from "../chat/chatView";
import { CHAT_SAVED_TURNS, ChatToWebview } from "../chat/messages";
import type { ExcelMindApi } from "../extension";
import { AskParams, AskResult, RpcErrorCode } from "../python/protocol";

const REPO_ROOT = path.resolve(__dirname, "..", "..", "..");
const FIXTURES = path.join(REPO_ROOT, "core", "tests", "fixtures");

interface PendingRequest {
  method: string;
  params: AskParams;
  token?: vscode.CancellationToken;
  resolve: (r: unknown) => void;
  reject: (e: unknown) => void;
}

/** Client RPC giả: giữ request để test tự trả lời, phát notification bằng emit(). */
class FakeClient implements RpcClient {
  readonly requests: PendingRequest[] = [];
  private readonly handlers = new Map<string, Set<(p: unknown) => void>>();

  request<R>(method: string, params?: object, token?: vscode.CancellationToken): Promise<R> {
    return new Promise<R>((resolve, reject) => {
      const req: PendingRequest = {
        method,
        params: params as AskParams,
        token,
        resolve: resolve as (r: unknown) => void,
        reject,
      };
      this.requests.push(req);
      // giống vscode-jsonrpc + máy chủ: hủy thì máy chủ trả ngay -32800
      token?.onCancellationRequested(() => reject(new ResponseError(RpcErrorCode.RequestCancelled, "Yêu cầu đã bị hủy.")));
    });
  }

  onNotification<P>(method: string, handler: (params: P) => void): vscode.Disposable {
    let set = this.handlers.get(method);
    if (!set) {
      set = new Set();
      this.handlers.set(method, set);
    }
    const h = handler as (p: unknown) => void;
    set.add(h);
    return new vscode.Disposable(() => set.delete(h));
  }

  emit(method: string, params: unknown): void {
    for (const h of this.handlers.get(method) ?? []) {
      h(params);
    }
  }

  get handlerCount(): number {
    return [...this.handlers.values()].reduce((n, s) => n + s.size, 0);
  }
}

function answer(text: string, toolCalls = 0): AskResult {
  return {
    text,
    model: "fake/model",
    input_tokens: 10,
    output_tokens: 2,
    elapsed: 0.5,
    tool_calls: Array.from({ length: toolCalls }, () => ({ args: {}, result: { value: 1 } })),
    context: { truncated: false, tokens: 5 },
  };
}

const tick = () => new Promise((r) => setTimeout(r, 0));

suite("ChatSession (client RPC giả)", () => {
  let client: FakeClient;
  let posted: ChatToWebview[];
  let session: ChatSession;
  let current: string | undefined;

  setup(() => {
    client = new FakeClient();
    posted = [];
    current = undefined;
    session = new ChatSession(
      client,
      (m) => posted.push(m),
      (a, b) => a.toLowerCase() === b.toLowerCase(),
      () => current,
    );
  });

  teardown(() => session.dispose());

  test("trimHistory giữ 3 lượt cuối có đủ chữ", () => {
    const h = [1, 2, 3, 4, 5].map((i) => ({ question: `q${i}`, answer: i === 4 ? " " : `a${i}` }));
    assert.deepStrictEqual(
      trimHistory(h).map((t) => t.question),
      ["q2", "q3", "q5"],
    );
  });

  test("ask có công cụ: tham số, history, progress theo request_id, answer", async () => {
    const history = [1, 2, 3, 4].map((i) => ({ question: `q${i}`, answer: `a${i}` }));
    const done = session.ask("t1", "D:\\a.xlsx", "Tổng?", history, { tools: true, model: "gemini/x" });
    await tick();
    assert.strictEqual(session.activeTurn, "t1");
    const req = client.requests[0];
    assert.strictEqual(req.method, "ask");
    assert.deepStrictEqual(req.params, {
      path: "D:\\a.xlsx",
      question: "Tổng?",
      tools: true,
      history: history.slice(1),
      model: "gemini/x",
    });
    client.emit("ask/progress", { request_id: 7, tool_call: { args: { a: 1 }, result: { matched_rows: 3 } } });
    client.emit("ask/progress", { request_id: 99, tool_call: { args: {}, result: {} } }); // ask khác: bỏ
    client.emit("ask/progress", { request_id: 7, tool_call: { args: { a: 2 }, result: { value: 5 } } });
    req.resolve(answer("Tổng là 5 (Sheet A, dòng 2).", 2));
    await done;
    assert.deepStrictEqual(
      posted.map((m) => m.type),
      ["started", "progress", "progress", "answer"],
    );
    assert.deepStrictEqual(posted[0], { type: "started", turnId: "t1", tools: true });
    const answered = posted[3];
    assert.ok(answered.type === "answer" && answered.result.tool_calls.length === 2);
    assert.strictEqual(session.activeTurn, undefined);
    // notification sau khi xong bị bỏ
    client.emit("ask/progress", { request_id: 7, tool_call: { args: {}, result: {} } });
    assert.strictEqual(posted.length, 4);
  });

  test("ask không công cụ: chunk, không gửi model khi trống", async () => {
    const done = session.ask("t2", "D:\\a.xlsx", "Hỏi?", [], { tools: false });
    await tick();
    assert.strictEqual(client.requests[0].params.model, undefined);
    assert.strictEqual(client.requests[0].params.tools, false);
    client.emit("ask/chunk", { request_id: 1, text: "Tổng " });
    client.emit("ask/chunk", { request_id: 1, text: "là 5" });
    client.requests[0].resolve(answer("Tổng là 5"));
    await done;
    const chunks = posted.filter((m) => m.type === "chunk").map((m) => (m.type === "chunk" ? m.text : ""));
    assert.deepStrictEqual(chunks, ["Tổng ", "là 5"]);
  });

  test("hủy: CancellationToken được hủy, báo cancelled ngay, bỏ kết quả và notification muộn", async () => {
    const done = session.ask("t3", "D:\\a.xlsx", "Hỏi?", [], { tools: true });
    await tick();
    const req = client.requests[0];
    client.emit("ask/progress", { request_id: 3, tool_call: { args: {}, result: {} } });
    session.cancel("khác"); // sai lượt: không làm gì
    assert.strictEqual(req.token?.isCancellationRequested, false);
    session.cancel("t3");
    assert.strictEqual(req.token?.isCancellationRequested, true);
    assert.strictEqual(posted[posted.length - 1].type, "cancelled");
    assert.strictEqual(session.activeTurn, undefined);
    client.emit("ask/progress", { request_id: 3, tool_call: { args: {}, result: {} } });
    req.resolve(answer("muộn"));
    await done;
    assert.deepStrictEqual(
      posted.map((m) => m.type),
      ["started", "progress", "cancelled"],
    );
    // hủy xong thì hỏi tiếp được
    const next = session.ask("t4", "D:\\a.xlsx", "Hỏi lại?", [], { tools: true });
    await tick();
    client.requests[1].resolve(answer("ok"));
    await next;
    assert.strictEqual(posted[posted.length - 1].type, "answer");
  });

  test("máy chủ trả -32800 (hủy từ nơi khác) cũng là cancelled", async () => {
    const done = session.ask("t5", "D:\\a.xlsx", "Hỏi?", [], { tools: true });
    await tick();
    client.requests[0].reject(new ResponseError(RpcErrorCode.RequestCancelled, "Yêu cầu đã bị hủy."));
    await done;
    assert.strictEqual(posted[posted.length - 1].type, "cancelled");
  });

  test("lỗi: -32003 kind auth -> auth true; lỗi khác -> auth false; đang chạy thì từ chối lượt mới", async () => {
    const done = session.ask("t6", "D:\\a.xlsx", "Hỏi?", [], { tools: true });
    await tick();
    await session.ask("t7", "D:\\a.xlsx", "Chen ngang?", [], { tools: true });
    assert.deepStrictEqual(posted[posted.length - 1].type, "error");
    assert.strictEqual(client.requests.length, 1);
    client.requests[0].reject(new ResponseError(RpcErrorCode.AiError, "API key không hợp lệ", { kind: "auth" }));
    await done;
    const err = posted[posted.length - 1];
    assert.ok(err.type === "error" && err.turnId === "t6" && err.auth);

    const done2 = session.ask("t8", "D:\\a.xlsx", "Hỏi?", [], { tools: true });
    await tick();
    client.requests[1].reject(new ResponseError(RpcErrorCode.AiError, "Hết hạn mức"));
    await done2;
    const err2 = posted[posted.length - 1];
    assert.ok(err2.type === "error" && !err2.auth && err2.message === "Hết hạn mức");
  });

  test("document/changed của file đang hỏi -> dataChanged; file khác bị bỏ", () => {
    current = "D:\\Data\\a.xlsx";
    client.emit("document/changed", { path: "d:\\data\\A.xlsx", changes: { summary: ["Sheet S, thêm 3 dòng"] } });
    client.emit("document/changed", { path: "D:\\data\\b.xlsx", changes: { summary: [] } });
    assert.strictEqual(posted.length, 1);
    const m = posted[0];
    assert.ok(m.type === "dataChanged" && m.file === current && m.summary[0] === "Sheet S, thêm 3 dòng");
    assert.ok(!Number.isNaN(Date.parse(m.type === "dataChanged" ? m.at : "")));
  });

  test("dispose gỡ handler notification", () => {
    assert.strictEqual(client.handlerCount, 3);
    session.dispose();
    assert.strictEqual(client.handlerCount, 0);
  });
});

suite("Lưu hội thoại (workspaceState)", () => {
  /** Memento giả trong bộ nhớ. */
  class FakeMemento implements vscode.Memento {
    readonly data = new Map<string, unknown>();
    keys(): readonly string[] {
      return [...this.data.keys()];
    }
    get<T>(key: string, defaultValue?: T): T | undefined {
      return this.data.has(key) ? (this.data.get(key) as T) : defaultValue;
    }
    update(key: string, value: unknown): Thenable<void> {
      if (value === undefined) {
        this.data.delete(key);
      } else {
        this.data.set(key, value);
      }
      return Promise.resolve();
    }
  }

  test("lưu, đọc lại, giới hạn số mục, xóa khi rỗng, bỏ dữ liệu hỏng", async () => {
    const state = new FakeMemento();
    assert.deepStrictEqual(loadChatHistory(state), []);
    const items = [{ kind: "turn", id: "a" }, { kind: "note", id: "n" }];
    await saveChatHistory(state, items);
    assert.deepStrictEqual(loadChatHistory(state), items);

    const many = Array.from({ length: 2 * CHAT_SAVED_TURNS + 80 }, (_, i) => ({ kind: "turn", id: String(i) }));
    await saveChatHistory(state, many);
    const saved = loadChatHistory(state) as { id: string }[];
    assert.ok(saved.length < many.length);
    assert.strictEqual(saved[saved.length - 1].id, many[many.length - 1].id);

    await saveChatHistory(state, []);
    assert.strictEqual(state.data.has(CHAT_HISTORY_KEY), false);
    await state.update(CHAT_HISTORY_KEY, "hỏng");
    assert.deepStrictEqual(loadChatHistory(state), []);
    await saveChatHistory(state, "hỏng");
    assert.strictEqual(state.data.has(CHAT_HISTORY_KEY), false);
  });
});

suite("Khung chat (Activity Bar)", () => {
  test("mở view chat: webview nạp xong, ghi nhận file và hủy an toàn khi rảnh", async () => {
    const ext = vscode.extensions.getExtension<ExcelMindApi>("excelmind.excelmind");
    assert.ok(ext);
    const api = await ext.activate();
    const ready = new Promise<void>((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("Quá hạn chờ khung chat nạp")), 45_000);
      const sub = api.chat.onDidReady(() => {
        clearTimeout(timer);
        sub.dispose();
        resolve();
      });
    });
    await vscode.commands.executeCommand("workbench.view.extension.excelmind");
    await ready;
    const file = path.join(FIXTURES, "totals.xlsx");
    api.chat.noteFile(file);
    assert.strictEqual(api.chat.currentFile, path.resolve(file));
    assert.strictEqual(api.chat.activeTurn, undefined);
  });
});
