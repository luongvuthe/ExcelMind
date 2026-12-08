// Test theo dõi file (P10): tiện ích thuần (debounce, bỏ file ~$*, thử lại) và WatchManager
// với máy chủ thật (file trong thư mục tạm, không đổi cài đặt workspace).
import * as assert from "node:assert";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import type { ExcelMindApi } from "../extension";
import { RpcErrorCode } from "../python/protocol";
import { formatTime } from "../statusBar";
import { isTransientError, SyncOutcome, WATCH_STATE_KEY, WatchManager } from "../watch/watchManager";
import { Debouncer, isTempFile, pathKey, sleep, withRetry } from "../watch/watchUtils";

const REPO_ROOT = path.resolve(__dirname, "..", "..", "..");
const FIXTURES = path.join(REPO_ROOT, "core", "tests", "fixtures");

suite("watchUtils", () => {
  test("bỏ qua file tạm ~$* của Excel", () => {
    assert.strictEqual(isTempFile("D:\\data\\~$luong.xlsx"), true);
    assert.strictEqual(isTempFile("/data/~$bao cao.xls"), true);
    assert.strictEqual(isTempFile("D:\\data\\~DF1234.tmp"), true);
    assert.strictEqual(isTempFile("D:\\data\\luong.xlsx"), false);
    assert.strictEqual(isTempFile("D:\\~$thu muc\\luong.xlsx"), false);
    assert.strictEqual(isTempFile("D:\\data\\a~$b.xlsx"), false);
  });

  test("pathKey không phân biệt hoa thường trên Windows", () => {
    assert.strictEqual(pathKey("D:\\Data\\A.xlsx", "win32"), pathKey("d:\\data\\a.XLSX", "win32"));
    assert.notStrictEqual(pathKey("/data/A.xlsx", "linux"), pathKey("/data/a.xlsx", "linux"));
  });

  test("debounce: nhiều lần trong khoảng chờ chỉ gọi một lần, mỗi file riêng", async () => {
    const calls: string[] = [];
    const d = new Debouncer<string>(60, (k) => calls.push(k));
    d.trigger("a");
    await sleep(30);
    d.trigger("a"); // đếm lại từ đầu
    d.trigger("b");
    await sleep(30);
    assert.deepStrictEqual(calls, []);
    assert.ok(d.isPending("a") && d.isPending("b"));
    await sleep(80);
    assert.deepStrictEqual(calls.sort(), ["a", "b"]);
    assert.ok(!d.isPending("a"));
    d.dispose();
  });

  test("debounce: cancel và dispose không gọi nữa", async () => {
    const calls: string[] = [];
    const d = new Debouncer<string>(20, (k) => calls.push(k));
    d.trigger("a");
    d.cancel("a");
    d.trigger("b");
    d.dispose();
    await sleep(50);
    assert.deepStrictEqual(calls, []);
  });

  test("thử lại tối đa 3 lần, chờ 1/2/4 giây", async () => {
    const waits: number[] = [];
    const wait = async (ms: number) => {
      waits.push(ms);
    };
    let n = 0;
    const result = await withRetry(
      async () => {
        n++;
        if (n < 3) {
          throw new Error("đang khóa");
        }
        return "ok";
      },
      () => true,
      undefined,
      wait,
    );
    assert.strictEqual(result, "ok");
    assert.deepStrictEqual(waits, [1000, 2000]);

    waits.length = 0;
    n = 0;
    await assert.rejects(
      withRetry(
        async () => {
          n++;
          throw new Error("vẫn khóa");
        },
        () => true,
        undefined,
        wait,
      ),
      /vẫn khóa/,
    );
    assert.strictEqual(n, 4); // 1 lần đầu + 3 lần thử lại
    assert.deepStrictEqual(waits, [1000, 2000, 4000]);
  });

  test("lỗi không tạm thời thì không thử lại", async () => {
    let n = 0;
    await assert.rejects(
      withRetry(
        async () => {
          n++;
          throw new ResponseError(-32602, "sai tham số");
        },
        isTransientError,
        [1, 1, 1],
      ),
    );
    assert.strictEqual(n, 1);
    assert.ok(isTransientError(new ResponseError(RpcErrorCode.FileUnreadable, "khóa")));
    assert.ok(isTransientError(new ResponseError(RpcErrorCode.FileNotFound, "đổi tên")));
    assert.ok(!isTransientError(new Error("khác")));
  });

  test("formatTime", () => {
    const now = new Date(2026, 11, 8, 15, 0);
    assert.strictEqual(formatTime(new Date(2026, 11, 8, 9, 5), now), "09:05");
    assert.strictEqual(formatTime(new Date(2026, 11, 7, 23, 59), now), "07/12 23:59");
  });
});

/** Memento trong bộ nhớ (không đụng workspaceState thật). */
class MemoryMemento implements vscode.Memento {
  private data = new Map<string, unknown>();
  keys(): readonly string[] {
    return [...this.data.keys()];
  }
  get<T>(key: string, defaultValue?: T): T {
    return (this.data.has(key) ? this.data.get(key) : defaultValue) as T;
  }
  update(key: string, value: unknown): Thenable<void> {
    this.data.set(key, JSON.parse(JSON.stringify(value)));
    return Promise.resolve();
  }
}

function nextSync(manager: WatchManager, timeoutMs = 30_000): Promise<SyncOutcome> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      sub.dispose();
      reject(new Error("Hết thời gian chờ đồng bộ"));
    }, timeoutMs);
    const sub = manager.onDidSync((o) => {
      clearTimeout(timer);
      sub.dispose();
      resolve(o);
    });
  });
}

suite("WatchManager (máy chủ thật)", () => {
  let api: ExcelMindApi;
  let tmp: string;
  const managers: WatchManager[] = [];

  suiteSetup(async () => {
    const ext = vscode.extensions.getExtension<ExcelMindApi>("excelmind.excelmind");
    assert.ok(ext);
    api = await ext.activate();
    tmp = await fs.mkdtemp(path.join(os.tmpdir(), "excelmind-watch-"));
  });

  suiteTeardown(async () => {
    managers.forEach((m) => m.dispose());
    await api?.server.stop();
    if (tmp) {
      await fs.rm(tmp, { recursive: true, force: true });
    }
  });

  test("lệnh bật/tắt theo dõi được đăng ký", async () => {
    const commands = await vscode.commands.getCommands(true);
    assert.ok(commands.includes("excelmind.toggleWatch"));
  });

  test("bật theo dõi -> đồng bộ; lưu file -> cập nhật; ~$ bị bỏ qua; khôi phục", async () => {
    const source = path.join(tmp, "multi_sheet.xlsx");
    await fs.copyFile(path.join(FIXTURES, "multi_sheet.xlsx"), source);
    const memento = new MemoryMemento();
    const manager = new WatchManager(api.server, api.output, memento, { debounceMs: 200, retryDelays: [50] });
    managers.push(manager);

    const first = nextSync(manager);
    assert.strictEqual(await manager.toggle(source), true);
    const o1 = await first;
    assert.ok(o1.result, o1.error);
    assert.strictEqual(o1.result.changes?.baseline, "none");
    assert.strictEqual(manager.count, 1);
    assert.ok(manager.lastSync);
    const saved = memento.get<{ path: string; lastSync?: number }[]>(WATCH_STATE_KEY, []);
    assert.strictEqual(saved.length, 1);
    assert.ok(saved[0].lastSync);

    // File khóa tạm ~$ của Excel: không kích hoạt đồng bộ
    manager.onFileEvent(vscode.Uri.file(path.join(tmp, "~$multi_sheet.xlsx")));
    assert.ok(!manager.isPending(source));

    // "Lưu" file: ghi nội dung file khác vào cùng tên (sheet thêm/xóa) -> watcher -> debounce -> convert
    const second = nextSync(manager);
    await fs.copyFile(path.join(FIXTURES, "totals.xlsx"), source);
    const o2 = await second;
    assert.ok(o2.result, o2.error);
    const changes = o2.result.changes!;
    assert.strictEqual(changes.baseline, "previous");
    assert.ok(changes.has_changes);
    assert.deepStrictEqual(changes.added_sheets, ["Lương tháng 11"]);
    assert.ok(o2.result.changelog_path);
    const log = await fs.readFile(o2.result.changelog_path, "utf8");
    assert.match(log, /Thêm sheet Lương tháng 11/);

    // Khôi phục ở "phiên" mới: file không đổi sau lastSync thì không đồng bộ lại
    const restored = new WatchManager(api.server, api.output, memento, { debounceMs: 200 });
    managers.push(restored);
    await restored.restore();
    assert.strictEqual(restored.count, 1);
    assert.ok(restored.isWatched(source));
    assert.ok(!restored.isPending(source));
    restored.dispose();

    // Tắt theo dõi
    assert.strictEqual(await manager.toggle(source), false);
    assert.strictEqual(manager.count, 0);
    assert.deepStrictEqual(memento.get(WATCH_STATE_KEY, []), []);
  });

  test("khôi phục: file đã bị xóa thì bỏ khỏi danh sách", async () => {
    const kept = path.join(tmp, "kept.xlsx");
    await fs.copyFile(path.join(FIXTURES, "simple.xlsx"), kept);
    const gone = path.join(tmp, "da_xoa.xlsx");
    const memento = new MemoryMemento();
    const later = Date.now() + 60_000; // lastSync mới hơn mtime: không đồng bộ lại
    await memento.update(WATCH_STATE_KEY, [
      { path: gone, lastSync: later },
      { path: kept, lastSync: later },
    ]);
    const manager = new WatchManager(api.server, api.output, memento, { debounceMs: 200 });
    managers.push(manager);
    await manager.restore();
    assert.strictEqual(manager.count, 1);
    assert.ok(manager.isWatched(kept));
    assert.ok(!manager.isWatched(gone));
    const saved = memento.get<{ path: string }[]>(WATCH_STATE_KEY, []);
    assert.deepStrictEqual(saved.map((f) => f.path), [kept]);
  });

  test("khôi phục: file đổi khi VS Code tắt thì đồng bộ lại", async () => {
    const source = path.join(tmp, "simple.xlsx");
    await fs.copyFile(path.join(FIXTURES, "simple.xlsx"), source);
    // copyFile trên Windows giữ mtime của file gốc: đặt mtime = bây giờ (file "vừa sửa")
    const now = new Date();
    await fs.utimes(source, now, now);
    const memento = new MemoryMemento();
    await memento.update(WATCH_STATE_KEY, [{ path: source, lastSync: Date.now() - 60_000 }]);
    const manager = new WatchManager(api.server, api.output, memento, { debounceMs: 300 });
    managers.push(manager);
    const synced = nextSync(manager);
    await manager.restore();
    assert.ok(manager.isPending(source));
    const o = await synced;
    assert.ok(o.result, o.error);
  });
});
