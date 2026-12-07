// Test tích hợp trong VS Code: máy chủ thật từ core/.venv, không gọi model AI.
import * as assert from "node:assert";
import { realpathSync } from "node:fs";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as vscode from "vscode";
import type { ConvertOutcome } from "../commands/convert";
import type { ExcelMindApi } from "../extension";
import type { PingResult } from "../python/protocol";

const REPO_ROOT = path.resolve(__dirname, "..", "..", "..");
const FIXTURE = path.join(REPO_ROOT, "core", "tests", "fixtures", "simple.xlsx");

async function waitFor(cond: () => boolean, timeoutMs: number, what: string): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  while (!cond()) {
    if (Date.now() > deadline) {
      throw new Error(`Hết thời gian chờ: ${what}`);
    }
    await new Promise((r) => setTimeout(r, 100));
  }
}

suite("ExcelMind extension", () => {
  let api: ExcelMindApi;
  let tmp: string;

  suiteSetup(async () => {
    const ext = vscode.extensions.getExtension<ExcelMindApi>("excelmind.excelmind");
    assert.ok(ext, "không tìm thấy extension excelmind.excelmind");
    api = await ext.activate();
    tmp = await fs.mkdtemp(path.join(os.tmpdir(), "excelmind-test-"));
  });

  suiteTeardown(async () => {
    await api?.server.stop();
    if (tmp) {
      await fs.rm(tmp, { recursive: true, force: true });
    }
  });

  test("các lệnh được đăng ký", async () => {
    const commands = await vscode.commands.getCommands(true);
    for (const id of [
      "excelmind.convertToMarkdown",
      "excelmind.setApiKey",
      "excelmind.showOutput",
      "excelmind.restartServer",
    ]) {
      assert.ok(commands.includes(id), `thiếu lệnh ${id}`);
    }
  });

  test("chuyển simple.xlsx tạo ra file .md", async () => {
    const source = path.join(tmp, "simple.xlsx");
    await fs.copyFile(FIXTURE, source);

    const outcomes = await vscode.commands.executeCommand<ConvertOutcome[]>(
      "excelmind.convertToMarkdown",
      vscode.Uri.file(source),
    );

    assert.strictEqual(outcomes.length, 1);
    const md = outcomes[0].result.markdown_path;
    // So bằng realpath.native: thư mục tạm có thể là tên ngắn 8.3 (LUONGV~1) trên Windows.
    assert.strictEqual(realpathSync.native(md), realpathSync.native(path.join(tmp, "simple.md")));
    const text = await fs.readFile(md, "utf8");
    assert.match(text, /^---\n/);
    assert.match(text, /# Sheet: /);
    assert.match(text, /## Bảng 1/);
    assert.strictEqual(api.server.state, "running");
    assert.match(api.statusBar.text, /\$\(check\) ExcelMind/);
  });

  test("máy chủ chết thì được khởi động lại", async () => {
    await api.server.ensureStarted();
    const oldPid = api.server.pid;
    assert.ok(oldPid, "máy chủ chưa có PID");

    process.kill(oldPid);

    await waitFor(() => api.server.pid !== oldPid, 10_000, "phát hiện máy chủ đã chết");
    await waitFor(
      () => api.server.state === "running" && api.server.pid !== undefined && api.server.pid !== oldPid,
      60_000,
      "máy chủ khởi động lại",
    );
    const ping = await api.server.request<PingResult>("ping");
    assert.strictEqual(ping.name, "excel2md");
  });

  test("stop gửi shutdown và máy chủ dừng", async () => {
    await api.server.ensureStarted();
    await api.server.stop();
    assert.strictEqual(api.server.state, "stopped");
    assert.strictEqual(api.server.pid, undefined);
    assert.match(api.statusBar.text, /\$\(circle-outline\) ExcelMind/);
  });
});
