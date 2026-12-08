// Test panel xem trước (P11a) với máy chủ thật và webview thật: mở panel + Markdown Preview,
// reveal ngoài/trong đoạn đang hiện, tự làm mới khi có document/changed (kể cả sau khi khởi động
// lại máy chủ). File CSV trong thư mục tạm, không đổi cài đặt workspace.
import * as assert from "node:assert";
import * as fs from "node:fs/promises";
import * as os from "node:os";
import * as path from "node:path";
import * as vscode from "vscode";
import type { ExcelMindApi } from "../extension";
import { PREVIEW_WINDOW_ROWS } from "../preview/messages";
import { buildWebviewHtml, fileKey, PreviewRendered, webviewDistUri } from "../preview/previewPanel";
import { ConvertResult, SheetGridResult } from "../python/protocol";
import { SyncOutcome } from "../watch/watchManager";
import { pathKey } from "../watch/watchUtils";

const N_ROWS = 1200;
const REPO_ROOT = path.resolve(__dirname, "..", "..", "..");
const FIXTURES = path.join(REPO_ROOT, "core", "tests", "fixtures");

function csvContent(n: number): string {
  const lines = ["STT,Họ tên,Điểm"];
  for (let i = 1; i <= n; i++) {
    lines.push(`${i},Người ${i},${i % 10}`);
  }
  return lines.join("\n") + "\n";
}

/** Chờ sự kiện render thỏa điều kiện (lỗi nếu quá hạn). */
function waitRender(
  api: ExcelMindApi,
  predicate: (r: PreviewRendered) => boolean,
  ms = 45_000,
): Promise<PreviewRendered> {
  return new Promise((resolve, reject) => {
    const timer = setTimeout(() => {
      sub.dispose();
      reject(new Error("Quá hạn chờ webview vẽ lưới"));
    }, ms);
    const sub = api.preview.onDidRender((r) => {
      if (predicate(r)) {
        clearTimeout(timer);
        sub.dispose();
        resolve(r);
      }
    });
  });
}

suite("Xem trước (P11a)", () => {
  let api: ExcelMindApi;
  let dir: string;
  let file: string;
  let sheet = "";

  suiteSetup(async () => {
    const ext = vscode.extensions.getExtension<ExcelMindApi>("excelmind.excelmind");
    assert.ok(ext, "không tìm thấy extension");
    api = await ext.activate();
    dir = await fs.mkdtemp(path.join(os.tmpdir(), "excelmind-preview-"));
    file = path.join(dir, "diem.csv");
    await fs.writeFile(file, csvContent(N_ROWS), "utf8");
  });

  suiteTeardown(async () => {
    await vscode.commands.executeCommand("workbench.action.closeAllEditors");
    await fs.rm(dir, { recursive: true, force: true });
  });

  test("fileKey: cùng file dù khác hoa thường hoặc tên 8.3", async () => {
    assert.strictEqual(fileKey(file.toUpperCase()), fileKey(file));
    assert.strictEqual(fileKey(file), fileKey(await fs.realpath(file)));
  });

  test("HTML webview có CSP chặt và nonce", () => {
    const fake = {
      cspSource: "https://file+.vscode-resource.example",
      asWebviewUri: (u: vscode.Uri) => u,
    } as unknown as vscode.Webview;
    const html = buildWebviewHtml(fake, webviewDistUri(vscode.Uri.file(dir)), "preview", "T");
    const csp = /content="([^"]+)"/.exec(html)![1];
    assert.ok(csp.startsWith("default-src 'none'"));
    const nonce = /'nonce-([^']+)'/.exec(csp)![1];
    assert.ok(html.includes(`<script type="module" nonce="${nonce}"`));
    assert.ok(!csp.includes("unsafe-inline") && !csp.includes("unsafe-eval"));
    // Mỗi lần một nonce mới
    assert.notStrictEqual(buildWebviewHtml(fake, webviewDistUri(vscode.Uri.file(dir)), "preview", "T"), html);
  });

  test("mở panel bên trái và Markdown Preview bên phải", async () => {
    const first = waitRender(api, () => true);
    await vscode.commands.executeCommand("excelmind.preview", vscode.Uri.file(file));
    const r = await first;
    assert.strictEqual(r.startRow, 1);
    assert.strictEqual(r.highlightRow, null);
    assert.strictEqual(fileKey(r.file), fileKey(file));
    assert.strictEqual(fileKey(api.preview.currentFile!), fileKey(file));
    sheet = r.sheet;

    await fs.access(path.join(dir, "diem.md")); // convert đã ghi file .md
    // Markdown Preview mở bất đồng bộ (extension markdown có thể chưa kích hoạt): chờ tab xuất hiện.
    type Found = { t: vscode.Tab; col: vscode.ViewColumn };
    const findTab = (suffix: string): Found | undefined =>
      vscode.window.tabGroups.all
        .flatMap((g) => g.tabs.map((t) => ({ t, col: g.viewColumn })))
        .find(({ t }) => t.input instanceof vscode.TabInputWebview && t.input.viewType.endsWith(suffix));
    let md: Found | undefined;
    for (let i = 0; i < 50 && !md; i++) {
      md = findTab("markdown.preview");
      if (!md) {
        await new Promise((res) => setTimeout(res, 200));
      }
    }
    const panel = findTab("excelmind.preview");
    assert.ok(panel, "không thấy panel xem trước");
    assert.ok(md, "không thấy Markdown Preview");
    assert.strictEqual(panel.col, vscode.ViewColumn.One);
    assert.ok(md.col > panel.col, "Markdown Preview phải ở bên phải");
  });

  test("reveal dòng ngoài đoạn đang hiện thì tải đoạn chứa dòng đó và tô sáng", async () => {
    assert.ok(sheet, "cần test mở panel chạy trước");
    const row = 900;
    const done = waitRender(api, (r) => r.highlightRow === row);
    await api.preview.reveal(file, sheet, row);
    const r = await done;
    assert.ok(r.startRow > 1 && r.startRow <= row && row < r.startRow + PREVIEW_WINDOW_ROWS);

    // Dòng trong đoạn đang hiện: không tải lại, chỉ cuộn + tô sáng
    const again = waitRender(api, (x) => x.highlightRow === row + 10);
    await api.preview.reveal(file, sheet, row + 10);
    assert.strictEqual((await again).startRow, r.startRow);
  });

  test("tự làm mới khi có document/changed của file đang xem (cả sau khi khởi động lại máy chủ)", async () => {
    await api.server.restart();
    await fs.appendFile(file, `${N_ROWS + 1},Người mới,5\n`, "utf8");
    const later = new Date(Date.now() + 5_000);
    await fs.utimes(file, later, later);
    const refreshed = waitRender(api, () => true);
    const result = await api.server.request<ConvertResult>("convert", { path: file, incremental: true });
    assert.ok(result.changes?.has_changes, "convert phải báo có thay đổi");
    const r = await refreshed;
    assert.ok(r.startRow > 1, "làm mới giữ nguyên đoạn đang xem");
  });

  test("reveal sang sheet khác (cả sheet ẩn) thì đổi sheet, tải lưới và tô sáng", async () => {
    const xlsx = path.join(dir, "nhieu_sheet.xlsx");
    await fs.copyFile(path.join(FIXTURES, "multi_sheet.xlsx"), xlsx);
    const info = await api.server.request<SheetGridResult>("get_sheet_grid", { path: xlsx });
    const names = info.sheets.map((s) => s.name);
    assert.ok(names.length >= 3 && info.sheets.some((s) => s.hidden), "cần file có ≥ 3 sheet, có sheet ẩn");

    const first = waitRender(api, (r) => fileKey(r.file) === fileKey(xlsx));
    await api.preview.open(vscode.Uri.file(xlsx), { markdown: false });
    assert.strictEqual((await first).sheet, names[0]);

    for (const [target, row] of [[names[1], 3], [info.sheets.find((s) => s.hidden)!.name, 2], [names[0], 1]] as const) {
      const done = waitRender(api, (r) => r.sheet === target && r.highlightRow === row);
      await api.preview.reveal(xlsx, target, row);
      const r = await done;
      assert.strictEqual(r.startRow, 1);
    }
  });

  test("file đang theo dõi: Xem trước đồng bộ incremental, không làm mất thay đổi chưa đồng bộ", async () => {
    const watched = path.join(dir, "theo_doi.csv");
    await fs.writeFile(watched, csvContent(5), "utf8");
    assert.strictEqual(await api.watch.toggle(watched), true); // bật theo dõi + đồng bộ làm mốc
    try {
      // File đổi nhưng watcher chưa kịp đồng bộ (debounce 1,5 s) thì mở Xem trước ngay
      await fs.appendFile(watched, "6,Người 6,6\n7,Người 7,7\n", "utf8");
      const later = new Date(Date.now() + 5_000);
      await fs.utimes(watched, later, later);
      const synced = new Promise<SyncOutcome>((resolve, reject) => {
        const timer = setTimeout(() => {
          sub.dispose();
          reject(new Error("không thấy lần đồng bộ nào báo thay đổi"));
        }, 30_000);
        const sub = api.watch.onDidSync((o) => {
          if (pathKey(o.path) === pathKey(watched) && o.result?.changes?.has_changes) {
            clearTimeout(timer);
            sub.dispose();
            resolve(o);
          }
        });
      });
      await api.preview.open(vscode.Uri.file(watched));
      const outcome = await synced;
      assert.ok(
        outcome.result!.changes!.summary.join(" ").includes("thêm 2 dòng"),
        `tóm tắt: ${outcome.result!.changes!.summary.join("; ")}`,
      );
      assert.ok(outcome.result!.changelog_path, "phải ghi nhật ký thay đổi");
    } finally {
      if (api.watch.isWatched(watched)) {
        await api.watch.toggle(watched);
      }
    }
  });
});
