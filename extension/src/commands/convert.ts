// Lệnh "ExcelMind: Chuyển sang Markdown": gọi method convert, mở file .md bằng Markdown Preview bên cạnh.
import * as fs from "node:fs/promises";
import * as path from "node:path";
import * as vscode from "vscode";
import { ResponseError } from "vscode-jsonrpc/node";
import { ConvertParams, ConvertResult, RpcErrorCode } from "../python/protocol";
import { errorMessage, PythonServer, ServerStartError } from "../python/pythonServer";

export const SUPPORTED_EXTENSIONS = [".xlsx", ".xls", ".csv"];

export interface ConvertOutcome {
  source: string;
  result: ConvertResult;
}

export function isSupported(uri: vscode.Uri): boolean {
  return uri.scheme === "file" && SUPPORTED_EXTENSIONS.includes(path.extname(uri.fsPath).toLowerCase());
}

/** Thư mục đích từ cài đặt outputDir; trống = cạnh file gốc (undefined). */
export function resolveOutputDir(setting: string, source: string): string | undefined {
  const dir = setting.trim();
  if (!dir) {
    return undefined;
  }
  if (path.isAbsolute(dir)) {
    return dir;
  }
  const base = vscode.workspace.workspaceFolders?.[0]?.uri.fsPath ?? path.dirname(source);
  return path.join(base, dir);
}

/** File cần chuyển: chọn nhiều ở Explorer -> file bấm chuột phải -> tab đang mở -> hộp thoại chọn file. */
async function pickTargets(uri?: vscode.Uri, uris?: vscode.Uri[]): Promise<vscode.Uri[]> {
  if (Array.isArray(uris) && uris.length > 1) {
    return uris.filter(isSupported);
  }
  if (uri instanceof vscode.Uri) {
    return [uri];
  }
  const input = vscode.window.tabGroups.activeTabGroup.activeTab?.input as { uri?: unknown } | undefined;
  if (input?.uri instanceof vscode.Uri && isSupported(input.uri)) {
    return [input.uri];
  }
  const picked = await vscode.window.showOpenDialog({
    canSelectMany: true,
    openLabel: "Chuyển sang Markdown",
    filters: { "Excel/CSV": SUPPORTED_EXTENSIONS.map((e) => e.slice(1)) },
  });
  return picked ?? [];
}

export async function convertCommand(
  server: PythonServer,
  output: vscode.OutputChannel,
  uri?: vscode.Uri,
  uris?: vscode.Uri[],
): Promise<ConvertOutcome[]> {
  const targets = await pickTargets(uri, uris);
  const bad = targets.filter((u) => !isSupported(u));
  if (bad.length) {
    void vscode.window.showErrorMessage(
      `ExcelMind chỉ chuyển được file ${SUPPORTED_EXTENSIONS.join(", ")} trên máy: ${path.basename(bad[0].fsPath)}`,
    );
    return [];
  }

  const outcomes: ConvertOutcome[] = [];
  for (const target of targets) {
    const outcome = await convertOne(server, output, target.fsPath);
    if (outcome === "cancelled") {
      break;
    }
    if (outcome) {
      outcomes.push(outcome);
    }
  }

  if (outcomes.length === 1) {
    await openPreview(outcomes[0].result.markdown_path);
  } else if (outcomes.length > 1) {
    void vscode.window.showInformationMessage(`ExcelMind: đã chuyển ${outcomes.length} file sang Markdown.`);
  }
  return outcomes;
}

/** Tham số convert theo cài đặt hiện tại (tạo thư mục outputDir nếu cần). */
export async function buildConvertParams(source: string): Promise<ConvertParams> {
  const config = vscode.workspace.getConfiguration("excelmind");
  const params: ConvertParams = {
    path: source,
    options: {
      max_rows: config.get<number>("maxRows", 200),
      include_formulas: config.get<boolean>("includeFormulas", false),
      include_hidden: config.get<boolean>("includeHidden", false),
    },
  };
  const outDir = resolveOutputDir(config.get<string>("outputDir", ""), source);
  if (outDir) {
    await fs.mkdir(outDir, { recursive: true });
    params.out = outDir;
  }
  return params;
}

async function convertOne(
  server: PythonServer,
  output: vscode.OutputChannel,
  source: string,
): Promise<ConvertOutcome | "cancelled" | undefined> {
  const name = path.basename(source);
  try {
    const params = await buildConvertParams(source);
    const result = await vscode.window.withProgress(
      { location: vscode.ProgressLocation.Notification, title: "ExcelMind", cancellable: true },
      async (progress, token) => {
        progress.report({ message: `Đang chuyển ${name} sang Markdown…` });
        return server.request<ConvertResult>("convert", params, token);
      },
    );
    const s = result.summary;
    output.appendLine(
      `[convert] ${source} -> ${result.markdown_path} (${s.sheets} sheet, ${s.tables} bảng, ${s.rows} dòng` +
        `${result.cached ? ", dùng cache" : ""})`,
    );
    for (const w of result.warnings) {
      output.appendLine(`  Cảnh báo: ${w}`);
    }
    if (result.warnings.length) {
      void vscode.window
        .showWarningMessage(`ExcelMind: ${name} có ${result.warnings.length} cảnh báo khi chuyển.`, "Xem nhật ký")
        .then((c) => c && output.show(true));
    }
    return { source, result };
  } catch (e) {
    if (e instanceof ResponseError && e.code === RpcErrorCode.RequestCancelled) {
      output.appendLine(`[convert] Đã hủy: ${source}`);
      return "cancelled";
    }
    if (e instanceof ServerStartError) {
      return undefined; // đã thông báo khi khởi động
    }
    const msg = errorMessage(e);
    output.appendLine(`[convert] Lỗi ${source}: ${msg}`);
    void vscode.window.showErrorMessage(`Không chuyển được ${name}: ${msg}`);
    return undefined;
  }
}

async function openPreview(markdownPath: string): Promise<void> {
  const uri = vscode.Uri.file(markdownPath);
  try {
    await vscode.commands.executeCommand("markdown.showPreviewToSide", uri);
  } catch {
    // Không có extension Markdown tích hợp: mở file văn bản bên cạnh.
    const doc = await vscode.workspace.openTextDocument(uri);
    await vscode.window.showTextDocument(doc, vscode.ViewColumn.Beside);
  }
}
