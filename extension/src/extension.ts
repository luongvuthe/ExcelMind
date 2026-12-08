// Điểm vào của extension ExcelMind.
import * as vscode from "vscode";
import { ChatViewProvider, CHAT_VIEW_ID } from "./chat/chatView";
import { buildServerEnv, setApiKeyCommand } from "./commands/apiKey";
import { convertCommand } from "./commands/convert";
import { EXPECTED_SERVER_VERSION } from "./python/protocol";
import { PythonServer } from "./python/pythonServer";
import { PreviewManager, previewCommand } from "./preview/previewPanel";
import { StatusBar } from "./statusBar";
import { toggleWatchCommand, WatchManager } from "./watch/watchManager";

/** API trả về từ activate (dùng cho test và các phân đoạn sau). */
export interface ExcelMindApi {
  server: PythonServer;
  output: vscode.OutputChannel;
  statusBar: StatusBar;
  watch: WatchManager;
  /** Panel xem trước (P11a): open(uri), reveal(file, sheet, row). */
  preview: PreviewManager;
  /** Khung chat (P11b): noteFile(file), currentFile, checkApiKey(). */
  chat: ChatViewProvider;
}

let server: PythonServer | undefined;

export function activate(context: vscode.ExtensionContext): ExcelMindApi {
  const output = vscode.window.createOutputChannel("ExcelMind");
  server = new PythonServer({
    output,
    extensionPath: context.extensionPath,
    expectedVersion: EXPECTED_SERVER_VERSION,
    getEnv: () => buildServerEnv(context.secrets),
  });
  const srv = server;
  const statusBar = new StatusBar(srv);
  const watch = new WatchManager(srv, output, context.workspaceState);
  const preview = new PreviewManager(srv, output, context.extensionUri, watch);
  const chat = new ChatViewProvider(srv, output, context.extensionUri, context.secrets, context.workspaceState, preview);
  const updateWatchInfo = () => statusBar.setWatchInfo(watch.count, watch.lastSync);

  const restartIfActive = (reason: string) => {
    if (srv.state !== "stopped") {
      output.appendLine(`${reason}: khởi động lại máy chủ.`);
      srv.restart().catch(() => undefined);
    }
  };

  context.subscriptions.push(
    output,
    statusBar,
    watch,
    preview,
    chat,
    vscode.window.registerWebviewViewProvider(CHAT_VIEW_ID, chat),
    watch.onDidChange(updateWatchInfo),
    // Khung chat mặc định hỏi file vừa chuyển đổi/xem trước (P11b).
    vscode.commands.registerCommand("excelmind.convertToMarkdown", async (uri?: vscode.Uri, uris?: vscode.Uri[]) => {
      const outcomes = await convertCommand(srv, output, uri, uris);
      if (outcomes.length === 1) {
        chat.noteFile(outcomes[0].source);
      }
      return outcomes;
    }),
    vscode.commands.registerCommand("excelmind.preview", async (uri?: vscode.Uri) => {
      await previewCommand(preview, uri);
      if (preview.currentFile) {
        chat.noteFile(preview.currentFile);
      }
    }),
    vscode.commands.registerCommand("excelmind.toggleWatch", (uri?: vscode.Uri) => toggleWatchCommand(watch, uri)),
    vscode.commands.registerCommand("excelmind.setApiKey", async () => {
      await setApiKeyCommand(context.secrets, srv, output);
      void chat.checkApiKey();
    }),
    vscode.commands.registerCommand("excelmind.showOutput", () => output.show()),
    vscode.commands.registerCommand("excelmind.restartServer", () => srv.restart().catch(() => undefined)),
    vscode.workspace.onDidChangeConfiguration((e) => {
      if (e.affectsConfiguration("excelmind.pythonPath") || e.affectsConfiguration("excelmind.model")) {
        restartIfActive("Đổi cài đặt pythonPath/model");
      }
    }),
  );

  void watch.restore().catch((e) => output.appendLine(`[watch] Lỗi khôi phục danh sách theo dõi: ${e}`));

  return { server: srv, output, statusBar, watch, preview, chat };
}

export async function deactivate(): Promise<void> {
  await server?.dispose();
  server = undefined;
}
