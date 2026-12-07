// Điểm vào của extension ExcelMind.
import * as vscode from "vscode";
import { buildServerEnv, setApiKeyCommand } from "./commands/apiKey";
import { convertCommand } from "./commands/convert";
import { EXPECTED_SERVER_VERSION } from "./python/protocol";
import { PythonServer } from "./python/pythonServer";
import { StatusBar } from "./statusBar";

/** API trả về từ activate (dùng cho test và các phân đoạn sau). */
export interface ExcelMindApi {
  server: PythonServer;
  output: vscode.OutputChannel;
  statusBar: StatusBar;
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

  const restartIfActive = (reason: string) => {
    if (srv.state !== "stopped") {
      output.appendLine(`${reason}: khởi động lại máy chủ.`);
      srv.restart().catch(() => undefined);
    }
  };

  context.subscriptions.push(
    output,
    statusBar,
    vscode.commands.registerCommand("excelmind.convertToMarkdown", (uri?: vscode.Uri, uris?: vscode.Uri[]) =>
      convertCommand(srv, output, uri, uris),
    ),
    vscode.commands.registerCommand("excelmind.setApiKey", () => setApiKeyCommand(context.secrets, srv, output)),
    vscode.commands.registerCommand("excelmind.showOutput", () => output.show()),
    vscode.commands.registerCommand("excelmind.restartServer", () => srv.restart().catch(() => undefined)),
    vscode.workspace.onDidChangeConfiguration((e) => {
      if (e.affectsConfiguration("excelmind.pythonPath") || e.affectsConfiguration("excelmind.model")) {
        restartIfActive("Đổi cài đặt pythonPath/model");
      }
    }),
  );

  return { server: srv, output, statusBar };
}

export async function deactivate(): Promise<void> {
  await server?.dispose();
  server = undefined;
}
