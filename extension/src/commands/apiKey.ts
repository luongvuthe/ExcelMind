// Lệnh "ExcelMind: Đặt API key" và biến môi trường truyền cho máy chủ.
// API key chỉ nằm trong SecretStorage và biến môi trường của tiến trình máy chủ:
// không ghi vào settings.json, nhật ký hay Output Channel.
import * as vscode from "vscode";
import { apiKeyEnvVar, DEFAULT_PROVIDER, providerOf, secretKeyFor } from "../python/apiKeys";
import { PythonServer } from "../python/pythonServer";

function configuredModel(): string {
  return vscode.workspace.getConfiguration("excelmind").get<string>("model", "").trim();
}

/** Biến môi trường thêm khi spawn máy chủ: EXCEL2MD_MODEL (nếu đặt) và API key theo nhà cung cấp. */
export async function buildServerEnv(secrets: vscode.SecretStorage): Promise<Record<string, string>> {
  const env: Record<string, string> = {};
  const model = configuredModel();
  if (model) {
    env.EXCEL2MD_MODEL = model;
  }
  const envVar = apiKeyEnvVar(model);
  if (envVar) {
    const key = await secrets.get(secretKeyFor(providerOf(model)));
    // Không có key trong SecretStorage thì để máy chủ đọc từ .env (không đặt biến rỗng).
    if (key) {
      env[envVar] = key;
    }
  }
  return env;
}

export async function setApiKeyCommand(
  secrets: vscode.SecretStorage,
  server: PythonServer,
  output: vscode.OutputChannel,
): Promise<void> {
  const model = configuredModel();
  const provider = providerOf(model);
  const envVar = apiKeyEnvVar(model);
  if (envVar === null) {
    void vscode.window.showInformationMessage(`Model "${model}" chạy cục bộ (${provider}), không cần API key.`);
    return;
  }
  if (envVar === undefined) {
    void vscode.window.showWarningMessage(
      `ExcelMind chưa biết tên biến API key của nhà cung cấp "${provider}". ` +
        "Hãy đặt key trong file core/.env theo tên biến của LiteLLM.",
    );
    return;
  }
  const modelNote = model ? `model ${model}` : `model để trống, mặc định ${DEFAULT_PROVIDER}`;
  const value = await vscode.window.showInputBox({
    title: `ExcelMind: API key cho ${provider}`,
    prompt: `Key cho ${modelNote}; lưu an toàn trong SecretStorage của VS Code, truyền cho máy chủ qua biến ${envVar}. Để trống để xóa key đã lưu.`,
    password: true,
    ignoreFocusOut: true,
    placeHolder: "Dán API key",
  });
  if (value === undefined) {
    return; // hủy
  }
  const key = value.trim();
  if (key) {
    await secrets.store(secretKeyFor(provider), key);
    output.appendLine(`Đã lưu API key cho ${provider} vào SecretStorage.`);
  } else {
    await secrets.delete(secretKeyFor(provider));
    output.appendLine(`Đã xóa API key của ${provider} khỏi SecretStorage.`);
  }
  if (server.state !== "stopped") {
    output.appendLine("Khởi động lại máy chủ để dùng API key mới.");
    server.restart().catch(() => undefined);
  }
  void vscode.window.showInformationMessage(
    key ? `Đã lưu API key cho ${provider}.` : `Đã xóa API key của ${provider}.`,
  );
}
