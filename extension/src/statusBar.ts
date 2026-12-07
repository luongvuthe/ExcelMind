// Mục "ExcelMind" trên thanh trạng thái: hiện trạng thái máy chủ, bấm vào mở Output Channel.
import * as vscode from "vscode";
import { PythonServer, ServerState } from "./python/pythonServer";

const ICONS: Record<ServerState, string> = {
  stopped: "$(circle-outline)",
  starting: "$(sync~spin)",
  running: "$(check)",
  error: "$(error)",
};

const LABELS: Record<ServerState, string> = {
  stopped: "chưa chạy",
  starting: "đang khởi động",
  running: "đang chạy",
  error: "lỗi",
};

export class StatusBar implements vscode.Disposable {
  private readonly item: vscode.StatusBarItem;
  private readonly sub: vscode.Disposable;

  constructor(private readonly server: PythonServer) {
    this.item = vscode.window.createStatusBarItem("excelmind.status", vscode.StatusBarAlignment.Right, 100);
    this.item.name = "ExcelMind";
    this.item.command = "excelmind.showOutput";
    this.sub = server.onDidChangeState(() => this.update());
    this.update();
    this.item.show();
  }

  /** Chữ đang hiện (dùng cho test). */
  get text(): string {
    return this.item.text;
  }

  private update(): void {
    const state = this.server.state;
    this.item.text = `${ICONS[state]} ExcelMind`;
    const lines = [`Máy chủ ExcelMind: ${LABELS[state]}`];
    const info = this.server.info;
    if (state === "running" && info) {
      lines.push(`excel2md ${info.version ?? "?"}, PID ${info.pid ?? "?"}`, `Lệnh: ${info.label}`);
    }
    if (state === "error" && this.server.lastError) {
      lines.push(this.server.lastError);
    }
    lines.push("Bấm để mở nhật ký.");
    this.item.tooltip = lines.join("\n");
    this.item.backgroundColor =
      state === "error" ? new vscode.ThemeColor("statusBarItem.errorBackground") : undefined;
  }

  dispose(): void {
    this.sub.dispose();
    this.item.dispose();
  }
}
