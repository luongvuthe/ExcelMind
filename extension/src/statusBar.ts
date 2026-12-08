// Mục "ExcelMind" trên thanh trạng thái: trạng thái máy chủ, số file đang theo dõi và giờ đồng bộ
// gần nhất (P10); bấm vào mở Output Channel.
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
  private watchCount = 0;
  private lastSync: Date | undefined;

  constructor(private readonly server: PythonServer) {
    this.item = vscode.window.createStatusBarItem("excelmind.status", vscode.StatusBarAlignment.Right, 100);
    this.item.name = "ExcelMind";
    this.item.command = "excelmind.showOutput";
    this.sub = server.onDidChangeState(() => this.update());
    this.update();
    this.item.show();
  }

  /** Cập nhật phần theo dõi file: số file và giờ đồng bộ gần nhất. */
  setWatchInfo(count: number, lastSync: Date | undefined): void {
    this.watchCount = count;
    this.lastSync = lastSync;
    this.update();
  }

  /** Chữ đang hiện (dùng cho test). */
  get text(): string {
    return this.item.text;
  }

  private update(): void {
    const state = this.server.state;
    let text = `${ICONS[state]} ExcelMind`;
    const lines = [`Máy chủ ExcelMind: ${LABELS[state]}`];
    if (this.watchCount > 0) {
      text += ` $(eye) ${this.watchCount}`;
      const sync = this.lastSync ? formatTime(this.lastSync) : undefined;
      if (sync) {
        text += ` · ${sync}`;
      }
      lines.push(`Đang theo dõi ${this.watchCount} file; đồng bộ gần nhất: ${sync ?? "chưa có"}`);
    }
    this.item.text = text;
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

/** Giờ:phút (thêm ngày nếu không phải hôm nay). */
export function formatTime(d: Date, now: Date = new Date()): string {
  const pad = (n: number) => String(n).padStart(2, "0");
  const hm = `${pad(d.getHours())}:${pad(d.getMinutes())}`;
  return d.toDateString() === now.toDateString() ? hm : `${pad(d.getDate())}/${pad(d.getMonth() + 1)} ${hm}`;
}
