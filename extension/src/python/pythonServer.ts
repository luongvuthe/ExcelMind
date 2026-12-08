// Quản lý tiến trình máy chủ excel2md (JSON-RPC 2.0 qua stdio, xem docs/RPC.md):
// tìm lệnh chạy, khởi động khi cần lần đầu, ping + kiểm tra phiên bản, tự khởi động lại khi chết,
// tắt bằng shutdown/exit, stderr đẩy vào Output Channel.
import * as cp from "node:child_process";
import * as vscode from "vscode";
import {
  createMessageConnection,
  MessageConnection,
  StreamMessageReader,
  StreamMessageWriter,
} from "vscode-jsonrpc/node";
import { PingResult } from "./protocol";
import { fileExists, findServerCommands, ServerCommand, which } from "./serverCommand";

/** Số lần tự khởi động lại liên tiếp tối đa khi máy chủ chết. */
export const MAX_RESTARTS = 3;
/** Máy chủ sống lâu hơn mức này thì đếm lại số lần khởi động lại từ 0. */
export const STABLE_MS = 60_000;
/** Chờ trước khi khởi động lại (nhân với số lần thử). */
export const RESTART_DELAY_MS = 500;
/** Chờ trả lời shutdown, rồi chờ tiến trình thoát; quá thì kill. */
export const SHUTDOWN_TIMEOUT_MS = 2_000;
export const EXIT_TIMEOUT_MS = 2_000;
/** Số dòng stderr cuối giữ lại để đưa vào thông báo lỗi khởi động. */
const STDERR_TAIL_LINES = 15;

export type ServerState = "stopped" | "starting" | "running" | "error";

export interface ServerInfo {
  label: string;
  pid?: number;
  version?: string;
}

export interface PythonServerOptions {
  output: vscode.OutputChannel;
  /** Thư mục chứa extension; thư mục cha của nó được thử như thư mục gốc repo (chạy từ mã nguồn). */
  extensionPath: string;
  expectedVersion: string;
  /** Biến môi trường thêm khi spawn (API key, model). KHÔNG bao giờ ghi ra nhật ký. */
  getEnv: () => Promise<Record<string, string>>;
}

/** Lỗi không khởi động được máy chủ (đã thông báo cho người dùng). */
export class ServerStartError extends Error {}

export class PythonServer implements vscode.Disposable {
  private stateValue: ServerState = "stopped";
  private child: cp.ChildProcess | undefined;
  private connection: MessageConnection | undefined;
  private starting: Promise<MessageConnection> | undefined;
  private stopping = false;
  private disposed = false;
  private restartCount = 0;
  private startedAt = 0;
  private versionWarned = false;
  private readonly stateEmitter = new vscode.EventEmitter<ServerState>();
  /** Handler notification theo method; giữ qua các lần khởi động lại (P11a). */
  private readonly notificationHandlers = new Map<string, Set<(params: unknown) => void>>();

  readonly onDidChangeState = this.stateEmitter.event;
  info: ServerInfo | undefined;
  lastError: string | undefined;

  constructor(private readonly opts: PythonServerOptions) {}

  get state(): ServerState {
    return this.stateValue;
  }

  /** PID tiến trình máy chủ đang chạy (dùng cho test). */
  get pid(): number | undefined {
    return this.child?.pid;
  }

  /** Gửi request; khởi động máy chủ nếu chưa chạy. */
  async request<R>(method: string, params?: object, token?: vscode.CancellationToken): Promise<R> {
    const conn = await this.ensureStarted();
    return token ? conn.sendRequest<R>(method, params, token) : conn.sendRequest<R>(method, params);
  }

  /**
   * Nghe notification máy chủ gửi (ví dụ `document/changed`). Handler được giữ khi máy chủ khởi động
   * lại (kết nối mới); không tự khởi động máy chủ.
   */
  onNotification<P>(method: string, handler: (params: P) => void): vscode.Disposable {
    let set = this.notificationHandlers.get(method);
    if (!set) {
      set = new Set();
      this.notificationHandlers.set(method, set);
    }
    const h = handler as (params: unknown) => void;
    set.add(h);
    return new vscode.Disposable(() => set.delete(h));
  }

  private dispatchNotification(method: string, params: unknown): void {
    for (const handler of this.notificationHandlers.get(method) ?? []) {
      try {
        handler(params);
      } catch (e) {
        this.log(`Lỗi xử lý notification ${method}: ${errorMessage(e)}`);
      }
    }
  }

  /** Kết nối tới máy chủ, khởi động nếu cần. Nhiều lời gọi cùng lúc dùng chung một lần khởi động. */
  ensureStarted(): Promise<MessageConnection> {
    if (this.disposed) {
      return Promise.reject(new Error("Extension ExcelMind đang tắt."));
    }
    if (this.connection && this.stateValue === "running") {
      return Promise.resolve(this.connection);
    }
    if (!this.starting) {
      this.starting = this.start().finally(() => {
        this.starting = undefined;
      });
    }
    return this.starting;
  }

  /** Khởi động lại theo yêu cầu (đặt API key mới, đổi cài đặt). */
  async restart(): Promise<void> {
    this.restartCount = 0;
    await this.stop();
    await this.ensureStarted();
  }

  /** Tắt lịch sự: shutdown -> exit; quá hạn thì kill. */
  async stop(): Promise<void> {
    if (this.starting) {
      try {
        await this.starting;
      } catch {
        // khởi động lỗi thì không có gì để tắt
      }
    }
    const child = this.child;
    const conn = this.connection;
    if (!child || !conn) {
      this.setState("stopped");
      return;
    }
    this.stopping = true;
    try {
      const exited = waitForExit(child);
      try {
        await withTimeout(conn.sendRequest("shutdown"), SHUTDOWN_TIMEOUT_MS, "shutdown quá thời gian");
        await conn.sendNotification("exit");
      } catch (e) {
        this.log(`Không gửi được shutdown/exit: ${errorMessage(e)}`);
      }
      const ok = await Promise.race([exited.then(() => true), delay(EXIT_TIMEOUT_MS).then(() => false)]);
      if (!ok) {
        this.log("Máy chủ không tự thoát, buộc dừng tiến trình.");
        child.kill();
      }
    } finally {
      conn.dispose();
      if (this.child === child) {
        this.child = undefined;
        this.connection = undefined;
      }
      this.stopping = false;
      this.info = undefined;
      this.setState("stopped");
    }
  }

  async dispose(): Promise<void> {
    if (this.disposed) {
      return;
    }
    await this.stop();
    this.disposed = true;
    this.stateEmitter.dispose();
  }

  // ------------------------------------------------------------------ khởi động

  private async start(): Promise<MessageConnection> {
    this.setState("starting");
    const config = vscode.workspace.getConfiguration("excelmind");
    const pythonPath = config.get<string>("pythonPath", "");
    const roots = [
      ...(vscode.workspace.workspaceFolders ?? []).map((f) => f.uri.fsPath),
      vscode.Uri.joinPath(vscode.Uri.file(this.opts.extensionPath), "..").fsPath,
    ];
    const candidates = findServerCommands({
      pythonPath,
      roots,
      platform: process.platform,
      exists: fileExists,
      which: (cmd) => which(cmd),
    });

    const failures: string[] = [];
    for (const cand of candidates) {
      try {
        return await this.tryStart(cand);
      } catch (e) {
        const msg = errorMessage(e);
        failures.push(`- ${cand.label}: ${msg}`);
        this.log(`Không khởi động được bằng ${cand.label}: ${msg}`);
      }
    }

    this.lastError = candidates.length === 0 ? "Không tìm thấy Python." : "Không khởi động được lõi excel2md.";
    this.setState("error");
    this.log(
      candidates.length === 0
        ? "Không tìm thấy Python (excelmind.pythonPath, core/.venv, excel2md, uv, py, python, python3)."
        : `Đã thử ${candidates.length} cách, đều lỗi:\n${failures.join("\n")}`,
    );
    void this.showStartError(candidates.length === 0, Boolean(pythonPath.trim()));
    throw new ServerStartError(this.lastError);
  }

  private async tryStart(cand: ServerCommand): Promise<MessageConnection> {
    const env: NodeJS.ProcessEnv = {
      ...process.env,
      ...(await this.opts.getEnv()),
      PYTHONIOENCODING: "utf-8",
      PYTHONUTF8: "1",
      PYTHONUNBUFFERED: "1",
    };
    // Chỉ ghi lệnh và đối số (không có key); không bao giờ ghi env.
    this.log(`Khởi động máy chủ: ${cand.command} ${cand.args.join(" ")}${cand.cwd ? ` (thư mục ${cand.cwd})` : ""}`);
    const child = cp.spawn(cand.command, cand.args, {
      cwd: cand.cwd,
      env,
      stdio: ["pipe", "pipe", "pipe"],
      windowsHide: true,
    });

    const tail: string[] = [];
    this.pipeStderr(child, tail);
    child.stdin?.on("error", (e) => this.log(`Lỗi ghi stdin máy chủ: ${e.message}`));

    const exited = new Promise<never>((_, reject) => {
      child.once("error", (e) => reject(new Error(`không chạy được lệnh (${e.message})`)));
      child.once("exit", (code, signal) =>
        reject(new Error(`tiến trình thoát (mã ${code ?? signal}) trước khi trả lời ping`)),
      );
    });
    exited.catch(() => undefined); // tránh unhandled rejection khi máy chủ thoát sau này

    const connection = createMessageConnection(
      new StreamMessageReader(child.stdout!),
      new StreamMessageWriter(child.stdin!),
    );
    connection.onError(([err]) => this.log(`Lỗi kết nối JSON-RPC: ${err.message}`));
    connection.onNotification((method, params) => this.dispatchNotification(method, params));
    connection.listen();

    let ping: PingResult;
    try {
      ping = await withTimeout(
        Promise.race([connection.sendRequest<PingResult>("ping"), exited]),
        cand.timeoutMs,
        `không trả lời ping sau ${Math.round(cand.timeoutMs / 1000)} giây`,
      );
      if (!ping || ping.name !== "excel2md") {
        throw new Error("phản hồi ping không phải của excel2md");
      }
    } catch (e) {
      connection.dispose();
      if (child.exitCode === null && child.signalCode === null) {
        child.kill();
      }
      const detail = tail.length ? `\n  stderr: ${tail.slice(-3).join(" | ")}` : "";
      throw new Error(errorMessage(e) + detail);
    }

    this.child = child;
    this.connection = connection;
    this.startedAt = Date.now();
    this.info = { label: cand.label, pid: child.pid, version: ping.version };
    this.lastError = undefined;
    child.on("exit", (code, signal) => this.onExit(child, code, signal));
    this.log(`Máy chủ sẵn sàng: excel2md ${ping.version}, PID ${child.pid}.`);
    this.checkVersion(ping.version);
    this.setState("running");
    return connection;
  }

  private pipeStderr(child: cp.ChildProcess, tail: string[]): void {
    let buffer = "";
    child.stderr?.setEncoding("utf8");
    child.stderr?.on("data", (chunk: string) => {
      buffer += chunk;
      const lines = buffer.split(/\r?\n/);
      buffer = lines.pop() ?? "";
      for (const line of lines) {
        this.opts.output.appendLine(`[python] ${line}`);
        tail.push(line);
        if (tail.length > STDERR_TAIL_LINES) {
          tail.shift();
        }
      }
    });
    child.stderr?.on("end", () => {
      if (buffer) {
        this.opts.output.appendLine(`[python] ${buffer}`);
        tail.push(buffer);
        buffer = "";
      }
    });
  }

  private checkVersion(version: string): void {
    if (version === this.opts.expectedVersion || this.versionWarned) {
      return;
    }
    this.versionWarned = true;
    const msg =
      `Phiên bản lõi excel2md (${version}) khác phiên bản extension cần (${this.opts.expectedVersion}). ` +
      "Một số chức năng có thể lỗi; hãy cập nhật lõi (uv tool install --force <file .whl> hoặc cd core; uv sync).";
    this.log(msg);
    void vscode.window.showWarningMessage(msg);
  }

  private onExit(child: cp.ChildProcess, code: number | null, signal: NodeJS.Signals | null): void {
    if (child !== this.child) {
      return;
    }
    this.connection?.dispose();
    this.connection = undefined;
    this.child = undefined;
    this.info = undefined;
    if (this.stopping || this.disposed) {
      return; // stop() tự đặt trạng thái
    }
    if (Date.now() - this.startedAt > STABLE_MS) {
      this.restartCount = 0;
    }
    this.log(`Máy chủ dừng bất ngờ (mã ${code ?? signal}).`);
    if (this.restartCount >= MAX_RESTARTS) {
      this.lastError = `Máy chủ dừng liên tục (đã tự khởi động lại ${MAX_RESTARTS} lần).`;
      this.setState("error");
      void vscode.window
        .showErrorMessage(
          `Máy chủ ExcelMind dừng liên tục (đã tự khởi động lại ${MAX_RESTARTS} lần). Xem nhật ký để biết nguyên nhân.`,
          "Mở nhật ký",
          "Khởi động lại",
        )
        .then((choice) => {
          if (choice === "Mở nhật ký") {
            this.opts.output.show();
          } else if (choice === "Khởi động lại") {
            this.restart().catch(() => undefined);
          }
        });
      return;
    }
    this.restartCount++;
    this.setState("starting");
    const wait = RESTART_DELAY_MS * this.restartCount;
    this.log(`Tự khởi động lại (lần ${this.restartCount}/${MAX_RESTARTS}) sau ${wait} ms.`);
    setTimeout(() => {
      if (!this.disposed && !this.stopping && !this.child && !this.starting) {
        this.ensureStarted().catch(() => undefined);
      }
    }, wait);
  }

  private async showStartError(noPython: boolean, usesSetting: boolean): Promise<void> {
    const head = noPython
      ? "Không tìm thấy Python để chạy lõi ExcelMind (excel2md)."
      : "Không khởi động được lõi ExcelMind (excel2md).";
    const hint = usesSetting
      ? " Kiểm tra cài đặt excelmind.pythonPath: Python đó phải cài excel2md."
      : " Cài lõi bằng lệnh \"uv tool install <file excel2md-….whl>\" rồi mở lại VS Code " +
        "(xem docs/INSTALL.md), hoặc đặt excelmind.pythonPath tới Python đã cài excel2md.";
    const choice = await vscode.window.showErrorMessage(head + hint, "Mở nhật ký", "Mở cài đặt");
    if (choice === "Mở nhật ký") {
      this.opts.output.show();
    } else if (choice === "Mở cài đặt") {
      await vscode.commands.executeCommand("workbench.action.openSettings", "excelmind.pythonPath");
    }
  }

  private setState(state: ServerState): void {
    if (this.stateValue !== state) {
      this.stateValue = state;
      if (!this.disposed) {
        this.stateEmitter.fire(state);
      }
    }
  }

  private log(message: string): void {
    this.opts.output.appendLine(`[${new Date().toLocaleTimeString()}] ${message}`);
  }
}

// ---------------------------------------------------------------------- tiện ích

function waitForExit(child: cp.ChildProcess): Promise<void> {
  if (child.exitCode !== null || child.signalCode !== null) {
    return Promise.resolve();
  }
  return new Promise((resolve) => child.once("exit", () => resolve()));
}

function delay(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export function withTimeout<T>(promise: Promise<T>, ms: number, message: string): Promise<T> {
  let timer: NodeJS.Timeout | undefined;
  const timeout = new Promise<never>((_, reject) => {
    timer = setTimeout(() => reject(new Error(message)), ms);
  });
  return Promise.race([promise, timeout]).finally(() => clearTimeout(timer));
}

export function errorMessage(e: unknown): string {
  return e instanceof Error ? e.message : String(e);
}
