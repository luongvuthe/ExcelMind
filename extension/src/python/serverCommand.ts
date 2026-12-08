// Tìm lệnh chạy máy chủ excel2md. Module thuần (không import vscode) để test được.
import * as fs from "node:fs";
import * as path from "node:path";

/** Đối số chạy máy chủ JSON-RPC sau tên Python. */
export const SERVE_ARGS: readonly string[] = ["-m", "excel2md", "serve"];

/** Lệnh excel2md cài sẵn (uv tool install <wheel>) và đối số chạy máy chủ của nó. */
export const CLI_NAME = "excel2md";
export const CLI_SERVE_ARGS: readonly string[] = ["serve"];

/** Thời gian chờ ping đầu tiên (ms). uv run có thể phải đồng bộ môi trường nên chờ lâu hơn. */
export const START_TIMEOUT_MS = 30_000;
export const UV_START_TIMEOUT_MS = 180_000;

export interface ServerCommand {
  /** Mô tả ngắn để ghi nhật ký và báo lỗi. */
  label: string;
  command: string;
  args: string[];
  /** Thư mục làm việc: core/ nếu có (để máy chủ tìm thấy core/.env). */
  cwd?: string;
  timeoutMs: number;
}

export interface FindOptions {
  /** Cài đặt excelmind.pythonPath; có thì CHỈ dùng đường dẫn này. */
  pythonPath?: string;
  /** Các thư mục gốc có thể chứa core/ (workspace, thư mục cha của extension khi phát triển). */
  roots: string[];
  platform: NodeJS.Platform;
  exists: (p: string) => boolean;
  which: (cmd: string) => string | undefined;
}

/** Thư mục core/ (có pyproject.toml) trong các thư mục gốc, không trùng. */
export function findCoreDirs(roots: string[], exists: (p: string) => boolean): string[] {
  const seen = new Set<string>();
  const result: string[] = [];
  for (const root of roots) {
    const core = path.join(root, "core");
    const key = core.toLowerCase();
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);
    if (exists(path.join(core, "pyproject.toml"))) {
      result.push(core);
    }
  }
  return result;
}

export function venvPython(coreDir: string, platform: NodeJS.Platform): string {
  return platform === "win32"
    ? path.join(coreDir, ".venv", "Scripts", "python.exe")
    : path.join(coreDir, ".venv", "bin", "python");
}

/**
 * Danh sách lệnh thử lần lượt: excelmind.pythonPath -> core/.venv -> excel2md trên PATH
 * -> "uv run --project core" -> py, python, python3 trên PATH.
 */
export function findServerCommands(o: FindOptions): ServerCommand[] {
  const cores = findCoreDirs(o.roots, o.exists);
  const defaultCwd = cores[0] ?? o.roots.find((r) => o.exists(r));
  const configured = o.pythonPath?.trim();
  if (configured) {
    return [
      {
        label: `excelmind.pythonPath (${configured})`,
        command: configured,
        args: [...SERVE_ARGS],
        cwd: defaultCwd,
        timeoutMs: START_TIMEOUT_MS,
      },
    ];
  }

  const list: ServerCommand[] = [];
  for (const core of cores) {
    const py = venvPython(core, o.platform);
    if (o.exists(py)) {
      list.push({ label: `core/.venv (${py})`, command: py, args: [...SERVE_ARGS], cwd: core, timeoutMs: START_TIMEOUT_MS });
    }
  }
  // Bản cài bằng wheel (máy người dùng không có mã nguồn core/).
  const cli = o.which(CLI_NAME);
  if (cli) {
    list.push({
      label: `${CLI_NAME} trên PATH (${cli})`,
      command: cli,
      args: [...CLI_SERVE_ARGS],
      cwd: defaultCwd,
      timeoutMs: START_TIMEOUT_MS,
    });
  }
  const uv = o.which("uv");
  if (uv) {
    for (const core of cores) {
      list.push({
        label: `uv run --project "${core}"`,
        command: uv,
        args: ["run", "--project", core, "python", ...SERVE_ARGS],
        cwd: core,
        timeoutMs: UV_START_TIMEOUT_MS,
      });
    }
  }
  for (const name of ["py", "python", "python3"]) {
    const exe = o.which(name);
    if (exe) {
      list.push({ label: `${name} (${exe})`, command: exe, args: [...SERVE_ARGS], cwd: defaultCwd, timeoutMs: START_TIMEOUT_MS });
    }
  }
  return list;
}

/** Tìm file chạy được trên PATH. Windows chỉ nhận .exe/.com (spawn không qua shell). */
export function which(
  cmd: string,
  env: NodeJS.ProcessEnv = process.env,
  platform: NodeJS.Platform = process.platform,
): string | undefined {
  const dirs = (env.PATH ?? env.Path ?? "").split(path.delimiter).filter(Boolean);
  const exts = platform === "win32" ? [".exe", ".com"] : [""];
  for (const dir of dirs) {
    for (const ext of exts) {
      const candidate = path.join(dir.replace(/^"|"$/g, ""), cmd + ext);
      try {
        if (fs.statSync(candidate).isFile()) {
          return candidate;
        }
      } catch {
        // không có ở thư mục này
      }
    }
  }
  return undefined;
}

export function fileExists(p: string): boolean {
  try {
    fs.accessSync(p);
    return true;
  } catch {
    return false;
  }
}
