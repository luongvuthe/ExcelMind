// Cấu hình @vscode/test-cli. Workspace mở khi test là thư mục gốc repo để extension tìm được
// core/.venv (máy chủ thật, không gọi model AI).
import { defineConfig } from "@vscode/test-cli";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));

export default defineConfig({
  files: "out/test/**/*.test.js",
  version: "stable",
  workspaceFolder: path.resolve(here, ".."),
  launchArgs: ["--disable-extensions"],
  mocha: { ui: "tdd", timeout: 60000 },
});
