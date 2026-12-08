// Test thuần: bảng API key và thứ tự tìm lệnh chạy máy chủ.
import * as assert from "node:assert";
import * as path from "node:path";
import { apiKeyEnvVar, providerOf, secretKeyFor } from "../python/apiKeys";
import { CLI_SERVE_ARGS, findServerCommands, SERVE_ARGS, venvPython } from "../python/serverCommand";

suite("apiKeys", () => {
  test("providerOf theo cú pháp LiteLLM", () => {
    assert.strictEqual(providerOf("gemini/gemini-3.5-flash-lite"), "gemini");
    assert.strictEqual(providerOf("ollama/qwen3"), "ollama");
    assert.strictEqual(providerOf("OpenAI/gpt-5"), "openai");
    assert.strictEqual(providerOf("gpt-4o"), "openai");
    assert.strictEqual(providerOf("claude-sonnet-5-5"), "anthropic");
    assert.strictEqual(providerOf(""), "gemini");
    assert.strictEqual(providerOf(undefined), "gemini");
  });

  test("apiKeyEnvVar", () => {
    assert.strictEqual(apiKeyEnvVar("gemini/gemini-3.5-flash-lite"), "GEMINI_API_KEY");
    assert.strictEqual(apiKeyEnvVar(""), "GEMINI_API_KEY");
    assert.strictEqual(apiKeyEnvVar("anthropic/claude-x"), "ANTHROPIC_API_KEY");
    assert.strictEqual(apiKeyEnvVar("ollama/qwen3"), null);
    assert.strictEqual(apiKeyEnvVar("lạ/model"), undefined);
    assert.strictEqual(apiKeyEnvVar("constructor/x"), undefined);
    assert.strictEqual(secretKeyFor("gemini"), "excelmind.apiKey.gemini");
  });
});

suite("serverCommand", () => {
  const root = path.join("D:", "repo");
  const core = path.join(root, "core");
  const venv = venvPython(core, "win32");

  function find(opts: { pythonPath?: string; files: string[]; onPath: string[] }) {
    return findServerCommands({
      pythonPath: opts.pythonPath,
      roots: [root, root],
      platform: "win32",
      exists: (p) => opts.files.includes(p) || p === root,
      which: (cmd) => (opts.onPath.includes(cmd) ? `C:\\bin\\${cmd}.exe` : undefined),
    });
  }

  test("thứ tự: core/.venv -> uv -> py, python, python3", () => {
    const list = find({
      files: [path.join(core, "pyproject.toml"), venv],
      onPath: ["uv", "py", "python", "python3"],
    });
    assert.deepStrictEqual(
      list.map((c) => c.command),
      [venv, "C:\\bin\\uv.exe", "C:\\bin\\py.exe", "C:\\bin\\python.exe", "C:\\bin\\python3.exe"],
    );
    assert.deepStrictEqual(list[0].args, [...SERVE_ARGS]);
    assert.strictEqual(list[0].cwd, core);
    assert.deepStrictEqual(list[1].args, ["run", "--project", core, "python", ...SERVE_ARGS]);
  });

  test("pythonPath trong cài đặt được dùng duy nhất", () => {
    const list = find({
      pythonPath: "E:\\py\\python.exe",
      files: [path.join(core, "pyproject.toml"), venv],
      onPath: ["uv", "python"],
    });
    assert.strictEqual(list.length, 1);
    assert.strictEqual(list[0].command, "E:\\py\\python.exe");
    assert.strictEqual(list[0].cwd, core);
  });

  test("không có core/ thì chỉ thử Python trên PATH", () => {
    const list = find({ files: [], onPath: ["uv", "python3"] });
    assert.deepStrictEqual(
      list.map((c) => c.command),
      ["C:\\bin\\python3.exe"],
    );
  });

  test("excel2md trên PATH: sau core/.venv, trước uv và py", () => {
    const list = find({
      files: [path.join(core, "pyproject.toml"), venv],
      onPath: ["uv", "excel2md", "python"],
    });
    assert.deepStrictEqual(
      list.map((c) => c.command),
      [venv, "C:\\bin\\excel2md.exe", "C:\\bin\\uv.exe", "C:\\bin\\python.exe"],
    );
    assert.deepStrictEqual(list[1].args, [...CLI_SERVE_ARGS]);
    assert.strictEqual(list[1].cwd, core);
  });

  test("không có core/: excel2md trên PATH được thử đầu tiên, cwd là workspace", () => {
    const list = find({ files: [], onPath: ["excel2md", "python"] });
    assert.deepStrictEqual(
      list.map((c) => c.command),
      ["C:\\bin\\excel2md.exe", "C:\\bin\\python.exe"],
    );
    assert.deepStrictEqual(list[0].args, ["serve"]);
    assert.strictEqual(list[0].cwd, root);
  });

  test("pythonPath trong cài đặt vẫn bỏ qua excel2md trên PATH", () => {
    const list = find({ pythonPath: "E:\\py\\python.exe", files: [], onPath: ["excel2md"] });
    assert.deepStrictEqual(list.map((c) => c.command), ["E:\\py\\python.exe"]);
  });

  test("venv trên Linux/macOS", () => {
    assert.strictEqual(venvPython("/r/core", "linux"), path.join("/r/core", ".venv", "bin", "python"));
  });
});
