// Bảng ánh xạ nhà cung cấp model -> tên biến môi trường chứa API key (theo LiteLLM).
// Đây là chỗ DUY NHẤT khai báo ánh xạ này. Module thuần (không import vscode) để test được.

/** Nhà cung cấp dùng khi cài đặt model để trống (máy chủ lấy model từ .env; mặc định dự án là Gemini). */
export const DEFAULT_PROVIDER = "gemini";

/** null = nhà cung cấp chạy cục bộ, không cần API key. */
export const PROVIDER_KEY_ENV: Readonly<Record<string, string | null>> = {
  gemini: "GEMINI_API_KEY",
  openai: "OPENAI_API_KEY",
  anthropic: "ANTHROPIC_API_KEY",
  groq: "GROQ_API_KEY",
  mistral: "MISTRAL_API_KEY",
  deepseek: "DEEPSEEK_API_KEY",
  openrouter: "OPENROUTER_API_KEY",
  xai: "XAI_API_KEY",
  together_ai: "TOGETHERAI_API_KEY",
  ollama: null,
  ollama_chat: null,
};

/** Tiền tố model không có "/" mà LiteLLM tự hiểu nhà cung cấp. */
const BARE_MODEL_PREFIXES: ReadonlyArray<[RegExp, string]> = [
  [/^(gpt-|o\d|chatgpt-)/i, "openai"],
  [/^claude-/i, "anthropic"],
  [/^gemini-/i, "gemini"],
];

/** Nhà cung cấp của model theo cú pháp LiteLLM ("gemini/gemini-3.5-flash-lite" -> "gemini"). */
export function providerOf(model: string | undefined): string {
  const m = (model ?? "").trim();
  if (!m) {
    return DEFAULT_PROVIDER;
  }
  const slash = m.indexOf("/");
  if (slash > 0) {
    return m.slice(0, slash).toLowerCase();
  }
  for (const [pattern, provider] of BARE_MODEL_PREFIXES) {
    if (pattern.test(m)) {
      return provider;
    }
  }
  return m.toLowerCase();
}

/**
 * Tên biến môi trường cho API key của model.
 * null: không cần key (ollama). undefined: nhà cung cấp chưa có trong bảng.
 */
export function apiKeyEnvVar(model: string | undefined): string | null | undefined {
  const provider = providerOf(model);
  return Object.prototype.hasOwnProperty.call(PROVIDER_KEY_ENV, provider)
    ? PROVIDER_KEY_ENV[provider]
    : undefined;
}

/** Khóa SecretStorage lưu API key của một nhà cung cấp. */
export function secretKeyFor(provider: string): string {
  return `excelmind.apiKey.${provider}`;
}
