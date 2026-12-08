// Cầu nối tới extension: acquireVsCodeApi chỉ được gọi MỘT lần trong mỗi webview.
interface VsCodeApi<TOut> {
  postMessage(message: TOut): void;
  getState(): unknown;
  setState(state: unknown): void;
}

declare function acquireVsCodeApi<TOut>(): VsCodeApi<TOut>;

let api: VsCodeApi<unknown> | undefined;

export function vscodeApi<TOut>(): VsCodeApi<TOut> {
  api ??= acquireVsCodeApi<unknown>();
  return api as VsCodeApi<TOut>;
}
