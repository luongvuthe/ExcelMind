// Tiện ích thuần (không phụ thuộc vscode) cho theo dõi file: lọc file tạm, debounce, thử lại.
import * as path from "node:path";

/** Chờ sau lần thay đổi cuối của một file rồi mới đồng bộ (Excel ghi nhiều lần khi lưu). */
export const DEBOUNCE_MS = 1_500;
/** Thời gian chờ trước mỗi lần thử lại khi file đang bị khóa/ghi dở (tối đa 3 lần). */
export const RETRY_DELAYS_MS: readonly number[] = [1_000, 2_000, 4_000];

/** File tạm của Excel/Office: file khóa `~$tên.xlsx` (và tệp ghi tạm `~tên.tmp`). */
export function isTempFile(fsPath: string): boolean {
  const name = path.basename(fsPath);
  return name.startsWith("~$") || (name.startsWith("~") && name.toLowerCase().endsWith(".tmp"));
}

/** Khóa so sánh đường dẫn: Windows không phân biệt hoa thường. */
export function pathKey(fsPath: string, platform: NodeJS.Platform = process.platform): string {
  const normalized = path.normalize(fsPath);
  return platform === "win32" ? normalized.toLowerCase() : normalized;
}

/** Debounce theo khóa: mỗi khóa có hẹn giờ riêng, gọi lại trong lúc chờ thì đếm lại từ đầu. */
export class Debouncer<K> {
  private readonly timers = new Map<K, ReturnType<typeof setTimeout>>();

  constructor(
    private readonly delayMs: number,
    private readonly callback: (key: K) => void,
  ) {}

  trigger(key: K): void {
    this.cancel(key);
    this.timers.set(
      key,
      setTimeout(() => {
        this.timers.delete(key);
        this.callback(key);
      }, this.delayMs),
    );
  }

  cancel(key: K): void {
    const timer = this.timers.get(key);
    if (timer !== undefined) {
      clearTimeout(timer);
      this.timers.delete(key);
    }
  }

  isPending(key: K): boolean {
    return this.timers.has(key);
  }

  dispose(): void {
    for (const timer of this.timers.values()) {
      clearTimeout(timer);
    }
    this.timers.clear();
  }
}

export const sleep = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms));

/**
 * Chạy `fn`; lỗi mà `shouldRetry` nhận là tạm thời thì chờ lần lượt theo `delays` rồi thử lại
 * (số lần thử lại = độ dài `delays`). Hết lượt hoặc lỗi khác thì ném lỗi cuối cùng.
 */
export async function withRetry<T>(
  fn: (attempt: number) => Promise<T>,
  shouldRetry: (error: unknown) => boolean,
  delays: readonly number[] = RETRY_DELAYS_MS,
  wait: (ms: number) => Promise<void> = sleep,
): Promise<T> {
  for (let attempt = 0; ; attempt++) {
    try {
      return await fn(attempt);
    } catch (e) {
      if (attempt >= delays.length || !shouldRetry(e)) {
        throw e;
      }
      await wait(delays[attempt]);
    }
  }
}
