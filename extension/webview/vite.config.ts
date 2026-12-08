// Một cấu hình build cho mọi trang webview: mỗi trang là một đầu vào, ra webview/dist/<tên>.js|.css
// (tên cố định để extension tự sinh HTML có CSP + nonce, không dùng file HTML của Vite).
import react from "@vitejs/plugin-react";
import { defineConfig } from "vite";

export default defineConfig({
  plugins: [react()],
  base: "./",
  build: {
    outDir: "dist",
    emptyOutDir: true,
    target: "es2022",
    // Webview của VS Code là Chromium mới: không cần polyfill modulepreload (sẽ là script nội tuyến).
    modulePreload: false,
    sourcemap: false,
    rolldownOptions: {
      input: {
        preview: "src/preview/main.tsx",
        chat: "src/chat/main.tsx",
      },
      output: {
        entryFileNames: "[name].js",
        chunkFileNames: "chunks/[name]-[hash].js",
        assetFileNames: "[name][extname]",
      },
    },
  },
});
