// Điểm vào webview khung chat (P11b).
import "@vscode-elements/elements/dist/vscode-button/index.js";
import "@vscode-elements/elements/dist/vscode-option/index.js";
import "@vscode-elements/elements/dist/vscode-progress-ring/index.js";
import "@vscode-elements/elements/dist/vscode-single-select/index.js";
import { createRoot } from "react-dom/client";
import { App } from "./App";
import "./chat.css";

createRoot(document.getElementById("root")!).render(<App />);
