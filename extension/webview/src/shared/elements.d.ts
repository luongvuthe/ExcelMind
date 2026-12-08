// Khai báo JSX cho các web component của @vscode-elements/elements dùng trong webview.
import type { DetailedHTMLProps, HTMLAttributes } from "react";

type El<T = object> = DetailedHTMLProps<HTMLAttributes<HTMLElement>, HTMLElement> & T;

declare module "react" {
  namespace JSX {
    interface IntrinsicElements {
      "vscode-button": El<{ secondary?: boolean; disabled?: boolean }>;
      "vscode-single-select": El<{ value?: string; disabled?: boolean }>;
      "vscode-option": El<{ value?: string; selected?: boolean; description?: string }>;
      "vscode-progress-ring": El;
    }
  }
}
