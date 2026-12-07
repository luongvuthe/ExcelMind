import tseslint from "typescript-eslint";

export default tseslint.config(
  { ignores: ["dist/**", "out/**", "node_modules/**", ".vscode-test/**", "*.js", "*.mjs"] },
  ...tseslint.configs.recommended,
  {
    rules: {
      curly: "warn",
      eqeqeq: "warn",
      "@typescript-eslint/no-unused-vars": ["warn", { argsIgnorePattern: "^_" }],
    },
  },
);
