import eslint from "@eslint/js";
import { defineConfig } from "eslint/config";
import eslintConfigPrettier from "eslint-config-prettier";
import tseslint from "typescript-eslint";

export default defineConfig(
  {
    ignores: [
      "**/dist/**",
      "**/node_modules/**",
      "**/coverage/**",
      "eslint.config.mjs",
      "fixtures/generate.mjs",
      "packages/core/scripts/build.mjs",
      "examples/**/*.mjs",
    ],
  },
  eslint.configs.recommended,
  ...tseslint.configs.strictTypeChecked,
  {
    languageOptions: {
      parserOptions: {
        projectService: {
          allowDefaultProject: ["packages/core/vitest.config.ts"],
        },
        tsconfigRootDir: import.meta.dirname,
      },
    },
    rules: {
      "@typescript-eslint/no-explicit-any": "error",
      "@typescript-eslint/consistent-type-imports": [
        "error",
        { prefer: "type-imports", fixStyle: "inline-type-imports" },
      ],
    },
  },
  {
    files: ["packages/core/src/**/*.ts"],
    ignores: ["packages/core/src/node/**/*.ts", "packages/core/src/cli/**/*.ts"],
    rules: {
      "no-restricted-imports": [
        "error",
        {
          patterns: [
            {
              group: [
                "node:*",
                "fs",
                "fs/*",
                "path",
                "os",
                "crypto",
                "stream",
                "buffer",
                "url",
                "util",
                "child_process",
              ],
              message:
                "Node built-ins are forbidden in the browser-safe main entry. Put Node-only helpers in packages/core/src/node/.",
            },
          ],
        },
      ],
      "no-restricted-globals": [
        "error",
        {
          name: "Buffer",
          message: "Use Uint8Array/ArrayBuffer instead of Buffer in the browser-safe main entry.",
        },
        {
          name: "window",
          message: "DOM globals are forbidden in the main entry.",
        },
        {
          name: "document",
          message: "DOM globals are forbidden in the main entry.",
        },
        {
          name: "localStorage",
          message: "Browser storage globals are forbidden in the main entry.",
        },
      ],
    },
  },
  eslintConfigPrettier,
);
