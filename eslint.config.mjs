import { defineConfig, globalIgnores } from "eslint/config";
import nextVitals from "eslint-config-next/core-web-vitals";
import nextTs from "eslint-config-next/typescript";

const eslintConfig = defineConfig([
  ...nextVitals,
  ...nextTs,
  {
    rules: {
      "@typescript-eslint/no-explicit-any": "error",
    },
  },
  {
    // Core boundary: src/core/ is pure TypeScript (see .kiro/steering/structure.md).
    files: ["src/core/**/*.ts"],
    rules: {
      "no-restricted-imports": [
        "error",
        {
          patterns: [
            { group: ["react", "react/*", "react-dom", "react-dom/*"], message: "src/core must not import React." },
            { group: ["next", "next/*"], message: "src/core must not import Next.js." },
            { group: ["fs", "fs/*", "node:fs", "node:fs/*"], message: "src/core must not use the filesystem." },
          ],
        },
      ],
      "no-restricted-globals": [
        "error",
        { name: "window", message: "src/core must not touch the DOM." },
        { name: "document", message: "src/core must not touch the DOM." },
        { name: "File", message: "src/core takes ArrayBuffer, not File." },
      ],
    },
  },
  // Override default ignores of eslint-config-next.
  globalIgnores([
    // Default ignores of eslint-config-next:
    ".next/**",
    "out/**",
    "build/**",
    "next-env.d.ts",
  ]),
]);

export default eslintConfig;
