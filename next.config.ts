import type { NextConfig } from "next";

// DreadSheet ships as a 100% client-side static export built with Webpack.
// Turbopack is never used: it breaks ExcelJS bundling and Web Worker chunks.
// cacheComponents / partialPrefetching are intentionally absent: Next.js 16.5
// does not support them with `output: 'export'`.

type ResolveFallback = Record<string, string | false | string[]>;

interface WebpackRule {
  readonly test: RegExp;
  readonly type: string;
  readonly parser?: { readonly dataUrlCondition: () => boolean };
}

interface WebpackConfigShape {
  resolve?: {
    fallback?: ResolveFallback;
  };
  module?: {
    rules?: unknown[];
  };
}

/**
 * `.xlsx` imports become base64 `data:` URLs inside a JS chunk: the Try Demo
 * workbook (demo/saas-operating-model.xlsx) arrives through a dynamic
 * `import()`, which loads a script, so the page never calls `fetch` and the
 * CSP can keep `connect-src 'none'`. The rule is an `asset` that always
 * inlines, rather than `asset/inline`, because Next gives every asset
 * generator a `filename` option, which `asset/inline` refuses.
 */
const XLSX_INLINE: WebpackRule = { test: /\.xlsx$/i, type: "asset", parser: { dataUrlCondition: () => true } };

const nextConfig: NextConfig = {
  output: "export",
  images: { unoptimized: true },
  webpack: (config: WebpackConfigShape) => {
    config.resolve = config.resolve ?? {};
    config.resolve.fallback = {
      ...(config.resolve.fallback ?? {}),
      fs: false,
      path: false,
      child_process: false,
    };
    config.module = config.module ?? {};
    config.module.rules = [...(config.module.rules ?? []), XLSX_INLINE];
    return config;
  },
};

export default nextConfig;
