import type { NextConfig } from "next";

// DreadSheet ships as a 100% client-side static export built with Webpack.
// Turbopack is never used: it breaks ExcelJS bundling and Web Worker chunks.
// cacheComponents / partialPrefetching are intentionally absent: Next.js 16.5
// does not support them with `output: 'export'`.

type ResolveFallback = Record<string, string | false | string[]>;

interface WebpackConfigShape {
  resolve?: {
    fallback?: ResolveFallback;
  };
}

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
    return config;
  },
};

export default nextConfig;
