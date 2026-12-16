#!/usr/bin/env node
/**
 * Serves the static export in `out/` with the response headers from
 * `vercel.json`, so the production Content-Security-Policy can be checked in a
 * real browser before deploying (Phase 0 P0-6).
 *
 *   node scripts/serve-out.mjs [port]      (default 4173, bound to 127.0.0.1)
 *
 * Local verification only: it is not a dev server, does no rebuilds, and
 * exits on Ctrl+C. Routing follows a static host: "/" is index.html, "/name"
 * is name.html or name/index.html, anything else is 404.html with status 404.
 * Header `source` patterns are read as regular expressions anchored at both
 * ends, which covers the "/(.*)" pattern vercel.json uses.
 */
import { createServer } from "node:http";
import { readFile, stat } from "node:fs/promises";
import { extname, join, normalize, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";

const root = resolve(fileURLToPath(new URL("..", import.meta.url)));
const outDir = join(root, "out");
const port = Number(process.argv[2] ?? process.env.PORT ?? 4173);

const TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".txt": "text/plain; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".ico": "image/x-icon",
  ".woff": "font/woff",
  ".woff2": "font/woff2",
  ".map": "application/json; charset=utf-8",
  ".webmanifest": "application/manifest+json",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
};

const config = JSON.parse(await readFile(join(root, "vercel.json"), "utf8"));
const rules = (config.headers ?? []).map((rule) => ({ pattern: new RegExp(`^${rule.source}$`), headers: rule.headers }));

function headersFor(pathname) {
  const out = {};
  for (const rule of rules) {
    if (!rule.pattern.test(pathname)) continue;
    for (const { key, value } of rule.headers) out[key] = value;
  }
  return out;
}

async function isFile(path) {
  try {
    return (await stat(path)).isFile();
  } catch {
    return false;
  }
}

/** The file a static host serves for `pathname`, or undefined. */
async function fileFor(pathname) {
  const decoded = decodeURIComponent(pathname);
  const target = normalize(join(outDir, decoded));
  if (target !== outDir && !target.startsWith(outDir + sep)) return undefined;
  const candidates = decoded.endsWith("/") ? [join(target, "index.html")] : [target, `${target}.html`, join(target, "index.html")];
  for (const candidate of candidates) if (await isFile(candidate)) return candidate;
  return undefined;
}

const server = createServer(async (request, response) => {
  const url = new URL(request.url ?? "/", "http://localhost");
  const headers = headersFor(url.pathname);
  try {
    if (request.method !== "GET" && request.method !== "HEAD") {
      response.writeHead(405, { ...headers, Allow: "GET, HEAD" });
      response.end();
      return;
    }
    const file = await fileFor(url.pathname);
    const status = file === undefined ? 404 : 200;
    const path = file ?? join(outDir, "404.html");
    const body = (await isFile(path)) ? await readFile(path) : Buffer.from("Not found");
    response.writeHead(status, { ...headers, "Content-Type": TYPES[extname(path)] ?? "application/octet-stream", "Cache-Control": "no-store" });
    response.end(request.method === "HEAD" ? undefined : body);
    console.log(`${status} ${request.method} ${url.pathname}`);
  } catch (error) {
    response.writeHead(500, headers);
    response.end();
    console.error(`500 ${url.pathname}: ${error instanceof Error ? error.message : String(error)}`);
  }
});

server.listen(port, "127.0.0.1", () => {
  console.log(`Serving ${outDir} with vercel.json headers at http://localhost:${port}`);
});

for (const signal of ["SIGINT", "SIGTERM"]) process.on(signal, () => server.close(() => process.exit(0)));
