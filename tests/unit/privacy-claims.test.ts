/**
 * Phase 0 P0-5 / P0-6, tightened in Phase 1A (P2-4): every privacy claim in
 * the UI is backed by the Content-Security-Policy in vercel.json or by these
 * checks.
 *
 * - "Your files never leave this browser": the app source calls no network
 *   API at all (the Try Demo workbook arrives as a script chunk through a
 *   dynamic `import()`), and the CSP forbids every connection
 *   (connect-src 'none') and every form submission (form-action 'none').
 * - Page links are plain `<a href>`: a Next `<Link>` fetches the next page's
 *   data, which connect-src 'none' would block.
 * - The one place an absolute address may appear is
 *   src/components/site/storefront.ts: Paddle hosted checkout links, the
 *   site's own address, and its source code. They are links a person follows
 *   or text, never a request the page makes.
 * - "No analytics": no analytics or telemetry package is installed, and the
 *   CSP names no third-party host a tracker could load from.
 * - "No accounts": there is no sign-in code and no server (static export).
 */
import { readdirSync, readFileSync, statSync } from "node:fs";
import path from "node:path";
import { describe, expect, it } from "vitest";

const ROOT = path.resolve(__dirname, "../..");

function sourceFiles(dir: string): string[] {
  return readdirSync(dir).flatMap((name) => {
    const full = path.join(dir, name);
    if (statSync(full).isDirectory()) return sourceFiles(full);
    return /\.(?:ts|tsx|mjs|js)$/.test(name) ? [full] : [];
  });
}

/** Code without block comments and whole-line `//` comments, which may name APIs and addresses in prose. */
function code(text: string): string {
  return text.replace(/\/\*[\s\S]*?\*\//g, "").replace(/^\s*\/\/.*$/gm, "");
}

const SOURCES = sourceFiles(path.join(ROOT, "src")).map((file) => ({ file: path.relative(ROOT, file).replace(/\\/g, "/"), text: code(readFileSync(file, "utf8")) }));

interface VercelConfig {
  readonly headers: readonly { readonly source: string; readonly headers: readonly { readonly key: string; readonly value: string }[] }[];
}

const VERCEL = JSON.parse(readFileSync(path.join(ROOT, "vercel.json"), "utf8")) as VercelConfig;

function header(key: string): string | undefined {
  const all = VERCEL.headers.find((rule) => rule.source === "/(.*)");
  return all?.headers.find((entry) => entry.key.toLowerCase() === key.toLowerCase())?.value;
}

function directives(csp: string): Map<string, string[]> {
  return new Map(
    csp
      .split(";")
      .map((part) => part.trim().split(/\s+/))
      .filter((tokens) => tokens[0] !== "")
      .map(([name, ...values]) => [name, values]),
  );
}

const STOREFRONT_FILE = "src/components/site/storefront.ts";

describe("the app source sends nothing", () => {
  it("uses no network API at all", () => {
    const calls = SOURCES.flatMap(({ file, text }) =>
      [...text.matchAll(/\b(fetch|XMLHttpRequest|sendBeacon|WebSocket|EventSource|RTCPeerConnection|importScripts)\b\s*\(?/g)].map((match) => `${file}: ${match[1]}`),
    );
    expect(calls).toEqual([]);
  });

  it("loads the Try Demo workbook as an inlined script chunk, never as a request", () => {
    const demo = SOURCES.find(({ file }) => file === "src/components/demo-workbook.ts")?.text ?? "";
    expect(demo).toContain('import("../../demo/saas-operating-model.xlsx")');
    expect(demo).toContain("atob(");
    const config = readFileSync(path.join(ROOT, "next.config.ts"), "utf8");
    expect(config).toMatch(/test: \/\\\.xlsx\$\/i, type: "asset", parser: \{ dataUrlCondition: \(\) => true \}/);
  });

  it("links pages with plain anchors, never next/link", () => {
    const links = SOURCES.filter(({ text }) => /from\s+["']next\/link["']/.test(text)).map(({ file }) => file);
    expect(links).toEqual([]);
  });

  it("names no absolute http(s) or protocol-relative URL in a string, except in the storefront settings", () => {
    const urls = SOURCES.flatMap(({ file, text }) => [...text.matchAll(/["'`](?:https?:)?\/\/[^\s"'`)]+/g)].map((match) => ({ file, url: match[0] })));
    expect(urls.filter(({ file }) => file !== STOREFRONT_FILE).map(({ file, url }) => `${file}: ${url}`)).toEqual([]);
    // Each is a page a person goes to, over https only.
    for (const { url } of urls.filter(({ file }) => file === STOREFRONT_FILE)) expect(url).toMatch(/^["'`]https:\/\//);
  });

  it("installs no analytics, telemetry, or sign-in package", () => {
    const pkg = JSON.parse(readFileSync(path.join(ROOT, "package.json"), "utf8")) as { dependencies?: Record<string, string>; devDependencies?: Record<string, string> };
    const names = Object.keys({ ...pkg.dependencies, ...pkg.devDependencies });
    expect(names.filter((name) => /analytics|telemetry|sentry|posthog|segment|mixpanel|amplitude|gtag|datadog|plausible|hotjar|auth|clerk|firebase|supabase/i.test(name))).toEqual([]);
  });
});

describe("vercel.json headers (every route)", () => {
  it("applies one header set to every route", () => {
    expect(VERCEL.headers.map((rule) => rule.source)).toEqual(["/(.*)"]);
  });

  it("sends the Phase 1A Content-Security-Policy: no connections at all", () => {
    const csp = header("Content-Security-Policy");
    expect(csp).toBe(
      "default-src 'self'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; img-src 'self' data: blob:; font-src 'self' data:; worker-src 'self'; object-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'; connect-src 'none'",
    );
    const parsed = directives(csp ?? "");
    expect(parsed.get("connect-src")).toEqual(["'none'"]);
    expect(parsed.get("form-action")).toEqual(["'none'"]);
    expect(parsed.get("default-src")).toEqual(["'self'"]);
    // No directive names another host: nothing can be sent to, or loaded from, anywhere else.
    for (const [name, values] of parsed) {
      for (const value of values) expect(`${name} ${value}`).toMatch(/ (?:'self'|'none'|'unsafe-inline'|data:|blob:)$/);
    }
  });

  it("sends the other hardening headers", () => {
    expect(header("X-Content-Type-Options")).toBe("nosniff");
    expect(header("Referrer-Policy")).toBe("no-referrer");
    expect(header("Cross-Origin-Opener-Policy")).toBe("same-origin");
    const permissions = header("Permissions-Policy") ?? "";
    for (const feature of ["camera", "microphone", "geolocation", "payment", "usb"]) expect(permissions).toContain(`${feature}=()`);
    expect(permissions).not.toMatch(/=\((?!\))/);
  });
});

describe("UI copy (P0-5)", () => {
  it("claims nothing about network silence", () => {
    const ui = SOURCES.filter(({ file }) => file.startsWith("src/components/") || file.startsWith("src/app/"));
    const claims = ui.flatMap(({ file, text }) => [...text.matchAll(/no network|zero network|network requests?|0 requests/gi)].map((match) => `${file}: ${match[0]}`));
    expect(claims).toEqual([]);
  });
});
