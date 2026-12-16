/**
 * The start page (src/components/landing/Landing.tsx) rendered to static
 * HTML, after the Phase 1A redesign (P1-5, P2-1 to P2-6): the wordmark alone
 * on top, one continuous grid with no dividers, a two-line headline, a dashed
 * drop zone with Browse files and one Try Demo button, one privacy line, and
 * five feature sections that alternate text and demo sides.
 * Layout at 375, 768, 1280, and 1920 px is checked in a real browser.
 */
import { readdirSync, readFileSync } from "node:fs";
import path from "node:path";
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import Landing, { FEATURES } from "../../src/components/landing/Landing";

function render(embedded: boolean, error?: string): string {
  return renderToStaticMarkup(createElement(Landing, { error, embedded, onUpload: () => undefined, onDemo: () => undefined, onBatch: () => undefined }));
}

/** Each feature section's opening tag and the order of its text and demo parts. */
function sections(html: string): { number: string; layout: string; parts: string[]; textOrder: string; demoOrder: string }[] {
  const found = [...html.matchAll(/<section[^>]*data-feature-section="(\d+)"[^>]*data-layout="([a-z-]+)"[^>]*>([\s\S]*?)<\/section>/g)];
  return found.map((match) => {
    const body = match[3];
    const parts = [...body.matchAll(/data-part="(text|demo)"/g)].map((part) => part[1]);
    const order = (part: string) => new RegExp(`class="([^"]*)"\\s+data-part="${part}"`).exec(body)?.[1] ?? "";
    return { number: match[1], layout: match[2], parts, textOrder: order("text"), demoOrder: order("demo") };
  });
}

function count(html: string, pattern: RegExp): number {
  return (html.match(new RegExp(pattern.source, `${pattern.flags.replace("g", "")}g`)) ?? []).length;
}

describe("start page", () => {
  it("has five feature sections, alternating text-left and demo-left, readable without script", () => {
    const html = render(false);
    const found = sections(html);
    expect(found.map((section) => section.number)).toEqual(["01", "02", "03", "04", "05"]);
    expect(found.map((section) => section.layout)).toEqual(["text-left", "demo-left", "text-left", "demo-left", "text-left"]);
    for (const section of found) {
      expect(section.parts).toEqual(["text", "demo"]);
      // On wide screens the order classes put the demo first in even sections.
      const textFirst = section.layout === "text-left";
      expect(section.textOrder).toContain(textFirst ? "md:order-1" : "md:order-2");
      expect(section.demoOrder).toContain(textFirst ? "md:order-2" : "md:order-1");
    }
    expect(FEATURES).toHaveLength(5);
    expect(new Set(FEATURES.map((feature) => feature.id)).size).toBe(5);
    // P2-6: the server HTML shows every section; only the scroll hook hides one below the fold.
    expect(count(html, /data-reveal="shown"/)).toBe(5);
    expect(html).not.toContain('data-reveal="waiting"');
  });

  it("holds the headline and every section in one main landmark, as a page and inside a new tab", () => {
    for (const embedded of [false, true]) {
      const html = render(embedded);
      expect(count(html, /<main\b/)).toBe(1);
      const main = /<main\b[^>]*>([\s\S]*)<\/main>/.exec(html)?.[1] ?? "";
      expect(count(main, /<h1\b/)).toBe(1);
      expect(sections(main)).toHaveLength(5);
      expect(main).not.toMatch(/<header\b|<footer\b/);
    }
  });

  it("skips off-screen work: sections are laid out as they near the screen and loops run only on screen", () => {
    const html = render(false);
    // The five feature sections and the "How it works" tile, none running until the scroll hook reports it on screen.
    expect(count(html, /data-loops=/)).toBe(6);
    expect(html).not.toContain("data-inview");
    const css = readFileSync(path.resolve(__dirname, "../../src/app/globals.css"), "utf8");
    expect(css).toMatch(/\[data-reveal\] \{\s*content-visibility: auto;\s*contain-intrinsic-size: auto \d+px;/);
    expect(css).toMatch(/\[data-loops\]:not\(\[data-inview="true"\]\) \* \{\s*animation-play-state: paused;/);
    // A printed page still shows every section.
    expect(css).toMatch(/@media print \{\s*\[data-reveal\] \{\s*content-visibility: visible;/);
    expect(css).toMatch(/@media screen and \(max-width: 47\.99rem\) \{\s*\[data-loops\]:not\(\[data-reveal\]\) \{\s*content-visibility: auto;/);
  });

  it("keeps the workbook editor out of the start page's script: it loads on demand", () => {
    const dir = path.resolve(__dirname, "../../src");
    const files = readdirSync(dir, { recursive: true, encoding: "utf8" }).filter((file) => /\.tsx?$/.test(file));
    const importers = files.filter((file) => /(?:from|import)\s*\(?\s*["'][^"']*\/WorkbookWorkspace["']/.test(readFileSync(path.join(dir, file), "utf8")));
    expect(importers.map((file) => path.basename(file))).toEqual(["workspace-chunk.ts"]);
    const chunk = readFileSync(path.join(dir, "components/workspace-chunk.ts"), "utf8");
    // One dynamic import, and no static one.
    expect(chunk).toContain('await import("./WorkbookWorkspace")');
    expect(chunk).not.toMatch(/^import\b/m);
  });

  it("puts the wordmark alone in the top bar, and no top bar inside a new tab (P2-1)", () => {
    const header = /<header[^>]*>([\s\S]*?)<\/header>/.exec(render(false))?.[1] ?? "";
    expect(header).toContain("DreadSheet");
    expect(header).not.toMatch(/<nav|<a |<button/);
    expect(render(true)).not.toContain("<header");
  });

  it("draws one continuous grid with no dividers and no jump pills (P2-2, P2-5)", () => {
    const html = render(false);
    expect(html).toMatch(/^<div[^>]*class="ds-grid-paper /);
    expect(count(html, /ds-grid-paper/)).toBe(1);
    // No section, top bar, or footer draws a fill or a border across the grid (the illustrations keep their own frames).
    expect(html).not.toMatch(/<(?:section|header|footer)\b[^>]*class="[^"]*(?:border-|bg-)/);
    expect(html).not.toContain("Jump to a feature");
  });

  it("fits the headline in two lines", () => {
    const h1 = /<h1[^>]*>([\s\S]*?)<\/h1>/.exec(render(false))?.[1] ?? "";
    expect(count(h1, /<span class="block">/)).toBe(2);
    expect(h1.replace(/<[^>]+>/g, "")).toBe("Find where your spreadsheet breaks.Fix every copy of the formula.");
  });

  it("offers a dashed drop zone, Browse files, and one Try Demo button, and no sample menu (P1-5, P2-3)", () => {
    const html = render(false);
    expect(html).toMatch(/data-testid="drop-zone" class="[^"]*border-dashed/);
    expect(html).toContain("Drop .xlsx files here");
    expect(count(html, />\s*Browse files/)).toBe(1);
    expect(count(html, /data-testid="try-demo"/)).toBe(1);
    expect(count(html, /Try Demo/)).toBe(2); // the button and the line that says what it opens
    expect(html).not.toMatch(/Try it on|Load sample|sample \.xlsx/i);
  });

  it("states privacy in one line, with the real upload limits", () => {
    const html = render(false);
    // Phase 0 P0-5: a claim the page can back (CSP and tests/unit/privacy-claims.test.ts), never "no network".
    expect(count(html, /Your files never leave this browser/)).toBe(1);
    expect(html).toContain("no uploads, no accounts, no analytics");
    expect(html).toContain("Check it yourself: open DevTools → Network");
    expect(html).not.toContain('aria-label="Privacy"');
    expect(html).not.toMatch(/no network|zero network|network requests|0 requests/i);
    expect(html).toContain("Up to 500,000 cells and 50 MB per file");
    expect(html).not.toMatch(/100,000 cells|15 MB/);
  });

  it("links the storefront pages from the footer, but not inside a new tab (open workbooks would close)", () => {
    const html = render(false);
    for (const href of ["/pricing", "/terms", "/privacy", "/refund"]) expect(html).toContain(`href="${href}"`);
    expect(render(true)).not.toContain('href="/pricing"');
  });

  it("shows a load error as an alert", () => {
    const html = render(false, "This file is empty (0 bytes), so there is no workbook to open.");
    expect(html).toMatch(/role="alert"[^>]*>[\s\S]*This file is empty \(0 bytes\)/);
  });
});
