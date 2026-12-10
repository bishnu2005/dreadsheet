/**
 * The start page (src/components/landing/Landing.tsx) rendered to static
 * HTML: five feature sections that alternate text and demo sides, one
 * privacy badge, the real upload limits, and no header inside a new tab.
 * Layout at 1024, 1280, and 1440 px is checked in a real browser (E2E).
 */
import { createElement } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import Landing, { FEATURES } from "../../src/components/landing/Landing";

function render(embedded: boolean, error?: string): string {
  return renderToStaticMarkup(
    createElement(Landing, {
      fixtures: ["saas-runway.xlsx", "loan-irr.xlsx"],
      defaultSample: "saas-runway.xlsx",
      error,
      dragging: false,
      embedded,
      onUpload: () => undefined,
      onSample: () => undefined,
    }),
  );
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

describe("start page", () => {
  it("has five feature sections, alternating text-left and demo-left", () => {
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
  });

  it("shows the privacy badge once and the real upload limits", () => {
    const html = render(false);
    expect((html.match(/Local only · No network/g) ?? []).length).toBe(1);
    expect(html).toContain("Up to 500,000 cells · 50 MB per file");
    expect(html).not.toMatch(/100,000 cells|15 MB/);
  });

  it("drops the sticky header inside a new tab, and shows a load error as an alert", () => {
    expect(render(false)).toContain('aria-label="Features"');
    expect(render(true)).not.toContain('aria-label="Features"');
    const html = render(false, "This file is empty (0 bytes), so there is no workbook to open.");
    expect(html).toMatch(/role="alert"[^>]*>[\s\S]*This file is empty \(0 bytes\)/);
  });

  it("offers every feature's sample action on the default sample", () => {
    const html = render(false);
    const tries = html.match(/Try it on saas-runway\.xlsx/g) ?? [];
    const opens = html.match(/Open your workbooks/g) ?? [];
    expect(tries.length + opens.length).toBe(5);
  });
});
