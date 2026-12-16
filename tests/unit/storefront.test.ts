/**
 * The storefront pages (Phase 1A, ROADMAP Phase 1 item 1): Pricing, Terms,
 * Privacy, and Refund, rendered to static HTML with the settings in
 * src/components/site/storefront.ts.
 */
import { existsSync } from "node:fs";
import { createElement, type FunctionComponent } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import Pricing from "../../src/app/pricing/page";
import Privacy from "../../src/app/privacy/page";
import Refund from "../../src/app/refund/page";
import Terms from "../../src/app/terms/page";
import Verify from "../../src/app/verify/page";
import { Checkout, isPaddleLink } from "../../src/components/site/Checkout";
import { PRICES, STOREFRONT } from "../../src/components/site/storefront";

const page = (component: FunctionComponent) => renderToStaticMarkup(createElement(component));
const text = (html: string) => html.replace(/<[^>]+>/g, " ").replace(/&#x27;|&apos;/g, "'").replace(/&quot;/g, '"').replace(/\s+/g, " ");

describe("storefront", () => {
  it("prices Free, Pro ($49 a year or $129 lifetime), $79 founding lifetime for the first 50, and a Team waitlist", () => {
    expect(PRICES).toEqual({ proYearly: 49, proLifetime: 129, foundingLifetime: 79 });
    expect(STOREFRONT.foundingLimit).toBe(50);
    const html = text(page(Pricing));
    for (const plan of ["Free", "Pro", "Founding", "Team"]) expect(html).toContain(plan);
    expect(html).toContain("$0");
    expect(html).toContain("$49 a year, or $129 once for lifetime");
    expect(html).toContain("$79 once, lifetime");
    expect(html).toContain("for the first 50 buyers");
    expect(html).toContain("Waitlist");
    expect(html).toContain("Merchant of Record");
  });

  it("keeps checkout closed and marks every unset detail until the owner fills it in", () => {
    const html = page(Pricing);
    const unset = Object.values(STOREFRONT.checkout).filter((link) => link === undefined).length;
    expect((html.match(/Checkout opens soon/g) ?? []).length).toBe(unset);
    for (const link of Object.values(STOREFRONT.checkout)) {
      if (link === undefined) continue;
      // A mistyped or sandbox link would leave buyers at a dead or pretend checkout.
      expect(isPaddleLink(link) && !link.includes("sandbox")).toBe(true);
      expect(html).toContain(`href="${link.replace(/&/g, "&amp;")}"`);
    }
    if (STOREFRONT.contactEmail === undefined) expect(html).toContain("Waitlist opens soon");
  });

  it("turns a Paddle link into a plain link, and keeps the button off for anything else", () => {
    const button = (href: string | undefined) => renderToStaticMarkup(Checkout({ href, children: "Buy Pro" }));
    for (const href of ["https://pay.paddle.io/hsc_01abc?price_id=pri_01", "https://dreadsheet.paddle.io/pay/hsc_01abc", "https://buy.paddle.com/product/1"]) {
      expect(button(href)).toMatch(/^<a href="https:[^"]+" rel="noopener"[^>]*>Buy Pro<\/a>$/);
    }
    for (const href of [undefined, "", "/pricing", "http://pay.paddle.io/hsc_01abc", "https://paddle.io.example.com/hsc_1", "https://notpaddle.com/", "https://pay.paddle.io@example.com/", "javascript:alert(1)"]) {
      expect(button(href)).toContain("Checkout opens soon");
      expect(button(href)).not.toContain("<a");
    }
  });

  it("loads no script, frame, or image from anywhere on any page", () => {
    for (const component of [Pricing, Terms, Privacy, Refund, Verify]) expect(page(component)).not.toMatch(/<(?:script|iframe|img|link|form)\b/);
  });

  it("says what Pro holds, how the key arrives, and where it goes", () => {
    const html = text(page(Pricing));
    expect(html).toContain("PDF Audit Sign-Off Report");
    expect(html).toContain("Batch mode: up to 20 files");
    expect(html).toContain("email it to the address on your order");
    expect(html).toContain("checked on your computer");
    expect(html).not.toMatch(/in development|ships by/i);
  });

  it("has Terms naming Paddle as Merchant of Record, the GPL-3.0, no warranty, and a liability limit", () => {
    const html = text(page(Terms));
    expect(html).toContain("Paddle.com is the Merchant of Record for all our orders");
    expect(html).toContain("GPL-3.0");
    expect(html).toMatch(/"as is", without warranty/);
    expect(html).toContain("Limitation of liability");
    expect(html).toContain(`within ${STOREFRONT.refundDays} days`);
  });

  it("has a Privacy policy that matches the app: no uploads, no analytics, no cookies, connect-src 'none'", () => {
    const html = text(page(Privacy));
    expect(html).toContain("never sent to us or to anyone else");
    expect(html).toContain("connect-src 'none'");
    expect(html).toContain("No analytics");
    expect(html).toContain("No cookies, and nothing stored on your device unless you ask for it");
    expect(html).toContain("No accounts");
    expect(html).toContain("Paddle");
  });

  it("has a Refund policy with the refund window, the same for founding licences", () => {
    const html = text(page(Refund));
    expect(html).toContain(`refunded in full within ${STOREFRONT.refundDays} days`);
    expect(html).toContain("Founding lifetime licences");
  });

  it("explains how to check the privacy claim: Network tab, header, offline, and source", () => {
    const html = page(Verify);
    const words = text(html);
    for (const phrase of ["Network", "content-security-policy", "connect-src 'none'", "form-action 'none'", "Offline", "GPL-3.0"]) expect(words).toContain(phrase);
    expect(words).toContain(`curl -sI ${STOREFRONT.siteUrl}`);
    expect(html).toContain(`href="${STOREFRONT.sourceUrl}"`);
    // The files it names exist.
    for (const file of ["vercel.json", "tests/unit/privacy-claims.test.ts", "src/worker/session.ts"]) {
      expect(words).toContain(file);
      expect(existsSync(file)).toBe(true);
    }
  });

  it("links between pages with plain anchors to local paths only", () => {
    for (const component of [Pricing, Terms, Privacy, Refund, Verify]) {
      const hrefs = [...page(component).matchAll(/href="([^"]+)"/g)].map((match) => match[1]);
      for (const href of hrefs) expect(href).toMatch(/^(?:\/[a-z]*|mailto:.+|https:\/\/.+)$/);
      expect(hrefs).toContain("/");
      expect(hrefs).toContain("/pricing");
    }
  });
});
