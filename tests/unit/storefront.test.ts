/**
 * The storefront pages (Phase 1A, ROADMAP Phase 1 item 1): Pricing, Terms,
 * Privacy, and Refund, rendered to static HTML with the settings in
 * src/components/site/storefront.ts.
 */
import { createElement, type FunctionComponent } from "react";
import { renderToStaticMarkup } from "react-dom/server";
import { describe, expect, it } from "vitest";
import Pricing from "../../src/app/pricing/page";
import Privacy from "../../src/app/privacy/page";
import Refund from "../../src/app/refund/page";
import Terms from "../../src/app/terms/page";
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
    for (const link of Object.values(STOREFRONT.checkout)) if (link !== undefined) expect(html).toContain(`href="${link}"`);
    if (STOREFRONT.pdfReportShipDate === undefined) expect(html).toContain("[PDF report ship date]");
    if (STOREFRONT.contactEmail === undefined) expect(html).toContain("Waitlist opens soon");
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
    expect(html).toContain("No cookies");
    expect(html).toContain("No accounts");
    expect(html).toContain("Paddle");
  });

  it("has a Refund policy with the refund window and the founding promise", () => {
    const html = text(page(Refund));
    expect(html).toContain(`refunded in full within ${STOREFRONT.refundDays} days`);
    expect(html).toContain("The founding promise");
    expect(html).toContain("even after the");
  });

  it("links between pages with plain anchors to local paths only", () => {
    for (const component of [Pricing, Terms, Privacy, Refund]) {
      const hrefs = [...page(component).matchAll(/href="([^"]+)"/g)].map((match) => match[1]);
      for (const href of hrefs) expect(href).toMatch(/^(?:\/[a-z]*|mailto:.+|https:\/\/.+)$/);
      expect(hrefs).toContain("/");
      expect(hrefs).toContain("/pricing");
    }
  });
});
