/**
 * Storefront settings for the Pricing, Terms, Privacy, and Refund pages
 * (Phase 1A, ROADMAP Phase 1 item 1). Every `undefined` below is a decision
 * or detail the owner fills in before the pages go live; until then the
 * pages show it as a marked placeholder and the checkout buttons read
 * "Checkout opens soon".
 *
 * Checkout is a Paddle hosted checkout link: a plain link that leaves this
 * site, so no Paddle script ever loads on a DreadSheet page and the
 * Content-Security-Policy keeps `connect-src 'none'`. This file is the only
 * source file allowed to name an absolute `https://` address: these links,
 * the site's own address, and its source code
 * (tests/unit/privacy-claims.test.ts).
 *
 * The legal texts that read these values need a review by a lawyer before
 * launch.
 */

export interface Storefront {
  /** Legal name of the person or company selling Pro (shown in Terms and Privacy). */
  readonly sellerName: string | undefined;
  /** Address for support, refunds, privacy requests, and the Team waitlist. */
  readonly contactEmail: string | undefined;
  /** The law the Terms are governed by, as a phrase: "the laws of …". */
  readonly governingLaw: string | undefined;
  /** Days after purchase within which any order is refunded in full on request. */
  readonly refundDays: number;
  /** How many founding lifetime licences are sold at the founding price. */
  readonly foundingLimit: number;
  /** Shown as "Last updated" on the legal pages. */
  readonly legalUpdated: string;
  /** Where the site is published, without a slash at the end: share images and the Verify page name it. */
  readonly siteUrl: string;
  /** The public source code. */
  readonly sourceUrl: string;
  /**
   * Paddle hosted checkout links, one per product: in Paddle, make a hosted
   * checkout, copy its link, and add the product's price, as in
   * `https://pay.paddle.io/hsc_…?price_id=pri_…`. Anything that is not a
   * Paddle address keeps its button off (Checkout.tsx).
   */
  readonly checkout: {
    readonly proYearly: string | undefined;
    readonly proLifetime: string | undefined;
    readonly foundingLifetime: string | undefined;
  };
}

export const STOREFRONT: Storefront = {
  sellerName: undefined,
  contactEmail: undefined,
  governingLaw: undefined,
  // Proposed default; the owner decides the refund window.
  refundDays: 30,
  foundingLimit: 50,
  legalUpdated: "16 December 2026",
  siteUrl: "https://dreadsheet.vercel.app",
  sourceUrl: "https://github.com/bishnu2005/dreadsheet",
  checkout: {
    proYearly: undefined,
    proLifetime: undefined,
    foundingLifetime: undefined,
  },
};

export const PRICES = {
  proYearly: 49,
  proLifetime: 129,
  foundingLifetime: 79,
} as const;

/** The pages of the site, linked with plain `<a href>`: a Next `<Link>` would fetch the page's data, which `connect-src 'none'` blocks. */
export const SITE_LINKS: readonly { readonly href: string; readonly label: string }[] = [
  { href: "/pricing", label: "Pricing" },
  { href: "/verify", label: "Verify it yourself" },
  { href: "/terms", label: "Terms" },
  { href: "/privacy", label: "Privacy" },
  { href: "/refund", label: "Refunds" },
];
