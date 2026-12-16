/**
 * A checkout button that is a plain link to Paddle's own page. Nothing of
 * Paddle's loads on a DreadSheet page, so `connect-src 'none'` stays. Until
 * the link is set in storefront.ts, or while it is not a Paddle address, the
 * button is off and says so.
 */
import type { ReactNode } from "react";

/** `https://pay.paddle.io/hsc_…`, a subdomain of your own on paddle.io, or a paddle.com page. */
export function isPaddleLink(href: string): boolean {
  let url: URL;
  try {
    url = new URL(href);
  } catch {
    return false;
  }
  return url.protocol === "https:" && url.username === "" && url.password === "" && /(?:^|\.)paddle\.(?:io|com)$/.test(url.hostname);
}

export function Checkout({ href, children }: { readonly href: string | undefined; readonly children: ReactNode }) {
  const style = "nb-btn inline-flex h-11 w-full items-center justify-center px-2 text-center text-xs";
  if (href === undefined || !isPaddleLink(href)) {
    return (
      <button type="button" disabled className={`${style} bg-paper`}>
        Checkout opens soon
      </button>
    );
  }
  return (
    <a href={href} rel="noopener" className={`${style} bg-lime`}>
      {children}
    </a>
  );
}
