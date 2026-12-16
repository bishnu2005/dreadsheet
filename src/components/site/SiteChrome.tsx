/**
 * The top bar and footer shared by the start page and the storefront pages.
 * The top bar is the wordmark alone (P2-1). Both sit on the page's continuous
 * grid paper: no fill, no dividers. Links are plain `<a href>` (see SITE_LINKS).
 */
import { ShieldCheck } from "lucide-react";
import type { ReactNode } from "react";
import { SITE_LINKS, STOREFRONT } from "./storefront";

export function SiteHeader({ home }: { readonly home: boolean }) {
  const wordmark = <span className="ds-display text-2xl tracking-[0.04em]">DreadSheet</span>;
  return (
    <header className="mx-auto flex h-16 max-w-6xl items-center px-6">
      {home ? (
        wordmark
      ) : (
        <a href="/" className="nb-focus" aria-label="DreadSheet home">
          {wordmark}
        </a>
      )}
    </header>
  );
}

export function SiteFooter() {
  return (
    <footer className="mx-auto flex max-w-6xl flex-col gap-4 px-6 py-10 text-xs text-pencil md:flex-row md:items-center md:justify-between">
      <span className="inline-flex items-center gap-1.5 font-bold text-ink uppercase">
        <ShieldCheck size={14} aria-hidden /> Your workbooks are read in this browser and never uploaded.
      </span>
      <nav aria-label="Site" className="flex flex-wrap gap-x-4 gap-y-1 font-semibold">
        {SITE_LINKS.map((link) => (
          <a key={link.href} href={link.href} className="nb-focus text-ink underline decoration-1 underline-offset-2 hover:bg-lime">
            {link.label}
          </a>
        ))}
      </nav>
      <span>Built from ExcelJS, HyperFormula, and fast-check. Free software under GPL-3.0.</span>
    </footer>
  );
}

/** A detail the owner has not filled in yet (storefront.ts), marked so it cannot be missed in review. */
export function Placeholder({ children }: { readonly children: ReactNode }) {
  return (
    <span data-placeholder className="border border-dashed border-ink px-1 font-semibold">
      [{children}]
    </span>
  );
}

/** A storefront value, or its placeholder while it is unset. */
export function Fill({ value, label }: { readonly value: string | undefined; readonly label: string }) {
  return value === undefined ? <Placeholder>{label}</Placeholder> : <>{value}</>;
}

/** The contact address as a mail link, or its placeholder while it is unset. */
export function ContactEmail() {
  const email = STOREFRONT.contactEmail;
  return email === undefined ? <Placeholder>contact email</Placeholder> : <a href={`mailto:${email}`}>{email}</a>;
}

/** A storefront page: wordmark, one paper sheet of content on the grid, footer. */
export function SitePage({ title, intro, children }: { readonly title: string; readonly intro?: ReactNode; readonly children: ReactNode }) {
  return (
    <div className="ds-grid-paper min-h-screen">
      <SiteHeader home={false} />
      <main className="mx-auto max-w-6xl px-6 pt-4 pb-10">
        <h1 className="ds-display text-[2.4rem] leading-[0.95] lg:text-[3.2rem]">{title}</h1>
        {intro === undefined ? null : <div className="mt-3 max-w-[44rem] text-lg leading-snug">{intro}</div>}
        <div className="mt-8">{children}</div>
      </main>
      <SiteFooter />
    </div>
  );
}

/** The body of a legal page: numbered sections on one paper sheet. */
export function LegalSheet({ updated, children }: { readonly updated: string; readonly children: ReactNode }) {
  return (
    <article className="nb ds-legal max-w-[46rem] bg-paper px-6 py-8 text-[15px] leading-relaxed sm:px-10">
      <p className="ds-condensed text-xs font-bold text-pencil">Last updated {updated}</p>
      {children}
    </article>
  );
}
