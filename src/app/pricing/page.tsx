import { Check } from "lucide-react";
import type { Metadata } from "next";
import type { ReactNode } from "react";
import { ContactEmail, Fill, SitePage } from "@/components/site/SiteChrome";
import { PRICES, STOREFRONT } from "@/components/site/storefront";

export const metadata: Metadata = {
  title: "Pricing · DreadSheet",
  description: "DreadSheet is free and open source. Pro adds the PDF Audit Sign-Off Report and batch runs, from $49 a year or $129 once.",
};

/** A Paddle hosted checkout link, or a disabled button until the link is set in storefront.ts. */
function Checkout({ href, children }: { readonly href: string | undefined; readonly children: ReactNode }) {
  const style = "nb-btn inline-flex h-11 w-full items-center justify-center px-4 text-sm";
  if (href === undefined) {
    return (
      <button type="button" disabled className={`${style} bg-paper`}>
        Checkout opens soon
      </button>
    );
  }
  return (
    <a href={href} className={`${style} bg-lime`}>
      {children}
    </a>
  );
}

function Plan({ name, price, per, blurb, items, children }: { readonly name: string; readonly price: string; readonly per: string; readonly blurb: ReactNode; readonly items: readonly string[]; readonly children: ReactNode }) {
  return (
    <section aria-label={name} className="nb flex flex-col bg-paper p-6">
      <h2 className="ds-display text-2xl leading-none">{name}</h2>
      <p className="mt-4 flex items-baseline gap-2">
        <span className="ds-display text-5xl leading-none">{price}</span>
        <span className="text-sm text-pencil">{per}</span>
      </p>
      <div className="mt-3 text-sm leading-snug">{blurb}</div>
      <ul className="mt-5 flex-1 space-y-2 text-sm leading-snug">
        {items.map((item) => (
          <li key={item} className="flex gap-2">
            <Check size={16} className="mt-0.5 shrink-0" aria-hidden />
            <span>{item}</span>
          </li>
        ))}
      </ul>
      <div className="mt-6 flex flex-col gap-3">{children}</div>
    </section>
  );
}

export default function Pricing() {
  const email = STOREFRONT.contactEmail;
  return (
    <SitePage
      title="Pricing"
      intro={
        <p>
          Every check DreadSheet runs today is free and open source (GPL-3.0), with no account. Pro is for people who sign off on models: a PDF report of
          the audit, and batch runs.
        </p>
      }
    >
      <div className="grid gap-6 md:grid-cols-2 xl:grid-cols-4">
        <Plan
          name="Free"
          price="$0"
          per="for everyone"
          blurb="Everything DreadSheet does today."
          items={[
            "Open .xlsx files up to 500,000 cells and 50 MB",
            "Structural scan and Excel parity labels",
            "Plain-language rules and seeded stress tests",
            "One fix for every copy of a formula, verified before download",
            "Runs in your browser; files are never uploaded",
          ]}
        >
          <a href="/" className="nb-btn inline-flex h-11 w-full items-center justify-center bg-paper px-4 text-sm hover:bg-lime">
            Open DreadSheet
          </a>
        </Plan>

        <Plan
          name="Pro"
          price={`$${PRICES.proYearly}`}
          per={`a year, or $${PRICES.proLifetime} once for lifetime`}
          blurb={
            <p>
              In development. The PDF report ships by <Fill value={STOREFRONT.pdfReportShipDate} label="PDF report ship date" />; batch mode follows.
            </p>
          }
          items={[
            "Everything in Free",
            "PDF Audit Sign-Off Report: file SHA-256, rules, seeds, findings, before and after formulas, verification receipts, and a sign-off block",
            "Batch mode: up to 20 files, a summary table, and CSV export",
            "An offline licence key: no account, checked on your computer",
            "Email support",
          ]}
        >
          <Checkout href={STOREFRONT.checkout.proYearly}>Buy Pro, ${PRICES.proYearly} a year</Checkout>
          <Checkout href={STOREFRONT.checkout.proLifetime}>Buy Pro lifetime, ${PRICES.proLifetime}</Checkout>
        </Plan>

        <Plan
          name="Founding"
          price={`$${PRICES.foundingLifetime}`}
          per="once, lifetime"
          blurb={
            <p>
              Pro for life at the founding price, for the first {STOREFRONT.foundingLimit} buyers. If the PDF report has not shipped by{" "}
              <Fill value={STOREFRONT.pdfReportShipDate} label="PDF report ship date" />, you get a full refund whenever you ask.
            </p>
          }
          items={["Everything in Pro, for as long as Pro is sold", `Limited to ${STOREFRONT.foundingLimit} licences`, `Full refund within ${STOREFRONT.refundDays} days, no questions asked`]}
        >
          <Checkout href={STOREFRONT.checkout.foundingLifetime}>Buy founding lifetime, ${PRICES.foundingLifetime}</Checkout>
        </Plan>

        <Plan name="Team" price="Waitlist" per="" blurb="Shared licences, one invoice, and sign-off reports across a team." items={["Everything in Pro for each member", "One invoice for the team", "Priority email support"]}>
          {email === undefined ? (
            <button type="button" disabled className="nb-btn inline-flex h-11 w-full items-center justify-center bg-paper px-4 text-sm">
              Waitlist opens soon
            </button>
          ) : (
            <a href={`mailto:${email}?subject=${encodeURIComponent("DreadSheet Team waitlist")}`} className="nb-btn inline-flex h-11 w-full items-center justify-center bg-paper px-4 text-sm hover:bg-lime">
              Join the waitlist by email
            </a>
          )}
        </Plan>
      </div>

      <dl className="nb mt-10 grid max-w-[46rem] gap-5 bg-paper px-6 py-8 text-[15px] leading-snug sm:px-10">
        <div>
          <dt className="font-bold">Who takes the payment?</dt>
          <dd className="mt-1">
            Paddle.com, our reseller and Merchant of Record. Paddle takes the payment, adds any sales tax or VAT, and sends your receipt. DreadSheet
            never sees your card details, and no Paddle script runs on DreadSheet pages: checkout opens on Paddle&apos;s own page.
          </dd>
        </div>
        <div>
          <dt className="font-bold">What currency are the prices in?</dt>
          <dd className="mt-1">US dollars. Tax is added at checkout where the law requires it.</dd>
        </div>
        <div>
          <dt className="font-bold">Can I get my money back?</dt>
          <dd className="mt-1">
            Yes. Any order is refunded in full within {STOREFRONT.refundDays} days, no questions asked. See the <a href="/refund" className="underline underline-offset-2">refund policy</a>.
          </dd>
        </div>
        <div>
          <dt className="font-bold">Does Pro read my workbooks on a server?</dt>
          <dd className="mt-1">
            No. Pro runs in your browser like everything else, and its licence key is checked on your computer. See the{" "}
            <a href="/privacy" className="underline underline-offset-2">privacy policy</a>.
          </dd>
        </div>
        <div>
          <dt className="font-bold">Questions?</dt>
          <dd className="mt-1">
            Write to <ContactEmail />.
          </dd>
        </div>
      </dl>
    </SitePage>
  );
}
