import type { Metadata } from "next";
import type { ReactNode } from "react";
import { SitePage } from "@/components/site/SiteChrome";
import { STOREFRONT } from "@/components/site/storefront";

export const metadata: Metadata = {
  title: "Verify it yourself · DreadSheet",
  description: "Check in your own browser that DreadSheet never sends your workbook anywhere: the Network tab, the security header, and the app with the connection off.",
};

function Check({ number, title, children }: { readonly number: number; readonly title: string; readonly children: ReactNode }) {
  return (
    <section aria-labelledby={`check-${number}`} className="nb bg-paper px-6 py-7 sm:px-10">
      <p className="ds-condensed text-xs font-bold text-pencil">Check {number}</p>
      <h2 id={`check-${number}`} className="ds-display mt-1 text-2xl leading-none sm:text-3xl">
        {title}
      </h2>
      <div className="ds-verify mt-4 space-y-3 text-[15px] leading-snug">{children}</div>
    </section>
  );
}

function Code({ children }: { readonly children: ReactNode }) {
  return <code className="border border-ink bg-paper px-1 text-[13px] font-semibold break-words">{children}</code>;
}

/** A command on a line of its own. */
function Command({ children }: { readonly children: ReactNode }) {
  return <pre className="overflow-x-auto border-2 border-ink bg-paper px-3 py-2 text-[13px] font-semibold">{children}</pre>;
}

// Run every step here against the built site in a real browser before changing it (ROADMAP Phase 2 item 4).
export default function Verify() {
  return (
    <SitePage
      title="Verify it yourself"
      intro={<p>DreadSheet says your workbooks never leave your computer. You do not have to take that on trust: four checks, in the browser you already have.</p>}
    >
      <div className="grid max-w-[50rem] grid-cols-1 gap-6">
        <Check number={1} title="Watch the Network tab">
          <ol className="list-decimal space-y-2 pl-5">
            <li>
              Open DreadSheet, then your browser&apos;s developer tools: <Code>F12</Code>, or <Code>Cmd Option I</Code> on a Mac. Choose the <strong>Network</strong> tab.
            </li>
            <li>Open a workbook, run an audit, verify the fixes, and download the result.</li>
            <li>
              Read the list. You will see DreadSheet&apos;s own script files, each loaded from this site the first time it is needed. Entries that start with{" "}
              <Code>blob:</Code> or <Code>data:</Code> are files your browser holds in memory, such as your download.
            </li>
          </ol>
          <p>
            Every line is something your browser received. An upload would be a <Code>POST</Code> or <Code>PUT</Code> with a <strong>Payload</strong> tab; there is none.
          </p>
        </Check>

        <Check number={2} title="Read the rule your browser enforces">
          <p>
            In the Network tab, reload the page, click the first line (the page itself), and look under <strong>Response Headers</strong> for <Code>content-security-policy</Code>. It ends with:
          </p>
          <Command>connect-src &apos;none&apos;</Command>
          <p>
            With that rule, your browser refuses the ways a page&apos;s code sends data in the background, to any address, ours included. <Code>form-action &apos;none&apos;</Code> does the same for forms. The page may still load its own scripts,
            fonts, and images from this site, which is what check 1 shows.
          </p>
          <p>You can read the header without a browser too (on Windows, type curl.exe):</p>
          <Command>curl -sI {STOREFRONT.siteUrl}</Command>
        </Check>

        <Check number={3} title="Turn the connection off">
          <ol className="list-decimal space-y-2 pl-5">
            <li>Open a workbook in DreadSheet and wait until the grid shows.</li>
            <li>
              Disconnect: turn off Wi-Fi, or choose <strong>Offline</strong> in the Network tab, where it says &quot;No throttling&quot;.
            </li>
            <li>Run the audit, verify the fixes, and download the fixed workbook. It all works, because it all happens on your computer.</li>
          </ol>
          <p>Parts you have not used yet still have to load once from this site. To try the PDF report with the connection off, make one report first.</p>
        </Check>

        <Check number={4} title="Read the code">
          <p>
            DreadSheet is free software under the GPL-3.0, and <a href={STOREFRONT.sourceUrl}>its source code is public</a>. Three files to start with:
          </p>
          <ul className="list-disc space-y-1 pl-5">
            <li>
              <Code>vercel.json</Code> sets the header from check 2.
            </li>
            <li>
              <Code>tests/unit/privacy-claims.test.ts</Code> fails if the app&apos;s code names any of the browser&apos;s ways to send data, or if the header changes.
            </li>
            <li>
              <Code>src/worker/session.ts</Code> is where your workbook is opened, tested, and fixed: in a background worker of your own browser.
            </li>
          </ul>
        </Check>

        <section aria-labelledby="what-leaves" className="max-w-[46rem] text-[15px] leading-snug">
          <h2 id="what-leaves" className="ds-display text-xl">
            What our host does see
          </h2>
          <p className="mt-2">
            Your browser asks our host for the pages and scripts of this site, as it does for any website, so the host sees your IP address and which page you opened. It never sees a workbook, a file name, or a licence
            key. The <a href="/privacy" className="underline underline-offset-2">privacy policy</a> has the details.
          </p>
        </section>
      </div>
    </SitePage>
  );
}
