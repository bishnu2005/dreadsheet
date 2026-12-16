import type { Metadata } from "next";
import { ContactEmail, Fill, LegalSheet, SitePage } from "@/components/site/SiteChrome";
import { STOREFRONT } from "@/components/site/storefront";

export const metadata: Metadata = {
  title: "Privacy · DreadSheet",
  description: "Your workbooks never leave your browser. No analytics, no cookies, no accounts.",
};

// Needs a lawyer's review before launch (see storefront.ts). Claims about the app are backed by
// vercel.json and tests/unit/privacy-claims.test.ts.
export default function Privacy() {
  return (
    <SitePage title="Privacy policy" intro={<p>Your workbooks never leave your browser. No analytics, no cookies, no accounts.</p>}>
      <LegalSheet updated={STOREFRONT.legalUpdated}>
        <h2>1. Your workbooks</h2>
        <p>
          DreadSheet opens, checks, fixes, and saves your workbooks inside your browser, in a background worker on your own computer. The contents of a
          workbook are never sent to us or to anyone else.
        </p>
        <p>
          The site enforces this with its Content-Security-Policy, which sets <code>connect-src &apos;none&apos;</code>: the page is not allowed to open
          any network connection, so it could not send a workbook even by mistake. <a href="/verify">Verify it yourself</a> shows how to check this in
          your own browser.
        </p>

        <h2>2. What we do not collect</h2>
        <ul>
          <li>No analytics, tracking, or advertising scripts.</li>
          <li>
            No cookies, and nothing stored on your device unless you ask for it: if you tick &quot;Remember this key&quot; when you unlock Pro, your licence
            key is kept in that browser until you press &quot;Remove key&quot;.
          </li>
          <li>No accounts and no sign-in.</li>
        </ul>

        <h2>3. Hosting</h2>
        <p>
          Like any website, the site is served by a hosting provider, which receives the technical details of each page request (such as your IP
          address, browser type, and the address of the page) and may keep them for a short time in its logs to run and protect the service. We do not
          use these logs to identify or profile you.
        </p>

        <h2>4. Purchases</h2>
        <p>
          Purchases of Pro are handled by Paddle.com, our Merchant of Record, under Paddle&apos;s own privacy notice. Paddle collects your payment
          details; we never see them. Paddle shares with us what we need to fulfil the order and support you: your name, email address, country, the
          product, and the order number. We use it to issue your licence key, answer your questions, and keep the records the law requires.
        </p>
        <p>
          A licence key holds your name, a licence number, the plan, and its dates. DreadSheet reads it on your computer, sends it nowhere, and prints the
          name and number on the PDF reports you make.
        </p>

        <h2>5. Email</h2>
        <p>If you write to us, we keep your messages and address to answer you and to handle refunds or support. We do not send marketing email.</p>

        <h2>6. Sharing</h2>
        <p>We do not sell or rent personal data. We share it only with Paddle for orders, and with authorities where the law requires it.</p>

        <h2>7. Your rights</h2>
        <p>
          You can ask to see, correct, or delete the personal data we hold about you (order and email records) by writing to <ContactEmail />. Records
          that tax law requires us to keep are kept for the period it sets.
        </p>

        <h2>8. Who is responsible</h2>
        <p>
          The controller of the personal data described here is <Fill value={STOREFRONT.sellerName} label="seller legal name" />, reachable at{" "}
          <ContactEmail />. We will update this page if anything here changes; the date at the top shows the latest version.
        </p>
      </LegalSheet>
    </SitePage>
  );
}
