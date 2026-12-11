import type { Metadata } from "next";
import { ContactEmail, Fill, LegalSheet, SitePage } from "@/components/site/SiteChrome";
import { STOREFRONT } from "@/components/site/storefront";

export const metadata: Metadata = {
  title: "Terms · DreadSheet",
  description: "The terms for using the DreadSheet website and buying DreadSheet Pro.",
};

// Needs a lawyer's review before launch (see storefront.ts).
export default function Terms() {
  return (
    <SitePage title="Terms of service">
      <LegalSheet updated={STOREFRONT.legalUpdated}>
        <h2>1. Who we are</h2>
        <p>
          DreadSheet is made and sold by <Fill value={STOREFRONT.sellerName} label="seller legal name" /> (&quot;we&quot;). You can reach us at{" "}
          <ContactEmail />. These terms cover your use of this website and any purchase of DreadSheet Pro. By using the site or buying Pro you agree to
          them.
        </p>

        <h2>2. The software is free software</h2>
        <p>
          The DreadSheet app is free software under the GNU General Public License, version 3 (GPL-3.0). The GPL governs the code: you may run, study,
          change, and share it under that licence. Nothing in these terms limits the rights the GPL gives you.
        </p>

        <h2>3. Your workbooks stay with you</h2>
        <p>
          DreadSheet reads your workbooks in your browser. We never receive them, store them, or see them. You are responsible for your files, for
          keeping your own copies, and for checking any result before you rely on it.
        </p>

        <h2>4. What DreadSheet does and does not promise</h2>
        <p>
          DreadSheet looks for certain kinds of spreadsheet errors: formulas that can fail for some inputs, rules your model breaks, and differences from
          the values Excel saved. It tests a large but limited number of inputs. A workbook that passes is not proven correct, and a fix that passes
          verification is checked only against the rules that were tested.
        </p>
        <p>
          The software and this website are provided &quot;as is&quot;, without warranty of any kind, express or implied, including fitness for a
          particular purpose, to the extent the law allows. The GPL-3.0 disclaimer of warranty applies to the software.
        </p>

        <h2>5. Limitation of liability</h2>
        <p>
          To the extent the law allows, we are not liable for indirect or consequential loss, lost profits, lost data, or decisions made on the basis of
          a workbook, and our total liability for any claim about a purchase is limited to the amount you paid for it. Nothing in these terms limits
          liability that cannot be limited by law.
        </p>

        <h2>6. Buying Pro</h2>
        <p>
          Our order process is run by our online reseller Paddle.com. Paddle.com is the Merchant of Record for all our orders. Paddle handles payment,
          sales tax and VAT, invoices, and refunds, and Paddle&apos;s buyer terms, shown at checkout, apply to the purchase itself.
        </p>
        <ul>
          <li>Pro yearly renews each year until you cancel. Cancelling stops the next renewal; Pro keeps working until the paid year ends.</li>
          <li>Pro lifetime and founding lifetime are paid once and cover Pro for as long as DreadSheet Pro is sold, including later releases.</li>
          <li>
            Founding lifetime is limited to the first {STOREFRONT.foundingLimit} buyers and is sold before the PDF report ships. The ship date is stated at
            checkout: <Fill value={STOREFRONT.pdfReportShipDate} label="PDF report ship date" />.
          </li>
          <li>A licence key is for one person. Please do not share or publish it.</li>
          <li>Prices are in US dollars; tax is added at checkout where the law requires it.</li>
        </ul>

        <h2>7. Refunds</h2>
        <p>
          Any order is refunded in full within {STOREFRONT.refundDays} days. The <a href="/refund">refund policy</a> has the details, including the
          founding promise.
        </p>

        <h2>8. Changes</h2>
        <p>
          We may update these terms. The date at the top shows the latest version. A change never takes away a licence you already paid for.
        </p>

        <h2>9. Governing law</h2>
        <p>
          These terms are governed by <Fill value={STOREFRONT.governingLaw} label="governing law, e.g. the laws of …" />, except where the law of
          your country of residence gives you rights that cannot be waived.
        </p>
      </LegalSheet>
    </SitePage>
  );
}
