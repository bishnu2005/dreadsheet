import type { Metadata } from "next";
import { ContactEmail, LegalSheet, SitePage } from "@/components/site/SiteChrome";
import { STOREFRONT } from "@/components/site/storefront";

export const metadata: Metadata = {
  title: "Refunds · DreadSheet",
  description: `Any DreadSheet order is refunded in full within ${STOREFRONT.refundDays} days, no questions asked.`,
};

// Needs a lawyer's review before launch (see storefront.ts).
export default function Refund() {
  return (
    <SitePage title="Refund policy" intro={<p>Any order is refunded in full within {STOREFRONT.refundDays} days, no questions asked.</p>}>
      <LegalSheet updated={STOREFRONT.legalUpdated}>
        <h2>1. {STOREFRONT.refundDays} days, in full</h2>
        <p>
          If DreadSheet Pro is not right for you, ask for a refund within {STOREFRONT.refundDays} days of the order and you get the full amount back. You
          do not need to give a reason.
        </p>

        <h2>2. Founding licences</h2>
        <p>
          Founding lifetime licences include the PDF Audit Sign-Off Report and Batch mode, as every Pro licence does, and are refunded in the same way:
          in full within {STOREFRONT.refundDays} days.
        </p>

        <h2>3. Yearly renewals</h2>
        <p>
          Pro yearly renews each year until you cancel. A renewal is also refunded in full within {STOREFRONT.refundDays} days of the renewal date.
          Cancelling stops the next renewal.
        </p>

        <h2>4. How to ask</h2>
        <p>
          Reply to your Paddle receipt, or write to <ContactEmail /> with your order number. Paddle.com, our Merchant of Record, processes the refund to
          the card or account you paid with; banks usually take 5 to 10 business days to show it.
        </p>
      </LegalSheet>
    </SitePage>
  );
}
