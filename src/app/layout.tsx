import type { Metadata } from "next";
import { Archivo } from "next/font/google";
import { STOREFRONT } from "@/components/site/storefront";
import "./globals.css";

const archivo = Archivo({
  variable: "--font-archivo",
  subsets: ["latin"],
  axes: ["wdth"],
});

// The share images are opengraph-image.png and twitter-image.png beside this file (made from tools/share-image.html).
// They are text for other sites to read: the page itself never loads them.
export const metadata: Metadata = {
  metadataBase: new URL(STOREFRONT.siteUrl),
  title: "DreadSheet: find where your spreadsheet breaks",
  description: "Find where your spreadsheet breaks and fix every copy of the formula. Runs in your browser; your .xlsx files are never uploaded.",
  // No title here: each page's own title and description are used for its link preview.
  openGraph: { type: "website", siteName: "DreadSheet" },
  twitter: { card: "summary_large_image" },
};

export default function RootLayout({ children }: Readonly<{ children: React.ReactNode }>) {
  return (
    <html lang="en" className={`${archivo.variable} h-full`}>
      <body className="min-h-full bg-paper text-ink">{children}</body>
    </html>
  );
}
