import type { Metadata, Viewport } from "next";
import "@fontsource-variable/geist";
import "@fontsource-variable/geist-mono";
import Link from "next/link";
import { SiteHeader, SiteFooter } from "@betteroffice/shared/site/chrome";
import { SITE, SITE_DESCRIPTION, SITE_TITLE } from "./content";
import { publishedPosts } from "../lib/blog";
import "./globals.css";

// the blog is linked only once it has a published post
const BLOG_LIVE = publishedPosts().length > 0;

export const metadata: Metadata = {
  metadataBase: new URL(SITE),
  title: {
    default: SITE_TITLE,
    template: "%s — BetterOffice",
  },
  description: SITE_DESCRIPTION,
  keywords: [
    "BetterOffice",
    "open-source office suite",
    "Apache-2.0 document editor",
    "open source docx editor",
    "DOCX editor",
    "DOCX viewer",
    "react docx viewer",
    "react docx editor",
    "javascript docx viewer",
    "javascript docx editor",
    "render docx in browser",
    "XLSX editor",
    "react spreadsheet component",
    "javascript spreadsheet library",
    "PPTX editor",
    "react pptx viewer",
    "Word-compatible editor",
    "Excel-compatible spreadsheet",
    "OOXML",
    "OpenOOXML",
    "real-time collaboration",
    "CRDT document editing",
    "headless document processing",
    "Rust",
    "WebAssembly",
  ],
  openGraph: {
    type: "website",
    siteName: "BetterOffice",
    url: SITE,
    title: SITE_TITLE,
    description: SITE_DESCRIPTION,
  },
  twitter: {
    card: "summary_large_image",
    title: SITE_TITLE,
    description: SITE_DESCRIPTION,
  },
  robots: {
    index: true,
    follow: true,
  },
};

export const viewport: Viewport = {
  themeColor: [
    { media: "(prefers-color-scheme: light)", color: "#ffffff" },
    { media: "(prefers-color-scheme: dark)", color: "#090909" },
  ],
  colorScheme: "light dark",
};

export default function RootLayout({
  children,
}: {
  children: React.ReactNode;
}) {
  return (
    <html lang="en">
      <body className="flex min-h-dvh flex-col">
        <SiteHeader Link={Link} blogLive={BLOG_LIVE} />
        <main className="flex-1">{children}</main>
        <SiteFooter Link={Link} blogLive={BLOG_LIVE} />
      </body>
    </html>
  );
}
