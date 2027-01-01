import type { Metadata } from "next";
import { notFound } from "next/navigation";
import { btnPrimary } from "@/lib/buttons";
import { SITES, findSite } from "@/lib/sites";

export const dynamicParams = false;
export const generateStaticParams = () => SITES.map(({ key }) => ({ site: key }));
export const metadata: Metadata = { title: "Page not found – BetterOffice", robots: { index: false } };

export default async function Missing({ params }: { params: Promise<{ site: string }> }) {
  const site = findSite((await params).site);
  if (!site) notFound();
  return (
    <div className="wrap py-section">
      <h1 className="max-w-[14ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
        This page does not exist
      </h1>
      <p className="prose mt-head">The editor does, though. Here is what else is on this site:</p>
      <ul className="mt-4 grid gap-2">
        {site.pages.slice(1).map((page) => (
          <li key={page.path}>
            <a href={`/${page.path}`} className="textlink">
              {page.heading}
            </a>
          </li>
        ))}
      </ul>
      <p className="mt-part">
        <a href="/" className={btnPrimary}>
          Open the front page
        </a>
      </p>
    </div>
  );
}
