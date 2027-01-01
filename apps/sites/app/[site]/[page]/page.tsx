import type { Metadata } from "next";
import { notFound } from "next/navigation";
import type { ComponentType } from "react";
import { StructuredData } from "@/components/Parts";
import { Compare } from "@/content/compare";
import { Compatibility } from "@/content/compatibility";
import { DocxCompatibility } from "@/content/docx-compatibility";
import { Formulas } from "@/content/formulas";
import { PptxJavascript, XlsxJavascript } from "@/content/javascript";
import { TrackedChanges } from "@/content/tracked-changes";
import { pageMetadata } from "@/lib/metadata";
import { SITES, findPage, findSite, type Site, type SiteKey } from "@/lib/sites";

type Props = { params: Promise<{ site: string; page: string }> };

const PAGES: Partial<Record<SiteKey, Record<string, ComponentType<{ site: Site }>>>> = {
  docx: { compatibility: DocxCompatibility, "tracked-changes": TrackedChanges, compare: Compare },
  pptx: { compatibility: Compatibility, compare: Compare, javascript: PptxJavascript },
  xlsx: { formulas: Formulas, javascript: XlsxJavascript },
};

export const dynamicParams = false;
export const generateStaticParams = () =>
  SITES.flatMap((site) =>
    site.pages.filter(({ path }) => PAGES[site.key]?.[path]).map(({ path }) => ({ site: site.key, page: path })),
  );

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const { site: key, page } = await params;
  const site = findSite(key);
  return site ? pageMetadata(site, page) : {};
}

export default async function Page({ params }: Props) {
  const { site: key, page } = await params;
  const site = findSite(key);
  const Body = site && findPage(site, page) && PAGES[site.key]?.[page];
  if (!site || !Body) notFound();
  return (
    <>
      <StructuredData site={site} path={page} />
      <Body site={site} />
    </>
  );
}
