import type { Metadata } from "next";
import { notFound } from "next/navigation";
import type { ComponentType } from "react";
import { StructuredData } from "@/components/Parts";
import { AcceptTrackedChanges } from "@/content/articles/accept-tracked-changes";
import { DocxNextjs } from "@/content/articles/docx-nextjs";
import { EditPptxReact } from "@/content/articles/edit-pptx-react";
import { Formatting } from "@/content/articles/formatting";
import { OpenpyxlFormulaNone } from "@/content/articles/openpyxl-formula-none";
import { pageMetadata } from "@/lib/metadata";
import { SITES, findPage, findSite, type Site } from "@/lib/sites";

type Props = { params: Promise<{ site: string; slug: string }> };

const ARTICLES: Record<string, ComponentType<{ site: Site }>> = {
  "docx/accept-tracked-changes": AcceptTrackedChanges,
  "docx/nextjs": DocxNextjs,
  "pptx/react": EditPptxReact,
  "xlsx/formatting": Formatting,
  "xlsx/openpyxl-formula-none": OpenpyxlFormulaNone,
};

export const dynamicParams = false;
export const generateStaticParams = () =>
  SITES.flatMap((site) => site.pages.filter((page) => page.published).map((page) => ({ site: site.key, slug: page.path.split("/")[1] })));

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const { site: key, slug } = await params;
  const site = findSite(key);
  return site ? pageMetadata(site, `examples/${slug}`) : {};
}

export default async function ArticlePage({ params }: Props) {
  const { site: key, slug } = await params;
  const site = findSite(key);
  const Body = ARTICLES[`${key}/${slug}`];
  if (!site || !Body || !findPage(site, `examples/${slug}`)) notFound();
  return (
    <>
      <StructuredData site={site} path={`examples/${slug}`} />
      <Body site={site} />
    </>
  );
}
