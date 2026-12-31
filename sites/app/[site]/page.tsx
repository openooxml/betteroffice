import type { ComponentType, ReactNode } from "react";
import type { Metadata } from "next";
import { notFound } from "next/navigation";
import { Family } from "@/components/family/Family";
import { FINALES } from "@/finale";
import { Bullets, Code, Questions, Section, StructuredData } from "@/components/Parts";
import { FreePackage, type Piece } from "@/components/FreePackage";
import * as docxFree from "@/content/free/docx";
import * as pptxFree from "@/content/free/pptx";
import * as xlsxFree from "@/content/free/xlsx";
import DocxHero from "@/heroes/docx/Hero";
import PptxHero from "@/heroes/pptx/Hero";
import XlsxHero from "@/heroes/xlsx/Hero";
import DocxProof from "@/proofs/docx";
import PptxProof from "@/proofs/pptx";
import XlsxProof from "@/proofs/xlsx";
import { HOME } from "@/content/home";
import { pageMetadata } from "@/lib/metadata";
import { findSite, type Site, type SiteKey } from "@/lib/sites";

const FREE: Record<SiteKey, { lead: ReactNode; pieces: Piece[] }> = { docx: docxFree, xlsx: xlsxFree, pptx: pptxFree };
const HEROES: Record<SiteKey, ComponentType<{ site: Site }>> = { docx: DocxHero, xlsx: XlsxHero, pptx: PptxHero };

const PROOFS: Record<SiteKey, ComponentType> = { docx: DocxProof, xlsx: XlsxProof, pptx: PptxProof };

type Props = { params: Promise<{ site: string }> };

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const site = findSite((await params).site);
  return site ? pageMetadata(site, "") : {};
}

export default async function Home({ params }: Props) {
  const site = findSite((await params).site);
  if (!site) notFound();
  const Hero = HEROES[site.key];
  const Proof = PROOFS[site.key];
  const Finale = FINALES[site.key];
  const free = FREE[site.key];
  const content = HOME[site.key];

  return (
    <>
      <StructuredData site={site} path="" />
      <section aria-labelledby="hero">
        <Hero site={site} />
      </section>

      <Proof />

      <Family site={site} />

      <Section wide id="install" heading="Add it to your app">
        <div className="grid grid-cols-1 gap-item">
          <div className="prose">{content.install.intro}</div>
          <Code label="Terminal">{`npm install @betteroffice/${site.key}-react`}</Code>
          <Code label={content.install.file}>{content.install.code}</Code>
          <div className="prose">{content.install.after}</div>
        </div>
      </Section>

      <FreePackage {...free} />

      <Section wide id="limits" heading={content.limits.heading}>
        <Bullets>{content.limits.items}</Bullets>
      </Section>

      <Section wide id="questions" heading="Questions">
        <Questions items={content.questions} />
      </Section>

      <Finale />
    </>
  );
}
