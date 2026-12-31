import type { Metadata } from "next";
import { notFound } from "next/navigation";
import { EditorHost } from "@/components/EditorHost";
import { Handover, Section, StructuredData } from "@/components/Parts";
import { EDITOR } from "@/content/editor";
import { SAMPLES } from "@/content/samples";
import { pageMetadata } from "@/lib/metadata";
import { findPage, findSite } from "@/lib/sites";

type Props = { params: Promise<{ site: string }> };

export async function generateMetadata({ params }: Props): Promise<Metadata> {
  const site = findSite((await params).site);
  return site ? pageMetadata(site, "editor") : {};
}

export default async function EditorPage({ params }: Props) {
  const site = findSite((await params).site);
  if (!site) notFound();
  const content = EDITOR[site.key];
  return (
    <>
      <StructuredData site={site} path="editor" />
      <section aria-labelledby="title">
        <div className="wrap pt-part pb-section">
          <div className="flex flex-wrap items-baseline justify-between gap-x-10 gap-y-2 pb-head">
            <h1 id="title" className="text-[1.75rem] leading-tight font-[580] tracking-[-0.035em]">
              {findPage(site, "editor")!.heading}
            </h1>
            <p className="text-ink">The file stays in your browser. No upload, no account.</p>
          </div>
          <EditorHost format={site.key} samples={SAMPLES[site.key]} className="h-[max(30rem,calc(100svh-14rem))] min-[1330px]:-mx-12" />
          <div className="mt-part">
            <Handover site={site} />
          </div>
        </div>
      </section>
      {content.map((part) => (
        <Section key={part.id} id={part.id} heading={part.heading}>
          <div className="prose">{part.body}</div>
        </Section>
      ))}
    </>
  );
}
