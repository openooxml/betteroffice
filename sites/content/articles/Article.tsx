import type { ReactNode } from "react";
import { Handover } from "@/components/Parts";
import { findPage, type Site } from "@/lib/sites";

const day = (iso: string) => new Date(`${iso}T00:00:00Z`).toLocaleDateString("en-GB", { day: "numeric", month: "long", year: "numeric", timeZone: "UTC" });

interface Props {
  site: Site;
  path: string;
  lead: ReactNode;
  answer: ReactNode;
  children: ReactNode;
  handover?: ReactNode;
}

export function Article({ site, path, lead, answer, children, handover }: Props) {
  const page = findPage(site, path)!;
  return (
    <article>
      <header className="wrap grid gap-x-12 gap-y-head pt-open pb-row lg:grid-cols-12">
        <div className="min-w-0 lg:col-span-12">
          <h1 className="max-w-[20ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">{page.heading}</h1>
          {page.published && (
            <p className="mt-5 font-mono text-xs text-dim">
              By BetterOffice, <time dateTime={page.published}>{day(page.published)}</time>
            </p>
          )}
        </div>
        <div className="prose min-w-0 [overflow-wrap:anywhere] lg:col-span-7">{lead}</div>
        <div className="min-w-0 lg:col-span-12">{answer}</div>
      </header>
      {children}
      <footer className="wrap rule py-row">
        <Handover site={site}>{handover}</Handover>
      </footer>
    </article>
  );
}
