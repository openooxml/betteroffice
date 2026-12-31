import type { ReactNode } from "react";
import { Handover, Section } from "@/components/Parts";
import { DOCS, NOTICES, REPO, type Site } from "@/lib/sites";

const SEEN = { iso: "2026-12-26", text: "26 December 2026" };

interface Row {
  feature: string;
  ours: ReactNode;
  theirs: ReactNode;
}

interface Comparison {
  other: string;
  sources: { href: string; label: string }[];
  price: ReactNode;
  freeHere: Row[];
  theirsOnly: Row[];
  both: string[];
  open: ReactNode;
}

const PAID = "In the paid plan";

const COMPARISONS: Partial<Record<Site["key"], Comparison>> = {
  docx: {
    other: "docx-editor.dev",
    sources: [
      { href: "https://docx-editor.dev/pricing", label: "their price page" },
      { href: "https://docx-editor.dev/commercial-license", label: "their licence terms" },
    ],
    price: "500 US dollars a month for up to 100,000 monthly active users",
    freeHere: [
      { feature: "Tracked changes", ours: <a href="/#tracked-changes" className="textlink">Suggest, accept, reject</a>, theirs: PAID },
      { feature: "Comments", ours: <a href="/#comments" className="textlink">Add, answer, resolve, delete, save</a>, theirs: PAID },
      { feature: "Comparing two documents", ours: <a href={`${DOCS}/docs/javascript`} className="textlink">One function, the result is a file with tracked changes</a>, theirs: PAID },
      { feature: "Live collaboration", ours: <a href="/#collaboration" className="textlink">With the cursors of the others</a>, theirs: PAID },
      {
        feature: "Collaboration server",
        ours: <a href={`${REPO}/tree/main/apps/relay`} className="textlink">Two small relays as source code; you host them</a>,
        theirs: `${PAID}, you host it`,
      },
      { feature: "Editing from code", ours: <a href="/#agents" className="textlink">Typed edits and proposals, for programs and agents</a>, theirs: PAID },
    ],
    theirsOnly: [
      { feature: "Vue editor", ours: "No. React only; the engine package needs no framework", theirs: "Yes, free" },
      { feature: "PDF export", ours: "Not in the browser packages", theirs: PAID },
      { feature: "Hyphenation", ours: "No", theirs: PAID },
    ],
    both: ["Open and save .docx files", "Text, tables, pictures, links and lists", "A finished React editor", "Export to Markdown", "Apache-2.0 for the free part"],
    open: "Both projects can connect an agent through MCP. Their price page does not say in which plan. Here the server is in the free agents package.",
  },
  pptx: {
    other: "pptx-editor.dev",
    sources: [{ href: "https://pptx-editor.dev/pricing", label: "their price page" }],
    price: "500 US dollars a month",
    freeHere: [
      { feature: "Live collaboration", ours: <a href="/#collaboration" className="textlink">Others see your slide and the shape you selected</a>, theirs: PAID },
      { feature: "Editing from code", ours: <a href="/#agent-proposals" className="textlink">Typed edits, for programs and agents</a>, theirs: PAID },
      { feature: "Comments from code", ours: <a href="/#comments" className="textlink">Read, add, answer, resolve</a>, theirs: PAID },
    ],
    theirsOnly: [
      { feature: "Comment controls in the editor", ours: "No. Comments work from code only", theirs: PAID },
      { feature: "Vue editor", ours: "No. React only; the engine package needs no framework", theirs: "Yes, free" },
      { feature: "PDF export", ours: "No", theirs: `${PAID}, on Node.js` },
    ],
    both: ["Open, edit and save .pptx files", "Text, shapes, pictures, tables and notes", "A finished React editor", "Slides as PNG pictures", "Apache-2.0 for the free part"],
    open: "Their pages show the paid editing interface inside an agent's tools. They do not mention MCP. Here an MCP server is in the free agents package.",
  },
};

function Rows({ title, rows }: { title: string; rows: Row[] }) {
  return (
    <tbody>
      <tr className="group">
        <th scope="colgroup" colSpan={3}>
          {title}
        </th>
      </tr>
      {rows.map((row) => (
        <tr key={row.feature}>
          <th scope="row">{row.feature}</th>
          <td>{row.ours}</td>
          <td className="text-ink">{row.theirs}</td>
        </tr>
      ))}
    </tbody>
  );
}

export function Compare({ site }: { site: Site }) {
  const comparison = COMPARISONS[site.key]!;
  const { other } = comparison;
  return (
    <>
      <section aria-labelledby="title">
        <div className="wrap pt-open pb-row">
          <h1 id="title" className="max-w-[15ch] text-[clamp(2.25rem,5.4vw,4.25rem)] leading-[0.96] font-[580] tracking-[-0.048em]">
            What is free, and what costs extra
          </h1>
          <p className="prose mt-head">
            {comparison.freeHere.slice(0, 3).map(({ feature }, index) => (index ? feature.toLowerCase() : feature)).join(", ").replace(/, ([^,]*)$/, " and $1")} are free in BetterOffice. In {other}, by EigenPal, they are part of a plan
            for 500 US dollars a month. The names sound alike, but these are separate projects, and we make BetterOffice.
          </p>
          <table className="datatable versus mt-part table-fixed">
            <caption className="sr-only">
              Features of BetterOffice and {other}, and what each costs
            </caption>
            <thead>
              <tr>
                <th scope="col" className="w-[26%]">
                  <span className="sr-only">Feature</span>
                </th>
                <th scope="col">
                  <span className="name">BetterOffice</span>
                  <span className="terms">Free, under Apache-2.0</span>
                </th>
                <th scope="col">
                  <span className="name">{other}</span>
                  <span className="terms">
                    Free part under Apache-2.0, paid plan {comparison.price}. From{" "}
                    {comparison.sources.map((source, index) => (
                      <span key={source.href}>
                        {index > 0 && " and "}
                        <a href={source.href} rel="nofollow" className="textlink">
                          {source.label}
                        </a>
                      </span>
                    ))}
                    , <time dateTime={SEEN.iso}>{SEEN.text}</time>
                  </span>
                </th>
              </tr>
            </thead>
            <Rows title="Free here, paid there" rows={comparison.freeHere} />
            <Rows title="They have it, we do not" rows={comparison.theirsOnly} />
            <Rows title="Free in both" rows={comparison.both.map((feature) => ({ feature, ours: "Yes", theirs: "Yes" }))} />
          </table>
        </div>
      </section>
      <Section id="choose" heading="How to choose">
        <div className="prose">
          <p>If one of the things we do not have decides it for you, take their editor.</p>
          <p>
            For collaboration you bring two things yourself with ours: the connection between the people, and their sign-in. {comparison.open}
          </p>
          <p>
            Try both with a file that is hard for you. <a href="/editor">Ours is here</a>, and your file is not uploaded.
          </p>
        </div>
      </Section>
      <Section id="correct" heading="Something wrong here?">
        <div className="grid gap-5">
          <p className="prose">
            Prices and plans change. If a line is out of date, <a href={`${REPO}/issues`}>tell us on GitHub</a> and we correct it.
            {site.key === "docx" && (
              <>
                {" "}
                Parts of our DOCX packages derive from EigenPal&rsquo;s Apache-2.0 editor; the <a href={NOTICES}>notices</a> name them.
              </>
            )}
          </p>
          <Handover site={site} />
        </div>
      </Section>
    </>
  );
}
