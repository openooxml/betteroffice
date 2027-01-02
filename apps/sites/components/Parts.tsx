import { CopyButton } from "@/components/CopyButton";
import { BETTEROFFICE, type Site } from "@/lib/sites";
import { structuredData } from "@/lib/metadata";

export function StructuredData({ site, path }: { site: Site; path: string }) {
  return (
    <script
      type="application/ld+json"
      dangerouslySetInnerHTML={{ __html: JSON.stringify(structuredData(site, path)).replace(/</g, "\\u003c") }}
    />
  );
}

/** `wide` is the room of the home page; the inner pages have shorter sections and stand closer. */
export function Section({ id, heading, wide, children }: { id: string; heading: string; wide?: boolean; children: React.ReactNode }) {
  return (
    <section aria-labelledby={id}>
      <div className={`wrap rule grid grid-cols-1 gap-x-12 gap-y-head lg:grid-cols-12 ${wide ? "py-section" : "py-row"}`}>
        <h2
          id={id}
          className="text-[clamp(1.625rem,3vw,2.375rem)] leading-[1.05] font-[560] tracking-[-0.035em] lg:col-span-4"
        >
          {heading}
        </h2>
        <div className="min-w-0 lg:col-span-8">{children}</div>
      </div>
    </section>
  );
}

export function Code({ children, label }: { children: string; label: string }) {
  return (
    <figure className="border border-line bg-surface">
      <figcaption className="flex items-center justify-between gap-4 border-b border-line-soft py-2 pr-2 pl-4 font-mono text-xs text-dim">
        {label}
        <CopyButton text={children.trim()} label={label} />
      </figcaption>
      <pre className="overflow-x-auto px-4 py-4 text-[0.8125rem] leading-relaxed text-fg" tabIndex={0}>
        <code>{children.trim()}</code>
      </pre>
    </figure>
  );
}

/** The one way from each page to the central site. */
export function Handover({ site, children }: { site: Site; children?: React.ReactNode }) {
  return (
    <p className="prose">
      {children ?? (
        <>
          Need {site.others} too?{" "}
          <a href={`${BETTEROFFICE}/`} className="textlink">
            BetterOffice has all three editors
          </a>
          , under one licence and with the same way of working.
        </>
      )}
    </p>
  );
}

export function Questions({ items }: { items: { q: string; a: React.ReactNode }[] }) {
  return (
    <dl className="grid gap-part">
      {items.map(({ q, a }) => (
        <div key={q}>
          <dt className="text-[1.0625rem] font-[560] tracking-[-0.015em]">{q}</dt>
          <dd className="prose mt-3">{a}</dd>
        </div>
      ))}
    </dl>
  );
}

export function Bullets({ children }: { children: React.ReactNode[] }) {
  return (
    <div className="prose">
      <ul>
        {children.map((item, index) => (
          <li key={index}>{item}</li>
        ))}
      </ul>
    </div>
  );
}
