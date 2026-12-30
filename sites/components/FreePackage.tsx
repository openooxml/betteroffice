import type { ReactNode } from "react";

export interface Piece {
  id: string;
  title: string;
  action?: ReactNode;
  text: ReactNode;
  docs: { href: string; label: string };
  /** The live part. `wide` gives it the full width below the text. */
  live: ReactNode;
  wide?: boolean;
}

export function FreePackage({ lead, pieces }: { lead: ReactNode; pieces: Piece[] }) {
  return (
    <section aria-labelledby="free" className="pb-section">
      <div className="wrap rule pt-section">
        <h2 id="free" className="text-[clamp(2.25rem,6vw,4.5rem)] leading-[0.95] font-[590] tracking-[-0.05em]">
          In the free package
        </h2>
        <p className="mt-head max-w-[60ch] text-[1.0625rem] leading-relaxed text-ink">{lead}</p>
      </div>
      {pieces.map((piece, index) => (
        <div key={piece.id} className="wrap">
          <article
            aria-labelledby={piece.id}
            className={`grid grid-cols-1 items-start gap-x-12 gap-y-part ${index ? "pt-feature" : "pt-open"} ${piece.wide ? "" : "lg:grid-cols-12"}`}
          >
            <div className={piece.wide ? "grid grid-cols-1 gap-x-12 lg:grid-cols-12" : "lg:col-span-4"}>
              <div className={piece.wide ? "lg:col-span-4" : ""}>
                <h3 id={piece.id} className="text-[clamp(1.5rem,2.6vw,2.125rem)] leading-[1.05] font-[570] tracking-[-0.035em]">
                  {piece.title}
                </h3>
                {piece.action && <div className="mt-item">{piece.action}</div>}
              </div>
              <div className={piece.wide ? "mt-4 lg:col-span-8 lg:mt-0" : "mt-item"}>
                <div className="prose">{piece.text}</div>
                <p className="mt-item">
                  <a href={piece.docs.href} className="textlink">
                    {piece.docs.label}
                  </a>
                </p>
              </div>
            </div>
            {piece.live && <div className={`min-w-0 ${piece.wide ? "" : "lg:col-span-8"}`}>{piece.live}</div>}
          </article>
        </div>
      ))}
    </section>
  );
}
