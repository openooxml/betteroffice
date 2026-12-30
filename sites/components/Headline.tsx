import type { Site } from "@/lib/sites";

/** The home headline. Fixed line breaks on phones keep it from moving when the font arrives. */
export function Headline({ site }: { site: Site }) {
  return (
    <h1 id="hero" className="text-[clamp(2.5rem,5.35vw,4.05rem)] leading-[0.98] font-[600] tracking-[-0.05em]">
      An <span className="whitespace-nowrap">open-source</span> <br className="sm:hidden" />
      <span className="text-acc">{site.key.toUpperCase()}</span> editor <br className="sm:hidden" />
      for React
    </h1>
  );
}
