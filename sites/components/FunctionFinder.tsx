"use client";

import { useState } from "react";

const SHOWN = 12;

export function FunctionFinder({ known, stored }: { known: string[]; stored: string[] }) {
  const [query, setQuery] = useState("");
  const wanted = query.trim().toUpperCase().replace(/^=/, "").replace(/\(.*$/, "");
  const near = wanted ? known.filter((name) => name.includes(wanted) && name !== wanted) : [];

  return (
    <div className="max-w-2xl">
      <label className="block">
        <span className="text-sm text-ink">Is your function on the list?</span>
        <input
          type="search"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          placeholder="XLOOKUP"
          autoComplete="off"
          spellCheck={false}
          className="mt-2 h-14 w-full border border-line bg-surface px-4 font-mono text-lg placeholder:text-dim focus:border-fg focus:outline-none"
        />
      </label>
      <p role="status" className="mt-3 min-h-14 text-sm text-ink">
        {wanted && (
          <>
            <strong className="text-fg">
              {known.includes(wanted) ? `Yes, ${wanted} is calculated. ` : stored.includes(wanted) ? `${wanted} keeps the result that Excel stored. Typed new, it shows #NAME? or an empty cell. ` : near.length ? "" : `${wanted} is on neither list. `}
            </strong>
            {near.length > 0 && (
              <span className="font-mono text-[0.8125rem]">
                {near.slice(0, SHOWN).join(", ")}
                {near.length > SHOWN && ` and ${near.length - SHOWN} more`}
              </span>
            )}
          </>
        )}
      </p>
    </div>
  );
}
