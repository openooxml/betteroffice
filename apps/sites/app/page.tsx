import type { Metadata } from "next";
import { SITES } from "@/lib/sites";

export const metadata: Metadata = { title: "Local index", robots: { index: false } };

export default function LocalIndex() {
  return (
    <main className="wrap py-16">
      <h1 className="text-2xl font-semibold">Specialised sites, local index</h1>
      <ul className="mt-6 grid gap-2">
        {SITES.flatMap((site) =>
          site.pages.map((page) => (
            <li key={`${site.key}/${page.path}`}>
              <a href={`http://${site.key}.localhost:4310/${page.path}`}>{`${site.host}/${page.path}`}</a>
            </li>
          )),
        )}
      </ul>
    </main>
  );
}
