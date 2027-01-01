import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { ImageResponse } from "next/og";
import { ogCard } from "../../../../../../shared/site/og-card";
import { cardName } from "@/lib/metadata";
import { SITES, findSite } from "@/lib/sites";

export const dynamic = "force-static";
export const generateStaticParams = () =>
  SITES.flatMap((site) => site.pages.map((page) => ({ site: site.key, card: `${cardName(page.path)}.png` })));

export async function GET(_: Request, { params }: { params: Promise<{ site: string; card: string }> }) {
  const { site: key, card } = await params;
  const site = findSite(key);
  const name = card.replace(/\.png$/, "");
  const page = site?.pages.find(({ path }) => cardName(path) === name);
  if (!site || !page) return new Response("Not found", { status: 404 });
  const picture = await readFile(join(process.cwd(), "public/img", site.key, "card.jpg"), "base64");
  return new ImageResponse(ogCard(page.heading, site.host, "by BetterOffice", `data:image/jpeg;base64,${picture}`), { width: 1200, height: 630 });
}
