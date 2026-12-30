import { SITES, findSite, sitemap } from "@/lib/sites";

export const dynamic = "force-static";
export const generateStaticParams = () => SITES.map(({ key }) => ({ site: key }));

export async function GET(_: Request, { params }: { params: Promise<{ site: string }> }) {
  const site = findSite((await params).site);
  if (!site) return new Response("Not found", { status: 404 });
  return new Response(sitemap(site), { headers: { "content-type": "application/xml" } });
}
