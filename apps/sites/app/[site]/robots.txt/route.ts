import { SITES, findSite } from "@/lib/sites";

export const dynamic = "force-static";
export const generateStaticParams = () => SITES.map(({ key }) => ({ site: key }));

export async function GET(_: Request, { params }: { params: Promise<{ site: string }> }) {
  const site = findSite((await params).site);
  if (!site) return new Response("Not found", { status: 404 });
  return new Response(`User-agent: *\nAllow: /\n\nSitemap: https://${site.host}/sitemap.xml\n`, {
    headers: { "content-type": "text/plain" },
  });
}
