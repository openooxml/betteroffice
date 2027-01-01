import { notFound } from "next/navigation";
import { Footer, Header } from "@/components/Chrome";
import { KeyboardExit } from "@/components/KeyboardExit";
import { SITES, findSite } from "@/lib/sites";

export const dynamicParams = false;
export const generateStaticParams = () => SITES.map(({ key }) => ({ site: key }));

export default async function SiteLayout({
  children,
  params,
}: {
  children: React.ReactNode;
  params: Promise<{ site: string }>;
}) {
  const site = findSite((await params).site);
  if (!site) notFound();
  return (
    <div data-site={site.key}>
      <a href="#content" className="sr-only focus:not-sr-only focus:absolute focus:z-50 focus:bg-fg focus:px-4 focus:py-3 focus:text-bg">
        Skip to the content
      </a>
      <Header site={site} />
      <main id="content" tabIndex={-1} className="overflow-x-clip outline-none">
        {children}
      </main>
      <Footer site={site} />
      <KeyboardExit />
    </div>
  );
}
