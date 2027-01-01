import type { Metadata } from "next";
import { findPage, pageUrl, type Site } from "./sites";

export const cardName = (path: string) => path.replaceAll("/", "-") || "home";

export function pageMetadata(site: Site, path: string): Metadata {
  const page = findPage(site, path);
  if (!page) return {};
  const url = pageUrl(site, path);
  const image = {
    url: `https://${site.host}/og/${cardName(path)}.png`,
    width: 1200,
    height: 630,
    alt: `${page.heading}. ${site.host}, by BetterOffice`,
  };
  return {
    metadataBase: new URL(`https://${site.host}`),
    title: page.title,
    description: page.description,
    icons: { icon: { url: "/img/icon.svg", type: "image/svg+xml" } },
    alternates: { canonical: url },
    openGraph: {
      ...(page.published ? { type: "article" as const, publishedTime: page.published } : { type: "website" as const }),
      url,
      title: page.title,
      description: page.description,
      siteName: `${site.host} by BetterOffice`,
      locale: "en_US",
      images: [image],
    },
    twitter: { card: "summary_large_image", title: page.title, description: page.description, images: [image] },
    robots: { index: true, follow: true, "max-image-preview": "large", "max-snippet": -1 },
  };
}

export function structuredData(site: Site, path: string): object {
  const page = findPage(site, path)!;
  const url = pageUrl(site, path);
  const home = `https://${site.host}/`;
  const publisher = {
    "@type": "Organization",
    "@id": "https://betteroffice.dev/#organization",
    name: "BetterOffice",
    url: "https://betteroffice.dev/",
  };
  const graph: object[] = [
    publisher,
    { "@type": "WebSite", "@id": `${home}#website`, name: `${site.host} by BetterOffice`, alternateName: site.host, url: home, inLanguage: "en", publisher: { "@id": publisher["@id"] } },
    {
      "@type": "WebPage",
      "@id": `${url}#page`,
      url,
      name: page.heading,
      description: page.description,
      inLanguage: "en",
      isPartOf: { "@id": `${home}#website` },
    },
  ];
  if (path === "") {
    graph.push({
      "@type": "SoftwareSourceCode",
      name: `@betteroffice/${site.key}-react`,
      description: page.description,
      codeRepository: "https://github.com/openooxml/betteroffice",
      programmingLanguage: ["TypeScript", "Rust"],
      runtimePlatform: "Web browser",
      license: "https://www.apache.org/licenses/LICENSE-2.0",
      author: { "@id": publisher["@id"] },
    });
  } else {
    if (page.published) {
      graph.push({
        "@type": "TechArticle",
        headline: page.heading,
        description: page.description,
        image: `https://${site.host}/og/${cardName(path)}.png`,
        datePublished: page.published,
        dateModified: page.published,
        inLanguage: "en",
        author: { "@id": publisher["@id"] },
        publisher: { "@id": publisher["@id"] },
        mainEntityOfPage: { "@id": `${url}#page` },
      });
    }
    graph.push({
      "@type": "BreadcrumbList",
      itemListElement: [
        { "@type": "ListItem", position: 1, name: site.host, item: home },
        { "@type": "ListItem", position: 2, name: page.heading, item: url },
      ],
    });
  }
  return { "@context": "https://schema.org", "@graph": graph };
}
