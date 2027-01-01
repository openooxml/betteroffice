import { HOME } from "@/content/home";
import { BENCHMARKS, BETTEROFFICE, DOCS, NOTICES, REPO, SITES, findSite, pageUrl } from "@/lib/sites";
import release from "../../../engine.json";

export const dynamic = "force-static";
export const generateStaticParams = () => SITES.map(({ key }) => ({ site: key }));

export async function GET(_: Request, { params }: { params: Promise<{ site: string }> }) {
  const site = findSite((await params).site);
  if (!site) return new Response("Not found", { status: 404 });
  const [home, ...pages] = site.pages;
  const { install, facts } = HOME[site.key];
  const text = `# ${site.host}

> ${home.description}

Made by [BetterOffice](${BETTEROFFICE}/), an open-source project with editors for Word, Excel and PowerPoint files. Not connected with EigenPal or its docx-editor.dev and pptx-editor.dev, and not a Microsoft product. The examples on this site use version ${release.engine}.

## Install

\`\`\`
npm install @betteroffice/${site.key}-react
\`\`\`

\`\`\`tsx
${install.code.trim()}
\`\`\`

## Facts

${facts.map((fact) => `- ${fact}`).join("\n")}

## Pages

${[home, ...pages].map((page) => `- [${page.heading}](${pageUrl(site, page.path)}): ${page.description}`).join("\n")}

## More

- [Documentation](${DOCS}): every option of every package
- [Source code](${REPO}), Apache-2.0
- [Benchmarks](${BENCHMARKS}): figures and method
- [Third-party notices](${NOTICES})
`;
  return new Response(text, { headers: { "content-type": "text/plain; charset=utf-8" } });
}
