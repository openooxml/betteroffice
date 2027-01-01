import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { Bullets, Code, Section } from "@/components/Parts";
import { Stage } from "@/examples/docx/Stage";
import { DOCS, type Site } from "@/lib/sites";
import { Article } from "./Article";

const source = (name: string) => readFile(join(process.cwd(), "examples/docx/next", name), "utf8");

export async function DocxNextjs({ site }: { site: Site }) {
  const [editor, page, route] = await Promise.all(["Editor.tsx", "page.tsx", "route.ts"].map(source));
  return (
    <Article
      site={site}
      path="examples/nextjs"
      lead={
        <p>
          Three short files put a Word editor into a Next.js app: one for the editor, one for the page, one for a route that loads and
          stores the document. The editor needs a browser, so it is left out of the server render. This website is a Next.js app
          too, and the first of the three files runs below.
        </p>
      }
      answer={<Stage />}
    >
      <Section id="install" heading="Install">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal, Next.js with the App Router">npm install @betteroffice/docx-react</Code>
          <p className="prose">
            Put a Word file named <code>contract.docx</code> next to your <code>package.json</code>. You can take{" "}
            <a href="/samples/docx/contract-clean.docx" download>our sample contract</a>.
          </p>
        </div>
      </Section>
      <Section id="editor" heading="1. The editor, in the browser only">
        <div className="grid grid-cols-1 gap-item">
          <Code label="app/contract/Editor.tsx">{editor}</Code>
          <div className="prose">
            <p>
              <code>ssr: false</code> keeps the editor out of the server render, and out of the first download. The page is there at once,
              the editor follows. Next.js allows <code>ssr: false</code> only in a file that starts with <code>&quot;use client&quot;</code>.
            </p>
            <p>
              The box needs a height. Without one the editor is zero pixels high. Setting <code>showFileOpen</code> to{" "}
              <code>false</code> keeps someone from opening a local file and saving it over the contract.
            </p>
          </div>
        </div>
      </Section>
      <Section id="page" heading="2. The page">
        <Code label="app/contract/page.tsx">{page}</Code>
      </Section>
      <Section id="route" heading="3. Load and store">
        <div className="grid grid-cols-1 gap-item">
          <Code label="app/api/contract/route.ts">{route}</Code>
          <div className="prose">
            <p>
              File &gt; Save calls <code>onSave</code> with the complete .docx. The page shows “Saved” once the route writes it to disk. On a host
              without a disk of its own, such as Vercel, write to your storage service in the same place.
            </p>
            <p>
              <strong>Before you use it for real</strong>, check in both functions who is asking. As it stands, anybody who knows the
              address can read and replace the contract.
            </p>
          </div>
        </div>
      </Section>
      <Section id="know" heading="Good to know">
        <Bullets>
          {[
            <>
              <strong>Fonts.</strong> The editor loads the fonts a document needs from a public font host. To serve them yourself, see{" "}
              <a href={`${DOCS}/docs/fonts`}>fonts</a>.
            </>,
            <>
              <strong>A strict content policy.</strong> The engine is WebAssembly. Your policy has to allow{" "}
              <code>&apos;wasm-unsafe-eval&apos;</code> for scripts.
            </>,
            <>
              <strong>Tracked changes, comments, several people at once.</strong> All in the package you just installed.{" "}
              <a href="/#free">See them run</a>.
            </>,
          ]}
        </Bullets>
      </Section>
    </Article>
  );
}
