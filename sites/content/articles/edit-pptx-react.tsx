import { readFile } from "node:fs/promises";
import { join } from "node:path";
import { Bullets, Code, Section } from "@/components/Parts";
import { Stage } from "@/examples/pptx/Stage";
import { DOCS, type Site } from "@/lib/sites";
import { Article } from "./Article";

export async function EditPptxReact({ site }: { site: Site }) {
  const example = await readFile(join(process.cwd(), "examples/pptx/Presentation.tsx"), "utf8");
  return (
    <Article
      site={site}
      path="examples/react"
      lead={
        <p>
          One React component opens a PowerPoint file, lets people edit the slides and hands you the finished .pptx. Run
          the example, then copy the component below it. There is no server in between: the deck stays in the browser until you
          send it somewhere.
        </p>
      }
      answer={<Stage />}
    >
      <Section id="code" heading="Install it, copy the component">
        <div className="grid grid-cols-1 gap-item">
          <Code label="Terminal, React 18 or 19">npm install @betteroffice/pptx-react</Code>
          <Code label="Presentation.tsx">{example}</Code>
          <p className="prose">This is the file that runs above, unchanged: a file button, the editor, and one function that receives the result.</p>
          <div className="prose">
            <p>
              <strong>Give the box a height.</strong> The editor fills its container. A container without a height is zero pixels
              high, and the page looks empty.
            </p>
            <p>
              <strong>Pass bytes, not a path.</strong> <code>file</code> takes a <code>Uint8Array</code>. A new value opens the new deck. If a
              file is damaged, the editor says so itself.
            </p>
          </div>
        </div>
      </Section>
      <Section id="save" heading="Send the saved deck to your server">
        <div className="grid grid-cols-1 gap-item">
          <Code label="main.tsx, with a div whose id is root">{`
import { createRoot } from "react-dom/client";
import Presentation, { type Deck } from "./Presentation";

const root = createRoot(document.getElementById("root")!);
const url = "/decks/42.pptx";
let queue = Promise.resolve();

function save({ bytes }: Deck) {
  const job = queue.then(async () => {
    const response = await fetch(url, { method: "PUT", body: bytes.slice() }).catch(() => null);
    if (queue !== job) return;
    alert(response?.ok ? "Saved" : "Could not save. Press Save to try again.");
  });
  queue = job;
}

async function load() {
  const response = await fetch(url);
  if (!response.ok) throw new Error();
  return new Uint8Array(await response.arrayBuffer());
}

load().then(
  (bytes) => root.render(<Presentation start={{ name: "42.pptx", bytes }} allowOpen={false} onSave={save} />),
  () => root.render(<p>Could not load the slides. Reload to try again.</p>),
);`}</Code>
          <p className="prose">
            This page hides the file picker so you cannot save a local file over deck 42. <code>onSave</code> gets the complete .pptx.
            If you leave <code>onSave</code> off <code>PptxEditor</code>, Save downloads the file instead.
          </p>
        </div>
      </Section>
      <Section id="next" heading="In Next.js, skip the server render">
        <div className="grid grid-cols-1 gap-item">
          <p className="prose">The editor needs a browser. Load it from a client component, without server rendering:</p>
          <Code label="Deck.tsx">{`
"use client";

import dynamic from "next/dynamic";

const Presentation = dynamic(() => import("./Presentation"), { ssr: false });`}</Code>
        </div>
      </Section>
      <Section id="limits" heading="What does not work yet">
        <Bullets>
          {[
            <>The old .ppt format. Convert it to .pptx first.</>,
            <>The numbers in a chart. The chart is drawn and kept, but its data cannot be changed in the editor.</>,
            <>Transitions and animations. They stay in the file, but slides are shown still.</>,
            <>The slide master. New slides can use its layouts; the master itself is kept as it is.</>,
          ]}
        </Bullets>
        <p className="mt-5">
          <a href="/compatibility" className="textlink">
            Seven decks, edited, saved and compared part by part
          </a>
          , or every option in the <a href={`${DOCS}/docs/javascript`} className="textlink">documentation</a>.
        </p>
      </Section>
    </Article>
  );
}
