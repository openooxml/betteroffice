import { readFile } from "node:fs/promises";
import { join } from "node:path";
import type { Piece } from "@/components/FreePackage";
import { Runnable } from "@/components/live/Runnable";
import { DOCS, REPO } from "@/lib/sites";
import Bars from "@/pieces/pptx/Bars";
import Review from "@/pieces/pptx/Review";
import TwoPeople from "@/pieces/pptx/TwoPeople";

async function RectangleExample() {
  const code = await readFile(join(process.cwd(), "snippets/pptx/plot-data.ts"), "utf8");
  return <Bars code={code.trim()} />;
}

export const lead = (
  <>
    Live collaboration, comments through code and agent edits are often sold as an extra. Here they are free, all in{" "}
    <code>@betteroffice/pptx-react</code> under Apache-2.0. <a className="textlink" href="/compare">See what is free and what costs extra</a>, or
    try the examples below.
  </>
);

export const pieces: Piece[] = [
  {
    id: "agent-proposals",
    title: "Agent proposals",
    text: (
      <>
        <p>Run a scripted agent to change the star’s color. Compare the two versions on the slide, then accept or reject the change.</p>
        <p>
          This editor has no tracked changes for PowerPoint files. A proposal stays on the page until you decide.
          Only accepted edits go into the file.
        </p>
      </>
    ),
    docs: { href: `${DOCS}/docs/agents#spreadsheets-and-presentations`, label: "Connect an agent to a deck" },
    live: (
      <div className="grid min-w-0 grid-cols-1 gap-item">
        <Runnable id="pptx/agent-proposal" title="Suggest a new color for the star" />
        <Review />
      </div>
    ),
  },
  {
    id: "collaboration",
    title: "Live collaboration",
    text: (
      <>
        <p>
          Both editors open the farm delivery deck and connect inside this page. Other people can see which slide
          you’re on and which shape you selected. They can’t see your text cursor.
        </p>
        <p>
          You provide the connection and sign-in. The repository includes two relays,{" "}
          <a href={`${REPO}/tree/main/apps/relay`}>apps/relay</a> and{" "}
          <a href={`${REPO}/tree/main/examples/node-relay`}>examples/node-relay</a>.
          During collaboration the editor refuses to insert or delete table rows and columns.
        </p>
      </>
    ),
    docs: { href: `${DOCS}/docs/collaboration`, label: "Set up live collaboration" },
    live: <TwoPeople />,
    wide: true,
  },
  {
    id: "comments",
    title: "Slide comments",
    text: (
      <p>
        The React editor has no comment controls. This JavaScript example adds a comment to slide 3,
        replies to it and reads the thread back from the deck.
      </p>
    ),
    docs: { href: `${DOCS}/docs/javascript#pptx-structured-export`, label: "Read slide content with comments" },
    live: <Runnable id="pptx/comment-thread" title="Ask about the big Aa" />,
  },
  {
    id: "build-slides",
    title: "Drawing shapes in code",
    text: (
      <p>
        Each bar is a rectangle. The code sets its height without creating a chart or a data table.
        Run it twice to add both bars to the last slide.
      </p>
    ),
    docs: { href: `${DOCS}/docs/javascript#edit-pptx-in-version-checked-batches`, label: "Edit shapes in batches" },
    live: <RectangleExample />,
  },
];
