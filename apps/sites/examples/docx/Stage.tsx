"use client";

import { ExampleStage } from "../ExampleStage";

const SAMPLE = "contract-clean.docx";

const poster = {
  wide: { src: "/img/docx/contract-wide.webp", width: 2232, height: 1490 },
  narrow: { src: "/img/docx/contract-narrow.webp", width: 696, height: 1490 },
  alt: "The Word editor with a contract: menus, toolbar and the first page",
};

export function Stage() {
  return (
    <ExampleStage
      poster={poster}
      weight="about 12 MB, compressed"
      hint="Change a word, then choose File > Save. This line shows what onSave receives."
      load={async () => {
        const { default: Editor } = await import("./next/Editor");
        return (receive) => (
          <Editor url={`/samples/docx/${SAMPLE}`} onSave={(file) => receive({ name: SAMPLE, bytes: new Uint8Array(file) })} />
        );
      }}
    />
  );
}
