"use client";

import { ExampleStage } from "../ExampleStage";

const SAMPLE = "text-and-shapes.pptx";

const poster = {
  wide: { src: "/img/pptx/editor-wide.webp", width: 2400, height: 1350 },
  narrow: { src: "/img/pptx/editor-narrow.webp", width: 780, height: 1000 },
  alt: "The slide editor with the sample deck: slide list, toolbar and one open slide",
};

export function Stage() {
  return (
    <ExampleStage
      poster={poster}
      weight="about 4 MB"
      hint="Change a slide, then press Save in the toolbar. This line shows what onSave receives."
      load={async () => {
        const [{ default: Presentation }, response] = await Promise.all([import("./Presentation"), fetch(`/samples/pptx/${SAMPLE}`)]);
        const start = { name: SAMPLE, bytes: new Uint8Array(await response.arrayBuffer()) };
        return (receive) => <Presentation start={start} onSave={({ name, bytes }) => receive({ name, bytes: bytes.slice() })} />;
      }}
    />
  );
}
