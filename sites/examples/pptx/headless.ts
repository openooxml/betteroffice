import { initWasm, openPresentation } from "@betteroffice/pptx";

export async function retitle(file: Uint8Array) {
  await initWasm();
  const deck = openPresentation(file);
  try {
    const outline = deck.exportStructured();
    if (!outline.ok) throw new Error(outline.failure.message);
    if (outline.content.truncated) throw new Error("Could not read all the slides.");

    const targets = outline.content.slides.map(slide => {
      const title = slide.shapes.find(({ placeholder }) =>
        placeholder?.type === "title" || placeholder?.type === "ctrTitle"
      );
      const target = title?.stories[0]?.anchor;
      return target?.kind === "range" ? target : undefined;
    });

    function titles() {
      const read = deck.readContent();
      if (!read.ok) throw new Error(read.failure.message);
      return targets.map(target => target && read.stories.find(story =>
        story.slideId === target.slideId && story.shapeId === target.shapeId &&
        story.storyId === target.storyId
      )?.text);
    }

    const before = titles();
    const target = targets[1];
    if (!target) throw new Error("Slide 2 has no title.");
    const edit = deck.applyEdits({
      expectVersion: outline.version,
      steps: [{
        op: "replaceText",
        target,
        expect: { text: "Your first week" },
        text: "Your first five days",
      }],
    });
    if (!edit.ok) throw new Error(edit.failure.message);
    if (!edit.applied || !edit.receipts[0]?.changed) throw new Error("Title unchanged.");

    return { before, after: titles(), bytes: deck.save() };
  } finally {
    deck.dispose();
  }
}
