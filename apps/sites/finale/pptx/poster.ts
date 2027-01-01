import { decodeFontFace, initWasm, openPresentation, paintSlide } from "@betteroffice/pptx";
import { configureFontCdn, loadBundledFontBytes, registerBundledFontFace, resolveBundledFamilyFace } from "@betteroffice/fonts";

async function load() {
  configureFontCdn({ baseUrl: false, remote: "off" });
  const [response] = await Promise.all([fetch("/samples/pptx/hero-narrow.pptx"), initWasm()]);
  if (!response.ok) throw new Error("Missing deck.");
  const face = resolveBundledFamilyFace("Inter", true, false);
  if (!face) throw new Error("Missing typeface.");
  const [file, font] = await Promise.all([
    response.arrayBuffer(),
    loadBundledFontBytes(face, undefined, { decoder: decodeFontFace, strict: true }),
    registerBundledFontFace(face, "Inter", undefined, { decoder: decodeFontFace }),
  ]);
  return {
    file: new Uint8Array(file),
    fonts: [{ family: "Inter", bold: true, bytes: new Uint8Array(font) }],
  };
}

let source: Promise<Awaited<ReturnType<typeof load>>> | undefined;

export async function makePoster(words: string, signal: AbortSignal) {
  source ??= load().catch((error) => { source = undefined; throw error; });
  const { file, fonts } = await source;
  signal.throwIfAborted();
  const deck = openPresentation(file, { fonts });
  try {
    const slides = deck.snapshot().slides;
    for (const slide of slides.slice(0, -1)) deck.deleteSlide(slide.id);
    const poster = deck.snapshot().slides[0];
    const title = poster.shapes.flatMap((shape) => shape.textStories).find((story) => story.length > 0);
    if (!title) throw new Error("Missing poster title.");
    let size = 210;
    for (let attempt = 0; attempt < 6; attempt++) {
      const style = { fontFamily: "Inter", fontSizePt: size, bold: true, color: "#100D0B", spacingPt: 0 };
      deck.setStoryParagraphs(title.id, [{ runs: [{ text: words, style }] }]);
      const frame = deck.layoutSlide(0);
      const box = frame.primitives.find((item) => item.kind === "textBox" && item.storyId === title.id);
      if (box?.kind !== "textBox" || !box.lines.length) throw new Error("Missing title layout.");
      const width = Math.max(...box.lines.map((line) => line.width));
      const height = box.lines.reduce((sum, line) => sum + line.height, 0);
      const fit = Math.min(box.w * 0.96 / width, box.h / height);
      if (box.lines.length === 1 && fit >= 1 && !box.overflow) {
        const bytes = deck.save();
        const saved = openPresentation(bytes, { fonts });
        try {
          const read = saved.readContent();
          if (!read.ok || read.slides.length !== 1 || !read.stories.some((story) => story.text === words)) {
            throw new Error("The saved poster did not match.");
          }
          const slide = saved.layoutSlide(0);
          const canvas = document.createElement("canvas");
          canvas.width = slide.width;
          canvas.height = slide.height;
          const context = canvas.getContext("2d");
          if (!context) throw new Error("Missing canvas.");
          await paintSlide(context, slide);
          signal.throwIfAborted();
          return { words, bytes, canvas };
        } finally {
          saved.dispose();
        }
      }
      size = Math.max(12, Math.floor(size * Math.min(0.9, fit * 0.97)));
    }
    throw new Error("Title does not fit.");
  } finally {
    deck.dispose();
  }
}
