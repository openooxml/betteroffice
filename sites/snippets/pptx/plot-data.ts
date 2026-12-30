import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";

export default async function plotNextBar(editor: PptxAsyncEditorApi) {
  const deck = await editor.handleAsync();
  const { slides } = await deck.snapshot();
  const slide = slides.find((s) => s.shapes.some((item) => item.name === "Baseline"));
  const axis = slide?.shapes.find((item) => item.name === "Baseline");
  if (!slide || !axis) return "The plot is missing from this deck.";
  if (!(await editor.goToSlide(slides.indexOf(slide) + 1))) return "Could not open the plot.";

  const next = [4, 7];
  const names = slide.shapes.map((shape) => shape.name);
  const i = next.findIndex((_, index) => !names.includes(`Bar ${index + 5}`));
  if (i < 0) return "Both new bars are in the deck.";

  const inch = (n: number) => Math.round(n * 914400);
  const width = inch(1.78);
  const height = inch(next[i]);
  const x = axis.x + inch(2.05 * (i + 4));
  const y = axis.y - height;
  return await deck.addShape(slide.id, {
    name: `Bar ${i + 5}`, geometry: "rect", rect: { x, y, width, height },
    fill: i === 1 ? "#FF5A1F" : "#100D0B",
  });
}
