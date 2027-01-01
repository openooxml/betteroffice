import type { DeckSnapshot, ProposalEdit } from "@betteroffice/pptx";
import type { PptxPluginContext, definePptxPlugin } from "@betteroffice/pptx-react";

const ink = "#100D0B";
const white = "#FFFFFF";
const emu = (inches: number) => Math.round(inches * 914400);

export function posterSelection(define: typeof definePptxPlugin, leavePoster: () => void) {
  let run: PptxPluginContext<null>["run"] | undefined;
  const plugin = define<null>({
    id: "poster",
    createState: () => null,
    initialize(context) {
      run = context.run;
      context.onCleanup(() => { run = undefined; });
    },
    onEvent(_, event) {
      if (event.type === "layout-change" && event.layout && event.layout.slide !== 1) leavePoster();
    },
  });

  async function select(snapshot: DeckSnapshot, name: string, version: string) {
    const slide = snapshot.slides[0];
    const shape = slide?.shapes.find((item) => item.name === name);
    if (!shape || !run) return false;
    let selected = false;
    await run(async ({ navigation }) => {
      const result = await navigation.selectShape(
        { slideId: slide.id, shapeId: shape.id },
        { expectVersion: version },
      );
      selected = result.ok;
    });
    return selected;
  }

  return { plugins: [plugin], select };
}

export function posterEdits(deck: DeckSnapshot): ProposalEdit[] {
  const slide = deck.slides[0];
  const arrow = slide?.shapes.find((shape) => shape.name === "Arrow");
  if (!arrow) throw new Error("The arrow is missing.");

  const narrow = deck.widthEmu === deck.heightEmu;
  const slideId = slide.id;
  const shapeId = arrow.id;
  const rect = (x: number, y: number, w: number, h: number) => ({
    x: emu(x + (narrow ? 0 : 10)),
    y: emu(y + (narrow ? 5 : 0)),
    width: emu(w),
    height: emu(h),
  });
  const add = (name: string, geometry: string, fill: string, box: ReturnType<typeof rect>): ProposalEdit => ({
    type: "addShape", slideId, draft: { name, geometry, fill, rect: box },
  });

  return [
    { type: "setSlideBackground", slideId, background: { type: "solid", color: { rgb: "FF5A1F" } } },
    { type: "setShapeFill", slideId, shapeId, color: ink },
    { type: "setShapeRect", slideId, shapeId, rect: rect(3.55, 0.55, 9.8, 7.9) },
    { type: "setShapeAdjust", slideId, shapeId, adjustments: { adj1: 0.64, adj2: 0.54 } },
    add("Top streak", "rect", ink, rect(1.7, 1.97, 1.43, 0.98)),
    add("Middle streak", "rect", ink, rect(1.05, 4.01, 2.08, 0.98)),
    add("Bottom streak", "rect", ink, narrow ? rect(0.56, 6.05, 2.57, 0.98) : rect(-0.74, 6.05, 3.87, 0.98)),
    add("Left eye", "ellipse", white, rect(4.34, 2.5, 2.85, 4)),
    add("Right eye", "ellipse", white, rect(7.32, 2.5, 2.85, 4)),
    add("Left pupil", "ellipse", ink, rect(5.58, 3.48, 1.44, 2.04)),
    add("Right pupil", "ellipse", ink, rect(8.56, 3.48, 1.44, 2.04)),
  ];
}

export const agent = "Studio";
export const note = "Make the arrow look alive.";
export const call = `await deck.propose(${JSON.stringify(agent)}, ${JSON.stringify(note)}, edits)`;
