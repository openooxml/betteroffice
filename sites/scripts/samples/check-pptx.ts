import { initWasm, openPresentation } from '@betteroffice/pptx';
import { installed } from './compare.ts';
import type { Edit } from './pptx.ts';

export interface EngineRun {
  saved: Uint8Array;
  reopened: boolean;
  editFound: boolean;
  problem?: string;
}

export async function checkPptx(bytes: Uint8Array, edit: Edit): Promise<EngineRun> {
  await initWasm(installed('pptx', 'dist/generated/pptx_wasm_bg.wasm') as Uint8Array<ArrayBuffer>);
  const deck = openPresentation(bytes);
  const read = deck.readContent();
  if (!read.ok) throw new Error(read.failure.message);
  const slideId = deck.snapshot().slides[edit.slide - 1].id;
  const story = read.stories.find((item) => item.slideId === slideId && item.text.includes(edit.find));
  if (edit.kind === 'text' && !story) throw new Error(`No text “${edit.find}”`);
  const result = deck.applyEdits({
    expectVersion: read.version,
    steps: [
      edit.kind === 'notes'
        ? { op: 'setSlideNotes', target: { slideId }, text: edit.replace }
        : {
            op: 'replaceText',
            target: {
              kind: 'search',
              within: { slideId, shapeId: story!.shapeId, storyId: story!.storyId },
              text: edit.find,
            },
            text: edit.replace,
          },
    ],
  });
  if (!result.ok) {
    return { saved: bytes, reopened: false, editFound: false, problem: `Edit refused: ${result.failure.code}: ${result.failure.message}` };
  }
  const saved = deck.save();
  deck.dispose();
  const again = openPresentation(saved);
  const slide = again.snapshot().slides[edit.slide - 1];
  const content = again.readContent();
  const editFound =
    edit.kind === 'notes'
      ? slide.notes === edit.replace
      : content.ok &&
        content.stories.some((item) => item.slideId === slide.id && item.text.includes(edit.replace)) &&
        !content.stories.some((item) => item.slideId === slide.id && item.text.includes(edit.find));
  again.dispose();
  return { saved, reopened: true, editFound };
}
