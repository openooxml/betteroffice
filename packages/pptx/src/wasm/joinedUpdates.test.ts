import { beforeAll, expect, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import type { ShapeSnapshot } from '../types';
import { initWasm, openPresentation, type PresentationHandle } from './loader';
import { presentationApplyUpdates } from './recoveryUpdates';

const file = async (path: string) => new Uint8Array(await readFile(new URL(`../../../../${path}`, import.meta.url)));
const pixel = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0));

beforeAll(async () => { await initWasm(await file('packages/pptx/src/wasm/generated/pptx_wasm_bg.wasm')); });

const shapes = (handle: PresentationHandle): ShapeSnapshot[] => handle.snapshot().slides.flatMap((slide) => slide.shapes);
const story = (handle: PresentationHandle, at = 0) => shapes(handle).flatMap((shape) => shape.textStories)[at]!.id;
const slide = (handle: PresentationHandle, at = 0) => handle.snapshot().slides[at]!.id;

const EDITS: Record<string, (handle: PresentationHandle) => void> = {
  typed(handle) { [...'the quick brown fox 😀 é'].forEach((letter, at) => handle.insertText(story(handle), at, letter)); },
  undone(handle) {
    for (const letter of 'abc') { handle.insertText(story(handle), 0, letter); handle.addUndoBoundary(); }
    handle.undo(); handle.undo(); handle.redo(); handle.deleteText(story(handle), 0, 1);
  },
  pasted(handle) {
    handle.setStoryParagraphs(story(handle), Array.from({ length: 40 }, (_, at) => ({ runs: [{ text: `Line ${at} of the paste`, style: { bold: at % 2 === 0 } }] })));
    handle.insertParagraphBreak(story(handle), 4); handle.formatText(story(handle), 0, 9, { italic: true });
  },
  pictures(handle) {
    const rect = { x: 914400, y: 914400, width: 914400, height: 914400 };
    const { shapeId } = handle.addPicture(slide(handle), { name: 'Pixel', rect, contentType: 'image/png', mediaBase64: btoa(String.fromCharCode(...pixel)) });
    handle.moveShape(slide(handle), shapeId, 95250, 95250); handle.setShapeRotation(slide(handle), shapeId, 30);
  },
  slides(handle) {
    const { slideId } = handle.duplicateSlide(slide(handle), 1); handle.insertText(story(handle), 0, 'copied ');
    handle.moveSlide(slideId, 0); handle.setSlideNotes(slideId, 'Notes'); handle.deleteSlide(slide(handle, 1));
  },
  'a proposal open'(handle) {
    handle.propose('Writer', null, [{ type: 'setSlideNotes', slideId: slide(handle), text: 'Proposed' }]);
    handle.insertText(story(handle), 0, 'typed beside it ');
    const taken = handle.propose('Writer', null, [{ type: 'setSlideNotes', slideId: slide(handle), text: 'Taken' }]);
    handle.acceptProposal(taken.id);
  },
};

/** Every update of a session that edits, takes in what somebody else writes, and edits on. */
async function session(bytes: Uint8Array, edits: readonly ((handle: PresentationHandle) => void)[]) {
  const [mine, theirs] = [71, 72].map((clientId) => openPresentation(bytes, { clientId })) as [PresentationHandle, PresentationHandle];
  const updates: Uint8Array[] = [];
  mine.onUpdate((update) => { updates.push(update.slice()); });
  const foreign: Uint8Array[] = [];
  theirs.onUpdate((update) => { foreign.push(update.slice()); });
  for (const edit of edits) {
    edit(mine);
    theirs.insertText(story(theirs), 0, 'They wrote this. ');
    theirs.setSlideNotes(slide(theirs), 'Their notes');
    for (const update of foreign.splice(0)) mine.applyUpdate(update);
  }
  return { updates, mine, dispose() { mine.dispose(); theirs.dispose(); } };
}

function rebuilt(bytes: Uint8Array, apply: (handle: PresentationHandle) => void) {
  const handle = openPresentation(bytes, { clientId: 73 });
  try { apply(handle); return { saved: handle.save(), snapshot: handle.snapshot() }; } finally { handle.dispose(); }
}

async function tables(): Promise<Uint8Array> {
  const zip = await JSZip.loadAsync(await file('crates/pptx-render/tests/fixtures/table-basic.pptx'));
  const part = 'ppt/slides/slide1.xml';
  zip.file(part, (await zip.file(part)!.async('string')).replace(/ (gridSpan|rowSpan|hMerge|vMerge)="[^"]*"/gu, ''));
  return zip.generateAsync({ type: 'uint8array' });
}

function rowsAndColumns(handle: PresentationHandle): void {
  const at = [slide(handle), shapes(handle).find((shape) => (shape.graphic as { type?: string } | null)?.type === 'table')!.id] as const;
  handle.insertTableRow(...at, 0, 'after', ['New']); handle.insertTableColumn(...at, 0, 'before');
  handle.deleteTableRow(...at, 0); handle.undo(); handle.deleteTableColumn(...at, 0);
}

const all = [...Object.entries(EDITS).map(([name, edit]) => [name, [edit]] as const), ['all of it', Object.values(EDITS)] as const];
for (const [deck, open, cases] of [
  ['demo', () => file('apps/demo/public/betteroffice-demo.pptx'), all],
  ['comments', () => file('crates/pptx-edit/tests/fixtures/modern-comments.pptx'), all],
  ['table', tables, [['rows and columns', [rowsAndColumns]]]],
] as const) {
  for (const [name, edits] of cases) {
    test(`updates applied in one step make the file they make one by one: ${deck}, ${name}`, async () => {
      const bytes = await open();
      const { updates, mine, dispose } = await session(bytes, edits);
      try {
        expect(updates.length).toBeGreaterThan(2);
        const single = rebuilt(bytes, (handle) => { for (const update of updates) handle.applyUpdate(update); });
        const joined = rebuilt(bytes, (handle) => presentationApplyUpdates(handle, updates));
        expect(joined.snapshot).toEqual(single.snapshot);
        expect(Buffer.from(joined.saved).equals(Buffer.from(single.saved))).toBe(true);
        expect(joined.snapshot).toEqual(mine.snapshot());
        expect(Buffer.from(joined.saved).equals(Buffer.from(mine.save()))).toBe(true);
        expect(Buffer.from(joined.saved).equals(Buffer.from(bytes))).toBe(false);
      } finally { dispose(); }
    }, 60_000);
  }
}

test('refused updates leave the presentation as it was', async () => {
  const bytes = await file('apps/demo/public/betteroffice-demo.pptx');
  const { updates, dispose } = await session(bytes, [EDITS.typed!]);
  const handle = openPresentation(bytes, { clientId: 73 });
  try {
    const before = handle.version();
    expect(() => presentationApplyUpdates(handle, [...updates, Uint8Array.of(9, 9, 9)])).toThrow();
    expect(handle.version()).toBe(before);
    presentationApplyUpdates(handle, updates);
    expect(handle.version()).not.toBe(before);
  } finally { handle.dispose(); dispose(); }
});
