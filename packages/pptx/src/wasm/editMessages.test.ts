import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { engineKind } from './engine';
import type { StorySnapshot } from '../types';
import { initWasm, openPresentation, presentationStoryFormatting, type PresentationHandle } from './loader';

let deck: Uint8Array;
beforeAll(async () => {
  await initWasm();
  deck = readFileSync(new URL('../../../../apps/demo/public/betteroffice-demo.pptx', import.meta.url));
}, 30_000);

function withDeck<T>(run: (handle: PresentationHandle, storyId: string) => T): T {
  const handle = openPresentation(deck, { clientId: 7 });
  try {
    return run(handle, handle.snapshot().slides[0]!.shapes.find(({ textStories }) => textStories.length)!.textStories[0]!.id);
  } finally {
    handle.dispose();
  }
}
const textOf = (handle: PresentationHandle, storyId: string) =>
  handle.story(storyId).paragraphs.map(({ runs }) => runs.map(({ text }) => text).join('')).join('\n');
const shapeTarget = (handle: PresentationHandle) => {
  const slide = handle.snapshot().slides[0]!;
  const shape = slide.shapes.find(({ textStories }) => textStories.length) ?? slide.shapes[0]!;
  return { slideId: slide.id, shapeId: shape.id };
};
const onShape = (edit: (handle: PresentationHandle, target: ReturnType<typeof shapeTarget>) => unknown) =>
  (handle: PresentationHandle) => edit(handle, shapeTarget(handle));
const slideTarget = (handle: PresentationHandle) => handle.snapshot().slides[0]!.id;
const onSlide = (edit: (handle: PresentationHandle, slideId: string) => unknown) =>
  (handle: PresentationHandle) => edit(handle, slideTarget(handle));
const refusalOf = (edit: (handle: PresentationHandle, storyId: string) => unknown) => withDeck((handle, storyId) => {
  const before = handle.version();
  let refusal: unknown;
  try { edit(handle, storyId); } catch (error) { refusal = error; }
  expect(handle.version()).toBe(before);
  expect(refusal).toBeInstanceOf(Error);
  return (refusal as Error).message;
});
const wrong = (value: unknown) => value as never;

describe.skipIf(engineKind === 'native')('a command that its message cannot carry', () => {
  const PLACE = 'must be a whole number from 0 to 4294967295';
  const WHOLE = 'must be a whole number from -9007199254740991 to 9007199254740991';
  test.each<[string, (handle: PresentationHandle, storyId: string) => unknown]>([
    [`index ${PLACE}`, (h, id) => h.insertText(id, 1.5, 'x')],
    [`index ${PLACE}`, (h, id) => h.insertParagraphBreak(id, 2 ** 32)],
    [`start ${PLACE}`, (h, id) => h.deleteText(id, Number.NaN, 2)],
    [`end ${PLACE}`, (h, id) => h.formatText(id, 0, -1, {})],
    ['storyId is missing', (h) => h.deleteText(wrong(undefined), 0, 1)],
    ['storyId must be text', (h) => h.deleteText(wrong(null), 0, 1)],
    ['text holds half of a character', (h, id) => h.insertText(id, 0, 'a\ud83d')],
    ['style must be an object', (h, id) => h.insertText(id, 0, 'x', wrong(null))],
    ['style.bold must be true or false', (h, id) => h.insertTextProfiled(id, 0, 'x', wrong({ bold: 1 }))],
    ['patch.fontSizePt must be a number', (h, id) => h.formatText(id, 0, 1, wrong({ fontSizePt: '12' }))],
    ['alignment must be text', (h, id) => h.setParagraphAlignment(id, 0, 1, wrong(5))],
    ['bullet.type must be one of character, autoNumber, none', (h, id) => h.setParagraphBullet(id, 0, 1, wrong({ type: 'x' }))],
    ['bullet.scheme is missing', (h, id) => h.setParagraphBullet(id, 0, 1, wrong({ type: 'autoNumber' }))],
    ['paragraphs must be a list', (h, id) => h.setStoryParagraphs(id, wrong({}))],
    ['paragraphs.1.runs.0.text is missing', (h, id) => h.setStoryParagraphs(id, [{ runs: [] }, { runs: [wrong({})] }])],
    ['paragraphs.0.runs.0.style must be an object', (h, id) => h.setStoryParagraphs(id, [{ runs: [{ text: 'x', style: wrong(null) }] }])],
    ['slideId must be text', onShape((h, { shapeId }) => h.bringShapeToFront(wrong(null), shapeId))],
    ['shapeId is missing', onShape((h, { slideId }) => h.bringShapeToFront(slideId, wrong(undefined)))],
    ['slideId must be text', onShape((h, { shapeId }) => h.sendShapeToBack(wrong(5), shapeId))],
    ['shapeId must be text', onShape((h, { slideId }) => h.sendShapeToBack(slideId, wrong(null)))],
    ['slideId is missing', onShape((h, { shapeId }) => h.bringShapeForward(wrong(undefined), shapeId))],
    ['shapeId must be text', onShape((h, { slideId }) => h.bringShapeForward(slideId, wrong(5)))],
    ['slideId must be text', onShape((h, { shapeId }) => h.sendShapeBackward(wrong(null), shapeId))],
    ['shapeId is missing', onShape((h, { slideId }) => h.sendShapeBackward(slideId, wrong(undefined)))],
    [`x ${WHOLE}`, onShape((h, { slideId, shapeId }) => h.moveShape(slideId, shapeId, 1.5, 0))],
    [`y ${WHOLE}`, onShape((h, { slideId, shapeId }) => h.moveShape(slideId, shapeId, 0, wrong('0')))],
    [`width ${WHOLE}`, onShape((h, { slideId, shapeId }) => h.resizeShape(slideId, shapeId, 1.5, 1))],
    [`height ${WHOLE}`, onShape((h, { slideId, shapeId }) => h.resizeShape(slideId, shapeId, 1, wrong('1')))],
    ['rect must be an object', onShape((h, { slideId, shapeId }) => h.setShapeRect(slideId, shapeId, wrong(null)))],
    [`rect.width ${WHOLE}`, onShape((h, { slideId, shapeId }) => h.setShapeRect(slideId, shapeId, { x: 0, y: 0, width: 1.5, height: 1 }))],
    ['color must be text', onShape((h, { slideId, shapeId }) => h.setShapeFill(slideId, shapeId, wrong(5)))],
    ['slideId is missing', onShape((h, { shapeId }) => h.setShapeFill(wrong(undefined), shapeId, '#112233'))],
    ['stroke must be an object', onShape((h, { slideId, shapeId }) => h.setShapeStroke(slideId, shapeId, wrong(null)))],
    ['stroke.widthPt must be a number', onShape((h, { slideId, shapeId }) => h.setShapeStroke(slideId, shapeId, wrong({ widthPt: '2' })))],
    ['adjustments must be an object', onShape((h, { slideId, shapeId }) => h.setShapeAdjust(slideId, shapeId, wrong([])))],
    ['adjustments.adj1 must be a number', onShape((h, { slideId, shapeId }) => h.setShapeAdjust(slideId, shapeId, wrong({ adj1: '1' })))],
    ['degrees must be a number', onShape((h, { slideId, shapeId }) => h.setShapeRotation(slideId, shapeId, wrong('45')))],
    ['shapeId must be text', onShape((h, { slideId }) => h.setShapeRotation(slideId, wrong(null), 45))],
    ['slideId must be text', onShape((h, { shapeId }) => h.removeShape(wrong(null), shapeId))],
    ['shapeId is missing', onShape((h, { slideId }) => h.removeShape(slideId, wrong(undefined)))],
    ['shapeIds must be a list', onShape((h, { slideId }) => h.groupShapes(slideId, wrong({})))],
    ['shapeIds.0 must be text', onShape((h, { slideId, shapeId }) => h.groupShapes(slideId, [wrong(5), shapeId]))],
    ['slideId must be text', onShape((h, { shapeId }) => h.ungroupShapes(wrong(null), shapeId))],
    ['shapeId is missing', onShape((h, { slideId }) => h.ungroupShapes(slideId, wrong(undefined)))],
    [`index ${PLACE}`, (h) => h.insertSlide(1.5)],
    ['layoutPartPath must be text', (h) => h.insertSlideProfiled(0, wrong(5))],
    ['slideId must be text', (h) => h.duplicateSlide(wrong(null), 0)],
    [`toIndex ${PLACE}`, onSlide((h, slideId) => h.duplicateSlide(slideId, 2 ** 32))],
    ['slideId is missing', (h) => h.deleteSlide(wrong(undefined))],
    ['slideId must be text', (h) => h.deleteSlide(wrong(5))],
    ['slideId must be text', (h) => h.moveSlide(wrong(null), 0)],
    [`toIndex ${PLACE}`, onSlide((h, slideId) => h.moveSlide(slideId, 1.5))],
    ['layoutPartPath must be text', onSlide((h, slideId) => h.setSlideLayout(slideId, wrong(5)))],
    ['layoutPartPath is missing', onSlide((h, slideId) => h.setSlideLayout(slideId, wrong(undefined)))],
    ['mapping.0 must be a list', onSlide((h, slideId) => h.setSlideLayout(slideId, 'layout', Object.assign([], { 1: ['shape', '1'] })))],
    ['mapping.0.0 must be text', onSlide((h, slideId) => h.setSlideLayout(slideId, 'layout', [[wrong(null), '1']]))],
    ['mapping.0.0 holds half of a character', onSlide((h, slideId) => h.setSlideLayout(slideId, 'layout', [['a\ud83d', '1']]))],
    ['mapping.1.0 must be text', onSlide((h, slideId) => h.setSlideLayout(slideId, 'layout', [['shape', '1'], [wrong(5), '2']]))],
    ['slideId must be text', (h) => h.setSlideNotes(wrong(5), 'x')],
    ['text must be text', onSlide((h, slideId) => h.setSlideNotes(slideId, wrong(5)))],
    [`width ${WHOLE}`, (h) => h.setSlideSize(1.5, 6858000)],
    [`height ${WHOLE}`, (h) => h.setSlideSize(9144000, wrong('1'))],
    ['slideId is missing', (h) => h.setSlideHidden(wrong(undefined), true)],
    ['hidden must be true or false', onSlide((h, slideId) => h.setSlideHidden(slideId, wrong('true')))],
    ['slideIds.0 must be text', (h) => h.setSlideTransition([wrong(5)], null)],
    ['transition.effect.type must be one of none, cut, fade, push, wipe, split, other', onSlide((h, slideId) => h.setSlideTransition([slideId], wrong({ effect: { type: 'x' } })))],
    ['transition.other is not a known field', onSlide((h, slideId) => h.setSlideTransition([slideId], wrong({ effect: { type: 'fade' }, other: 1 })))],
    ['transition.effect.direction is not a known field', onSlide((h, slideId) => h.setSlideTransition([slideId], wrong({ effect: { type: 'fade', direction: 'up' } })))],
    ['slideId must be text', (h) => h.addComment(wrong(null), { author: 'Parity', text: 'x', created: '2025-01-01T00:00:00Z' })],
    [`xEmu ${WHOLE}`, onSlide((h, slideId) => h.addComment(slideId, { author: 'Parity', text: 'x', created: '2025-01-01T00:00:00Z', xEmu: 1.5 }))],
    ['commentId must be text', (h) => h.replyToComment(wrong(null), { author: 'Parity', text: 'x', created: '2025-01-01T00:00:00Z' })],
    ['author must be text', (h) => h.replyToComment('comment', { author: wrong(5), text: 'x', created: '2025-01-01T00:00:00Z' })],
    ['commentId must be text', (h) => h.setCommentPosition(wrong(null), { xEmu: 0, yEmu: 0 })],
    ['commentId is missing', (h) => h.setCommentPosition(wrong(undefined), { xEmu: 0, yEmu: 0 })],
    ['commentId must be text', (h) => h.setCommentStatus(wrong(5), true)],
    ['resolved must be true or false', (h) => h.setCommentStatus('comment', wrong('true'))],
    ['commentId must be text', (h) => h.removeComment(wrong(null))],
    ['commentId is missing', (h) => h.removeComment(wrong(undefined))],
    ['flavor must be one of legacy, modern', (h) => h.setCommentFlavor(wrong('unknown'))],
    ['flavor is missing', (h) => h.setCommentFlavor(wrong(undefined))],
    [`draft.rect.width ${WHOLE}`, onSlide((h, slideId) => h.addTextBox(slideId, { name: 'Box', rect: { x: 0, y: 0, width: 1.5, height: 500000 }, text: 'x', style: {} }))],
    ['draft.textInsets.other is not a known field', onSlide((h, slideId) => h.addTextBox(slideId, wrong({ name: 'Box', rect: { x: 0, y: 0, width: 1000000, height: 500000 }, text: 'x', style: {}, textInsets: { other: 1 } })))],
    [`draft.rect.height ${WHOLE}`, onSlide((h, slideId) => h.addShape(slideId, { name: 'Shape', geometry: 'ellipse', rect: { x: 0, y: 0, width: 1000000, height: wrong('1') }, fill: '#123456' }))],
    ['slideId must be text', (h) => h.addShape(wrong(null), { name: 'Shape', geometry: 'ellipse', rect: { x: 0, y: 0, width: 1000000, height: 500000 } })],
    [`draft.from.x ${WHOLE}`, onSlide((h, slideId) => h.addLine(slideId, { from: { x: 1.5, y: 0 }, to: { x: 1000000, y: 500000 } }))],
    ['draft.from.z is not a known field', onSlide((h, slideId) => h.addLine(slideId, { from: wrong({ x: 0, y: 0, z: 1 }), to: { x: 1000000, y: 500000 } }))],
    ['draft.to.z is not a known field', onSlide((h, slideId) => h.addLine(slideId, { from: { x: 0, y: 0 }, to: wrong({ x: 1000000, y: 500000, z: 1 }) }))],
    ['draft.other is not a known field', onSlide((h, slideId) => h.addLine(slideId, wrong({ from: { x: 0, y: 0 }, to: { x: 1000000, y: 500000 }, other: 1 })))],
    ['name must be text', onSlide((h, slideId) => h.addPicture(slideId, { name: wrong(5), rect: { x: 0, y: 0, width: 1000000, height: 500000 }, contentType: 'image/png', mediaBase64: 'AA==' }))],
    [`rect.x ${WHOLE}`, onSlide((h, slideId) => h.addPicture(slideId, { name: 'Picture', rect: { x: 1.5, y: 0, width: 1000000, height: 500000 }, contentType: 'image/png', mediaBase64: 'AA==' }))],
    [`draft.rows ${PLACE}`, onSlide((h, slideId) => h.addTable(slideId, { name: 'Table', rect: { x: 0, y: 0, width: 1000000, height: 500000 }, rows: 1.5, columns: 2 }))],
    ['draft.other is not a known field', onSlide((h, slideId) => h.addTable(slideId, wrong({ name: 'Table', rect: { x: 0, y: 0, width: 1000000, height: 500000 }, rows: 1, columns: 1, other: 1 })))],
    [`index ${PLACE}`, onShape((h, { slideId, shapeId }) => h.insertTableRow(slideId, shapeId, 1.5, 'after'))],
    ['position must be one of before, after', onShape((h, { slideId, shapeId }) => h.insertTableRow(slideId, shapeId, 0, wrong('middle')))],
    [`index ${PLACE}`, onShape((h, { slideId, shapeId }) => h.deleteTableRow(slideId, shapeId, 2 ** 32))],
    ['shapeId must be text', onShape((h, { slideId }) => h.deleteTableRow(slideId, wrong(null), 0))],
    [`index ${PLACE}`, onShape((h, { slideId, shapeId }) => h.insertTableColumn(slideId, shapeId, 1.5, 'after'))],
    ['width must be one of split, copy', onShape((h, { slideId, shapeId }) => h.insertTableColumn(slideId, shapeId, 0, 'after', [], wrong('wide')))],
    ['slideId must be text', onShape((h, { shapeId }) => h.deleteTableColumn(wrong(null), shapeId, 0))],
    [`index ${PLACE}`, onShape((h, { slideId, shapeId }) => h.deleteTableColumn(slideId, shapeId, -1))],
    ['storyId must be text', (h) => h.story(wrong(null))],
    ['shapeId must be text', onShape((h, { slideId }) => presentationStoryFormatting(h, { slideId, shapeId: wrong(5), storyId: 'x' }))],
    [`index ${PLACE}`, onShape((h, { slideId, shapeId }) => h.checkTableEdit('deleteTableRow', slideId, shapeId, -1))],
    [`index ${PLACE}`, (h, id) => h.anchorCaret(id, 1.5)],
    [`index ${PLACE}`, (h, id) => h.anchorCaret(id, Number.NaN)],
    ['storyId is missing', (h) => h.anchorCaret(wrong(undefined), 0)],
    ['storyId holds half of a character', (h) => h.anchorCaret('a\ud83d', 0)],
    ['position must be text', (h, id) => h.resolveCaretAnchor({ storyId: id, position: wrong(null) })],
  ])('is refused and changes nothing: %s', (message, edit) => {
    expect(refusalOf(edit)).toBe(message);
  });

  test('the paragraphs of a story are refused with a field nobody knows, a style is not', () => {
    const run = { text: 'x', style: wrong({ bold: true, other: 1 }) };
    expect(refusalOf((h, id) => h.setStoryParagraphs(id, [wrong({ runs: [run], other: 1 })]))).toBe('paragraphs.0.other is not a known field');
    expect(refusalOf((h, id) => h.setStoryParagraphs(id, [{ runs: [run, wrong({ text: 'x', other: null })] }])))
      .toBe('paragraphs.0.runs.1.other is not a known field');
    expect(refusalOf((h, id) => h.setStoryParagraphs(id, [wrong({ runs: [run], '': 1 })]))).toBe('paragraphs.0. is not a known field');
    withDeck((h, id) => expect(h.setStoryParagraphs(id, [wrong({ runs: [run], other: undefined })]).paragraphs[0]!.runs[0]!.style.bold).toBe(true));
  });
});

test('the engine refuses in its own words', () => {
  expect(refusalOf((h) => h.deleteText('missing', 0, 1))).toBe('story "missing" was not found');
  expect(refusalOf((h, id) => h.insertText(id, 100_000, 'x'))).toMatch(/^index 100000 is outside length \d+$/);
});

test('null and a number that is none leave a style as it is', () => withDeck((handle, storyId) => {
  handle.formatText(storyId, 0, 3, { bold: true, fontSizePt: 10.1, strike: 'sngStrike' });
  handle.formatText(storyId, 0, 3, wrong({ bold: null, fontSizePt: Number.NaN, strike: null, italic: true }));
  expect(handle.story(storyId).paragraphs[0]!.runs[0]!.style)
    .toMatchObject({ bold: true, fontSizePt: 10.1, strike: 'sngStrike', italic: true });
}));

describe('arguments as JSON text reads them', () => {
  const style = (fields: object) => wrong(fields);

  test('an object is sent as its toJSON gives it, a wrapped text as text', () => withDeck((handle, storyId) => {
    handle.insertText(storyId, 0, wrong(new String('wrapped ')), style({ bold: false, toJSON: () => ({ bold: true }) }));
    expect(textOf(handle, storyId)).toStartWith('wrapped ');
    expect(handle.story(storyId).paragraphs[0]!.runs[0]!.style.bold).toBe(true);
    const paragraph = (fields: object) => wrong({ runs: 'raw', toJSON: () => fields, at: () => 0 });
    expect(handle.setStoryParagraphs(storyId, [paragraph({ runs: [{ text: 'converted' }] })]).paragraphs).toHaveLength(1);
    expect(() => handle.setStoryParagraphs(storyId, [paragraph({ runs: [], other: 1 })])).toThrow(/other/);
    expect(textOf(handle, storyId)).toBe('converted');
  }));

  test('each field is read once, and an edit made meanwhile stands before the command', () => withDeck((handle, storyId) => {
    let reads = 0;
    const seen: string[] = [], before = textOf(handle, storyId);
    handle.onUpdate(() => seen.push(textOf(handle, storyId)));
    handle.insertText(storyId, 0, 'A', { get bold() { reads += 1; handle.insertText(storyId, 0, 'B'); return true; } });
    expect(reads).toBe(1);
    expect(textOf(handle, storyId)).toBe(`AB${before}`);
    expect(new Set(seen)).toEqual(new Set([`AB${before}`]));
  }));

  test('what throws while it is read ends the command, and so does what has no JSON', () => {
    const own = new Error('my own'), once = () => {
      let reads = 0;
      return style({ get bold() { reads += 1; if (reads === 1) throw own; return true; } });
    };
    expect(refusalOf((h, id) => h.insertText(id, 0, 'x', once()))).toBe('my own');
    expect(refusalOf((h, id) => h.insertText(id, 0, 'x', style({ bold: true, other: 1n })))).toMatch(/BigInt/);
    const round: Record<string, unknown> = { bold: true };
    round.self = round;
    expect(refusalOf((h, id) => h.insertText(id, 0, 'x', style(round)))).toMatch(/cyclic|circular/i);
  });

  test('negative zero is saved as zero', () => {
    const saved = (size: number) => withDeck((handle, storyId) => {
      handle.formatText(storyId, 0, 3, { baselinePct: size, spacingPt: size });
      return handle.save();
    });
    expect(Buffer.compare(saved(-0), saved(0))).toBe(0);
  });
});

test.skipIf(engineKind === 'native')('a command is run also when the clock of its times gives no number', () => {
  const clock = spyOn(performance, 'now').mockReturnValue(Number.NaN);
  try {
    withDeck((handle, storyId) => {
      const { receipt, profile } = handle.insertTextProfiled(storyId, 0, 'x');
      expect(receipt).toEqual({ storyId, start: 0, end: 1, text: 'x' });
      expect(profile).toEqual({ parseMs: null, applyMs: null, serializeMs: null } as never);
    });
  } finally {
    clock.mockRestore();
  }
});

test('a receipt has the fields of a receipt, in their order', () => withDeck((handle, storyId) => {
  const receipt = handle.insertText(storyId, 0, 'שלום 🙂');
  expect(JSON.stringify(receipt)).toBe(JSON.stringify({ storyId, start: 0, end: 7, text: 'שלום 🙂' }));
  for (const profiled of [handle.deleteTextProfiled(storyId, 0, 7), handle.insertTextProfiled(storyId, 0, 'x')]) {
    expect(Object.keys(profiled)).toEqual(['receipt', 'profile']);
    expect(Object.entries(profiled.profile).map(([name, time]) => [name, typeof time]))
      .toEqual([['parseMs', 'number'], ['applyMs', 'number'], ['serializeMs', 'number']]);
  }
  const story = handle.setStoryParagraphs(storyId, [{ alignment: 'ctr', runs: [{ text: 'a', style: { italic: true } }] }]);
  expect(JSON.stringify(story)).toBe(JSON.stringify(handle.story(storyId)));
}));

test('the receipts of the shape commands have the fields of their receipts, in their order', () => {
  const targetOf = (handle: PresentationHandle, storyId: string) => {
    const slide = handle.snapshot().slides[0]!;
    const shape = slide.shapes.find(({ textStories }) => textStories.some(({ id }) => id === storyId))!;
    return { slide, shape, index: slide.shapes.indexOf(shape) };
  };
  withDeck((handle, storyId) => {
    const { slide, shape, index } = targetOf(handle, storyId);
    expect(JSON.stringify(handle.bringShapeToFront(slide.id, shape.id)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, fromIndex: index, toIndex: slide.shapes.length - 1 }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape, index } = targetOf(handle, storyId);
    expect(JSON.stringify(handle.sendShapeToBack(slide.id, shape.id)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, fromIndex: index, toIndex: 0 }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape, index } = targetOf(handle, storyId);
    expect(JSON.stringify(handle.bringShapeForward(slide.id, shape.id)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, fromIndex: index, toIndex: Math.min(index + 1, slide.shapes.length - 1) }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape, index } = targetOf(handle, storyId);
    expect(JSON.stringify(handle.sendShapeBackward(slide.id, shape.id)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, fromIndex: index, toIndex: Math.max(index - 1, 0) }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    const before = { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
    expect(JSON.stringify(handle.moveShape(slide.id, shape.id, shape.x + 111, shape.y + 222)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before, after: { ...before, x: shape.x + 111, y: shape.y + 222 } }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    const before = { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
    expect(JSON.stringify(handle.resizeShape(slide.id, shape.id, shape.width + 333, shape.height + 444)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before, after: { ...before, width: shape.width + 333, height: shape.height + 444 } }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    const before = { x: shape.x, y: shape.y, width: shape.width, height: shape.height };
    const rect = { x: 914400, y: 1828800, width: 2743200, height: 914400 };
    expect(JSON.stringify(handle.setShapeRect(slide.id, shape.id, rect)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before, after: rect }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    handle.setShapeFill(slide.id, shape.id, '#112233');
    expect(JSON.stringify(handle.setShapeFill(slide.id, shape.id, '#3367D6')))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before: '#112233', after: '#3367D6' }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    handle.setShapeStroke(slide.id, shape.id, { color: '#112233', widthPt: 2 });
    expect(JSON.stringify(handle.setShapeStroke(slide.id, shape.id, { color: '#445566', widthPt: 3 })))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before: { color: '#112233', widthPt: 2 }, after: { color: '#445566', widthPt: 3 } }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    handle.setShapeAdjust(slide.id, shape.id, { adj: 0.1 });
    expect(JSON.stringify(handle.setShapeAdjust(slide.id, shape.id, { adj: 0.25 })))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before: { adj: 0.1 }, after: { adj: 0.25 } }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape } = targetOf(handle, storyId);
    handle.setShapeRotation(slide.id, shape.id, 10);
    expect(JSON.stringify(handle.setShapeRotation(slide.id, shape.id, 30)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, before: 10, after: 30 }));
  });
  withDeck((handle, storyId) => {
    const { slide, shape, index } = targetOf(handle, storyId);
    expect(JSON.stringify(handle.removeShape(slide.id, shape.id)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.id, index }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    const [first, second] = slide.shapes;
    const group = handle.groupShapes(slide.id, [first!.id, second!.id]);
    expect(JSON.stringify(group))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: group.shapeId, index: Math.max(slide.shapes.indexOf(first!), slide.shapes.indexOf(second!)) + 1 - 2 }));
    expect(JSON.stringify(handle.ungroupShapes(slide.id, group.shapeId)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: group.shapeId, shapeIds: [first!.id, second!.id] }));
  });
});

test('a transition to no effect takes the fields of the effect before it', () => withDeck((handle) => {
  const { id } = handle.snapshot().slides[0]!;
  handle.setSlideTransition([id], { effect: { type: 'push', direction: 'up' } });
  const { after } = handle.setSlideTransition([id], wrong({ effect: { type: 'none', direction: 'up' }, advanceAfterMs: 4000 }));
  expect(after).toMatchObject({ effect: { type: 'none' }, advanceAfterMs: 4000 });
  expect(after!.effect).toEqual({ type: 'none' });
}));

test('the receipts of the added shape and table commands have the fields of their receipts, in their order', () => {
  const rect = { x: 914400, y: 1828800, width: 2743200, height: 914400 };
  const mediaBase64 = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg==';
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    const index = () => handle.snapshot().slides[0]!.shapes.length;
    let at = index();
    const box = handle.addTextBox(slide.id, { name: 'Box', rect, text: 'x', style: {} });
    expect(JSON.stringify(box)).toBe(JSON.stringify({ slideId: slide.id, shapeId: box.shapeId, index: at }));
    expect(Object.keys(handle.addTextBoxProfiled(slide.id, { name: 'Box', rect, text: 'x', style: {} }))).toEqual(['receipt', 'profile']);
    at = index();
    const shape = handle.addShape(slide.id, { name: 'Shape', geometry: 'ellipse', rect, fill: '#123456' });
    expect(JSON.stringify(shape)).toBe(JSON.stringify({ slideId: slide.id, shapeId: shape.shapeId, index: at }));
    at = index();
    const line = handle.addLine(slide.id, { name: 'Line', from: { x: 0, y: 0 }, to: { x: 1000000, y: 500000 } });
    expect(JSON.stringify(line)).toBe(JSON.stringify({ slideId: slide.id, shapeId: line.shapeId, index: at }));
    at = index();
    const picture = handle.addPicture(slide.id, { name: 'Picture', rect, contentType: 'image/png', mediaBase64 });
    expect(JSON.stringify(picture)).toBe(JSON.stringify({ slideId: slide.id, shapeId: picture.shapeId, index: at }));
    at = index();
    const table = handle.addTable(slide.id, { name: 'Table', rect, rows: 2, columns: 2 });
    expect(JSON.stringify(table)).toBe(JSON.stringify({ slideId: slide.id, shapeId: table.shapeId, index: at }));
    const row = handle.insertTableRow(slide.id, table.shapeId, 0, 'after', ['New']);
    expect(JSON.stringify(row))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: table.shapeId, rowCount: 3, columnCount: 2, newCellRefs: row.newCellRefs }));
    const column = handle.insertTableColumn(slide.id, table.shapeId, 0, 'after', ['New']);
    expect(JSON.stringify(column))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: table.shapeId, rowCount: 3, columnCount: 3, newCellRefs: column.newCellRefs }));
    expect(JSON.stringify(handle.deleteTableRow(slide.id, table.shapeId, 0)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: table.shapeId, rowCount: 2, columnCount: 3, newCellRefs: [] }));
    expect(JSON.stringify(handle.deleteTableColumn(slide.id, table.shapeId, 0)))
      .toBe(JSON.stringify({ slideId: slide.id, shapeId: table.shapeId, rowCount: 2, columnCount: 2, newCellRefs: [] }));
  });
});

test('undo, redo and an update answer with the deck as a snapshot shows it', () => withDeck((handle, storyId) => {
  const deck = (applied: boolean) => JSON.stringify({ applied, snapshot: handle.snapshot() });
  handle.insertText(storyId, 0, 'x');
  expect(JSON.stringify(handle.undo())).toBe(deck(true));
  expect(JSON.stringify(handle.redo())).toBe(deck(true));
  expect(JSON.stringify(handle.redo())).toBe(deck(false));
  const { receipt, profile, ...others } = handle.undoProfiled();
  expect(others).toEqual({});
  expect(JSON.stringify(receipt)).toBe(deck(true));
  expect(Object.entries(profile).map(([name, time]) => [name, typeof time]))
    .toEqual([['undoMs', 'number'], ['snapshotMs', 'number'], ['serializeMs', 'number']]);
  const update = handle.encodeStateAsUpdate();
  withDeck((other) => expect(JSON.stringify(other.applyUpdate(update))).toBe(JSON.stringify(other.snapshot())));
}));

test('the receipts of the slide and comment commands have the fields of their receipts, in their order', () => {
  withDeck((handle) => {
    const inserted = handle.insertSlide(1);
    expect(JSON.stringify(inserted))
      .toBe(JSON.stringify({ slideId: inserted.slideId, fromIndex: null, toIndex: 1 }));
    expect(Object.keys(handle.insertSlideProfiled(2))).toEqual(['receipt', 'profile']);
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    const duplicated = handle.duplicateSlide(slide.id, 2);
    expect(JSON.stringify(duplicated))
      .toBe(JSON.stringify({ slideId: duplicated.slideId, fromIndex: null, toIndex: 2 }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[1]!;
    expect(JSON.stringify(handle.deleteSlide(slide.id)))
      .toBe(JSON.stringify({ slideId: slide.id, fromIndex: 1, toIndex: null }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[1]!;
    expect(JSON.stringify(handle.moveSlide(slide.id, 0)))
      .toBe(JSON.stringify({ slideId: slide.id, fromIndex: 1, toIndex: 0 }));
  });
  withDeck((handle) => {
    const before = handle.snapshot();
    const size = { width: before.widthEmu, height: before.heightEmu };
    expect(JSON.stringify(handle.setSlideSize(9144000, 6858000)))
      .toBe(JSON.stringify({ before: size, after: { width: 9144000, height: 6858000 } }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    handle.setSlideHidden(slide.id, true);
    expect(JSON.stringify(handle.setSlideHidden(slide.id, false)))
      .toBe(JSON.stringify({ slideId: slide.id, before: true, after: false }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    handle.setSlideTransition([slide.id], { effect: { type: 'fade' } });
    expect(JSON.stringify(handle.setSlideTransition([slide.id], null)))
      .toBe(JSON.stringify({ changedSlides: [slide.id], after: null }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    expect(handle.setSlideNotes(slide.id, 'Notes')).toBeUndefined();
    expect(handle.setSlideLayout(slide.id, slide.layoutPartPath!)).toBeUndefined();
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    const root = handle.addComment(slide.id, {
      author: 'Parity', initials: 'P', text: 'Root', created: '2025-01-01T00:00:00Z', xEmu: 31750, yEmu: 63500,
    });
    expect(JSON.stringify(root))
      .toBe(JSON.stringify({ commentId: root.commentId, slideId: slide.id, parentId: null, resolved: false }));
    const reply = handle.replyToComment(root.commentId, {
      author: 'Parity', initials: 'P', text: 'Reply', created: '2025-01-01T00:00:00Z',
    });
    expect(JSON.stringify(reply))
      .toBe(JSON.stringify({ commentId: reply.commentId, slideId: slide.id, parentId: root.commentId, resolved: false }));
    expect(JSON.stringify(handle.setCommentPosition(root.commentId, { xEmu: 95250, yEmu: 127000 })))
      .toBe(JSON.stringify({ commentId: root.commentId, slideId: slide.id, parentId: null, resolved: false }));
    expect(JSON.stringify(handle.removeComment(reply.commentId)))
      .toBe(JSON.stringify({ commentId: reply.commentId, slideId: slide.id, parentId: root.commentId, resolved: false }));
  });
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    expect(JSON.stringify(handle.setCommentFlavor('modern'))).toBe(JSON.stringify('modern'));
    const root = handle.addComment(slide.id, {
      author: 'Parity', initials: 'P', text: 'Root', created: '2025-01-01T00:00:00Z',
    });
    expect(JSON.stringify(handle.setCommentStatus(root.commentId, true)))
      .toBe(JSON.stringify({ commentId: root.commentId, slideId: slide.id, parentId: null, resolved: true }));
  });
});

test('a stroke width that is null, a number that is none and no width give the same receipt', () => {
  const receiptOf = (stroke: unknown) => withDeck((handle) => {
    const { slideId, shapeId } = shapeTarget(handle);
    return handle.setShapeStroke(slideId, shapeId, wrong(stroke));
  });
  const fromNull = receiptOf({ widthPt: null });
  expect(receiptOf({ widthPt: Number.NaN })).toEqual(fromNull);
  expect(receiptOf({})).toEqual(fromNull);
});

test('a story with its formatting has the paragraphs, the texts and the length of the story alone', () => {
  const texts = ({ id, length, paragraphs }: StorySnapshot) => ({ id, length, paragraphs: paragraphs.map(({ id, runs }) => [id, runs.map(({ text }) => text).join('')]) });
  withDeck((handle) => {
    let compared = 0;
    for (const slide of handle.snapshot().slides) for (const shape of slide.shapes) for (const { id } of shape.textStories) {
      handle.insertText(id, 0, 'א 🙂');
      handle.insertParagraphBreak(id, 2);
      expect(texts(presentationStoryFormatting(handle, { slideId: slide.id, shapeId: shape.id, storyId: id }))).toEqual(texts(handle.story(id)));
      compared += 1;
    }
    expect(compared).toBeGreaterThan(10);
  });
});

test('a story and the comments answer as the deck shows them', () => {
  withDeck((handle) => {
    const slide = handle.snapshot().slides[0]!;
    handle.addComment(slide.id, { author: 'Ada', initials: 'A', text: 'Root', created: '2025-01-01T00:00:00Z' });
    const { comments, slides } = handle.snapshot();
    expect(JSON.stringify(handle.comments())).toBe(JSON.stringify(comments));
    const stories = slides.flatMap(({ shapes }) => shapes.flatMap(({ textStories }) => textStories));
    expect(stories.length).toBeGreaterThan(3);
    for (const story of stories) expect(JSON.stringify(handle.story(story.id))).toBe(JSON.stringify(story));
  });
});
