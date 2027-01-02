import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { engineKind } from './engine';
import { initWasm, openPresentation, type PresentationHandle } from './loader';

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
