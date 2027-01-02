import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

type Parts = Record<string, Uint8Array>;
const MARK = [0xef, 0xbb, 0xbf];
/** A made document that holds notes, comments, a header, lists, changes, a picture, and bookmarks between paragraphs. */
const EVERY_PART = resolve(import.meta.dir, '__fixtures__/byte-order-mark/every-part.docx');

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(
  resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')
))), 30_000);

function write(session: YrsSession, paragraph: string, story = 'body') {
  const { paraId } = session.paragraphs(story).find(({ text }) => text.includes(paragraph))!;
  session.insertText({ story, paraId, offset: 2 }, 'x');
}

const EDITS: [name: string, edit: (session: YrsSession) => void][] = [
  ['a letter beside bookmarks', session => write(session, 'Second section')],
  ['a letter in the header', session => write(session, 'Head text', session.storyIds().find(story =>
    story.startsWith('hf:') && session.paragraphs(story)[0]!.text === 'Head text'))],
  ['a letter in a note', session => write(session, 'A note', 'fn:2')],
  ['accepted changes', session => {
    for (const revisionId of new Set(session.listRevisions().map(revision => revision.revisionId))) session.acceptChange({ revisionId });
  }],
  ['a wider page', session => session.setSectionProperties('final', { pageWidth: 15000 })],
];

const unmarked = (parts: Parts): Parts => Object.fromEntries(Object.entries(parts).map(([path, bytes]) =>
  [path, MARK.every((byte, at) => bytes[at] === byte) ? bytes.subarray(MARK.length) : bytes]));
const different = (left: Parts, right: Parts) => [...new Set([...Object.keys(left), ...Object.keys(right)])]
  .filter(path => !left[path] || !right[path] || Buffer.compare(left[path], right[path]) !== 0);

/** What `edit` saves, and the text of the body once that is opened again, with the mark in front of `marked`. */
async function saved(source: Parts, marked: readonly string[], edit: (session: YrsSession) => void) {
  const session = await createYrsSession({ clientId: 9700 }), again = await createYrsSession({ clientId: 9701 });
  try {
    session.openDocx(new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries(source).map(([path, bytes]) =>
      [path, marked.includes(path) ? new Uint8Array([...MARK, ...bytes]) : bytes])))), true);
    edit(session);
    const { bytes } = await saveYrsDocx(session, { updateModifiedDate: false });
    again.openDocx(bytes.slice(), true);
    return { parts: unmarked(unzipContainer(bytes)), text: again.paragraphs('body').map(({ text }) => text) };
  } finally {
    session.destroy();
    again.destroy();
  }
}

test('a byte order mark in front of a part changes nothing an edit saves', async () => {
  const source = unzipContainer(new Uint8Array(readFileSync(EVERY_PART)));
  const xml = Object.keys(source).filter(path => !path.endsWith('.png'));
  expect(xml).toHaveLength(23);
  const untouched = await saved(source, [], () => {});
  for (const [index, [name, edit]] of EDITS.entries()) {
    const plain = await saved(source, [], edit);
    expect(different(plain.parts, untouched.parts), `${name} changes a part`).not.toEqual([]);
    for (const marked of [...xml.filter((_, at) => at % EDITS.length === index).map(path => [path]), xml]) {
      const { parts, text } = await saved(source, marked, edit);
      expect(different(parts, plain.parts), `${name}, mark in ${marked}`).toEqual([]);
      expect(text, `${name}, mark in ${marked}`).toEqual(plain.text);
    }
  }
}, 30_000);
