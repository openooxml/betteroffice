import { afterEach, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { openDocx, type DocxAgentDocument } from '../src';
import { commentFixture, editFixture } from './fixture';

const opened: DocxAgentDocument[] = [];
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

/** `bytes` with every linked part that Word gives a fixed name under another one. */
async function renamed(bytes: Uint8Array) {
  const zip = await JSZip.loadAsync(bytes), names: string[] = [];
  for (const kind of ['styles', 'numbering', 'settings', 'footnotes', 'comments', 'commentsExtended', 'commentsIds', 'commentsExtensible']) {
    const file = zip.file(`word/${kind}.xml`);
    if (!file) continue;
    zip.file(`word/${kind}7.xml`, await file.async('uint8array')).remove(`word/${kind}.xml`);
    for (const name of ['[Content_Types].xml', 'word/_rels/document.xml.rels']) {
      zip.file(name, (await zip.file(name)!.async('string')).replace(new RegExp(`(["/])${kind}\\.xml"`), `$1${kind}7.xml"`));
    }
    names.push(kind);
  }
  expect(names).toContain('styles');
  return zip.generateAsync({ type: 'uint8array' });
}

for (const [label, fixture] of [['no comments', editFixture], ['comments', commentFixture]] as const) {
  test(`a document with ${label} whose parts have other names takes a comment, and the check finds nothing lost`, async () => {
    const usual = await fixture();
    const [want, got] = await Promise.all([usual, await renamed(usual)].map(async bytes => {
      const doc = await openDocx(bytes);
      opened.push(doc);
      const match = doc.grep({ query: 'Revenue' }).matches[0];
      await doc.edit({ version: doc.list().version, edits: [{ op: 'add_comment', match: match.match, author: 'Editor', text: 'A new note.' }] });
      const report = await doc.verify();
      const saved = await JSZip.loadAsync(await doc.export());
      const { lost, unattributed } = (report as { structure: { lost: unknown[]; unattributed: unknown[] } }).structure;
      return { lost, unattributed, parts: Object.keys(saved.files).filter(name => !name.endsWith('/')).sort(), comments: (await saved.file('word/comments.xml')!.async('string')).match(/A new note\./g)?.length };
    }));
    expect(got).toEqual(want);
    expect(got.comments).toBe(1);
  });
}
