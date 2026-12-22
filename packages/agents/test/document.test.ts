import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { attachDocx, openDocx, type DocxAgentDocument } from '../src';
import * as proposalSplices from '../src/proposal-splices';
import { fixture } from './fixture';

const opened: DocxAgentDocument[] = [];
async function open(extra: number | Uint8Array = 0) {
  const doc = await openDocx(typeof extra === 'number' ? await fixture(extra) : extra);
  opened.push(doc);
  return doc;
}
afterEach(() => { opened.splice(0).forEach(doc => doc.close()); });

const xmlText = (xml: string) => [...xml.matchAll(/<w:(?:t|delText)\b[^>]*>([^<]*)<\/w:(?:t|delText)>/g)].map(match => match[1]).join('');
const revisions = (xml: string, kind: 'ins' | 'del') => (xml.match(new RegExp(`<w:${kind}\\b[\\s\\S]*?<\\/w:${kind}>`, 'g')) ?? []).map(xmlText);

async function replacement(oldText: string, newText: string, tracked = true) {
  const zip = await JSZip.loadAsync(await fixture());
  const source = await zip.file('word/document.xml')!.async('string');
  zip.file('word/document.xml', source.replace('Executive summary', oldText));
  const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
  const [hit] = doc.grep({ query: oldText }).matches;
  const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText }] });
  await doc.accept(proposal.id, tracked ? { tracked: true, date: '2026-09-27T12:00:00Z' } : {});
  const saved = await JSZip.loadAsync(await doc.export());
  return { doc, ref: hit.ref, xml: await saved.file('word/document.xml')!.async('string') };
}

describe('grep, read, propose, export', () => {
  test('paginates a large document and returns exact contextual references', async () => {
    const doc = await open(1500);
    let cursor: string | undefined;
    const refs: string[] = [];
    do {
      const page = doc.grep({ query: 'risk assessment', limit: 100, cursor });
      expect(JSON.stringify(page).length).toBeLessThan(45000);
      for (const match of page.matches) {
        const p = doc.read(match.ref);
        expect(p.text.slice(match.start, match.end)).toBe(match.text);
        refs.push(match.ref);
      }
      cursor = page.nextCursor ?? undefined;
    } while (cursor);
    expect(refs.length).toBe(1500);
    expect(new Set(refs).size).toBe(1500);
    expect(doc.list({ headingsOnly: true }).items[0].text).toBe('Executive summary');
    expect(doc.grep({ query: 'Table target' }).matches).toHaveLength(1);
    expect(doc.grep({ query: 'Internal' }).matches).toHaveLength(1);
  });

  test('uses literal case-insensitive matching without regex interpretation', async () => {
    const doc = await open();
    expect(doc.grep({ query: 'project aurora' }).matches.length).toBe(2);
    expect(doc.grep({ query: 'project aurora', caseSensitive: true }).matches).toHaveLength(0);
    expect(doc.grep({ query: '.*' }).matches).toHaveLength(0);
    expect(() => doc.grep({ query: '' })).toThrow('query must');
    expect(() => doc.grep({ query: 'a', limit: -1 })).toThrow('limit must');
  });

  test('edits the selected repeated occurrence through a grep match ID', async () => {
    const doc = await open();
    const hits = doc.grep({ query: 'draft' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ match: hits[1].match, newText: 'approved' }] });
    await doc.accept(proposal.id);
    expect(doc.read(hits[0].ref).text).toBe('The forecast is draft; the appendix is approved.');
    expect(() => doc.propose({ author: 'test', edits: [{ match: hits[0].match, newText: 'stale' }] })).toThrow('changed');
    expect(() => doc.propose({ author: 'test', edits: [{ match: 'nonexistent', newText: 'wrong' }] })).toThrow('not the text to replace');
  });

  test('rejects U+FFFE and U+FFFF in proposed text', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'draft' }).matches;
    for (const newText of ['a\ufffeb', 'a\uffffb']) {
      expect(() => doc.propose({ author: 'test', edits: [{ match: hit.match, newText }] })).toThrow('control characters');
    }
  });

  test('preserves offsets across embeds and surrogate pairs', async () => {
    const doc = await open();
    const target = doc.session.paragraphs('body').find(p => p.text.startsWith('Before'))!;
    doc.session.insertImage({ story: 'body', paraId: target.paraId, offset: 6 }, { rId: 'rIdImage' });
    const [hit] = doc.grep({ query: 'After 😀' }).matches;
    expect(hit.start).toBe(7);
    const p = doc.read(hit.ref);
    expect(p.text).toContain('Before\ufffcAfter 😀');
    expect(doc.grep({ query: 'BeforeAfter' }).matches).toHaveLength(0);
    expect(() => doc.propose({ author: 'test', edits: [{ ...hit, oldText: '\ud83d', newText: 'x', start: 13 }] })).toThrow('Unicode');
    expect(() => doc.propose({ author: 'test', edits: [{ match: hit.match, newText: '\ud83d' }] })).toThrow('Unicode');
    const proposal = doc.propose({ author: 'test', edits: [{ ...hit, oldText: hit.text, newText: 'Updated 😀' }] });
    await doc.accept(proposal.id);
    expect(doc.read(hit.ref).text).toContain('Before\ufffcUpdated 😀');
  });

  test('exports a proposal without mutation and preserves formatting and untouched parts', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: '€4.2 million' }).matches;
    const before = doc.read(hit.ref);
    const proposal = doc.propose({ author: 'test-agent', note: 'Update revenue', edits: [{ ...hit, oldText: hit.text, newText: '€5.1 million' }] });
    const saved = await doc.export(proposal.id);
    expect(doc.read(hit.ref)).toEqual(before);
    expect(doc.review(proposal.id).status).toBe('pending');
    const zip = await JSZip.loadAsync(saved);
    expect(await zip.file('customXml/preserved.xml')!.async('string')).toBe('<payload>Keep these exact bytes.</payload>');
    expect(await zip.file('word/header1.xml')!.async('string')).toBe(await (await JSZip.loadAsync(await fixture())).file('word/header1.xml')!.async('string'));
    const reopened = await openDocx(saved);
    opened.push(reopened);
    const [changed] = reopened.grep({ query: '€5.1 million' }).matches;
    expect(changed).toBeDefined();
    const run = reopened.read(changed.ref).runs.find(run => run.start <= changed.start && run.end >= changed.end);
    expect(run?.formatting.bold).toBe(true);
    expect(run?.formatting.fontSizePt).toBe(11);
    expect(run?.formatting.fontSize).toBeUndefined();
    expect(JSON.stringify(run?.formatting)).toContain('0066AA');
    expect(await doc.verify(proposal.id)).toMatchObject({ reopened: true });
  });

  test('rejects ambiguous, stale, overlapping, invalid and protected edits without mutation', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'draft' }).matches;
    const before = doc.read(hit.ref);
    expect(() => doc.propose({ author: 'test', edits: [{ ref: hit.ref, revision: hit.revision, oldText: 'draft', newText: 'final' }] })).toThrow('more than once');
    expect(() => doc.propose({ author: 'test', edits: [{ ...hit, oldText: 'wrong', newText: 'final' }] })).toThrow('does not match');
    expect(() => doc.propose({ author: 'test', edits: [{ ...hit, oldText: 'draft', newText: 'final\nnext' }] })).toThrow('paragraph breaks');
    expect(() => doc.propose({ author: 'test', edits: [0, 1].map(() => ({ ...hit, oldText: 'draft', newText: 'final' })) })).toThrow('non-touching');
    const [embed] = doc.grep({ query: 'Before' }).matches;
    const target = doc.session.paragraphs('body').find(p => p.text.startsWith('Before'))!;
    doc.session.insertImage({ story: 'body', paraId: target.paraId, offset: 6 }, { rId: 'rIdImage' });
    const updated = doc.read(embed.ref);
    expect(() => doc.propose({ author: 'test', edits: [{ ...updated, start: 0, oldText: 'Before\ufffcAfter', newText: 'Removed' }] })).toThrow('embed');
    expect(doc.read(hit.ref)).toEqual(before);
    const proposal = doc.propose({ author: 'test', edits: [{ ...hit, oldText: 'draft', newText: 'final' }] });
    const p = doc.session.paragraphs(hit.story).find(p => p.text.includes('forecast'))!;
    doc.session.insertText({ story: hit.story, paraId: p.paraId, offset: 0 }, 'Changed ');
    expect(doc.review(proposal.id).staleRefs).toEqual([hit.ref]);
    await expect(doc.accept(proposal.id)).rejects.toThrow('changed');
    expect(() => doc.propose({ author: 'test', edits: [{ ...hit, oldText: 'draft', newText: 'final' }] })).toThrow('changed');
    expect(doc.reject(proposal.id).status).toBe('rejected');
  });

  test('accepts a batch as one undo step, isolated from prior and subsequent user edits', async () => {
    const doc = await open();
    const heading = doc.session.paragraphs('body')[0];
    const loc = { story: 'body', paraId: heading.paraId, offset: 0 };
    doc.session.insertText(loc, 'Prior ');
    const hits = doc.grep({ query: 'draft' }).matches;
    const proposal = doc.propose({ author: 'test', edits: hits.map(hit => ({ ...hit, oldText: hit.text, newText: 'approved' })) });
    await doc.accept(proposal.id);
    doc.session.insertText(loc, 'Later ');
    expect(doc.session.undo()).toBe(true);
    expect(doc.grep({ query: 'Later' }).matches).toHaveLength(0);
    expect(doc.grep({ query: 'approved' }).matches).toHaveLength(3);
    expect(doc.session.undo()).toBe(true);
    expect(doc.grep({ query: 'draft' }).matches).toHaveLength(2);
    expect(doc.grep({ query: 'Prior' }).matches).toHaveLength(1);
    expect(doc.session.redo()).toBe(true);
    expect(doc.grep({ query: 'draft' }).matches).toHaveLength(0);
  });

  test('inserts immediately after protected content without changing it', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'After 😀' }).matches;
    const before = doc.read(hit.ref);
    const proposal = doc.propose({ author: 'test', edits: [{ ...before, start: hit.start, oldText: '', newText: 'Inserted ' }] });
    await doc.accept(proposal.id);
    expect(doc.read(hit.ref).text).toBe(before.text.replace('After', 'Inserted After'));
    expect(doc.read(hit.ref).runs.filter(run => run.protected)).toEqual(before.runs.filter(run => run.protected));
    const target = doc.session.paragraphs('body')[0];
    doc.session.insertText({ story: 'body', paraId: target.paraId, offset: 0 }, 'Tracked', { name: 'Peer', date: '2026-09-27T12:00:00Z' });
    const heading = doc.list({ story: 'body' }).items[0];
    const revisions = doc.session.listRevisions();
    const next = doc.propose({ author: 'test', edits: [{ ...heading, start: 7, oldText: '', newText: ' Ordinary ' }] });
    await doc.accept(next.id);
    expect(doc.session.listRevisions()).toEqual(revisions);
    expect(doc.grep({ query: ' Ordinary ' }).matches).toHaveLength(1);
  });

  test('releases deleted identities and gives recreated paragraphs fresh references', async () => {
    const doc = await open();
    doc.session.createStory('temporary', 'Transient content');
    const [old] = doc.grep({ query: 'Transient content' }).matches;
    doc.session.deleteStory('temporary');
    expect(() => doc.read(old.ref)).toThrow('Paragraph missing');
    const identities = (doc as unknown as { identities: Map<string, unknown> }).identities;
    expect(identities.size).toBe(doc.overview().paragraphs);
    doc.session.createStory('temporary', 'Transient content');
    const [current] = doc.grep({ query: 'Transient content' }).matches;
    expect(current.ref).not.toBe(old.ref);
    expect(() => doc.propose({ author: 'test', edits: [{ match: old.match, newText: 'Changed' }] })).toThrow('Paragraph missing');
  });

  test('detects formatting and deletion changes, and permits unrelated edits', async () => {
    const doc = await open(1);
    const [hit] = doc.grep({ query: '€4.2 million' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ ...hit, oldText: hit.text, newText: '€5.1 million' }] });
    const tail = doc.session.paragraphs('body').at(-1)!;
    doc.session.insertText({ story: 'body', paraId: tail.paraId, offset: 0 }, 'Peer edit: ');
    await doc.accept(proposal.id);
    expect(doc.grep({ query: '€5.1 million' }).matches).toHaveLength(1);
    expect(doc.grep({ query: 'Peer edit:' }).matches).toHaveLength(1);
    const [newHit] = doc.grep({ query: '€5.1 million' }).matches;
    const next = doc.propose({ author: 'test', edits: [{ ...newHit, oldText: newHit.text, newText: '€6 million' }] });
    const target = doc.session.paragraphs('body').find(p => p.text.includes('€5.1'))!;
    doc.session.formatRange({ story: 'body', start: { paraId: target.paraId, offset: newHit.start }, end: { paraId: target.paraId, offset: newHit.end } }, { italic: true });
    await expect(doc.accept(next.id)).rejects.toThrow('changed');
  });

  test('batch applies against original offsets and supports tracked Word changes', async () => {
    const doc = await open();
    const hits = doc.grep({ query: 'draft' }).matches;
    const proposal = doc.propose({ author: 'GPT 6 Astra', edits: hits.map(hit => ({ ...hit, oldText: hit.text, newText: 'approved' })) });
    await doc.accept(proposal.id, { tracked: true, date: '2026-09-27T12:00:00Z' });
    expect(doc.session.listRevisions().length).toBeGreaterThan(0);
    const zip = await JSZip.loadAsync(await doc.export());
    const xml = await zip.file('word/document.xml')!.async('string');
    expect(xml).toContain('GPT 6 Astra');
    expect(xml).toContain('approved');
    expect(xml).toContain('w:del');
  });

  test('tracked accept inserts only appended text and preserves the original run text', async () => {
    const { xml } = await replacement('X', 'X tail');
    expect(revisions(xml, 'ins')).toEqual([' tail']);
    expect(revisions(xml, 'del')).toEqual([]);
    expect((xml.match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? []).map(xmlText)).toContain('X');
  });

  test('tracked accept inserts only prepended text', async () => {
    const { xml } = await replacement('X', 'tail X');
    expect(revisions(xml, 'ins')).toEqual(['tail ']);
    expect(revisions(xml, 'del')).toEqual([]);
    expect((xml.match(/<w:r\b[\s\S]*?<\/w:r>/g) ?? []).map(xmlText)).toContain('X');
  });

  test('tracked accept replaces only the changed middle word', async () => {
    const { xml } = await replacement('the red car', 'the blue car');
    expect(revisions(xml, 'del')).toEqual(['red']);
    expect(revisions(xml, 'ins')).toEqual(['blue']);
  });

  test('tracked accept trims shared text without splitting surrogate pairs or graphemes', async () => {
    for (const [oldText, newText, deleted, inserted] of [
      ['😀X', '😀X tail', '', ' tail'],
      ['😀 car', '😁 car', '😀', '😁'],
      ['X😀', 'Y🈀', 'X😀', 'Y🈀'],
      ['e\u0301 car', 'e\u0300 car', 'e\u0301', 'e\u0300'],
      ['👩\u200d💻 dev', '👩\u200d🔬 dev', '👩\u200d💻', '👩\u200d🔬'],
    ]) {
      const { xml } = await replacement(oldText, newText);
      expect(revisions(xml, 'del')).toEqual(deleted ? [deleted] : []);
      expect(revisions(xml, 'ins')).toEqual([inserted]);
      expect(xml).not.toMatch(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/);
    }
  });

  test('accepts replacing only a combining accent in a paragraph', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'Executive summary' }).matches;
    const { paraId } = doc.session.paragraphs('body')[0];
    doc.session.insertText({ story: 'body', paraId, offset: 0 }, 'e\u0301 ');
    const p = doc.read(hit.ref);
    const proposal = doc.propose({ author: 'test', edits: [{ ...p, start: 1, oldText: '\u0301', newText: '\u0300' }] });
    await doc.accept(proposal.id);
    expect(doc.read(p.ref).text).toBe('e\u0300 Executive summary');
  });

  test('direct accept trims shared text and exports the final text without revisions', async () => {
    for (const [oldText, newText] of [['X', 'X tail'], ['X', 'tail X'], ['the red car', 'the blue car'], ['aaa', 'aaaa']]) {
      const { doc, ref, xml } = await replacement(oldText, newText, false);
      expect(doc.read(ref).text).toBe(newText);
      expect(xmlText(xml.match(/<w:p\b[\s\S]*?<\/w:p>/)![0])).toBe(newText);
      expect(xml).not.toMatch(/<w:(ins|del)\b/);
    }
  });

  test('accept applies the stored proposal splices without recomputing them', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'Executive summary' }).matches;
    const split = spyOn(proposalSplices, 'spliceChange');
    try {
      const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText: 'EXECUTIVE SUMMARY' }] });
      expect(split).toHaveBeenCalledTimes(1);
      split.mockImplementation(() => { throw new Error('Recomputed proposal splices'); });
      await expect(doc.accept(proposal.id)).resolves.toMatchObject({ status: 'accepted' });
      expect(split).toHaveBeenCalledTimes(1);
      expect(doc.read(hit.ref).text).toBe('EXECUTIVE SUMMARY');
    } finally { split.mockRestore(); }
  });

  test('applying stored insertions checks the intervening text before making any edit', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'Executive summary' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText: 'START Executive summary END' }] });
    const held = doc['proposals'].get(proposal.id)!;
    expect(held.splices).toMatchObject([{ oldText: '' }, { oldText: '' }]);
    const draft = await doc['fork']();
    try {
      const { paraId } = draft.paragraphs('body')[0];
      draft.replaceRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 9 } }, 'Alternate');
      const before = draft.encodeState();
      await expect(Promise.resolve().then(() => doc['apply'](draft, held))).rejects.toMatchObject({ code: 'STALE_TARGET' });
      expect(draft.encodeState()).toEqual(before);
    } finally { draft.destroy(); }
  });

  test('applying a trimmed insertion checks the original context before making any edit', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: 'Executive summary' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText: 'Executive summary proposed' }] });
    const held = doc['proposals'].get(proposal.id)!;
    expect(held.splices).toMatchObject([{ oldText: '', newText: ' proposed' }]);
    const draft = await doc['fork']();
    try {
      const { paraId } = draft.paragraphs('body')[0];
      draft.replaceRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 9 } }, 'Alternate');
      const before = draft.encodeState();
      expect(() => doc['apply'](draft, held)).toThrow('Target text changed.');
      expect(draft.encodeState()).toEqual(before);
    } finally { draft.destroy(); doc.close(); }
  });

  test('direct accept inherits formatting at each splice and preserves untouched runs', async () => {
    const bold = (text: string) => `<w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r>`;
    const red = (text: string) => `<w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:t>${text}</w:t></w:r>`;
    const punctuation = '<w:r><w:rPr><w:i/></w:rPr><w:t>&#x21;</w:t></w:r>';
    const separator = '<w:r><w:t>&#x7C;</w:t></w:r>';
    const bracket = '<w:r><w:rPr><w:strike/></w:rPr><w:t>]</w:t></w:r>';
    const zip = await JSZip.loadAsync(await fixture());
    const source = await zip.file('word/document.xml')!.async('string');
    zip.file('word/document.xml', source
      .replace('<w:t>Project Aurora revenue is </w:t>', '<w:t xml:space="preserve">Project Aurora revenue is </w:t>')
      .replace('<w:r><w:t>Executive summary</w:t></w:r>', bold('Left?') + punctuation + red('old') + separator + bracket));
    const doc = await open(await zip.generateAsync({ type: 'uint8array' }));
    const [hit] = doc.grep({ query: 'Left?!old|]' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText: '(Left?!NEW|' }] });
    await doc.accept(proposal.id);
    expect(doc.read(hit.ref).text).toBe('(Left?!NEW|');
    const saved = await JSZip.loadAsync(await doc.export());
    const xml = await saved.file('word/document.xml')!.async('string');
    expect(xml).toContain(bold('(Left?') + punctuation + red('NEW') + separator + '</w:p>');
    expect(xml).not.toContain(bracket);
  });

  test('invalidates cursors after edits and releases attached sessions without destroying them', async () => {
    const doc = await open(50);
    const cursor = doc.grep({ query: 'Aurora', limit: 1 }).nextCursor!;
    expect(() => doc.grep({ query: 'different', cursor })).toThrow('Repeat grep');
    const p = doc.session.paragraphs('body')[0];
    doc.session.deleteRange({ story: 'body', start: { paraId: p.paraId, offset: 0 }, end: { paraId: p.paraId, offset: 1 } });
    expect(() => doc.grep({ query: 'Aurora', cursor })).toThrow('Repeat grep');
    const attached = attachDocx(doc.session);
    attached.close();
    expect(() => attached.overview()).toThrow('closed');
    expect(doc.overview().paragraphs).toBeGreaterThan(0);
  });

  test('rejects a target edited while asynchronous acceptance begins', async () => {
    const doc = await open();
    const [hit] = doc.grep({ query: '€4.2 million' }).matches;
    const proposal = doc.propose({ author: 'test', edits: [{ match: hit.match, newText: '€5.1 million' }] });
    const acceptance = doc.accept(proposal.id);
    const target = doc.session.paragraphs('body').find(p => p.text.includes('€4.2'))!;
    doc.session.insertText({ story: 'body', paraId: target.paraId, offset: 0 }, 'Concurrent: ');
    await expect(acceptance).rejects.toThrow('changed');
    expect(doc.grep({ query: '€5.1 million' }).matches).toHaveLength(0);
  });

  test('bounds long Unicode reads and discovers direct outline levels', async () => {
    const doc = await open();
    const target = doc.session.createStory('test:long', '😀'.repeat(9000));
    doc.session.setParagraphAttrs({ story: 'test:long', start: { paraId: target.paraId, offset: 0 }, end: { paraId: target.paraId, offset: 0 } }, { other: { outlineLevel: 2 } });
    const item = doc.list({ story: 'test:long' }).items[0];
    expect(item.headingLevel).toBe(3);
    const first = doc.read(item.ref, { length: 1 });
    expect(first.text).toBe('😀');
    expect(first.nextStart).toBe(2);
    const second = doc.read(item.ref, { start: first.nextStart!, length: 16000 });
    expect(second.text.length).toBe(16000);
    expect(second.nextStart).toBe(16002);
    expect(() => doc.read(item.ref, { start: 20000 })).toThrow('start must');
  });
});
