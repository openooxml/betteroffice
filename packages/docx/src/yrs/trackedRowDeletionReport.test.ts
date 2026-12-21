import { afterEach, beforeAll, expect, test } from 'bun:test';
import { markHeaderFooterAlias } from '../docx/headerFooterAliasProjection';
import { toBytes } from '../docx/rezip/parts';
import { createEditSession } from '../wasm/edit';
import { rezipContainer, unzipContainer } from '../wasm/opc';
import { DirtyProjectionStories, editorSaveStructureDropped, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, ownProjectedParagraphs, saveYrsDocx, yrsToDocument, type YrsSession } from './index';
import { preloadEngines } from './renderPngTestSupport';
import { saveResidentDocument, type ResidentSaveRecord } from './residentSave';
import { captureSessionSave, writeSessionSave } from './saveYrsDocx';
import { wrapOpenedEditSession } from './yrsSessionFacade';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const namespaces = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const main = 'word/document.xml';
const carol = { name: 'Carol', date: '2026-01-07T10:00:00Z' };
const alice = 'w:author="Alice" w:date="2026-01-05T10:00:00Z"';
const expected = (part = main) => [{ part, dropped: ['w:del'], paragraphs: [] }];
const paragraph = (id: number) => `<w:p w14:paraId="${String(id).padStart(8, '0')}"><w:r><w:t>Text ${id}</w:t></w:r></w:p>`;
const grid = '<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>';
function table(inserted = [true], property = false) {
  return grid + inserted.map((ins, i) => {
    const change = property ? `<w:trPrChange w:id="${50 + i}" ${alice}><w:trPr><w:cantSplit/></w:trPr></w:trPrChange>` : '';
    const mark = ins ? `<w:ins w:id="${32 + i}" ${alice}/>` : '';
    const properties = mark || change ? `<w:trPr>${mark}${change}</w:trPr>` : '';
    return `<w:tr>${properties}<w:tc>${paragraph(10 + i)}</w:tc></w:tr>`;
  }).join('') + '</w:tbl>';
}

type Story = 'header' | 'footer' | 'footnote' | 'endnote';
function source(body = table(), story?: Story, path = main, content = table()) {
  const parts: Record<string, Uint8Array> = {};
  const rels = (xml: string) => toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${xml}</Relationships>`);
  const rel = (id: string, type: string, target: string, mode = '') =>
    `<Relationship Id="${id}" Type="${R}/${type}" Target="${target}"${mode}/>`;
  const override = (part: string, kind: string) =>
    `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`;
  let types = override(path, 'document.main') + override('word/styles.xml', 'styles');
  let relationships = rel('styles', 'styles', 'styles.xml');
  let section = '';
  if (story) {
    const band = story === 'header' || story === 'footer';
    const kind = band ? story : `${story}s`;
    const filename = band ? `${story}7.xml` : `${kind}.xml`;
    const root = band ? (story === 'header' ? 'hdr' : 'ftr') : kind;
    types += override(`word/${filename}`, kind);
    relationships += rel('rId7', kind, `./${filename}`);
    if (band) {
      section = `<w:${story}Reference w:type="default" r:id="rId7"/>`;
      if (story === 'header') {
        relationships += rel('outside', kind, 'document.xml', ' TargetMode="External"');
      }
    } else {
      body += `<w:p><w:r><w:${story}Reference w:id="2"/></w:r></w:p>`;
      content = `<w:${story} w:id="2">${paragraph(5)}${content}</w:${story}>`;
    }
    parts[`word/${filename}`] = toBytes(`<w:${root} ${namespaces}>${content}</w:${root}>`);
  }
  parts['[Content_Types].xml'] = toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    `<Default Extension="xml" ContentType="application/xml"/>${types}</Types>`);
  parts['_rels/.rels'] = rels(rel('doc', 'officeDocument', path));
  parts[`word/_rels/${path.slice(5)}.rels`] = rels(relationships);
  parts['word/styles.xml'] = toBytes(`<w:styles xmlns:w="${W}"><w:docDefaults/></w:styles>`);
  parts[path] = toBytes(`<w:document ${namespaces}><w:body>${paragraph(1)}${body}${paragraph(2)}<w:sectPr>${section}</w:sectPr></w:body></w:document>`);
  return rezipContainer(parts);
}

function omitDeletion(blocks: ReturnType<typeof yrsToDocument>['package']['document']['content']) {
  const block = blocks.find(item => item.type === 'table');
  if (block?.type !== 'table' || !block.rows[0]?.deletionAfterInsertion) throw new Error('Expected paired row');
  delete block.rows[0].deletionAfterInsertion;
}

const sessions: YrsSession[] = [];
beforeAll(preloadEngines, 30_000);
afterEach(() => { for (const session of sessions.splice(0)) session.destroy(); });

async function open(bytes = source()) {
  const session = await createYrsSession({ clientId: 411 });
  sessions.push(session);
  session.openDocx(bytes, true);
  return session;
}

function remove(session: YrsSession, story = 'body', row = 0, last = row) {
  const anchor = { story, tableIndex: 0, row, column: 0 };
  const receipt = session.deleteRow({ anchor, head: { ...anchor, row: last } }, carol);
  expect(receipt.revisionIds).toHaveLength(1);
  return { revisionId: receipt.revisionIds[0]! };
}

function rows(session: YrsSession, story = 'body') {
  return session.tablePayload(story, 0)!.rows as { trPr: { trIns?: object; trDel?: object; trPrChange?: object[] } }[];
}
const paired = (session: YrsSession, story = 'body') => rows(session, story).some(({ trPr }) => trPr.trIns && trPr.trDel);
const xml = (bytes: Uint8Array, part = main) => new TextDecoder().decode(unzipContainer(bytes)[part]);
const first = (session: YrsSession, story = 'body') => ({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 });
const save = (session: YrsSession) => saveYrsDocx(session, { updateModifiedDate: false });

test('before any projected pair the report does not read the body', async () => {
  const session = await open();
  const projected = yrsToDocument(session, session.materializeDocx()!);
  const record = session.recordSavedParagraphIds;
  let reads = 0;
  session.recordSavedParagraphIds = ids => {
    const result = record(ids);
    const body = projected.package.document;
    const content = body.content;
    Object.defineProperty(body, 'content', { get() { reads++; return content; } });
    return result;
  };
  const saved = await writeSessionSave(session, projected, captureSessionSave(session), projected.originalBuffer!);
  expect(saved.structureDropped).toBeUndefined();
  expect(reads).toBe(0);
});

for (const [name, body, story, part, extra] of [
  ['body', table(), 'body', main],
  ['nonstandard body', table(), 'body', 'word/main.xml'],
  ['nested table', `${grid}<w:tr><w:tc>${table()}${paragraph(4)}</w:tc></w:tr></w:tbl>`, 'body:t0:r0c0', main],
  ['block control', `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>${table()}</w:sdtContent></w:sdt>`, 'body:sdt0', main],
  ['header beside an external relationship', '', 'hf:rId7', 'word/header7.xml', 'header'],
  ['footer', '', 'hf:rId7', 'word/footer7.xml', 'footer'],
  ['footnote', '', 'fn:2', 'word/footnotes.xml', 'footnote'],
  ['endnote', '', 'en:2', 'word/endnotes.xml', 'endnote'],
] as const) {
  test(`${name} writes the deletion exactly once in its own part`, async () => {
    const session = await open(source(body, extra, extra ? main : part));
    remove(session, story);
    expect(paired(session, story)).toBe(true);
    const saved = await save(session);
    expect(saved.structureDropped).toBeUndefined();
    expect(xml(saved.bytes, part)).toContain('w:author="Alice"');
    expect(xml(saved.bytes, part).match(/<w:del\b[^>]*w:author="Carol"/g)).toHaveLength(1);
  });
}

test('only the canonical header reports when an alias and an external target share its projected table', async () => {
  const session = await open(source('', 'header'));
  remove(session, 'hf:rId7');
  const projected = yrsToDocument(session, session.materializeDocx()!);
  const { headers, relationships } = projected.package;
  const header = headers!.get('rId7')!;
  omitDeletion(header.content);
  const alias = { ...header };
  markHeaderFooterAlias(alias, 'rId7');
  headers!.set('rId8', alias);
  relationships!.set('rId8', { ...relationships!.get('rId7')!, id: 'rId8', target: 'alias.xml' });
  headers!.set('outside', { ...header });
  expect(relationships!.get('outside')?.targetMode).toBe('External');
  await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, []);
  expect(editorSaveStructureDropped(session)).toEqual(expected('word/header7.xml'));
});

test('a spread copy of the projected package reports the pair', async () => {
  const session = await open();
  remove(session);
  const projected = yrsToDocument(session, session.materializeDocx()!);
  omitDeletion(projected.package.document.content);
  const copy = { ...projected, package: { ...projected.package } };
  const saved = await writeSessionSave(session, copy, captureSessionSave(session), copy.originalBuffer!);
  expect(saved.structureDropped).toEqual(expected());
});

test('a paired header supplied only by the host reports through the metadata merge', async () => {
  const session = await open(source('', 'header'));
  remove(session, 'hf:rId7');
  const base = session.materializeDocx()!;
  const host = yrsToDocument(session, base);
  omitDeletion(host.package.headers!.get('rId7')!.content);
  const merged = mergeDocxHostMetadata({ ...base, package: { ...base.package, headers: undefined } }, host);
  const bytes = await saveEditorDocument(session, { ...merged, originalBuffer: undefined }, []);
  expect(xml(new Uint8Array(bytes), 'word/header7.xml')).toContain('w:author="Alice"');
  expect(editorSaveStructureDropped(session)).toEqual(expected('word/header7.xml'));
});

test('a paired header with no relationship is neither written nor reported on creation', async () => {
  const session = await open(source('', 'header'));
  remove(session, 'hf:rId7');
  const projected = yrsToDocument(session, session.materializeDocx()!);
  expect(projected.package.relationships!.delete('rId7')).toBe(true);
  const bytes = await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, []);
  expect(unzipContainer(new Uint8Array(bytes))['word/header7.xml']).toBeUndefined();
  expect(editorSaveStructureDropped(session)).toBeUndefined();
});

test('a replacement body with only new paragraphs reports the persisted main part', async () => {
  const part = 'word/main.xml';
  const session = await open(source('', undefined, part));
  session.deleteStory('body');
  session.createStory('body', 'Replacement');
  session.insertTable(first(session), 1, 1, { name: 'Alice', date: '2026-01-05T10:00:00Z' });
  remove(session);
  const live = session.paragraphIdentities().paragraphs.filter(p => p.session?.story.startsWith('body'));
  expect(live.every(p => !p.source)).toBe(true);
  expect(live.some(p => p.persisted?.story.kind === 'body' && p.persisted.story.partUri === '/' + part)).toBe(true);
  const saved = await save(session);
  expect(xml(saved.bytes, part)).toContain('Replacement');
  expect(xml(saved.bytes, part)).toMatch(/<w:del\b[^>]*w:author="Carol"/);
  expect(saved.structureDropped).toBeUndefined();
});

for (const states of ['-', 'I', 'D', 'ID', 'I,D,-', 'ID,ID', 'D,ID,I', '-,ID,-']) {
  for (const property of [false, true]) {
    for (const edit of ['none', 'text', 'language', 'tracked', 'list']) {
      const name = `${states}/${property ? 'property' : 'plain'}/${edit}`;
      test(`row revisions ${name} preserve every row revision`, async () => {
        const flags = states.split(',');
        const session = await open(source(table(flags.map(flag => flag.includes('I')), property)));
        const deleted = flags.map(flag => flag.includes('D'));
        if (deleted.includes(true)) remove(session, 'body', deleted.indexOf(true), deleted.lastIndexOf(true));
        const start = first(session);
        if (edit === 'text' || edit === 'tracked') session.insertText(start, 'Extra', edit === 'tracked' ? carol : undefined);
        if (edit === 'language') session.setStyleLanguage(null, { lang: 'fr-FR' });
        if (edit === 'list') {
          const attrs = session.ensureListDefinition('body', start.paraId, 'bullet');
          session.setParagraphAttrs({ story: 'body', start, end: start }, attrs);
        }
        const held = rows(session);
        expect(held.map(({ trPr }) => (trPr.trIns ? 'I' : '') + (trPr.trDel ? 'D' : '') || '-')).toEqual(flags);
        if (property) expect(held.every(({ trPr }) => trPr.trPrChange?.length === 1)).toBe(true);
        const saved = await save(session);
        if (edit === 'text' || edit === 'tracked') expect(xml(saved.bytes)).toContain('Extra');
        if (edit === 'tracked') expect(xml(saved.bytes)).toMatch(/<w:ins\b[^>]*w:author="Carol"/);
        if (edit === 'language') expect(xml(saved.bytes, 'word/styles.xml')).toContain('fr-FR');
        if (edit === 'list') expect(xml(saved.bytes, 'word/numbering.xml')).toContain('<w:num ');
        expect(saved.structureDropped).toBeUndefined();
        const reopened = await open(saved.bytes);
        expect(rows(reopened).map(({ trPr }) => (trPr.trIns ? 'I' : '') + (trPr.trDel ? 'D' : '') || '-')).toEqual(flags);
      });
    }
  }
}

test('saves preserve both revisions through a comment baseline and unrelated edit', async () => {
  const session = await open(source(table([true, false])));
  remove(session);
  const initial = await save(session);
  expect(initial.structureDropped).toBeUndefined();
  expect((await save(session)).structureDropped).toBeUndefined();
  const baseline = await saveYrsDocx(session, { commentDeletion: true, commentBaseline: { bytes: initial.bytes, comments: [] } });
  expect(baseline.structureDropped).toBeUndefined();
  session.insertText(first(session), 'Edited ');
  const edited = await save(session);
  expect(xml(edited.bytes)).toContain('Edited');
  expect(edited.structureDropped).toBeUndefined();
  const reopened = await open(edited.bytes);
  expect(reopened.listRevisions().map(r => [r.kind, r.author]).sort()).toEqual([['trDel', 'Carol'], ['trIns', 'Alice']]);
  expect((await save(reopened)).structureDropped).toBeUndefined();
});

for (const action of ['reject deletion', 'accept insertion', 'undo', 'accept deletion', 'reject insertion']) {
  test(`${action} saves the remaining revisions without a loss warning`, async () => {
    const session = await open(source(table([true, false])));
    const insertion = session.listRevisions().find(r => r.kind === 'trIns')!;
    const deletion = remove(session);
    expect((await save(session)).structureDropped).toBeUndefined();
    if (action === 'reject deletion') session.rejectChange(deletion);
    if (action === 'accept insertion') session.acceptChange({ revisionId: insertion.revisionId });
    if (action === 'undo') expect(session.undo()).toBe(true);
    if (action === 'accept deletion') session.acceptChange(deletion);
    if (action === 'reject insertion') session.rejectChange({ revisionId: insertion.revisionId });
    const saved = await save(session);
    expect(saved.structureDropped?.flatMap(entry => entry.dropped) ?? []).not.toContain('w:del');
    const changes = session.listRevisions().map(r => r.kind);
    if (action === 'accept insertion') {
      expect(saved.structureDropped).toBeUndefined();
      expect(changes).toEqual(['trDel']);
      expect(xml(saved.bytes)).toMatch(/<w:trPr>\s*<w:del\b[^>]*w:author="Carol"/);
      expect(xml(saved.bytes)).not.toContain('<w:ins ');
    } else if (action === 'reject deletion' || action === 'undo') {
      expect(saved.structureDropped).toBeUndefined();
      expect(changes).toEqual(['trIns']);
      expect(xml(saved.bytes)).toContain('w:author="Alice"');
      expect(xml(saved.bytes)).not.toContain('<w:del ');
    } else {
      expect(changes).toEqual([]);
      expect(rows(session)).toHaveLength(1);
    }
  });
}

test('a pair in the source keeps both revisions through an unrelated edit', async () => {
  const original = table([true, false]).replace('</w:trPr>', '<w:del w:author="Bob" w:id="33"/></w:trPr>');
  const session = await open(source(original));
  expect(session.listRevisions().map(r => r.kind).sort()).toEqual(['trDel', 'trIns']);
  expect((await save(session)).structureDropped).toBeUndefined();
  session.insertText(first(session), 'Edited ');
  const edited = await save(session);
  expect(xml(edited.bytes)).toContain('Edited');
  expect(edited.structureDropped).toBeUndefined();
  expect(xml(edited.bytes)).toMatch(/<w:del\b[^>]*w:author="Bob"/);
});

test('the editor reports the captured pair after a rejection, including when creating a package', async () => {
  const session = await open();
  const deletion = remove(session);
  const projected = yrsToDocument(session, session.materializeDocx()!);
  omitDeletion(projected.package.document.content);
  await saveEditorDocument(session, projected, []);
  expect(editorSaveStructureDropped(session)).toEqual(expected());
  session.rejectChange(deletion);
  expect(paired(session)).toBe(false);
  projected.package.document.content = ownProjectedParagraphs(projected.package.document.content);
  await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, []);
  expect(editorSaveStructureDropped(session)).toEqual(expected());
  await saveEditorDocument(session, yrsToDocument(session, session.materializeDocx()!), []);
  expect(editorSaveStructureDropped(session)).toBeUndefined();
});

test('a resident header-only save retains the pair in the reused body', async () => {
  const bytes = source(table(), 'header', main, paragraph(8));
  const raw = createEditSession(411);
  const hostJson = raw.open_docx(bytes, true);
  const { session, host } = wrapOpenedEditSession(raw, 411, bytes, hostJson);
  sessions.push(session);
  const record: ResidentSaveRecord = { full: false };
  const dirty = new DirtyProjectionStories();
  const write = () => saveResidentDocument(raw, 411, bytes, hostJson, host.document, [], record, dirty);
  remove(session);
  dirty.add('body');
  await write();
  expect(record.structureDropped).toBeUndefined();
  const previous = record.base!.package.document.content;
  session.insertText(first(session, 'hf:rId7'), 'Edited ');
  dirty.add('hf:rId7');
  const next = await write();
  expect(record.base!.package.document.content).toBe(previous);
  expect(xml(new Uint8Array(next))).toMatch(/<w:del\b[^>]*w:author="Carol"/);
  expect(xml(new Uint8Array(next), 'word/header7.xml')).toContain('Edited');
  expect(record.structureDropped).toBeUndefined();
});

for (const already of [false, true]) {
  test(`merges into a writer warning ${already ? 'with' : 'without'} w:del and retains its paragraphs`, async () => {
    const session = await open();
    remove(session);
    const projected = yrsToDocument(session, session.materializeDocx()!);
    omitDeletion(projected.package.document.content);
    const paragraphs = [{ ordinal: 0, paraId: '00000001', text: 'Text 1', dropped: ['w:smartTag'] }];
    const dropped = already ? ['w:smartTag', 'w:del'] : ['w:smartTag'];
    const other = { part: 'word/footer1.xml', dropped: ['w:customXml'], paragraphs: [] };
    projected.warnings = ['DOCX_STRUCTURE_DROPPED ' + JSON.stringify([other, { part: main, dropped, paragraphs }])];
    const saved = await writeSessionSave(session, projected, captureSessionSave(session), projected.originalBuffer!);
    expect(saved.structureDropped).toEqual([other, { part: main, dropped: ['w:smartTag', 'w:del'], paragraphs }]);
  });
}

for (const initiallyPaired of [true, false]) {
  test(`a save that yields reports the projection even when a deletion is ${initiallyPaired ? 'rejected' : 'added'}`, async () => {
    const session = await open();
    const deletion = initiallyPaired ? remove(session) : undefined;
    const projected = yrsToDocument(session, session.materializeDocx()!);
    if (initiallyPaired) omitDeletion(projected.package.document.content);
    let changed = false;
    const saved = await writeSessionSave(session, projected, captureSessionSave(session), projected.originalBuffer!,
      {}, () => true, false, () => true, async () => {
        if (changed) return;
        changed = true;
        if (deletion) session.rejectChange(deletion);
        else remove(session);
      });
    expect(paired(session)).toBe(!initiallyPaired);
    expect(saved.structureDropped).toEqual(initiallyPaired ? expected() : undefined);
  });
}

test('a deletion already reported in the second entry for a part leaves both entries intact', async () => {
  const session = await open();
  remove(session);
  const projected = yrsToDocument(session, session.materializeDocx()!);
  omitDeletion(projected.package.document.content);
  const entries = [{ part: main, dropped: ['w:smartTag'], paragraphs: [] }, ...expected()];
  projected.warnings = ['DOCX_STRUCTURE_DROPPED ' + JSON.stringify(entries)];
  const saved = await writeSessionSave(session, projected, captureSessionSave(session), projected.originalBuffer!);
  expect(saved.structureDropped).toEqual(entries);
});

test('a failed save of a pair preserves the original error', async () => {
  const session = await open();
  remove(session);
  expect(paired(session)).toBe(true);
  const failure = new Error('recording failed');
  session.recordSavedParagraphIds = () => { throw failure; };
  await expect(save(session)).rejects.toBe(failure);
});
