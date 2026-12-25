import { afterEach, beforeAll, expect, test } from 'bun:test';
import { toBytes } from '../docx/rezip/parts';
import { createEditSession } from '../wasm/edit';
import { rezipContainer, unzipContainer } from '../wasm/opc';
import { documentToYrs } from './documentToYrs';
import { DirtyProjectionStories, editorSaveStructureDropped, mergeDocxHostMetadata, saveEditorDocument } from './editorSave';
import { createYrsSession, ownProjectedParagraphs, saveYrsDocx, yrsToDocument, type YrsSession } from './index';
import { preloadEngines } from './renderPngTestSupport';
import { saveResidentDocument, type ResidentSaveRecord } from './residentSave';
import { captureSessionSave, writeSessionSave, type DocxSavedDocument } from './saveYrsDocx';
import { wrapOpenedEditSession } from './yrsSessionFacade';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const namespaces = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const main = 'word/document.xml';
const carol = { name: 'Carol', date: '2026-01-07T10:00:00Z' };
const alice = 'w:author="Alice" w:date="2026-01-05T10:00:00Z"';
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

function expectRows(bytes: Uint8Array, states: string[], part = main) {
  const saved = [...xml(bytes, part).matchAll(/<w:tr\b[^>]*>\s*(?:<w:trPr>([\s\S]*?)<\/w:trPr>)?/g)];
  expect(saved.map(([, properties = '']) =>
    [...properties.matchAll(/<w:(ins|del)\b[^>]*w:author="([^"]*)"/g)].map(([, tag, author]) => [tag, author])
  )).toEqual(states.map(state => [
    ...(state.includes('I') ? [['ins', 'Alice']] : []),
    ...(state.includes('D') ? [['del', 'Carol']] : []),
  ]));
}

function expectPair(saved: DocxSavedDocument) {
  expect(saved.structureDropped).toBeUndefined();
  expectRows(saved.bytes, ['ID', '-']);
}

test('a host row seeds both marks and gives a deletion in structuralChange precedence', async () => {
  const base = (await open(source(table([true, false, false])))).materializeDocx()!;
  const block = base.package.document.content.find(item => item.type === 'table')!;
  for (const row of block.rows) row.structuralDeletion = { id: 33, author: 'Carol' };
  block.rows[1]!.structuralChange = { type: 'tableRowDeletion', info: { id: 34, author: 'Bob' } };
  const session = await createYrsSession();
  sessions.push(session);
  documentToYrs(session, base);
  const seeded = rows(session);
  expect(seeded[0]!.trPr).toMatchObject({ trIns: { author: 'Alice' }, trDel: { author: 'Carol' } });
  expect(seeded[1]!.trPr.trDel).toMatchObject({ author: 'Bob' });
  expect(seeded[2]!.trPr.trDel).toMatchObject({ author: 'Carol' });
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
  test(`${name} saves and reopens both revisions on the same row`, async () => {
    const session = await open(source(body, extra, extra ? main : part));
    remove(session, story);
    expect(paired(session, story)).toBe(true);
    const saved = await save(session);
    expect(saved.structureDropped).toBeUndefined();
    expectRows(saved.bytes, name === 'nested table' ? ['-', 'ID'] : ['ID'], part);
    expect(rows(await open(saved.bytes), story)[0]!.trPr).toMatchObject({
      trIns: { author: 'Alice' }, trDel: { author: 'Carol' },
    });
  });
}

test('a paired header supplied only by the host survives the metadata merge', async () => {
  const session = await open(source('', 'header'));
  remove(session, 'hf:rId7');
  const base = session.materializeDocx()!;
  const host = yrsToDocument(session, base);
  const merged = mergeDocxHostMetadata({ ...base, package: { ...base.package, headers: undefined } }, host);
  const bytes = await saveEditorDocument(session, { ...merged, originalBuffer: undefined }, []);
  expectRows(new Uint8Array(bytes), ['ID'], 'word/header7.xml');
  expect(editorSaveStructureDropped(session)).toBeUndefined();
});

test('a replacement body with only new paragraphs saves both marks in the main part', async () => {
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
  expect(saved.structureDropped).toBeUndefined();
  expectRows(saved.bytes, ['ID'], part);
});

for (const states of ['-', 'I', 'D', 'ID', 'I,D,-', 'ID,ID', 'D,ID,I', '-,ID,-']) {
  for (const property of [false, true]) {
    for (const edit of ['none', 'text', 'language', 'tracked', 'list']) {
      const name = `${states}/${property ? 'property' : 'plain'}/${edit}`;
      test(`row revisions ${name} survive saving and reopening`, async () => {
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
        const checkRows = (current: YrsSession) => {
          const held = rows(current);
          expect(held.map(({ trPr }) => (trPr.trIns ? 'I' : '') + (trPr.trDel ? 'D' : '') || '-')).toEqual(flags);
          if (property) expect(held.every(({ trPr }) => trPr.trPrChange?.length === 1)).toBe(true);
        };
        checkRows(session);
        const saved = await save(session);
        if (edit === 'text' || edit === 'tracked') expect(xml(saved.bytes)).toContain('Extra');
        if (edit === 'tracked') expect(xml(saved.bytes)).toMatch(/<w:ins\b[^>]*w:author="Carol"/);
        if (edit === 'language') expect(xml(saved.bytes, 'word/styles.xml')).toContain('fr-FR');
        if (edit === 'list') expect(xml(saved.bytes, 'word/numbering.xml')).toContain('<w:num ');
        expect(saved.structureDropped).toBeUndefined();
        expectRows(saved.bytes, flags);
        checkRows(await open(saved.bytes));
      });
    }
  }
}

test('both revisions survive repeated saves, a comment baseline and an unrelated edit', async () => {
  const session = await open(source(table([true, false])));
  remove(session);
  const initial = await save(session);
  expectPair(initial);
  expectPair(await save(session));
  const baseline = await saveYrsDocx(session, { commentDeletion: true, commentBaseline: { bytes: initial.bytes, comments: [] } });
  expectPair(baseline);
  session.insertText(first(session), 'Edited ');
  const edited = await save(session);
  expect(xml(edited.bytes)).toContain('Edited');
  expectPair(edited);
  const reopened = await open(edited.bytes);
  expect(reopened.listRevisions().map(r => [r.kind, r.author])).toEqual([['trIns', 'Alice'], ['trDel', 'Carol']]);
  expectPair(await save(reopened));
});

for (const action of ['reject deletion', 'accept insertion', 'undo', 'redo', 'accept deletion', 'reject insertion']) {
  test(`${action} saves only the remaining revisions`, async () => {
    const session = await open(source(table([true, false])));
    const insertion = session.listRevisions().find(r => r.kind === 'trIns')!;
    const deletion = remove(session);
    expectPair(await save(session));
    if (action === 'reject deletion') session.rejectChange(deletion);
    if (action === 'accept insertion') session.acceptChange({ revisionId: insertion.revisionId });
    if (action === 'undo' || action === 'redo') expect(session.undo()).toBe(true);
    if (action === 'redo') expect(session.redo()).toBe(true);
    if (action === 'accept deletion') session.acceptChange(deletion);
    if (action === 'reject insertion') session.rejectChange({ revisionId: insertion.revisionId });
    const saved = await save(session);
    const changes = session.listRevisions().map(r => r.kind);
    if (action === 'accept insertion') {
      expect(saved.structureDropped).toBeUndefined();
      expect(changes).toEqual(['trDel']);
      expectRows(saved.bytes, ['D', '-']);
    } else if (action === 'reject deletion' || action === 'undo') {
      expect(saved.structureDropped).toBeUndefined();
      expect(changes).toEqual(['trIns']);
      expectRows(saved.bytes, ['I', '-']);
    } else if (action === 'redo') {
      expect(changes).toEqual(['trIns', 'trDel']);
      expectPair(saved);
    } else {
      expect(changes).toEqual([]);
      expect(rows(session)).toHaveLength(1);
      expectRows(saved.bytes, ['-']);
    }
  });
}

for (const route of ['minimal', 'full'] as const) {
  for (const action of ['accept', 'reject'] as const) {
    test(`a suggested table deletion survives a ${route} save and ${action}s after reopening`, async () => {
      const session = await open(source(table([false, true, false])));
      session.deleteTable({ story: 'body', tableIndex: 0 }, carol);
      const saved = route === 'minimal' ? (await save(session)).bytes : new Uint8Array(await saveEditorDocument(session,
        { ...yrsToDocument(session, session.materializeDocx()!), originalBuffer: undefined }, []));
      expectRows(saved, ['D', 'ID', 'D']);
      for (const id of [10, 11, 12]) expect(xml(saved)).toContain(`Text ${id}`);

      const reopened = await open(saved);
      const deletions = reopened.listRevisions().filter(r => r.kind === 'trDel' || r.kind === 'tableDel');
      expect(new Set(deletions.map(r => r.author))).toEqual(new Set(['Carol']));
      for (const revisionId of new Set(deletions.map(r => r.revisionId))) {
        reopened[action === 'accept' ? 'acceptChange' : 'rejectChange']({ revisionId });
      }
      const resolved = (await save(reopened)).bytes;
      if (action === 'accept') expect(xml(resolved)).not.toMatch(/<w:tbl>|Text 1[012]/);
      else expectRows(resolved, ['-', 'I', '-']);
    });
  }
}

for (const [name, body, story] of [
  ['the same table', table([false, false]), 'body'],
  ['a table inside the deleted row', `${grid}<w:tr><w:tc>${table([false, false])}${paragraph(4)}</w:tc></w:tr></w:tbl>`, 'body:t0:r0c0'],
] as const) {
  for (const reopen of [false, true]) {
    test(`a suggested table deletion and an earlier row deletion in ${name} resolve apart${reopen ? ' after reopening' : ''}`, async () => {
      const dave = { name: 'Dave', date: '2026-01-08T10:00:00Z' };
      const nested = story !== 'body';
      const deletions = (session: YrsSession, at: string) => rows(session, at)
        .map(({ trPr }) => (trPr.trDel as { author: string } | undefined)?.author);
      for (const first of ['Carol', 'Dave']) {
        for (const actions of [['reject', 'reject'], ['reject', 'accept'], ['accept', 'reject'], ['accept', 'accept']]) {
          let session = await open(source(body));
          remove(session);
          session.deleteTable({ story, tableIndex: 0 }, dave);
          if (reopen) session = await open((await save(session)).bytes);
          expect(deletions(session, 'body')).toEqual(nested ? ['Carol'] : ['Carol', 'Dave']);
          if (nested) expect(deletions(session, story)).toEqual(['Dave', 'Dave']);

          const other = first === 'Carol' ? 'Dave' : 'Carol';
          for (const [author, action] of [[first, actions[0]], [other, actions[1]]]) {
            const ids = session.listRevisions().filter(revision => revision.author === author).map(r => r.revisionId);
            for (const revisionId of new Set(ids)) session[action === 'accept' ? 'acceptChange' : 'rejectChange']({ revisionId });
          }
          const accepted = (author: string) => actions[author === first ? 0 : 1] === 'accept';
          const text = xml((await save(session)).bytes);
          const kept = nested
            ? [!accepted('Carol') && !accepted('Dave'), !accepted('Carol') && !accepted('Dave')]
            : [!accepted('Carol'), !accepted('Dave')];
          expect([10, 11].map(id => text.includes(`Text ${id}`))).toEqual(kept);
          if (nested) expect(text.includes('Text 4')).toBe(!accepted('Carol'));
          expect(text).not.toMatch(/<w:trPr>[^]*?<w:del\b/);
        }
      }
    });
  }
}

test('a pair already in the source opens and saves with both authors', async () => {
  const original = table([true, false]).replace('</w:trPr>', '<w:del w:author="Carol" w:id="33"/></w:trPr>');
  const session = await open(source(original));
  expect(session.listRevisions().map(r => [r.kind, r.author])).toEqual([['trIns', 'Alice'], ['trDel', 'Carol']]);
  expectPair(await save(session));
  session.insertText(first(session), 'Edited ');
  const edited = await save(session);
  expect(xml(edited.bytes)).toContain('Edited');
  expectPair(edited);
  expect(paired(await open(edited.bytes))).toBe(true);
});

test('the editor writes the captured pair after a rejection, including when creating a package', async () => {
  const session = await open();
  const deletion = remove(session);
  const projected = yrsToDocument(session, session.materializeDocx()!);
  const initial = await saveEditorDocument(session, projected, []);
  expectRows(new Uint8Array(initial), ['ID']);
  expect(editorSaveStructureDropped(session)).toBeUndefined();
  session.rejectChange(deletion);
  expect(paired(session)).toBe(false);
  projected.package.document.content = ownProjectedParagraphs(projected.package.document.content);
  const created = await saveEditorDocument(session, { ...projected, originalBuffer: undefined }, []);
  expectRows(new Uint8Array(created), ['ID']);
  expect(editorSaveStructureDropped(session)).toBeUndefined();
  const current = await saveEditorDocument(session, yrsToDocument(session, session.materializeDocx()!), []);
  expectRows(new Uint8Array(current), ['I']);
  expect(editorSaveStructureDropped(session)).toBeUndefined();
});

test('a resident header-only save preserves the pair in the reused body', async () => {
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
  expectRows(new Uint8Array(await write()), ['ID']);
  expect(record.structureDropped).toBeUndefined();
  const previous = record.base!.package.document.content;
  session.insertText(first(session, 'hf:rId7'), 'Edited ');
  dirty.add('hf:rId7');
  const next = await write();
  expect(record.base!.package.document.content).toBe(previous);
  expect(xml(new Uint8Array(next), 'word/header7.xml')).toContain('Edited');
  expectRows(new Uint8Array(next), ['ID']);
  expect(record.structureDropped).toBeUndefined();
});

for (const initiallyPaired of [true, false]) {
  test(`a save that yields writes the projection even when a deletion is ${initiallyPaired ? 'rejected' : 'added'}`, async () => {
    const session = await open();
    const deletion = initiallyPaired ? remove(session) : undefined;
    const projected = yrsToDocument(session, session.materializeDocx()!);
    let changed = false;
    const saved = await writeSessionSave(session, projected, captureSessionSave(session), projected.originalBuffer!,
      {}, () => true, false, () => true, async () => {
        if (changed) return;
        changed = true;
        if (deletion) session.rejectChange(deletion);
        else remove(session);
      });
    expect(paired(session)).toBe(!initiallyPaired);
    expect(saved.structureDropped).toBeUndefined();
    expectRows(saved.bytes, [initiallyPaired ? 'ID' : 'I']);
  });
}

test('a failed save of a pair preserves the original error', async () => {
  const session = await open();
  remove(session);
  expect(paired(session)).toBe(true);
  const failure = new Error('recording failed');
  session.recordSavedParagraphIds = () => { throw failure; };
  await expect(save(session)).rejects.toBe(failure);
});

test('an edit elsewhere leaves a row marked on the row, the paragraph mark and the text as it was', async () => {
  const marks = (id: number) => `<w:ins w:id="${id}" ${alice}/><w:del w:id="${id + 1}" w:author="Carol" w:date="${carol.date}"/>`;
  const text = `<w:ins w:id="36" ${alice}><w:del w:id="37" w:author="Carol" w:date="${carol.date}"><w:r><w:delText>Added row</w:delText></w:r></w:del></w:ins>`;
  const row = `<w:tr><w:trPr>${marks(32)}</w:trPr><w:tc><w:p w14:paraId="00000010"><w:pPr><w:rPr>${marks(34)}</w:rPr></w:pPr>${text}</w:p></w:tc></w:tr>`;
  const bytes = source(`${grid}${row}<w:tr><w:tc>${paragraph(11)}</w:tc></w:tr></w:tbl>`);
  const session = await open(bytes);
  expect(xml((await save(session)).bytes)).toBe(xml(bytes));
  session.insertText(first(session), 'Edited ');
  const edited = await save(session);
  expectPair(edited);
  expect(xml(edited.bytes)).toContain(row);
});
