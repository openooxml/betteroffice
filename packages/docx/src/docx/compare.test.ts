import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import {
  compareDocx,
  type DocxCompareDiagnosticCode,
  type DocxCompareOptions,
  type DocxCompareResult,
} from '../core';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession, type YrsSession } from '../yrs/index';
import { sessionInternals } from '../yrs/sessionInternals';
import { yrsToDocument } from '../yrs/yrsToDocument';
import {
  AUTHOR, BOLD_CHAIN_OPTIONS, fixture, OPTIONS, p, paragraphCases, redlines, refusalCases, run, serviceAgreement, text, UTC, W,
} from './compare.fixtures';
import { repackDocx } from './rezip';
import { rezipContainer, unzipContainer } from './wasm';

const WASM = resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm');

function parts(bytes: Uint8Array): Record<string, Uint8Array> {
  return unzipContainer(bytes) as Record<string, Uint8Array>;
}

const decode = (bytes: Uint8Array) => new TextDecoder().decode(bytes);

interface XmlNode {
  ns: string | null;
  local: string;
  attributes: Map<string, string>;
  children: XmlNode[];
  text: string;
  start: number;
  end: number;
}

/** A small namespace-aware XML reader, independent of the engine's parser, with source spans. */
function parseXml(xml: string): XmlNode {
  const entity = (value: string) =>
    value
      .replace(/&lt;/g, '<')
      .replace(/&gt;/g, '>')
      .replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'")
      .replace(/&#(\d+);/g, (_, code: string) => String.fromCodePoint(Number(code)))
      .replace(/&#x([0-9a-f]+);/gi, (_, code: string) => String.fromCodePoint(parseInt(code, 16)))
      .replace(/&amp;/g, '&');
  const root: XmlNode = {
    ns: null,
    local: '#root',
    attributes: new Map(),
    children: [],
    text: '',
    start: 0,
    end: xml.length,
  };
  const stack: Array<{ node: XmlNode; scope: Map<string, string> }> = [
    { node: root, scope: new Map([['xml', 'http://www.w3.org/XML/1998/namespace']]) },
  ];
  const pattern =
    /<\?[\s\S]*?\?>|<!--[\s\S]*?-->|<\/([^>\s]+)\s*>|<([^\s/>]+)((?:\s+[^\s=]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|([^<]+)/g;
  for (const match of xml.matchAll(pattern)) {
    const top = stack[stack.length - 1]!;
    const end = match.index + match[0].length;
    if (match[5] !== undefined) {
      top.node.text += entity(match[5]);
      continue;
    }
    if (match[1] !== undefined) {
      top.node.end = end;
      stack.pop();
      continue;
    }
    if (match[2] === undefined) continue;
    const raw = [...(match[3] ?? '').matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map(
      (attribute) => [attribute[1]!, entity(attribute[2] ?? attribute[3] ?? '')] as const
    );
    const scope = new Map(top.scope);
    for (const [name, value] of raw) {
      if (name === 'xmlns') scope.set('', value);
      else if (name.startsWith('xmlns:')) scope.set(name.slice(6), value);
    }
    const qualify = (name: string, attribute: boolean) => {
      const [prefix, local] = name.includes(':') ? name.split(':') : ['', name];
      const ns = attribute && prefix === '' ? null : (scope.get(prefix!) ?? null);
      return { ns, local: local! };
    };
    const { ns, local } = qualify(match[2], false);
    const node: XmlNode = {
      ns,
      local,
      attributes: new Map(),
      children: [],
      text: '',
      start: match.index,
      end,
    };
    for (const [name, value] of raw) {
      if (name === 'xmlns' || name.startsWith('xmlns:')) continue;
      const attribute = qualify(name, true);
      node.attributes.set(
        attribute.ns ? `{${attribute.ns}}${attribute.local}` : attribute.local,
        value
      );
    }
    top.node.children.push(node);
    if (match[4] !== '/') stack.push({ node, scope });
  }
  return root.children[0]!;
}

const isW = (node: XmlNode, local: string) => node.ns === W && node.local === local;

function descendants(node: XmlNode, local: string): XmlNode[] {
  const found: XmlNode[] = [];
  const visit = (current: XmlNode) => {
    for (const child of current.children) {
      if (isW(child, local)) found.push(child);
      visit(child);
    }
  };
  visit(node);
  return found;
}

function at(root: XmlNode, path: number[]): XmlNode {
  return path.reduce((node, index) => node.children[index]!, root);
}

interface Unit {
  text: string;
  props: string[];
}

/**
 * A paragraph's text units in one view, each with its direct run properties by attribute. Text
 * must be `w:delText` in a deleted run and `w:t` anywhere else.
 */
function units(paragraph: XmlNode, view: 'plain' | 'original' | 'accepted'): Unit[] {
  const out: Unit[] = [];
  const readRun = (runNode: XmlNode, deleted = isW(paragraph, 'del')) => {
    const rPr = runNode.children.find((child) => isW(child, 'rPr'));
    const props = (rPr?.children ?? []).flatMap((child) => [
      child.local,
      ...[...child.attributes].map(([name, value]) => `${child.local}@${name}=${value}`),
    ]);
    for (const child of runNode.children) {
      if (isW(child, 't') || isW(child, 'delText')) {
        expect(child.local).toBe(deleted ? 'delText' : 't');
        for (let index = 0; index < child.text.length; index += 1) {
          out.push({ text: child.text[index]!, props });
        }
      } else if (isW(child, 'tab')) out.push({ text: '\t', props });
      else if (isW(child, 'softHyphen')) out.push({ text: '­', props });
      else if (isW(child, 'noBreakHyphen')) out.push({ text: '‑', props });
      else if (isW(child, 'br')) out.push({ text: '￼', props });
    }
  };
  for (const child of paragraph.children) {
    if (isW(child, 'r')) readRun(child);
    else if (isW(child, 'ins') && view === 'accepted') child.children.forEach((run) => readRun(run, false));
    else if (isW(child, 'del') && view === 'original') child.children.forEach((run) => readRun(run, true));
    else if ((isW(child, 'ins') || isW(child, 'del')) && view === 'plain') {
      throw new Error('a source paragraph holds a revision');
    }
  }
  return out;
}

function redline(result: DocxCompareResult): Extract<DocxCompareResult, { ok: true }> {
  if (!result.ok) throw new Error(JSON.stringify(result.diagnostics));
  return result;
}

let nextClientId = 88100;

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: nextClientId++ });
  session.openDocx(bytes, true);
  return session;
}

function texts(session: YrsSession, view: 'accepted' | 'original' = 'accepted'): string[] {
  const read = session.readParagraphs({ view });
  if (!read.ok) throw new Error(read.failure.message);
  return read.paragraphs.map((paragraph) => paragraph.text);
}

function segments(session: YrsSession): string[] {
  return session.storySegments('body').flatMap((segment) =>
    segment.kind === 'text' ? [`${segment.text}|${JSON.stringify(segment.attributes)}`] : []
  );
}

/** Resolves every tracked change in BetterOffice, saves, and reopens the result. */
async function resolveAll(docx: Uint8Array, accept: boolean): Promise<YrsSession> {
  const session = await open(docx);
  try {
    for (const revision of session.listRevisions()) {
      if (accept) session.acceptChange({ revisionId: revision.revisionId });
      else session.rejectChange({ revisionId: revision.revisionId });
    }
    expect(session.listRevisions()).toEqual([]);
    const saved = await repackDocx(yrsToDocument(session, session.materializeDocx()!));
    return await open(new Uint8Array(saved));
  } finally {
    session.destroy();
  }
}

/**
 * Compares through the public API and checks the redline independently: native revisions with
 * attribution and unique ids covering exactly the changed text, direct run properties kept on
 * both sides, every other part and byte preserved, and accept-all and reject-all in BetterOffice
 * reproducing the revised and original text and formatting after a save and reopen.
 */
async function expectRedline(
  original: Uint8Array,
  revised: Uint8Array,
  options: DocxCompareOptions = OPTIONS
): Promise<Extract<DocxCompareResult, { ok: true }>> {
  const result = redline(await compareDocx(original, revised, options));
  expect(result.changes.length).toBeGreaterThan(0);
  const [before, after, target] = [original, result.docx, revised].map(parts);
  expect(Object.keys(after!).sort()).toEqual(Object.keys(before!).sort());
  for (const name of Object.keys(before!)) {
    if (name !== 'word/document.xml') expect(after![name]).toEqual(before![name]);
  }
  const [sourceXml, savedXml, revisedXml] = [before, after, target].map((files) =>
    decode(files!['word/document.xml']!)
  );
  const [source, saved, wanted] = [sourceXml!, savedXml!, revisedXml!].map(parseXml);
  const changed = new Map<string, typeof result.changes>();
  for (const change of result.changes) {
    const key = JSON.stringify(change.original.path);
    changed.set(key, [...(changed.get(key) ?? []), change]);
  }
  const ids = new Set<string>();
  let sourceCursor = 0;
  let savedCursor = 0;
  for (const [key, changes] of [...changed].sort(
    ([left], [right]) => at(source!, JSON.parse(left)).start - at(source!, JSON.parse(right)).start
  )) {
    const path = JSON.parse(key) as number[];
    const [from, to] = [at(source!, path), at(saved!, path)];
    expect(savedXml!.slice(savedCursor, to.start)).toBe(sourceXml!.slice(sourceCursor, from.start));
    sourceCursor = from.end;
    savedCursor = to.end;
    for (const revision of [...descendants(to, 'ins'), ...descendants(to, 'del')]) {
      expect(revision.attributes.get(`{${W}}author`)).toBe(AUTHOR);
      expect(revision.attributes.get(`{${W}}date`)).toBe(UTC);
      const id = revision.attributes.get(`{${W}}id`)!;
      expect(id).toMatch(/^[1-9]\d*$/);
      expect(ids.has(id)).toBe(false);
      ids.add(id);
    }
    const covered = (local: 'ins' | 'del') =>
      descendants(to, local).map((wrapper) =>
        units(wrapper, local === 'ins' ? 'accepted' : 'original')
          .map((unit) => unit.text)
          .join('')
      );
    expect(covered('ins')).toEqual(changes.map((change) => change.revised.text).filter(Boolean));
    expect(covered('del')).toEqual(changes.map((change) => change.original.text).filter(Boolean));
    const revisedPath = changes[0]!.revised.path;
    for (const [view, expectedUnits] of [
      ['original', units(from, 'plain')],
      ['accepted', units(at(wanted!, revisedPath), 'plain')],
    ] as const) {
      const actual = units(to, view);
      expect(actual.map((unit) => unit.text).join('')).toBe(
        expectedUnits.map((unit) => unit.text).join('')
      );
      expectedUnits.forEach((unit, index) => {
        for (const prop of unit.props) expect(actual[index]!.props).toContain(prop);
      });
    }
  }
  expect(savedXml!.slice(savedCursor)).toBe(sourceXml!.slice(sourceCursor));

  await checkViews(original, revised, result.docx);
  return result;
}

async function checkViews(original: Uint8Array, revised: Uint8Array, saved: Uint8Array) {
  const [expectedRevised, expectedOriginal, reopened] = await Promise.all([
    open(revised),
    open(original),
    open(saved),
  ]);
  const [accepted, rejected] = [
    await resolveAll(saved, true),
    await resolveAll(saved, false),
  ];
  try {
    expect(texts(reopened)).toEqual(texts(expectedRevised));
    expect(texts(reopened, 'original')).toEqual(texts(expectedOriginal));
    for (const revision of reopened.listRevisions()) {
      expect([revision.author, revision.date]).toEqual([AUTHOR, UTC]);
    }
    expect(texts(accepted)).toEqual(texts(expectedRevised));
    expect(texts(rejected)).toEqual(texts(expectedOriginal));
    expect(segments(accepted)).toEqual(segments(expectedRevised));
    expect(segments(rejected)).toEqual(segments(expectedOriginal));
  } finally {
    for (const session of [expectedRevised, expectedOriginal, reopened, accepted, rejected]) {
      session.destroy();
    }
  }
}

async function expectRefusal(
  original: Uint8Array,
  revised: Uint8Array,
  code: DocxCompareDiagnosticCode,
  options: DocxCompareOptions = OPTIONS
): Promise<void> {
  for (const unsupported of ['fail', 'report'] as const) {
    const result = await compareDocx(original, revised, { ...options, unsupported });
    expect(result.ok).toBe(false);
    expect('docx' in result).toBe(false);
    expect(result.diagnostics.map((diagnostic) => diagnostic.code)).toContain(code);
    expect(result.diagnostics.every((diagnostic) => diagnostic.severity !== undefined)).toBe(true);
  }
}

describe('compareDocx', () => {
  beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(WASM))), 30_000);

  const { original, revised } = serviceAgreement();

  it('records insertions, deletions and replacements as attributed native revisions', async () => {
    const result = await expectRedline(original, revised);
    expect(result.diagnostics).toEqual([]);
    expect(
      result.changes.map((change) => [change.id, change.kind, change.original.text, change.revised.text])
    ).toEqual([
      ['change-0', 'insertion', '', ' (draft)'],
      ['change-1', 'replacement', 'ten', 'five'],
      ['change-2', 'replacement', 'soon', 'at twelve'],
      ['change-3', 'deletion', 'obsolete ', ''],
      ['change-4', 'insertion', '', ' more'],
    ]);
    expect(result.changes[1]!.original).toMatchObject({
      part: 'word/document.xml',
      path: [0, 1],
      start: 39,
      end: 42,
    });
  });

  it('keeps each side formatting and a cleared paragraph mark', async () => {
    await expectRedline(...redlines.formatting());
  });

  it('keeps complex-script formatting as the source states or leaves it', async () => {
    for (const defaults of ['implicit', 'explicit'] as const) {
      const { docx } = await expectRedline(...redlines.complexScript(defaults));
      if (defaults === 'implicit') {
        const saved = decode(parts(docx)['word/document.xml']!);
        expect(saved).not.toContain('w:szCs');
        expect(saved).not.toContain('w:cs=');
        expect(saved.match(/<w:bCs\/>/g)).toHaveLength(4);
      }
    }
  });

  it('reads style toggles at every level of a basedOn chain', async () => {
    await expectRedline(...redlines.styleToggle('Off'));
    const { docx } = await expectRedline(...redlines.styleToggle('Toggled'));
    const saved = parseXml(decode(parts(docx)['word/document.xml']!));
    for (const properties of descendants(saved, 'rPr')) {
      expect(decode(parts(docx)['word/document.xml']!).slice(properties.start, properties.end)).not.toContain('<w:b');
    }
  });

  it('redlines direct bold under bold paragraph and character styles', async () => {
    const result = await compareDocx(...redlines.boldStyles(), OPTIONS);
    expect(result.ok).toBe(true);
    expect(result.diagnostics.some((diagnostic) => diagnostic.code === 'roundtrip-mismatch')).toBe(false);
    await expectRedline(...redlines.boldStyles());
  });

  it.each(['paragraph', 'character'] as const)('redlines direct bold under a %s basedOn bold chain', async (type) => {
    const result = await compareDocx(...redlines.boldChain(type), BOLD_CHAIN_OPTIONS);
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(result.diagnostics).toEqual([]);
    expect(result.changes.map((change) => [change.kind, change.original.text, change.revised.text])).toEqual([
      ['replacement', 'old', 'new'],
    ]);
    const saved = parseXml(decode(parts(result.docx)['word/document.xml']!));
    const toggles = new Set(['b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'emboss', 'imprint', 'outline', 'shadow', 'vanish']);
    for (const kind of ['del', 'ins']) {
      const changedRuns = descendants(saved, kind).flatMap((revision) => descendants(revision, 'r'));
      expect(changedRuns.length).toBeGreaterThan(0);
      for (const changedRun of changedRuns) {
        const properties = changedRun.children.find((child) => isW(child, 'rPr'));
        expect(properties?.children.filter((child) => child.ns === W && toggles.has(child.local)).map((child) => child.local)).toEqual(['b']);
        expect(properties?.children.find((child) => isW(child, 'b'))?.attributes.size).toBe(0);
      }
    }
  });

  it('keeps Unicode, tabs and special hyphens exact in both granularities', async () => {
    for (const granularity of ['word', 'char'] as const) {
      const { docx } = await expectRedline(...redlines.unicode(), { ...OPTIONS, granularity });
      const paragraph = parseXml(decode(parts(docx)['word/document.xml']!)).children[0]!.children[4]!;
      for (const special of ['tab', 'softHyphen', 'noBreakHyphen']) {
        expect(descendants(paragraph, 'ins').flatMap((ins) => descendants(ins, special))).toHaveLength(1);
      }
    }
  });

  it('patches only changed paragraphs around tables, opaque blocks and bookkeeping', async () => {
    const { changes } = await expectRedline(...redlines.blocks());
    expect(changes.map((change) => [change.original.path, change.revised.text])).toEqual([
      [[0, 2], 'clauses'],
      [[0, 4], 'opaque '],
    ]);
  });

  it('addresses paragraphs by position when their ids repeat', async () => {
    const result = await expectRedline(...redlines.repeatedIds());
    expect(result.diagnostics).toMatchObject([{ code: 'ambiguous-identity', severity: 'warning' }]);
  });

  it('lists the fonts of both files when tracking a text edit', async () => {
    const path = 'word/fontTable.xml';
    const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml';
    const encode = (xml: string) => new TextEncoder().encode(xml);
    const withFont = (value: string, font: string, rest = '') => {
      const entries = parts(fixture({ body: text(value) + rest }));
      const types = '[Content_Types].xml';
      entries[types] = encode(decode(entries[types]!).replace(
        '</Types>',
        `<Override PartName="/${path}" ContentType="${type}"/></Types>`
      ));
      entries[path] = encode(`<w:fonts xmlns:w="${W}"><w:font w:name="${font}"/></w:fonts>`);
      return rezipContainer(entries);
    };
    const original = withFont('old', 'Calibri');
    const revised = withFont('new', 'Arial');
    const result = redline(await compareDocx(original, revised, OPTIONS));
    expect(result.changes.map((change) => change.kind)).toEqual(['replacement']);
    expect(result.diagnostics).toMatchObject([{
      code: 'metadata-difference',
      severity: 'info',
      message: 'word/fontTable.xml lists other fonts; the redline lists the fonts of both files',
      locations: [{ input: 'revised', part: path }],
    }]);
    expect(decode(parts(result.docx)[path]!)).toBe(
      `<w:fonts xmlns:w="${W}"><w:font w:name="Calibri"/><w:font w:name="Arial"/></w:fonts>`
    );
    const unchanged = redline(await compareDocx(original, withFont('old', 'Arial'), OPTIONS));
    expect(unchanged.docx).toEqual(original);
    const field = (name: string) => `<w:p><w:fldSimple w:instr="${name}">${run('1')}</w:fldSimple></w:p>`;
    const refused = await compareDocx(
      withFont('old', 'Calibri', field('PAGE')),
      withFont('new', 'Arial', field('NUMPAGES')),
      { ...OPTIONS, unsupported: 'report' }
    );
    expect(refused.ok).toBe(false);
    expect(refused.diagnostics.map(({ code, severity }) => [code, severity])).toEqual([
      ['field-change', 'error'],
      ['metadata-difference', 'info'],
    ]);
  });

  it('keeps the original title and creator unless a field shows properties', async () => {
    const [before, after] = redlines.properties();
    const result = redline(await compareDocx(before, after, OPTIONS));
    expect(result.diagnostics).toMatchObject([{
      code: 'metadata-difference',
      severity: 'info',
      message: "docProps/core.xml differs in creator, title; the original's values are kept",
    }]);
    expect(result.changes.map(({ kind, original, revised }) => [kind, original.text, revised.text])).toEqual([
      ['replacement', 'old', 'new'],
    ]);
    expect(parts(result.docx)['docProps/core.xml']).toEqual(parts(before)['docProps/core.xml']);
    const field = p(`<w:fldSimple w:instr=" TITLE ">${run('Draft')}</w:fldSimple>`);
    const pair = redlines.properties(field);
    for (const unsupported of ['fail', 'report'] as const) {
      const refused = await compareDocx(...pair, { ...OPTIONS, unsupported });
      expect(refused.ok).toBe(false);
      expect('docx' in refused).toBe(false);
      expect(refused.diagnostics[0]).toMatchObject({
        code: 'opaque-part-change',
        severity: 'error',
        message: 'docProps/core.xml differs: the document may show its properties in a field, a bound content control or imported content',
      });
    }
  });

  it('returns the original bytes for identical documents within the output limit', async () => {
    const result = redline(await compareDocx(original, original, OPTIONS));
    expect(result.changes).toEqual([]);
    expect(result.docx).toEqual(original);
    expect(await compareDocx(original, original, { ...OPTIONS, limits: { maxOutputBytes: 1 } })).toMatchObject({
      ok: false,
      diagnostics: [{ code: 'limit-exceeded' }],
    });
  });

  it('keeps live paragraph refusals and returns the standalone redline', async () => {
    for (const [before, after, code] of paragraphCases()) {
      for (const unsupported of ['fail', 'report'] as const) {
        const options = { ...OPTIONS, unsupported };
        const session = await createYrsSession({ clientId: nextClientId++ });
        try {
          const prepared = JSON.parse(sessionInternals(session).compareDocx(before, after, JSON.stringify(options)));
          expect(prepared.ok).toBe(false);
          expect(prepared.diagnostics[0]).toMatchObject({ code, severity: 'error' });
          const result = redline(await compareDocx(before, after, options));
          expect(result.docx).toEqual(new Uint8Array(Buffer.from(prepared.standalone.docx, 'base64')));
          expect(result.changes.length).toBeGreaterThan(0);
          if (code === 'limit-exceeded') expect(result.changes.length).toBe(67);
          expect(result.diagnostics.length).toBe(result.changes.length);
          const xml = parseXml(decode(parts(result.docx)['word/document.xml']!));
          const marked = xml.children[0]!.children.filter((child) =>
            isW(child, 'p') && child.children.some((node) =>
              isW(node, 'pPr') && (descendants(node, 'ins').length || descendants(node, 'del').length)
            )
          );
          expect(marked.length).toBe(result.changes.length);
          const originalXml = parseXml(decode(parts(before)['word/document.xml']!));
          const revisedXml = parseXml(decode(parts(after)['word/document.xml']!));
          let nextId = 1;
          for (const [i, change] of result.changes.entries()) {
            const insertion = change.kind === 'insertion';
            const local = insertion ? 'ins' : 'del';
            const full = insertion ? change.revised : change.original;
            const empty = insertion ? change.original : change.revised;
            expect(empty).toMatchObject({ start: 0, end: 0, text: '' });
            expect(full).toMatchObject({ start: 0, end: full.text.length });
            expect(change.id).toBe(`change-${i}`);
            expect(result.diagnostics[i]).toMatchObject({ code: `paragraph-${change.kind}`, severity: 'info' });
            const node = marked[i]!;
            const mark = descendants(node.children[0]!, 'rPr')[0]!.children[0]!;
            const source = insertion ? revisedXml : originalXml;
            const hasRuns = at(source, full.path).children.some((child) => isW(child, 'r'));
            expect(node.children).toHaveLength(hasRuns ? 2 : 1);
            for (const revision of [mark, ...node.children.slice(1)]) {
              expect(isW(revision, local)).toBe(true);
              expect(revision.attributes.get(`{${W}}id`)).toBe(String(nextId++));
              expect(revision.attributes.get(`{${W}}author`)).toBe(AUTHOR);
              expect(revision.attributes.get(`{${W}}date`)).toBe(UTC);
            }
            expect(units(node, insertion ? 'accepted' : 'original').map((u) => u.text).join('')).toBe(full.text);
          }
          await checkViews(before, after, result.docx);
        } finally {
          session.destroy();
        }
      }
    }
  }, 120_000);

  it('tracks trailing paragraphs from the end of the aligned text in each segment', async () => {
    const [short, long] = redlines.trailingParagraphs();
    for (const [before, after, kind] of [
      [short, long, 'insertion'],
      [long, short, 'deletion'],
    ] as const) {
      const result = redline(await compareDocx(before, after, OPTIONS));
      const added = kind === 'insertion';
      expect(result.changes.map(c => c.kind)).toEqual(['replacement', kind, kind, kind]);
      expect(result.changes.map(c => (added ? c.revised : c.original).text)).toEqual(['new', 'Extra', '', 'Last']);
      expect(result.changes.map(c => (added ? c.original : c.revised).text)).toEqual(['old', '', '', '']);
      const spans = result.changes.slice(1).map(c => added ? c.original : c.revised);
      expect(spans.map(({ path, start, end }) => [path, start, end])).toEqual([
        [[0, 0], 8, 8], [[0, 2], 5, 5], [[0, 2], 5, 5],
      ]);
      expect(result.diagnostics.map(d => d.code)).toEqual([
        'formatting-change', 'formatting-change', ...Array(3).fill(`paragraph-${kind}`),
      ]);
      expect(result.diagnostics[0]).toMatchObject({
        severity: 'info',
        message: 'paragraph properties changed',
        locations: [{ input: 'original', path: [0, 0] }, { input: 'revised', path: [0, 0] }],
      });
      const body = parseXml(decode(parts(result.docx)['word/document.xml']!)).children[0]!;
      const marks = body.children.filter(node => isW(node, 'p')).map(node =>
        node.children.some(child => isW(child, 'pPr') && descendants(child, added ? 'ins' : 'del').length > 0)
      );
      expect(marks).toEqual([true, false, true, true, false]);
      await checkViews(before, after, result.docx);
    }
  }, 30_000);

  it('refuses structural and unsupported changes without output', async () => {
    for (const [before, after, code] of refusalCases()) await expectRefusal(before, after, code);
  });

  it('counts text, formatting and paragraph edits together', async () => {
    const [before, after] = redlines.mixedParagraphs();
    const result = redline(await compareDocx(before, after, OPTIONS));
    expect(result.changes.map(({ id, kind, original, revised }) =>
      [id, kind, original.text, revised.text, original.path, revised.path]
    )).toEqual([
      ['change-0', 'replacement', 'Old', 'New', [0, 0], [0, 0]],
      ['change-1', 'insertion', '', 'Added', [0, 2], [0, 2]],
    ]);
    expect(result.diagnostics.map(({ code }) => code)).toEqual(['formatting-change', 'paragraph-insertion']);
    await checkViews(before, after, result.docx);
    await expectRefusal(before, after, 'limit-exceeded', { ...OPTIONS, limits: { maxChanges: 2 } });
  });

  it('reports the unsupported field change after a supported formatting change', async () => {
    const field = (code: string) => p(`<w:fldSimple w:instr=" ${code} ">${run('1')}</w:fldSimple>`);
    await expectRefusal(
      fixture({ body: text('Title') + field('PAGE') }),
      fixture({ body: p(run('Title', '<w:b/>')) + field('NUMPAGES') }),
      'field-change'
    );
  });

  it('reports run formatting separately from text edits', async () => {
    const only = redline(await compareDocx(
      fixture({ body: text('the cat sat') }),
      fixture({ body: p(run('the '), run('cat', '<w:b/>'), run(' sat')) }),
      OPTIONS
    ));
    expect(only.changes).toEqual([]);
    expect(only.diagnostics).toMatchObject([{
      code: 'formatting-change',
      severity: 'info',
      locations: [{ input: 'original', start: 4, end: 7 }, { input: 'revised', start: 4, end: 7 }],
    }]);
    expect(only.diagnostics[0]!.message).toContain('w:b');
    expect(decode(parts(only.docx)['word/document.xml']!)).toContain('<w:rPrChange');
    const pair = redlines.sharedFormatting();
    const mixed = await expectRedline(...pair, { ...OPTIONS, granularity: 'char' });
    expect(mixed.changes.map(c => [c.original.text, c.revised.text])).toEqual([['t', 'r']]);
    const word = redline(await compareDocx(...pair, OPTIONS));
    expect(word.changes.map(c => [c.original.text, c.revised.text])).toEqual([['cat', 'car']]);
    expect(decode(parts(word.docx)['word/document.xml']!)).not.toContain('<w:rPrChange');
  });

  it('refuses unusable options as data and throws for malformed ones', async () => {
    const base = fixture({ body: text('One') });
    for (const options of [
      { ...OPTIONS, author: '  ' },
      { ...OPTIONS, date: '2024-05-06' },
      { ...OPTIONS, limits: { maxChanges: 1000 } },
      { ...OPTIONS, limits: { maxResultBytes: 1023 } },
    ]) {
      expect(await compareDocx(base, base, options)).toMatchObject({
        ok: false,
        diagnostics: [{ code: 'invalid-options' }],
      });
    }
    expect(await compareDocx(new Uint8Array([1, 2, 3]), base, OPTIONS)).toMatchObject({
      ok: false,
      diagnostics: [{ code: 'invalid-docx' }],
    });
    await expect(
      compareDocx(base, base, { date: OPTIONS.date } as unknown as DocxCompareOptions)
    ).rejects.toThrow();
  });

  it('enforces change, output and diagnostic limits', async () => {
    for (const limits of [{ maxChanges: 2 }, { maxOutputBytes: 64 }]) {
      expect(await compareDocx(original, revised, { ...OPTIONS, limits })).toMatchObject({
        ok: false,
        diagnostics: [{ code: 'limit-exceeded' }],
      });
    }
    const many = fixture({ body: [text('a'), text('b'), text('c'), text('d')].join('') });
    const inserted = fixture({
      body: [text('a'), text('n1'), text('b'), text('n2'), text('c'), text('n3'), text('d')].join(''),
    });
    const truncated = await compareDocx(many, inserted, {
      ...OPTIONS,
      unsupported: 'report',
      limits: { maxDiagnostics: 2 },
    });
    expect(truncated).toMatchObject({
      ok: false,
      diagnostics: [{ code: 'paragraph-insertion' }, { code: 'diagnostics-truncated', severity: 'error' }],
    });
  });
});
