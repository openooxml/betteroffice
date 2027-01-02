import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFileSync, readdirSync } from 'node:fs';
import { resolve } from 'node:path';
import { EncodeError, pooledWriter, type PooledSchema } from 'hyperfly/pooled';

import type { Document } from '../types/document';
import { type EditorSaveRecord, saveEditorDocument } from '../yrs/editorSave';
import { createYrsSession, saveYrsDocx, type YrsSession } from '../yrs/index';
import { documentXml, structuralFixture, W, W14 } from '../yrs/structuralSaveTestSupport';
import { yrsToDocument } from '../yrs/yrsToDocument';
import { parseDocx } from './parser';
import * as parseWasm from './parseWasm';
import { rezipPartsToArrayBuffer, toBytes } from './rezip/parts';
import { writeDocumentWithRust, type RustParagraphIds } from './rustSaveFacade';
import * as saveMessage from './saveMessage';
import wire from './saveMessage.json';
import { preloadOpcWasm, unzipContainer } from './wasm';

const ROOT = resolve(import.meta.dir, '../../../..');
const DETERMINISM = { seed: 'a'.repeat(64), now: '2026-01-01T00:00:00.000Z' };
const SUGGESTER = { name: 'Bo', date: '2026-02-02T00:00:00Z' };
const fixtures = ['crates/docx-edit/tests/fixtures', 'crates/betteroffice-docx/tests/corpus/fixtures', 'packages/docx/src/yrs/__fixtures__'].flatMap((dir) =>
  readdirSync(resolve(ROOT, dir), { recursive: true, encoding: 'utf8' }).filter((name) => name.endsWith('.docx')).map((name) => `${dir}/${name}`)
).sort();
const read = (path: string) => new Uint8Array(readFileSync(resolve(ROOT, path)));
const parse = (bytes: Uint8Array) => parseDocx(bytes, { preloadFonts: false });
const save = (document: Document) => writeDocumentWithRust(document, document.originalBuffer!, {}, undefined, DETERMINISM, undefined, true);

beforeAll(async () => {
  await Promise.all([preloadOpcWasm(), parseWasm.preloadParseWasm()]);
});

/** Writes a plan, and refuses a field that Rust does not know, as JSON does. */
function strictPlanWriter() {
  const { schema, limits } = wire as unknown as { schema: PooledSchema & { ir: any }; limits: Record<string, number> };
  const child = (node: any, name: string) => node.fields.find((field: { name: string }) => field.name === name).type;
  const plan = child(child(schema.ir.root, 'request'), 'paragraphIds');
  return pooledWriter({ ...schema, ir: { ...schema.ir, root: plan } }, { limits, nullAsAbsent: true, unknownFields: 'error' });
}

/**
 * Runs `saves` and writes each request once more as JSON: what differs, and how many were messages.
 * `told` gets the names of what their plans say of parts.
 */
async function besideJson(saves: () => Promise<unknown>, told = new Set<string>()) {
  const { writeSaveMessage } = saveMessage, { writeDocxS13MessageWire, writeDocxS13WithWarningsWire } = parseWasm;
  const strict = strictPlanWriter(), faults: string[] = [];
  let json = '', messages = 0, plans = 0;
  const writer = spyOn(saveMessage, 'writeSaveMessage').mockImplementation((request, ordinals, fields) => {
    json = JSON.stringify(fields ? [request, ordinals ?? null, true] : ordinals ? [request, ordinals] : request);
    if (request.paragraphIds) {
      plans += 1;
      for (const part of request.paragraphIds.touchedParts ?? []) Object.keys(part).forEach((name) => told.add(name));
      try {
        strict.write(saveMessage.paragraphPlan(request.paragraphIds));
      } catch (error) {
        faults.push(String(error));
      }
    }
    return writeSaveMessage(request, ordinals, fields);
  });
  const engine = spyOn(parseWasm, 'writeDocxS13MessageWire').mockImplementation((message, original) => {
    messages += 1;
    const saved = writeDocxS13MessageWire(message, original), beside = writeDocxS13WithWarningsWire(json, original);
    if (!Buffer.from(saved.bytes).equals(beside.bytes)) faults.push('another file');
    if (saved.warnings.join() !== beside.warnings.join()) faults.push('other warnings');
    return saved;
  });
  try {
    await saves();
  } finally {
    writer.mockRestore();
    engine.mockRestore();
  }
  return { faults, messages, plans };
}

describe('a save by message writes the file that JSON writes', () => {
  test('for the models of repository documents', async () => {
    const result = await besideJson(async () => {
      for (const path of fixtures) await save(await parse(read(path)));
    });
    expect(result).toEqual({ faults: [], messages: fixtures.length, plans: 0 });
  }, 120_000);

  test('for edited sessions, whose plans hold no field that Rust does not know', async () => {
    const edit = (session: YrsSession, suggested: boolean) => {
      const lines = session.paragraphs('body').filter(({ text }) => text.length > 1);
      const author = suggested ? SUGGESTER : undefined;
      if (lines[0]) session.insertText({ story: 'body', paraId: lines[0].paraId, offset: 1 }, 'X', author);
      const last = lines.at(-1);
      if (last) session.deleteRange({ story: 'body', start: { paraId: last.paraId, offset: 0 }, end: { paraId: last.paraId, offset: 1 } }, author);
    };
    let sessions = 0;
    const result = await besideJson(async () => {
      for (const path of fixtures) for (const suggested of [false, true]) {
        const session = await createYrsSession();
        try {
          session.openDocx(read(path), true);
          edit(session, suggested);
          await saveYrsDocx(session);
          sessions += 1;
        } finally {
          session.destroy();
        }
      }
    });
    expect(result.faults).toEqual([]);
    expect(sessions).toBe(2 * fixtures.length);
    expect(result.messages).toBeGreaterThanOrEqual(sessions);
    expect(result.plans).toBeGreaterThan(fixtures.length);
  }, 240_000);

  test('for saves over the file of the one before', async () => {
    const root = `<w:document xmlns:w="${W}" xmlns:w14="${W14}">`, by = 'w:author="Ada" w:date="2026-01-01T00:00:00Z"';
    const struck = `<w:ins w:id="41" ${by}><w:del w:id="42" ${by}><w:r><w:delText>word</w:delText></w:r></w:del></w:ins>`;
    const line = (text: string, hidden = '') => `<w:p><w:r><w:t>${text}</w:t></w:r>${hidden}<w:r><w:t>end</w:t></w:r></w:p>`;
    const body = toBytes(`${root}<w:body>${line('First')}${line('Second', struck)}${line('Third')}</w:body></w:document>`);
    const source = new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({ ...unzipContainer(structuralFixture(root)), 'word/document.xml': body }))));
    const letter = (at: number) => (session: YrsSession) => void session.insertText({ story: 'body', paraId: session.paragraphs('body')[at]!.paraId, offset: 1 }, 'Q');
    const routes: ((session: YrsSession) => void)[][] = [
      [(session) => session.setSectionProperties('final', { margins: { left: 1800 } }), letter(2), letter(1)],
      [(session) => session.insertSectionBreak({ story: 'body', paraId: session.paragraphs('body')[2]!.paraId, offset: 2 }, 'nextPage'), letter(0), letter(1)],
    ];
    const told = new Set<string>();
    const result = await besideJson(async () => {
      for (const steps of routes) {
        const session = await createYrsSession();
        try {
          session.openDocx(source, true);
          const record: EditorSaveRecord = { full: false };
          let document = session.materializeDocx()!;
          for (const step of steps) {
            step(session);
            document = yrsToDocument(session, document);
            document.originalBuffer = await saveEditorDocument(session, document, [], record);
          }
        } finally {
          session.destroy();
        }
      }
    }, told);
    expect(result.faults).toEqual([]);
    expect(result.messages).toBeGreaterThanOrEqual(6);
    expect([...told]).toEqual(expect.arrayContaining(['lines', 'opened', 'names']));
  }, 60_000);

  test('a field that Rust does not know is found', () => {
    const plan = { assignments: [], patchedParts: [], splicedParts: [{ part: 'a', sha256: 'b', paragraphs: [], changed: [], later: 1 }] };
    expect(() => strictPlanWriter().write(saveMessage.paragraphPlan(plan as unknown as RustParagraphIds))).toThrow(EncodeError);
  });

  test('a plan with a field that Rust does not know is refused by its name', async () => {
    const document = await flat();
    const refusal = (plan: object) => writeDocumentWithRust(document, document.originalBuffer!, {}, undefined, DETERMINISM, { assignments: [], patchedParts: [], ...plan } as RustParagraphIds, true)
      .then(() => undefined, (error: unknown) => error);
    expect(await refusal({})).toBeUndefined();
    expect(await refusal({ later: undefined })).toBeUndefined();
    expect(await refusal({ later: 1 })).toContain('paragraphIds.later');
    expect(await refusal({ assignments: [{ part: 'word/document.xml', ordinal: 0, paraId: '00000001', later: 1 }] })).toContain('assignments[0].later');
  });
});

const flat = () => parse(structuralFixture(`<w:document xmlns:w="${W}" xmlns:w14="${W14}">`));
const firstParagraph = (document: Document) => document.package.document.content[0] as unknown as { formatting?: object; content: unknown[] };

async function savedBothWays(change: (document: Document) => void) {
  const messages = spyOn(parseWasm, 'writeDocxS13MessageWire');
  try {
    const outcome = async () => {
      const document = await flat();
      change(document);
      return save(document).then(({ buffer }) => documentXml(new Uint8Array(buffer)), (error: unknown) => ({ error }));
    };
    const now = await outcome(), asMessage = messages.mock.calls.length > 0;
    const without = spyOn(saveMessage, 'writeSaveMessage').mockReturnValue(undefined);
    const json = await outcome();
    without.mockRestore();
    return { now, json, asMessage };
  } finally {
    messages.mockRestore();
  }
}

describe('a model with values of its own', () => {
  const cases: [string, object, boolean, string][] = [
    ['a minus zero', { spaceBefore: -0, indentFirstLineChars: -0 }, true, 'w:before="0"'],
    ['numbers that JSON has no form for', { alignment: 'center', outlineLevel: NaN, spaceBefore: Infinity }, false, '<w:jc w:val="center"/>'],
    ['a boxed number', { spaceBefore: Object(120) }, false, 'w:before="120"'],
    ['an object that says its JSON itself', { spaceBefore: 40, toJSON: () => ({ spaceBefore: 120 }) }, false, 'w:before="120"'],
    ['nothing but what it says itself', { toJSON: () => ({ alignment: 'center' }) }, false, '<w:jc w:val="center"/>'],
    ['a field nobody knows', { alignment: 'center', ofACaller: { deep: [NaN] } }, true, '<w:jc w:val="center"/>'],
  ];
  for (const [name, formatting, byMessage, holds] of cases) {
    test(`is saved as JSON reads it: ${name}`, async () => {
      const { now, json, asMessage } = await savedBothWays((document) => { firstParagraph(document).formatting = formatting; });
      expect(now).toEqual(json);
      expect(now).toContain(holds);
      expect(now).not.toMatch(/NaN|Infinity|="-0"/);
      expect(asMessage).toBe(byMessage);
    });
  }

  test('is saved as JSON by an engine that reads no messages', async () => {
    const without = spyOn(parseWasm, 'takesSaveMessages').mockReturnValue(false);
    try {
      const { now, json, asMessage } = await savedBothWays((document) => { firstParagraph(document).formatting = { alignment: 'center' }; });
      expect(now).toEqual(json);
      expect(now).toContain('<w:jc w:val="center"/>');
      expect(asMessage).toBe(false);
    } finally {
      without.mockRestore();
    }
  });

  test('is refused by the engine for half an emoji', async () => {
    const { now, json } = await savedBothWays((document) => {
      firstParagraph(document).content = [{ type: 'run', content: [{ type: 'text', text: 'a\ud83d' }] }];
    });
    expect(now).toEqual({ error: expect.any(String) });
    expect(now).toEqual(json);
  });
});

describe('tables inside each other', () => {
  const nest = (document: Document, levels: number) => {
    const { content } = document.package.document, paragraph = { type: 'paragraph', content: [] };
    let inner: object = paragraph;
    for (let level = 0; level < levels; level += 1) {
      const cell = { type: 'tableCell', content: [inner, paragraph] };
      inner = { type: 'table', rows: [{ type: 'tableRow', cells: [cell] }] };
    }
    content.splice(1, 0, inner as (typeof content)[number]);
  };

  for (const levels of [12, 30, 62]) {
    test(`${levels} of them are saved and open again`, async () => {
      const document = await flat();
      nest(document, levels);
      const { buffer } = await save(document);
      expect(documentXml(new Uint8Array(buffer)).split('<w:tbl>').length).toBe(levels + 2);
      expect((await parse(new Uint8Array(buffer))).package.document.content.length).toBe(document.package.document.content.length);
    });
  }

  for (const levels of [90, 400, 700]) {
    test(`${levels} of them are refused by name, and the engine saves the next document`, async () => {
      const document = await flat();
      nest(document, levels);
      const refused = await save(document).then(() => undefined, (error: unknown) => error);
      expect(refused).toMatchObject({ code: 'nestingDepth' });
      expect((await save(await flat())).buffer.byteLength).toBeGreaterThan(0);
    });
  }
});

test('two documents saved at the same time each keep their own text', async () => {
  const source = read('crates/betteroffice-docx/tests/corpus/fixtures/wordprocessingml-comprehensive.docx');
  const typed = async (text: string) => {
    const document = await flat();
    firstParagraph(document).content = [{ type: 'run', content: [{ type: 'text', text }] }];
    return document;
  };
  const [first, second, large] = [await typed('first '.repeat(50)), await typed('second '.repeat(50)), await parse(source)];
  const xml = (buffer: ArrayBuffer) => documentXml(new Uint8Array(buffer));
  const [alone, aloneToo] = [xml((await save(first)).buffer), xml((await save(second)).buffer)];
  let between = '', pauses = 0;
  const { buffer } = await writeDocumentWithRust(first, first.originalBuffer!, {}, undefined, DETERMINISM, undefined, true, async () => {
    pauses += 1;
    await save(large);
    between = xml((await save(second)).buffer);
  });
  expect(pauses).toBeGreaterThan(2);
  expect(xml(buffer)).toBe(alone);
  expect(between).toBe(aloneToo);
});
