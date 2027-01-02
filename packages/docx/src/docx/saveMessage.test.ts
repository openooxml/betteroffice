import { describe, expect, test } from 'bun:test';
import { pooledReader, pooledWriter, type PooledSchema } from 'hyperfly/pooled';

import type { RustParagraphIds } from './rustSaveFacade';
import { type SaveRequest, writeSaveMessage } from './saveMessage';
import wire from './saveMessage.json';

interface Node {
  kind: string;
  name?: string;
  type?: Node;
  tag?: string;
  defs?: Array<{ name: string; type: Node }>;
  root?: Node;
  fields?: Array<{ name: string; type: Node }>;
  variants?: Array<{ name: string; type: Node }>;
  element?: Node;
  inner?: Node;
  values?: Node;
}

const { schema, limits } = wire as unknown as { schema: PooledSchema & { ir: Node }; limits: Record<string, number> };

/** Where the schema holds a record for a pair or a name for an object's only key. */
function changedForms(ir: Node): string[] {
  const defs = new Map((ir.defs ?? []).map(({ name, type }) => [name, type]));
  const found = new Set<string>();
  const visit = (node: Node | undefined, path: string, open: readonly string[]): void => {
    if (!node) return;
    if (node.kind === 'ref') {
      const name = node.name!;
      if (!open.includes(name)) visit(defs.get(name), path, [...open, name]);
      return;
    }
    if (node.fields?.[0]?.name === '$0' || node.tag === '$is') found.add(path);
    for (const field of node.fields ?? []) visit(field.type, `${path}.${field.name}`, open);
    for (const variant of node.variants ?? []) visit(variant.type, path, open);
    for (const next of [node.root, node.element, node.inner, node.values, node.type]) visit(next, path, open);
  };
  visit(ir, '', []);
  return [...found].sort();
}

const written = (...save: Parameters<typeof writeSaveMessage>) => writeSaveMessage(...save)!;
const determinism = { seed: 'a'.repeat(64), now: '2026-01-01T00:00:00Z' };
const empty = { determinism, document: { content: [] }, headerEntries: [], footerEntries: [], relationshipEntries: [] } as SaveRequest;

describe('the save message', () => {
  test('changes each form the schema asks for, and the document holds none', () => {
    expect(changedForms(schema.ir)).toEqual([
      '.request.footerEntries',
      '.request.headerEntries',
      '.request.paragraphIds.openedFields',
      '.request.paragraphIds.openedWatermarks',
      '.request.paragraphIds.pageNumbers.paragraphs',
      '.request.paragraphIds.patchedParts.paraIds',
      '.request.paragraphIds.splicedParts.breaks.lines',
      '.request.paragraphIds.splicedParts.inserted',
      '.request.paragraphIds.splicedParts.replaced',
      '.request.paragraphIds.splicedParts.stayed.runs.paragraph',
      '.request.paragraphIds.touchedParts.lines.edited',
      '.request.paragraphIds.touchedParts.lines.stayed.runs.paragraph',
      '.request.paragraphIds.touchedParts.names',
      '.request.paragraphIds.touchedParts.unedited',
      '.request.relationshipEntries',
    ]);
  });

  test('carries the whole plan of a save', () => {
    const runs = [{ from: 0, to: 2, at: 1, width: 4, paragraph: { inserted: 3 } }, { from: 2, to: 3, at: 0, width: 1, paragraph: { source: 7 } }];
    const stayed = [{ ordinal: 2, width: 5, runs }];
    const paragraphIds: RustParagraphIds = {
      assignments: [{ part: 'word/document.xml', ordinal: 1, paraId: '00000001' }],
      patchedParts: [{ part: 'word/footnotes.xml', paraIds: [[3, '00000003']] }],
      touchedParts: [{ part: 'word/header1.xml', touched: [1], unedited: [[1, '00000004']], lines: { stayed, edited: [[2, '00000005']], made: [] } }],
      pageNumbers: { part: 'word/document.xml', sha256: 'b'.repeat(64), paragraphs: [[4, [{ code: 'PAGE', locked: false, from: '1', to: '2' }]]] },
      splicedParts: [{ part: 'word/document.xml', sha256: 'c'.repeat(64), paragraphs: [0, 1], changed: [1], inserted: [{ before: 0 }, { after: 1 }], replaced: [[5, 'key']], stayed }],
    };
    const read = pooledReader(schema, { limits })(written({ ...empty, paragraphIds }, { part: 'word/document.xml', packageSha256: 'd', ordinals: [0, null, 2] }, true)) as never;
    expect(read).toMatchObject({
      fieldsInChanges: true,
      ordinals: { ordinals: [0, null, 2] },
      request: {
        paragraphIds: {
          patchedParts: [{ paraIds: [{ $0: 3, $1: '00000003' }] }],
          touchedParts: [{ unedited: [{ $0: 1, $1: '00000004' }], lines: { edited: [{ $0: 2, $1: '00000005' }], stayed: [{ runs: [{ paragraph: { $is: 'inserted', $of: 3 } }, { paragraph: { $is: 'source', $of: 7 } }] }] } }],
          pageNumbers: { paragraphs: [{ $0: 4, $1: [{ code: 'PAGE', locked: false, from: '1', to: '2' }] }] },
          splicedParts: [{ inserted: [{ $is: 'before', $of: 0 }, { $is: 'after', $of: 1 }], replaced: [{ $0: 5, $1: 'key' }], stayed: [{ runs: [{ paragraph: { $is: 'inserted', $of: 3 } }, { paragraph: { $is: 'source', $of: 7 } }] }] }],
        },
      },
    });
  });

  test('carries which opened field each field of a line is', () => {
    const fieldOrigins = { part: 'word/document.xml', fields: [[4, 0, 2], [4, 1, 2]] };
    const document = { content: [{ type: 'paragraph', content: [], fieldOrigins }] };
    const paragraphIds = { assignments: [], patchedParts: [], openedFields: [['word/document.xml', null], ['word/footnotes.xml', '<w:p/>']] } as unknown as RustParagraphIds;
    const read = pooledReader(schema, { limits })(written({ ...empty, document, paragraphIds } as SaveRequest));
    expect(read).toMatchObject({
      request: {
        document: { content: [{ fieldOrigins }] },
        paragraphIds: { openedFields: [{ $0: 'word/document.xml' }, { $0: 'word/footnotes.xml', $1: '<w:p/>' }] },
      },
    });
  });

  test('carries what the lines of an earlier file are called', () => {
    const touched = { part: 'word/document.xml', touched: [1], opened: '<w:document/>', names: [[null, [null, '#1']], ['3', ['#2']]] };
    const paragraphIds = { assignments: [], patchedParts: [], touchedParts: [touched] } as unknown as RustParagraphIds;
    const read = pooledReader(schema, { limits })(written({ ...empty, paragraphIds }));
    expect(read).toMatchObject({
      request: { paragraphIds: { touchedParts: [{ opened: '<w:document/>', names: [{ $1: [null, '#1'] }, { $0: '3', $1: ['#2'] }] }] } },
    });
  });

  test('keeps each null of a paragraph patch, which says that a value is taken away', () => {
    const taken = { bold: null, numPr: null, fontFamily: { hAnsi: null } };
    const sha = 'd'.repeat(64);
    const present = { state: 'present', value: null };
    const patch = {
      ordinal: 1, sessionKey: 'k', resultSha256: sha, paraInherit: taken, markInherit: taken, atomEdits: [{ at: 0, payload: taken }],
      seed: { units: [{ kind: 'text', text: 'a', attrs: taken }], properties: taken, unitSha256: sha, inherit: { paragraph: taken, runs: [taken], paragraphMark: taken } },
      textEdits: [{ from: 0, to: 1, insert: [{ text: 'b', attrs: taken, inherit: taken }], donor: { kind: 'pilcrow' } }],
      runEdits: [{ from: 0, to: 1, deltas: [{ path: ['bold'], before: { state: 'missing' }, after: present }], target: taken, inherit: taken }],
      paraDeltas: [{ path: ['numPr'], before: present, after: { state: 'missing' } }],
    };
    const splice = { part: 'word/document.xml', sha256: sha, paragraphs: [1], changed: [1], paragraphPatches: [patch] };
    const paragraphIds = { assignments: [], patchedParts: [], splicedParts: [splice] } as unknown as RustParagraphIds;
    const read = pooledReader(schema, { limits })(written({ ...empty, paragraphIds })) as {
      request: { paragraphIds: { splicedParts: [{ paragraphPatches: unknown[] }] } };
    };
    expect(read.request.paragraphIds.splicedParts[0].paragraphPatches).toEqual([patch]);
  });

  test('is none where a pair is no pair, an object names two kinds, a number is none, or a plan holds a field nobody knows', () => {
    const plan = (splice: object) => ({
      ...empty, paragraphIds: { assignments: [], patchedParts: [], splicedParts: [{ part: 'a', sha256: 'b', paragraphs: [], changed: [], ...splice }] } as unknown as RustParagraphIds,
    });
    expect(writeSaveMessage(plan({ inserted: [{ before: 0 }], replaced: [[1, 'k']] }))).toBeDefined();
    const at = { part: 'a', sha256: 'b', paragraphs: [], changed: [] };
    for (const splice of [{ later: 1 }, { stayed: [{ ordinal: 1, width: 1, runs: [{ from: 0, to: 1, at: 0, width: 1, paragraph: { source: 1 }, later: 1 }] }] }, { tablePatches: [{ ordinal: 1, before: at, after: at, later: 1 }] }]) {
      expect(writeSaveMessage(plan(splice))).toBeUndefined();
    }
    expect(writeSaveMessage(plan({ later: undefined, tablePatches: [{ ordinal: 1, before: { later: 1 }, after: null }] }))).toBeDefined();
    for (const splice of [{ inserted: [{ before: 0, after: 1 }] }, { inserted: [{}] }, { replaced: [[1, 'k', 2]] }, { replaced: [[1]] }, { changed: [1.5] }, { changed: [NaN] }]) {
      expect(writeSaveMessage(plan(splice))).toBeUndefined();
    }
  });

  test('carries where the breaks of a part belong', () => {
    const splice = {
      part: 'word/document.xml', sha256: 'c'.repeat(64), paragraphs: [0, 1], changed: [],
      breaks: { lines: [[1, [0, 2], [true, false]], [4, [], []]], counted: [3] },
    };
    const paragraphIds = { assignments: [], patchedParts: [], splicedParts: [splice] } as unknown as RustParagraphIds;
    const read = pooledReader(schema, { limits })(written({ ...empty, paragraphIds }));
    expect(read).toMatchObject({
      request: {
        paragraphIds: {
          splicedParts: [{ breaks: { lines: [{ $0: 1, $1: [0, 2], $2: [true, false] }, { $0: 4, $1: [], $2: [] }], counted: [3] } }],
        },
      },
    });
  });

  test('carries a table that was deleted, and how its part may be written', () => {
    const before = { type: 'table', rows: [] };
    const tablePatches = [{ ordinal: 3, before, after: null, whole: true }, { ordinal: 9, before, after: { ...before, rows: [null] }, rowPlan: true }];
    const splice = { part: 'word/document.xml', sha256: 'c'.repeat(64), paragraphs: [], changed: [], tablePatches };
    const paragraphIds = { assignments: [], patchedParts: [], splicedParts: [splice] } as unknown as RustParagraphIds;
    const read = pooledReader(schema, { limits })(written({ ...empty, paragraphIds })) as {
      request: { paragraphIds: { splicedParts: [{ tablePatches: unknown[] }] } };
    };
    expect(read.request.paragraphIds.splicedParts[0].tablePatches).toEqual(tablePatches);
  });

  test('holds nothing of a model that threw while it was read', () => {
    const alone = written(empty);
    const document = {
      content: [{ type: 'rawXml', xml: 'left behind' }],
      get finalSectionProperties(): never {
        throw new RangeError('of the model');
      },
    };
    expect(() => writeSaveMessage({ ...empty, document } as SaveRequest)).toThrow('of the model');
    expect(written(empty)).toEqual(alone);
  });

  test('is as free in size as JSON was', () => {
    const src = `data:image/png;base64,${'A'.repeat(70 * 2 ** 20)}`;
    const request = { ...empty, document: { content: [{ type: 'rawXml', xml: src }] } } as SaveRequest;
    expect(() => pooledWriter(schema, { nullAsAbsent: true }).write({ request })).toThrow();
    const read = pooledReader(schema, { limits })(written(request)) as { request: { document: { content: [{ xml: string }] } } };
    expect(read.request.document.content[0].xml.length).toBe(src.length);
  });
});
