import { describe, expect, it } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx } from './index';
import {
  SAVE_PATHS, SOURCE_ROWS, W, W14, documentXml, setupStructuralPackageSaves, structuralFixture,
} from './structuralSaveTestSupport';

const save = setupStructuralPackageSaves();
const insert = '<w:ins w:id="32" w:author="Alice" w:date="2026-01-05T10:00:00Z"/>';
const deletion = '<w:del w:id="33" w:author="Carol" w:date="2026-01-07T10:00:00Z"/>';

function source(changes: string) {
  const bytes = structuralFixture(`<w:document xmlns:w="${W}" xmlns:w14="${W14}">`);
  const parts = new Map(Object.entries(unzipContainer(bytes)));
  const row = SOURCE_ROWS[1]!;
  const xml = documentXml(bytes).replace(row, row.replace('</w:trPr>', `${changes}</w:trPr>`));
  parts.set('word/document.xml', toBytes(xml));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

function checkBoth(bytes: Uint8Array) {
  const xml = documentXml(bytes);
  const props = xml.match(/<w:trPr>(.*?)<\/w:trPr>/g)?.filter(p => p.includes('w:ins')) ?? [];
  expect(props).toHaveLength(1);
  expect(props[0]).toMatch(/<w:ins\b[^>]*w:author="Alice"/);
  expect(props[0]).toMatch(/<w:del\b[^>]*w:author="Carol"/);
  const ids = [...props[0]!.matchAll(/w:id="(\d+)"/g)].map(m => m[1]);
  expect(ids).toHaveLength(2);
  expect(new Set(ids).size).toBe(2);
  expect(xml).toContain('last row');
}

describe.each([...SAVE_PATHS])('%s retains both tracked changes on one row', (path) => {
  it('saves a suggested deletion and reopens it with the original insertion', async () => {
    const saved = await save(path, source(insert), engine => {
      const at = { story: 'body', tableIndex: 0, row: 1, column: 0 };
      engine.deleteRow({ anchor: at, head: at }, { name: 'Carol', date: '2026-01-07T10:00:00Z' });
    });
    checkBoth(saved);
    const session = await createYrsSession();
    try {
      session.openDocx(saved.slice(), true);
      expect(session.listRevisions().map(r => r.kind).sort()).toEqual(['trDel', 'trIns']);
      const first = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId: first.paraId, offset: 0 }, 'Next ');
      const second = await saveYrsDocx(session, {updateModifiedDate: false});
      expect(second.structureDropped ?? null).toBeNull();
      checkBoth(second.bytes);
      expect(documentXml(second.bytes)).toContain('Next ');
    } finally { session.destroy(); }
  }, 30000);
});

it.each([true, false])('reads both changes from a source row (openDocx: %s)', async (open) => {
  const session = await createYrsSession();
  try {
    const bytes = source(insert + deletion);
    if (open) session.openDocx(bytes, true);
    else session.seedFromDocx(bytes);
    expect(session.listRevisions().map(r => r.kind).sort()).toEqual(['trDel', 'trIns']);
  } finally { session.destroy(); }
});
