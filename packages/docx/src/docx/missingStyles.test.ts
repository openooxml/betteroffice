import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, rezipContainer, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from '../yrs';
import { storiesDocx } from '../yrs/__fixtures__/storiesDocx';
import { documentToYrs } from '../yrs/documentToYrs';
import { parseDocx } from '.';
import { partText, toBytes } from './rezip/parts';

beforeAll(async () => {
  await preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm'))));
  await preloadOpcWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm'))));
}, 30_000);

function source() {
  const parts = unzipContainer(storiesDocx());
  const body = partText(parts['word/document.xml'])!;
  parts['word/document.xml'] = toBytes(body.replace(
    '<w:p>', '<w:p><w:pPr><w:rPr><w:sz w:val="36"/></w:rPr></w:pPr>'
  ));
  return rezipContainer(parts);
}

function spacing(session: YrsSession) {
  return ['body', 'body:t0:r0c0', 'hf:rIdH2', 'hf:rIdF1', 'fn:1', 'body:sdt0'].map(story => {
    const { spaceAfter, lineSpacing, lineSpacingRule } = session.paragraphs(story)[0]!.properties;
    return { spaceAfter, lineSpacing, lineSpacingRule };
  });
}

const save = async (session: YrsSession) => (await saveYrsDocx(session, { updateModifiedDate: false })).bytes;

test('only an absent styles part leaves the font default unset after a JSON copy', async () => {
  const parts = unzipContainer(source());
  const start = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
  for (const xml of [
    undefined,
    start + '/>',
    start + '><w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults></w:styles>',
  ]) {
    if (xml) parts['word/styles.xml'] = toBytes(xml);
    const parsed = await parseDocx(rezipContainer(parts).slice().buffer, { preloadFonts: false });
    const request = buildResidentRegionLayoutRequest(parsed, 24, {});
    expect(request.renderEnv.docDefaultFontSize).toBe(xml ? 10 : undefined);
    const copy = JSON.parse(JSON.stringify(parsed));
    copy.package.headers = parsed.package.headers;
    expect(buildResidentRegionLayoutRequest(copy, 24, {})).toEqual(request);
  }
});

test('absent styles give both seeders inherited spacing across stories and preserve the paragraph mark size', async () => {
  const bytes = source();
  const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const native = await createYrsSession();
  const model = await createYrsSession();
  try {
    native.seedFromDocx(bytes);
    model.openDocx(bytes, false);
    documentToYrs(model, parsed);
    const expected = spacing(native);
    for (const props of expected) {
      expect(props).toEqual({ spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto' });
    }
    expect(spacing(model)).toEqual(expected);
    for (const session of [native, model]) {
      const { renderEnv } = buildResidentRegionLayoutRequest(session.materializeDocx(), 24, {});
      expect(renderEnv).not.toHaveProperty('docDefaultFontSize');
      const [first] = session.yrsBlocksForStory('body', renderEnv) as { runs: { fontSize: number }[] }[];
      expect(first!.runs[0]!.fontSize).toBe(18);
      expect(await save(session)).toEqual(bytes);
      const { paraId } = session.paragraphs('body')[0]!;
      session.insertText({ story: 'body', paraId, offset: 0 }, 'X');
      const saved = await save(session);
      const parts = unzipContainer(saved);
      expect(parts['word/styles.xml']).toBeUndefined();
      for (const part of Object.values(parts)) {
        expect(partText(part)).not.toContain('<w:spacing');
      }
      const reopened = await createYrsSession();
      try {
        reopened.seedFromDocx(saved);
        expect(reopened.paragraphs('body')[0]!.text).toStartWith('XIntro');
        expect(spacing(reopened)).toEqual(expected);
        expect(await save(reopened)).toEqual(saved);
      } finally {
        reopened.destroy();
      }
    }
  } finally {
    native.destroy();
    model.destroy();
  }
}, 30_000);
