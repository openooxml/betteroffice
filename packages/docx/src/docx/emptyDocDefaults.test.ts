import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { createStyleResolver } from '../styles';
import type { Document, StyleDefinitions } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession } from '../yrs';
import { documentToYrs } from '../yrs/documentToYrs';
import { saveYrsDocx } from '../yrs/saveYrsDocx';
import { parseDocx } from '.';
import { createEmptyDocx } from './rezip';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from './rezip/parts';
import { renderEnvironment } from './structuredExport';
import { readDocxContainer } from './zipContainer';

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')))), 30_000);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docx(styles: string): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'));
  parts.set('_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'));
  parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'));
  parts.set('word/styles.xml', toBytes(styles));
  parts.set('word/document.xml', toBytes(`<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p></w:body></w:document>`));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

type Spacing = { after?: number; line?: number } | undefined;

async function spacings(bytes: Uint8Array) {
  const lowered = async (open: (session: Awaited<ReturnType<typeof createYrsSession>>) => void | Promise<void>, clientId: number) => {
    const session = await createYrsSession({ clientId });
    try {
      await open(session);
      const blocks = session.yrsBlocksForStory('body', {}) as Array<{ kind: string; attrs?: { spacing?: Spacing } }>;
      expect(blocks[0]?.kind).toBe('paragraph');
      return blocks[0]!.attrs?.spacing;
    } finally {
      session.destroy();
    }
  };
  const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const { document, styles } = parsed.package;
  const restored: Document = JSON.parse(JSON.stringify({ package: { document, styles } }));
  return {
    styles,
    restored: restored.package.styles,
    rust: await lowered((session) => { session.seedFromDocx(bytes); }, 24860),
    ts: await lowered((session) => { documentToYrs(session, parsed); }, 24861),
    supplied: await lowered((session) => { documentToYrs(session, restored); }, 24862),
  };
}

test('an empty pPrDefault leaves unstyled paragraphs without spacing in both seeders', async () => {
  const { rust, ts, supplied } = await spacings(docx(`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style></w:styles>`));
  expect(ts).toEqual(rust);
  expect(supplied).toEqual(ts);
  expect(rust?.after ?? 0).toBe(0);
  expect(rust?.line ?? 1).toBe(1);
});

test('parsed styles without docDefaults keep Word spacing through JSON and both seeders', async () => {
  const { styles, restored, rust, ts, supplied } = await spacings(docx(`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style></w:styles>`));
  for (const model of [styles, restored]) {
    expect(model?.docDefaults).toEqual({
      pPr: { spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto' },
    });
  }
  expect(ts).toEqual(rust);
  expect(supplied).toEqual(ts);
  expect(rust?.after).toBeCloseTo(160 / 15, 6);
  expect(rust?.line).toBeCloseTo(278 / 240, 9);
});

test('supplied models keep their paragraph defaults', async () => {
  const source = docx(`<w:styles xmlns:w="${W}"/>`);
  const { package: { document } } = await parseDocx(source.slice().buffer, { preloadFonts: false });
  const cases: [StyleDefinitions | undefined, number | undefined, number | undefined][] = [
    [undefined, undefined, 259],
    [{ styles: [] }, 259, 259],
    [{ styles: [], docDefaults: {} }, undefined, undefined],
  ];
  for (const [styles, seededLine, resolvedLine] of cases) {
    const session = await createYrsSession({ clientId: 24864 });
    try {
      documentToYrs(session, { package: { document, styles } });
      const props = session.paragraphs('body')[0]!.properties;
      expect(props.spaceAfter ?? undefined).toBe(seededLine ? 160 : undefined);
      expect(props.lineSpacing ?? undefined).toBe(seededLine);
      expect(props.lineSpacingRule ?? undefined).toBe(seededLine ? 'auto' : undefined);
      const inheritance = session.runInheritance(styles);
      try {
        for (const resolved of [
          createStyleResolver(styles).resolveParagraphStyle(undefined).paragraphFormatting,
          inheritance.paragraphFormatting(null, undefined),
        ]) {
          expect(resolved?.spaceAfter).toBe(resolvedLine ? 160 : undefined);
          expect(resolved?.lineSpacing).toBe(resolvedLine);
          expect(resolved?.lineSpacingRule).toBe(resolvedLine ? 'auto' : undefined);
        }
      } finally {
        inheritance.dispose();
      }
    } finally {
      session.destroy();
    }
  }
});

test('createEmptyDocx keeps its explicit template spacing', async () => {
  const { styles, rust, ts } = await spacings(new Uint8Array(await createEmptyDocx()));
  expect(styles?.docDefaults?.pPr).toMatchObject({
    spaceAfter: 200, lineSpacing: 276, lineSpacingRule: 'auto',
  });
  expect(ts).toEqual(rust);
  expect(rust?.after).toBeCloseTo(200 / 15, 6);
  expect(rust?.line).toBeCloseTo(276 / 240, 9);
});

test('text edits preserve the styles part and leave paragraph spacing inherited', async () => {
  const styles = `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/></w:styles>`;
  const source = docx(styles);
  const parsed = await parseDocx(source.slice().buffer, { preloadFonts: false });
  const { renderEnv } = buildResidentRegionLayoutRequest(parsed, 24, renderEnvironment(parsed, undefined));
  expect(renderEnv.docDefaultFontSize).toBe(10);
  expect(renderEnv.paragraphStyleFontSizes).toEqual({ Normal: 10 });
  expect(renderEnv.defaultParagraphStyleId).toBe('Normal');
  expect(renderEnv.docDefaultLanguage).toBeUndefined();
  expect(renderEnv.hyperlinkStyleFontSizes).toBeUndefined();
  expect(renderEnv.tableStyleCellMargins).toBeUndefined();
  expect(renderEnv.defaultTableStyleId).toBeUndefined();
  const session = await createYrsSession({ clientId: 24863 });
  try {
    session.seedFromDocx(source);
    const { paraId, properties } = session.paragraphs('body')[0]!;
    expect(properties).toMatchObject({ spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto' });
    session.insertText({ story: 'body', paraId, offset: 0 }, 'Edited ');
    const { bytes } = await saveYrsDocx(session);
    const saved = readDocxContainer(bytes.buffer as ArrayBuffer);
    expect(saved.text('word/document.xml')).toContain('Edited ');
    expect(saved.text('word/document.xml')).not.toContain('<w:spacing');
    expect(saved.text('word/styles.xml')).toBe(styles);
  } finally {
    session.destroy();
  }
});
