import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import { createStyleResolver } from '../styles';
import type { StyleDefinitions } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession } from '../yrs';
import { documentToYrs } from '../yrs/documentToYrs';
import { saveYrsDocx } from '../yrs/saveYrsDocx';
import { parseDocx } from '.';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from './rezip/parts';
import { renderEnvironment } from './structuredExport';
import { readDocxContainer } from './zipContainer';

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')))), 30_000);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function docx(styles?: string): Uint8Array {
  const parts: PartsMap = new Map();
  const override = styles === undefined ? '' : '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>';
  parts.set('[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${override}</Types>`));
  parts.set('_rels/.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'));
  if (styles !== undefined) {
    parts.set('word/_rels/document.xml.rels', toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>'));
    parts.set('word/styles.xml', toBytes(styles));
  }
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
      return blocks.find((block) => block.kind === 'paragraph')?.attrs?.spacing;
    } finally {
      session.destroy();
    }
  };
  const parsed = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
  const styles = parsed.package.styles;
  const { styles: restored } = JSON.parse(JSON.stringify({ styles })) as { styles?: StyleDefinitions };
  return {
    styles,
    restored,
    rust: await lowered((session) => { session.seedFromDocx(bytes); }, 24860),
    ts: await lowered((session) => { documentToYrs(session, parsed); }, 24861),
    supplied: await lowered((session) => {
      documentToYrs(session, { ...parsed, package: { ...parsed.package, styles: restored } });
    }, 24862),
  };
}

test('an empty pPrDefault leaves unstyled paragraphs without spacing in both seeders', async () => {
  const { rust, ts, supplied } = await spacings(docx(`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style></w:styles>`));
  expect(ts).toEqual(rust);
  expect(supplied).toEqual(ts);
  expect(rust?.after ?? 0).toBe(0);
  expect(rust?.line ?? 1).toBe(1);
});

test('a styles part without docDefaults or Normal keeps Word\'s Normal fallback in both seeders', async () => {
  const { rust, ts, supplied } = await spacings(docx(`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style></w:styles>`));
  expect(ts).toEqual(rust);
  expect(supplied).toEqual(ts);
  expect(rust?.after).toBeCloseTo(160 / 15, 6);
  expect(rust?.line).toBeCloseTo(278 / 240, 9);
});

test('paragraph defaults resolve and seed identically after a JSON round trip of parsed styles', async () => {
  const cases: { xml: string; after: number | null; line: number | null }[] = JSON.parse(
    readFileSync(resolve(import.meta.dir, '../../../../crates/docx-edit/tests/fixtures/paragraph-defaults/cases.json'), 'utf8')
  );
  for (const present of [false, true]) {
    for (const entry of present ? cases : cases.slice(0, 1)) {
      const { after, line } = entry;
      const bytes = docx(present ? `<w:styles xmlns:w="${W}"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">${entry.xml}</w:styles>` : undefined);
      const { styles, restored, rust, ts, supplied } = await spacings(bytes);
      const resolved = createStyleResolver(styles).resolveParagraphStyle(undefined);
      const roundTrip = createStyleResolver(restored).resolveParagraphStyle(undefined);
      if (!present) expect(styles).toBeUndefined();
      if (line === null) expect(restored?.docDefaults).toEqual({});
      const formats = [resolved.paragraphFormatting, roundTrip.paragraphFormatting];
      if (present) formats.push(styles?.docDefaults?.pPr);
      for (const props of formats) {
        expect(props?.spaceAfter ?? null).toBe(after);
        expect(props?.lineSpacing ?? null).toBe(line);
        expect(props?.lineSpacingRule).toBe(line === null ? undefined : 'auto');
      }
      expect(ts).toEqual(rust);
      expect(supplied).toEqual(ts);
      expect(rust?.after ?? 0).toBeCloseTo((after ?? 0) / 15, 6);
      expect(rust?.line ?? 1).toBeCloseTo((line ?? 240) / 240, 9);
    }
  }
});

test('supplied models inherit Word spacing only when docDefaults is missing or null', async () => {
  const parsed = await parseDocx(docx().slice().buffer, { preloadFonts: false });
  const cases: [StyleDefinitions | undefined, boolean][] = [
    [undefined, true],
    [{ styles: [] }, true],
    [JSON.parse('{"styles":[],"docDefaults":null}'), true],
    [{ styles: [], docDefaults: {} }, false],
    [{ styles: [], docDefaults: { rPr: { fontSize: 22 } } }, false],
    [{ styles: [], docDefaults: { pPr: {} } }, false],
  ];
  for (const [styles, fallback] of cases) {
    const session = await createYrsSession({ clientId: 24864 });
    try {
      documentToYrs(session, { ...parsed, package: { ...parsed.package, styles } });
      const resolved = createStyleResolver(styles).resolveParagraphStyle(undefined);
      const inheritance = session.runInheritance(styles);
      try {
        for (const props of [
          session.paragraphs('body')[0]!.properties,
          resolved.paragraphFormatting,
          inheritance.paragraphFormatting(null, undefined),
        ]) {
          expect(props?.spaceAfter ?? null).toBe(fallback ? 160 : null);
          expect(props?.lineSpacing ?? null).toBe(fallback ? 278 : null);
          expect(props?.lineSpacingRule ?? null).toBe(fallback ? 'auto' : null);
        }
      } finally {
        inheritance.dispose();
      }
    } finally {
      session.destroy();
    }
  }
});

for (const styles of [undefined, `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"/></w:styles>`]) {
  test(`layout preserves font and style defaults when ${styles ? 'docDefaults' : 'styles.xml'} is absent`, async () => {
    const parsed = await parseDocx(docx(styles).slice().buffer, { preloadFonts: false });
    const { renderEnv } = buildResidentRegionLayoutRequest(parsed, 24, renderEnvironment(parsed, undefined));
    expect(renderEnv.docDefaultFontSize).toBe(styles ? 10 : undefined);
    expect(renderEnv.paragraphStyleFontSizes).toEqual(styles ? { Normal: 10 } : undefined);
    expect(renderEnv.defaultParagraphStyleId).toBe(styles ? 'Normal' : undefined);
    expect(renderEnv.docDefaultLanguage).toBeUndefined();
    expect(renderEnv.hyperlinkStyleFontSizes).toBeUndefined();
    expect(renderEnv.tableStyleCellMargins).toBeUndefined();
    expect(renderEnv.defaultTableStyleId).toBeUndefined();
    const resolved = createStyleResolver(parsed.package.styles).resolveParagraphStyle(undefined);
    expect(resolved.paragraphFormatting).toMatchObject({
      spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto',
    });
  });

  test(`text edits inherit Word spacing without writing it when ${styles ? 'docDefaults' : 'styles.xml'} is absent`, async () => {
    const session = await createYrsSession({ clientId: 24863 });
    try {
      session.seedFromDocx(docx(styles));
      const { paraId, properties } = session.paragraphs('body')[0]!;
      expect(properties).toMatchObject({ spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto' });
      session.insertText({ story: 'body', paraId, offset: 0 }, 'Edited ');
      const { bytes } = await saveYrsDocx(session);
      const saved = readDocxContainer(bytes.buffer as ArrayBuffer);
      const xml = saved.text('word/document.xml');
      expect(xml).toContain('Edited ');
      expect(xml).not.toContain('<w:spacing');
      expect(saved.text('word/styles.xml')).toBe(styles ?? null);
    } finally {
      session.destroy();
    }
  });
}
