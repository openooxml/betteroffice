import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import { createStyleResolver } from '../styles';
import { preloadEditWasm } from '../wasm/edit';
import { createYrsSession } from '../yrs';
import { documentToYrs } from '../yrs/documentToYrs';
import { saveYrsDocx } from '../yrs/saveYrsDocx';
import { parseDocx } from '.';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from './rezip/parts';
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

async function spacings(bytes: Uint8Array): Promise<[Spacing, Spacing]> {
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
  return [
    await lowered((session) => { session.seedFromDocx(bytes); }, 24860),
    await lowered((session) => { documentToYrs(session, parsed); }, 24861),
  ];
}

test('an empty docDefaults element leaves unstyled paragraphs without spacing in both seeders', async () => {
  const [rust, ts] = await spacings(docx(`<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault/><w:pPrDefault/></w:docDefaults><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/></w:style></w:styles>`));
  expect(ts).toEqual(rust);
  expect(rust?.after ?? 0).toBe(0);
  expect(rust?.line ?? 1).toBe(1);
});

test('a styles part without docDefaults or Normal keeps Word\'s Normal fallback in both seeders', async () => {
  const [rust, ts] = await spacings(docx(`<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style></w:styles>`));
  expect(ts).toEqual(rust);
  expect(rust?.after).toBeCloseTo(160 / 15, 6);
  expect(rust?.line).toBeCloseTo(278 / 240, 9);
});

test('the parsed model, style resolver and both seeders agree on paragraph defaults', async () => {
  const cases: { xml: string; after: number | null; line: number | null }[] = JSON.parse(
    readFileSync(resolve(import.meta.dir, '../../../../crates/docx-edit/tests/fixtures/paragraph-defaults/cases.json'), 'utf8')
  );
  for (const present of [false, true]) {
    for (const entry of cases) {
      const { after, line } = present ? entry : cases[0]!;
      const bytes = docx(present ? `<w:styles xmlns:w="${W}"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">${entry.xml}</w:styles>` : undefined);
      const { package: { styles } } = await parseDocx(bytes.slice().buffer, { preloadFonts: false });
      const resolved = createStyleResolver(styles).resolveParagraphStyle(undefined);
      for (const props of [styles?.docDefaults?.pPr, resolved.paragraphFormatting]) {
        expect(props?.spaceAfter ?? null).toBe(after);
        expect(props?.lineSpacing ?? null).toBe(line);
        expect(props?.lineSpacingRule).toBe(line === null ? undefined : 'auto');
      }
      const [rust, ts] = await spacings(bytes);
      expect(ts).toEqual(rust);
      expect(rust?.after ?? 0).toBeCloseTo((after ?? 0) / 15, 6);
      expect(rust?.line ?? 1).toBeCloseTo((line ?? 240) / 240, 9);
    }
  }
});

test('editing without a styles part writes no direct paragraph spacing', async () => {
  const session = await createYrsSession({ clientId: 24862 });
  try {
    session.seedFromDocx(docx());
    const { paraId } = session.paragraphs('body')[0]!;
    session.insertText({ story: 'body', paraId, offset: 0 }, 'Edited ');
    const { bytes } = await saveYrsDocx(session);
    const saved = readDocxContainer(bytes.buffer as ArrayBuffer);
    expect(saved.text('word/document.xml')).not.toContain('<w:spacing');
    expect(saved.text('word/styles.xml')).toBeNull();
  } finally {
    session.destroy();
  }
});
