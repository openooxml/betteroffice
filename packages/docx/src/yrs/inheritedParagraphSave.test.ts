import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { parseDocx } from '../docx';
import { repackDocx } from '../docx/rezip';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { readDocxContainer } from '../docx/zipContainer';
import { computeLayout, getLayoutKernelInputs } from '../editor/computeLayout';
import type { LayoutBlock } from '../layout/pagination/types';
import type { Document } from '../types/document';
import { preloadEditWasm } from '../wasm/edit';
import { documentToYrs } from './documentToYrs';
import { createYrsSession, type YrsParagraphAttrs, type YrsSession } from './index';
import { captureSessionSave, saveYrsDocx, writeSessionSave } from './saveYrsDocx';
import { paragraphAttrsToFormatting } from './saveFormatting';
import { headerFooterStoryId } from './storyAttributes';
import { yrsToDocument } from './yrsToDocument';

type Seeder = 'native' | 'projected';
type Save = 'editor' | 'repack' | 'public';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE_DOC = 'application/vnd.openxmlformats-officedocument';
const HEADER_FILENAME = 'HEADER1.XML';
const HEADER_PART = `word/${HEADER_FILENAME}`;
const HEADER_RELATIONSHIP = 'rIdHeader';

beforeAll(() => preloadEditWasm(new Uint8Array(readFileSync(
  resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')
))), 30_000);

function fixture(
  thirdProperties = '',
  normalProperties = '',
  extraStyles = '',
  {
    styles, numbering, table, normalBasedOn, firstProperties, tableStyle, cellProperties, headerProperties, latentStyles,
    extraParagraphs = 0,
    defaults = '<w:spacing w:after="200" w:line="276" w:lineRule="auto"/>',
  }: {
    styles?: string; numbering?: string; table?: boolean; normalBasedOn?: string;
    firstProperties?: string; tableStyle?: string; cellProperties?: string; headerProperties?: string;
    latentStyles?: string; defaults?: string; extraParagraphs?: number;
  } = {}
): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(`<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="${OFFICE_DOC}.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="${OFFICE_DOC}.wordprocessingml.styles+xml"/>
  ${numbering ? `<Override PartName="/word/numbering.xml" ContentType="${OFFICE_DOC}.wordprocessingml.numbering+xml"/>` : ''}
  ${headerProperties ? `<Override PartName="/${HEADER_PART}" ContentType="${OFFICE_DOC}.wordprocessingml.header+xml"/>` : ''}
</Types>`));
  parts.set('_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/>
</Relationships>`));
  parts.set('word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="styles" Type="${R}/styles" Target="styles.xml"/>
  ${numbering ? `<Relationship Id="numbering" Type="${R}/numbering" Target="numbering.xml"/>` : ''}
  ${headerProperties ? `<Relationship Id="${HEADER_RELATIONSHIP}" Type="${R}/header" Target="${HEADER_FILENAME}"/>` : ''}
</Relationships>`));
  if (numbering) parts.set('word/numbering.xml', toBytes(`<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`));
  if (headerProperties) {
    parts.set(HEADER_PART, toBytes(`<w:hdr xmlns:w="${W}"><w:p><w:pPr>${headerProperties}</w:pPr><w:r><w:t>Header QA</w:t></w:r></w:p></w:hdr>`));
  }
  parts.set('word/styles.xml', toBytes(styles ?? `<w:styles xmlns:w="${W}">
  ${defaults ? `<w:docDefaults><w:pPrDefault><w:pPr>${defaults}</w:pPr></w:pPrDefault></w:docDefaults>` : ''}
  ${latentStyles ?? ''}
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>${normalBasedOn ? `<w:basedOn w:val="${normalBasedOn}"/>` : ''}${normalProperties ? `<w:pPr>${normalProperties}</w:pPr>` : ''}</w:style>
  ${extraStyles}
</w:styles>`));
  const tableProperties = tableStyle ? `<w:tblPr><w:tblStyle w:val="${tableStyle}"/></w:tblPr>` : '';
  parts.set('word/document.xml', toBytes(`<w:document xmlns:w="${W}"${headerProperties ? ` xmlns:r="${R}"` : ''}><w:body>
  <w:p>${firstProperties ? `<w:pPr>${firstProperties}</w:pPr>` : ''}<w:r><w:t>Finding QA</w:t></w:r></w:p>
  <w:p><w:r><w:t>Conclusion QA</w:t></w:r></w:p>${'<w:p><w:r><w:t>Body QA</w:t></w:r></w:p>'.repeat(extraParagraphs)}
  ${thirdProperties ? `<w:p><w:pPr>${thirdProperties}</w:pPr><w:r><w:t>Override QA</w:t></w:r></w:p>` : ''}
  ${table ? `<w:tbl>${tableProperties}<w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p>${cellProperties ? `<w:pPr>${cellProperties}</w:pPr>` : ''}<w:r><w:t>Cell QA</w:t></w:r></w:p></w:tc></w:tr></w:tbl>` : ''}
  ${headerProperties ? `<w:sectPr><w:headerReference w:type="default" r:id="${HEADER_RELATIONSHIP}"/></w:sectPr>` : ''}
</w:body></w:document>`));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function saveOnce(
  bytes: Uint8Array,
  seeder: Seeder,
  save: Save,
  edit?: (session: YrsSession) => void
): Promise<Uint8Array> {
  const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
  const session = await createYrsSession({ clientId: 66101 });
  try {
    let base: Document;
    if (seeder === 'native') {
      session.seedFromDocx(bytes);
      base = session.materializeDocx()!;
      expect(base.package.document.content.map((block) =>
        block.type === 'paragraph' ? block.formatting : undefined
      )).toEqual(parsed.package.document.content.map((block) =>
        block.type === 'paragraph' ? block.formatting : undefined
      ));
    } else {
      documentToYrs(session, parsed);
      base = parsed;
    }
    const first = session.paragraphs('body')[0]!;
    expect(first.properties.spaceAfter).toBe(200);
    expect(first.properties.lineSpacing).toBe(276);
    edit?.(session);
    if (save === 'public') {
      session.insertText({ story: 'body', paraId: first.paraId, offset: 0 }, 'Edited ');
      return (await saveYrsDocx(session)).bytes;
    }
    if (save === 'repack') return new Uint8Array(await repackDocx(yrsToDocument(session, base)));
    const capture = captureSessionSave(session);
    const saved = await writeSessionSave(
      session,
      yrsToDocument(session, base),
      capture,
      base.originalBuffer ?? (bytes.buffer as ArrayBuffer),
      {},
      () => false
    );
    return saved.bytes;
  } finally {
    session.destroy();
  }
}

function documentXml(bytes: Uint8Array, part = 'word/document.xml'): string {
  const xml = readDocxContainer(bytes.buffer as ArrayBuffer).text(part);
  expect(xml).not.toBeNull();
  return xml!;
}

function spacingTags(xml: string): string[] {
  return xml.match(/<w:spacing\b[^>]*\/>/g) ?? [];
}

function paragraphs(xml: string): string[] {
  return xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) ?? [];
}

for (const seeder of ['native', 'projected'] as const) {
  const saves: Save[] = seeder === 'native' ? ['editor', 'repack', 'public'] : ['editor', 'repack'];
  for (const save of saves) {
    test(`${seeder} ${save} keeps document-default spacing inherited through three reopen cycles`, async () => {
      let bytes = fixture();
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save);
        const xml = documentXml(bytes);
        expect(xml).not.toContain('<w:spacing');
        expect(paragraphs(xml)).toHaveLength(2);
        expect(xml).toContain('Finding QA');
        expect(xml).toContain('Conclusion QA');
        if (save === 'public') expect(xml).toContain('Edited '.repeat(cycle + 1));
      }
    });

    for (const spacing of [
      '<w:spacing w:after="0"/>',
      '<w:spacing w:after="200"/>',
      '<w:spacing w:after="120" w:line="276" w:lineRule="auto"/>',
    ]) {
      test(`${seeder} ${save} preserves only the authored ${spacing} through three reopen cycles`, async () => {
        let bytes = fixture(spacing);
        for (let cycle = 0; cycle < 3; cycle += 1) {
          bytes = await saveOnce(bytes, seeder, save);
          const xml = documentXml(bytes);
          const savedParagraphs = paragraphs(xml);
          expect(savedParagraphs).toHaveLength(3);
          expect(savedParagraphs[0]).not.toContain('<w:spacing');
          expect(savedParagraphs[1]).not.toContain('<w:spacing');
          expect(spacingTags(xml)).toEqual([spacing]);
          expect(spacingTags(savedParagraphs[2]!)).toEqual([spacing]);
        }
      });
    }

    test(`${seeder} ${save} preserves paragraph-style inheritance through three reopen cycles`, async () => {
      const styleProperties = '<w:spacing w:after="480" w:line="360" w:lineRule="auto"/><w:jc w:val="center"/><w:keepNext/><w:widowControl w:val="0"/><w:ind w:left="720"/>';
      const styles = `<w:style w:type="paragraph" w:styleId="Spaced"><w:basedOn w:val="Normal"/><w:pPr>${styleProperties}</w:pPr></w:style>`;
      let bytes = fixture('<w:pStyle w:val="Spaced"/>', '', styles);
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, (session) => {
          expect(session.paragraphs('body')[2]!.properties).toMatchObject({
            spaceAfter: 480,
            lineSpacing: 360,
            alignment: 'center',
            keepNext: true,
            widowControl: false,
            indentLeft: 720,
          });
        });
        const xml = documentXml(bytes);
        expect(xml).toContain('<w:pStyle w:val="Spaced"/>');
        for (const tag of ['spacing', 'jc', 'keepNext', 'widowControl']) {
          expect(xml).not.toContain(`<w:${tag}`);
        }
      }
    });

    test(`${seeder} ${save} keeps default-style properties inherited through three reopen cycles`, async () => {
      let bytes = fixture('', '<w:jc w:val="center"/><w:keepNext/><w:widowControl w:val="0"/>');
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, (session) => {
          expect(session.paragraphs('body')[0]!.properties).toMatchObject({
            alignment: 'center', keepNext: true, widowControl: false,
          });
        });
        const xml = documentXml(bytes);
        for (const tag of ['spacing', 'jc', 'keepNext', 'widowControl']) {
          expect(xml).not.toContain(`<w:${tag}`);
        }
      }
    });

    test(`${seeder} ${save} writes edits that differ from inherited values through three reopen cycles`, async () => {
      let bytes = fixture();
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, cycle === 0 ? (session) => {
          const second = session.paragraphs('body')[1]!;
          const position = { paraId: second.paraId, offset: 0 };
          session.setParagraphAttrs({ story: 'body', start: position, end: position }, {
            spaceAfter: 0,
            alignment: 'right',
            indentLeft: 720,
          });
        } : undefined);
        const [untouched, edited] = paragraphs(documentXml(bytes));
        expect(edited).toContain('w:after="0"');
        expect(edited).not.toContain('w:line=');
        expect(edited).toContain('<w:jc w:val="right"/>');
        expect(edited).toContain('w:left="720"');
        expect(untouched).not.toContain('<w:pPr');
      }
    });

    test(`${seeder} ${save} clears a direct spacing override through three reopen cycles`, async () => {
      let bytes = fixture('<w:spacing w:after="0"/>');
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, cycle === 0 ? (session) => {
          const paragraph = session.paragraphs('body')[2]!;
          const position = { paraId: paragraph.paraId, offset: 0 };
          session.setParagraphAttrs({ story: 'body', start: position, end: position }, {
            spaceAfter: null,
          });
        } : undefined);
        expect(documentXml(bytes)).not.toContain('<w:spacing');
      }
    });

    test(`${seeder} ${save} keeps an indent outdented to zero over a style indent through three reopen cycles`, async () => {
      let bytes = fixture('<w:ind w:left="1440"/>', '<w:ind w:left="720"/>');
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, cycle === 0 ? (session) => {
          const paragraph = session.paragraphs('body')[2]!;
          const position = { paraId: paragraph.paraId, offset: 0 };
          session.setParagraphAttrs({ story: 'body', start: position, end: position }, { indentLeft: 0 });
        } : undefined);
        expect(paragraphs(documentXml(bytes))[2]).toContain('<w:ind w:left="0"/>');
      }
    });

    test(`${seeder} ${save} writes line spacing and indent edits over direct properties through three reopen cycles`, async () => {
      let bytes = fixture('<w:spacing w:before="120" w:after="240" w:line="240" w:lineRule="auto"/><w:ind w:left="360" w:hanging="360"/>');
      for (let cycle = 0; cycle < 3; cycle += 1) {
        bytes = await saveOnce(bytes, seeder, save, cycle === 0 ? (session) => {
          const paragraph = session.paragraphs('body')[2]!;
          const position = { paraId: paragraph.paraId, offset: 0 };
          session.setParagraphAttrs({ story: 'body', start: position, end: position }, {
            lineSpacing: 360,
            lineSpacingRule: 'auto',
            indentLeft: 1080,
          });
        } : undefined);
        const edited = paragraphs(documentXml(bytes))[2]!;
        expect(spacingTags(edited)).toEqual(['<w:spacing w:before="120" w:after="240" w:line="360" w:lineRule="auto"/>']);
        expect(edited).toContain('<w:ind w:left="1080" w:hanging="360"/>');
      }
    });
  }
}

test('the save projection leaves out values that only restate inherited ones', () => {
  const inherited = {
    spaceAfter: 200,
    lineSpacing: 276,
    lineSpacingRule: 'auto' as const,
    alignment: 'center' as const,
  };
  expect(paragraphAttrsToFormatting({ ...inherited }, inherited)).toBeUndefined();
  expect(paragraphAttrsToFormatting({ ...inherited, spaceAfter: 0, lineSpacingRule: 'exact' }, inherited))
    .toEqual(expect.objectContaining({ spaceAfter: 0, lineSpacing: 276, lineSpacingRule: 'exact' }));
  expect(paragraphAttrsToFormatting({ ...inherited, _originalFormatting: { spaceAfter: 200 } }, inherited))
    .toEqual({ spaceAfter: 200 });
  expect(paragraphAttrsToFormatting({ ...inherited, alignment: 'right', _originalFormatting: {} }, inherited))
    .toEqual({ alignment: 'right' });
});

async function repackAfter(bytes: Uint8Array, edit: (session: YrsSession) => void, part?: string): Promise<string> {
  const session = await createYrsSession({ clientId: 66103 });
  try {
    session.seedFromDocx(bytes);
    const base = session.materializeDocx()!;
    edit(session);
    return documentXml(new Uint8Array(await repackDocx(yrsToDocument(session, base))), part);
  } finally {
    session.destroy();
  }
}

function firstRange(session: YrsSession, story = 'body') {
  const first = session.paragraphs(story)[0]!;
  const position = { paraId: first.paraId, offset: 0 };
  return { story, start: position, end: position };
}

function setFirst(session: YrsSession, attrs: YrsParagraphAttrs, story = 'body'): void {
  session.setParagraphAttrs(firstRange(session, story), attrs);
}

const wordSpacing = '<w:spacing w:after="160" w:line="278" w:lineRule="auto"/>';
const explicitDefaults = `<w:pPrDefault><w:pPr>${wordSpacing}</w:pPr></w:pPrDefault>`;

for (const edit of ['applyParagraphStyle', 'setParagraphAttrs', 'insertTable', 'insertRow', 'setStyleLanguage'] as const) {
  test(`${edit} treats omitted paragraph defaults like explicit Word spacing`, async () => {
    const newCells = edit === 'insertTable' || edit === 'insertRow';
    function spacing(session: YrsSession) {
      const blocks = session.yrsBlocksForStory('body') as LayoutBlock[];
      const paragraphSpacing = (block: LayoutBlock) => {
        if (block.kind !== 'paragraph') throw new Error('expected paragraph');
        return block.attrs?.spacing;
      };
      if (!newCells) return [paragraphSpacing(blocks[0]!)];
      const table = blocks.find(block => block.kind === 'table');
      if (!table) throw new Error('expected table');
      const cells = table.rows[edit === 'insertRow' ? 1 : 0]!.cells;
      expect(cells).toHaveLength(edit === 'insertRow' ? 1 : 2);
      return cells.map(cell => paragraphSpacing(cell.blocks[0]!));
    }

    async function roundTrip(defaults: string, style = 'Plain') {
      const styles = `<w:styles xmlns:w="${W}">
        ${defaults}
        <w:style w:type="paragraph" w:styleId="Plain"><w:name w:val="Plain"/></w:style>
        <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
        <w:style w:type="paragraph" w:styleId="Compact"><w:name w:val="Compact"/>
          <w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
        </w:style>
      </w:styles>`;
      const firstProperties = edit === 'setParagraphAttrs' ? '<w:spacing w:after="0"/>' : '';
      const session = await createYrsSession({ clientId: 66104 });
      const reopened = await createYrsSession({ clientId: 66105 });
      try {
        session.seedFromDocx(fixture('', '', '', { styles, firstProperties, table: edit === 'insertRow' }));
        const first = session.paragraphs('body')[0]!.properties;
        expect(first.spaceAfter).toBe(edit === 'setParagraphAttrs' ? 0 : 160);
        expect(first.lineSpacing).toBe(278);
        expect(first.lineSpacingRule).toBe('auto');
        const range = firstRange(session);
        switch (edit) {
          case 'applyParagraphStyle':
            session.applyParagraphStyle(range, style);
            break;
          case 'setParagraphAttrs':
            setFirst(session, { spaceAfter: null });
            break;
          case 'insertTable':
            session.insertTable({ story: 'body', ...range.start }, 1, 2);
            break;
          case 'insertRow':
            session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'below');
            break;
          case 'setStyleLanguage':
            expect(session.setStyleLanguage(null, { lang: 'de-DE' })).toBe(true);
            break;
        }
        const live = spacing(session);
        const { bytes } = await saveYrsDocx(session);
        const xml = documentXml(bytes);
        if (edit === 'applyParagraphStyle') expect(xml).toContain(`<w:pStyle w:val="${style}"/>`);
        if (style === 'Plain' && edit !== 'insertRow') expect(xml).not.toContain('<w:spacing');
        if (!defaults.includes('w:pPrDefault')) expect(documentXml(bytes, 'word/styles.xml')).not.toContain('w:pPrDefault');
        if (edit === 'setStyleLanguage') expect(documentXml(bytes, 'word/styles.xml')).toContain('w:val="de-DE"');
        const properties = Array.from(
          xml.matchAll(/<w:p\b[^>]*>\s*(<w:pPr\b[^>]*?(?:\/>|>[\s\S]*?<\/w:pPr>))?/g),
          match => match[1]
        );
        expect(properties).toHaveLength(newCells ? 4 : 2);
        reopened.seedFromDocx(bytes);
        const saved = spacing(reopened);
        for (const value of live) {
          const after = edit === 'setParagraphAttrs' ? 0 : 160;
          expect(value?.after ?? 0).toBeCloseTo(after / 15, 6);
          expect(value?.line).toBeCloseTo(278 / 240, 9);
        }
        if (style === 'Plain') {
          for (const value of saved) {
            expect(value?.after).toBeCloseTo(160 / 15, 6);
            expect(value?.line).toBeCloseTo(278 / 240, 9);
          }
        }
        return { live, properties, saved };
      } finally {
        reopened.destroy();
        session.destroy();
      }
    }

    const run = '<w:rPrDefault><w:rPr><w:sz w:val="24"/></w:rPr></w:rPrDefault>';
    for (const style of edit === 'applyParagraphStyle' ? ['Plain', 'Compact'] : ['Plain']) {
      const explicit = await roundTrip(`<w:docDefaults>${run}${explicitDefaults}</w:docDefaults>`, style);
      expect(await roundTrip(`<w:docDefaults>${run}</w:docDefaults>`, style)).toEqual(explicit);
      expect(await roundTrip('', style)).toEqual(await roundTrip(`<w:docDefaults>${explicitDefaults}</w:docDefaults>`, style));
    }
  });
}

function editFirstText(session: YrsSession): void {
  const first = session.paragraphs('body')[0]!;
  session.insertText({ story: 'body', paraId: first.paraId, offset: 0 }, 'Edited ');
}

for (const { attribute, bidi, directBidi, side } of [
  { attribute: 'left', bidi: false, directBidi: false, side: 'left' },
  { attribute: 'start', bidi: false, directBidi: false, side: 'left' },
  { attribute: 'start', bidi: true, directBidi: false, side: 'right' },
  { attribute: 'start', bidi: true, directBidi: true, side: 'right' },
  { attribute: 'end', bidi: true, directBidi: false, side: 'left' },
]) {
  const direction = directBidi ? 'direct RTL' : bidi ? 'style RTL' : 'LTR';
  for (const [seeder, save] of [['native', 'public'], ['native', 'repack'], ['projected', 'repack']] as const) {
    test(`${seeder} ${save} preserves the effective w:${attribute} indent in a ${direction} paragraph on rewrite`, async () => {
      const inheritedBidi = bidi && !directBidi;
      const bytes = fixture(
        directBidi ? '<w:bidi/>' : '',
        `<w:ind w:${attribute}="720"/>`,
        inheritedBidi ? '<w:style w:type="paragraph" w:styleId="RTL"><w:pPr><w:bidi/></w:pPr></w:style>' : '',
        { table: save === 'public', normalBasedOn: inheritedBidi ? 'RTL' : undefined }
      );
      const saved = await saveOnce(bytes, seeder, save, (session) => {
        if (save === 'public') {
          session.insertColumn({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'right');
        } else {
          editFirstText(session);
        }
      });
      const xml = documentXml(saved);
      const index = directBidi ? 2 : 1;
      if (save === 'public') expect(xml.match(/<w:tc\b/g)).toHaveLength(2);
      expect(paragraphs(xml)[0]).toContain('Edited ');
      if (attribute === 'left' || directBidi) {
        expect(paragraphs(xml)[index]).not.toContain('<w:ind');
      } else if (save === 'repack') {
        expect(paragraphs(xml)[index]).toContain(`<w:ind w:${attribute === 'start' ? 'left' : 'right'}="720"/>`);
      }

      const reopened = await createYrsSession({ clientId: 66104 });
      try {
        reopened.seedFromDocx(saved);
        const properties = reopened.paragraphs('body')[index]!.properties;
        expect(Boolean(properties.bidi)).toBe(bidi);
        const [left, right] = properties.bidi
          ? [properties.indentRight, properties.indentLeft]
          : [properties.indentLeft, properties.indentRight];
        expect(side === 'left' ? left : right).toBe(720);
        expect((side === 'left' ? right : left) ?? null).toBeNull();
      } finally {
        reopened.destroy();
      }
    });
  }
}

for (const [styleId, numberingOff, indentLeft] of [
  ['Indented', true, 0],
  ['Derived', true, 0],
  ['Indented', false, 720],
] as const) {
  const condition = numberingOff ? 'with' : 'without';
  test(`restyling to ${styleId} ${condition} direct numId zero keeps the live indent on reopen`, async () => {
    const bytes = fixture('', '', `
      <w:style w:type="paragraph" w:styleId="Indented"><w:pPr><w:ind w:left="720"/></w:pPr></w:style>
      <w:style w:type="paragraph" w:styleId="Derived"><w:basedOn w:val="Indented"/></w:style>`, {
      firstProperties: numberingOff ? '<w:numPr><w:numId w:val="0"/></w:numPr>' : '',
    });
    const session = await createYrsSession({ clientId: 701 });
    const reopened = await createYrsSession({ clientId: 702 });
    const projected = await createYrsSession({ clientId: 703 });
    try {
      session.seedFromDocx(bytes);
      const { paraId } = session.paragraphs('body')[0]!;
      const result = session.applyEdits({
        expectVersion: session.version(),
        steps: [{ op: 'setParagraphStyle', target: { story: 'body', paraId }, styleId }],
      });
      if (!result.ok) throw new Error(`Edit refused ${JSON.stringify(result)}`);
      const live = session.paragraphs('body')[0]!.properties;
      expect(live).toMatchObject({ pStyle: styleId, indentLeft });
      if (numberingOff) expect(live.numPr).toMatchObject({ numId: 0 });
      else expect(live.numPr ?? null).toBeNull();
      const saved = (await saveYrsDocx(session)).bytes;
      expect(paragraphs(documentXml(saved))[0]).not.toContain('<w:ind');
      reopened.seedFromDocx(saved);
      documentToYrs(projected, await parseDocx(saved.buffer as ArrayBuffer, { preloadFonts: false }));
      for (const current of [reopened, projected]) {
        const { properties } = current.paragraphs('body')[0]!;
        expect(properties).toMatchObject({ pStyle: styleId, indentLeft: live.indentLeft });
        expect(properties.numPr ?? null).toEqual(live.numPr ?? null);
      }
    } finally {
      projected.destroy();
      reopened.destroy();
      session.destroy();
    }
  });
}

test('toolbar restyling with direct numId zero leaves the live left indent unset (known limit)', async () => {
  const bytes = fixture('', '', `
    <w:style w:type="paragraph" w:styleId="Indented"><w:pPr><w:ind w:left="720"/></w:pPr></w:style>`, {
    firstProperties: '<w:numPr><w:numId w:val="0"/></w:numPr>',
  });
  const session = await createYrsSession({ clientId: 701 });
  const reopened = await createYrsSession({ clientId: 702 });
  try {
    session.seedFromDocx(bytes);
    session.applyParagraphStyle(firstRange(session), 'Indented');
    const live = session.paragraphs('body')[0]!.properties;
    expect(live).toMatchObject({ pStyle: 'Indented', numPr: { numId: 0 } });
    expect(live.indentLeft).toBeUndefined();

    reopened.seedFromDocx((await saveYrsDocx(session)).bytes);
    expect(reopened.paragraphs('body')[0]!.properties).toMatchObject({
      pStyle: 'Indented', numPr: { numId: 0 }, indentLeft: 0,
    });
  } finally {
    reopened.destroy();
    session.destroy();
  }
});

test('clearing numId zero treats an explicit first-line zero as inherited (known limit)', async () => {
  const properties = '<w:pStyle w:val="Normal"/><w:numPr><w:numId w:val="0"/></w:numPr>';
  const bytes = fixture(properties, '<w:ind w:left="720" w:firstLine="180"/>', '', {
    firstProperties: properties,
  });
  const session = await createYrsSession({ clientId: 701 });
  const reopened = await createYrsSession({ clientId: 702 });
  try {
    session.seedFromDocx(bytes);
    setFirst(session, { indentLeft: 0, indentFirstLine: 0 });
    expect(session.paragraphs('body')[0]!.properties).toMatchObject({
      numPr: { numId: 0 }, indentLeft: 0, indentFirstLine: 0,
    });
    setFirst(session, { numPr: null });
    const live = session.paragraphs('body')[0]!.properties;
    expect(live.numPr).toBeUndefined();
    expect(live).toMatchObject({ indentLeft: 0, indentFirstLine: 180 });

    reopened.seedFromDocx((await saveYrsDocx(session)).bytes);
    const saved = reopened.paragraphs('body')[0]!.properties;
    expect(saved.numPr).toBeUndefined();
    expect(saved).toMatchObject({ indentLeft: 0, indentFirstLine: 180 });
  } finally {
    reopened.destroy();
    session.destroy();
  }
});

test('model seeding cancels style indents for a direct numId of zero', async () => {
  const numZero = '<w:numPr><w:numId w:val="0"/></w:numPr>';
  const bytes = fixture(
    `<w:pStyle w:val="Normal"/>${numZero}<w:ind w:firstLine="180"/>`,
    '<w:ind w:start="720" w:end="360" w:hanging="360"/>',
    '',
    { firstProperties: `<w:pStyle w:val="Normal"/>${numZero}` },
  );
  const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
  const session = await createYrsSession({ clientId: 66101 });
  try {
    documentToYrs(session, parsed);
    const [canceled, inherited, direct] = session.paragraphs('body');
    expect(canceled?.properties.indentLeft ?? 0).toBe(0);
    expect(canceled?.properties.indentFirstLine ?? 0).toBe(0);
    expect(canceled?.properties.indentRight).toBe(360);
    expect(inherited?.properties).toMatchObject({ indentLeft: 720, indentFirstLine: -360, hangingIndent: true });
    expect(direct?.properties.indentLeft ?? 0).toBe(0);
    expect(direct?.properties).toMatchObject({ indentFirstLine: 180, hangingIndent: false });
  } finally {
    session.destroy();
  }
});

test('direct numId zero ignores a table style named as the paragraph style', async () => {
  const numZero = '<w:numPr><w:numId w:val="0"/></w:numPr>';
  const bytes = fixture(
    '<w:pStyle w:val="Cells"/>',
    '',
    '<w:style w:type="table" w:styleId="Cells"><w:pPr><w:ind w:left="540"/></w:pPr></w:style>',
    { firstProperties: `<w:pStyle w:val="Cells"/>${numZero}` },
  );
  const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
  const session = await createYrsSession({ clientId: 66101 });
  try {
    documentToYrs(session, parsed);
    const paragraphs = session.paragraphs('body');
    expect(paragraphs[0]?.properties.indentLeft ?? null).toBe(paragraphs[2]?.properties.indentLeft ?? null);
  } finally {
    session.destroy();
  }
});

test('direct numId zero preserves an explicit style zero over document defaults', async () => {
  const bytes = fixture('', '<w:ind w:left="0"/>', '', {
    defaults: '<w:ind w:left="720" w:hanging="180"/>',
    firstProperties: '<w:pStyle w:val="Normal"/><w:numPr><w:numId w:val="0"/></w:numPr>',
  });
  const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
  const session = await createYrsSession({ clientId: 66101 });
  try {
    documentToYrs(session, parsed);
    expect(session.paragraphs('body')[0]?.properties).toMatchObject({
      indentLeft: 0, indentFirstLine: -180, hangingIndent: true,
    });
  } finally {
    session.destroy();
  }
});

test('both seeders clear the style first-line pair over table and document defaults for direct numId zero', async () => {
  const bytes = fixture(
    '',
    '<w:ind w:left="720" w:firstLine="360"/>',
    '<w:style w:type="table" w:styleId="Cells"><w:pPr><w:ind w:firstLine="240"/></w:pPr></w:style>',
    {
      defaults: '<w:ind w:hanging="360"/>',
      table: true,
      tableStyle: 'Cells',
      cellProperties: '<w:pStyle w:val="Normal"/><w:numPr><w:numId w:val="0"/></w:numPr>',
    },
  );
  const parsed = await parseDocx(bytes.buffer as ArrayBuffer, { preloadFonts: false });
  for (const seeder of ['native', 'projected'] as const) {
    const session = await createYrsSession({ clientId: 66101 });
    try {
      if (seeder === 'native') session.seedFromDocx(bytes);
      else documentToYrs(session, parsed);
      expect(session.paragraphs('body:t0:r0c0')[0]?.properties).toMatchObject({
        indentLeft: 0, indentFirstLine: 0, hangingIndent: false,
      });
    } finally {
      session.destroy();
    }
  }
});

test('a direct indent that differs from its style survives a rewrite', async () => {
  const bytes = fixture('<w:ind w:left="1440"/>', '<w:ind w:left="720"/>');
  const xml = await repackAfter(bytes, editFirstText);
  expect(paragraphs(xml)[2]).toContain('<w:ind w:left="1440"/>');
});

test('an indent edit to zero overrides an inherited indent on rewrite', async () => {
  const bytes = fixture('', '<w:ind w:left="720"/>');
  const xml = await repackAfter(bytes, (session) => setFirst(session, { indentLeft: 0 }));
  expect(paragraphs(xml)[0]).toContain('<w:ind w:left="0"/>');
});

for (const { name, style, attrs, indent } of [
  {
    name: 'keeps a right indent edit with inherited RTL start',
    style: '<w:bidi/><w:ind w:start="720"/>',
    attrs: { indentRight: 720 },
    indent: '<w:ind w:left="720" w:right="720"/>',
  },
  {
    name: 'keeps a left indent edit with inherited RTL end',
    style: '<w:bidi/><w:ind w:end="720"/>',
    attrs: { indentLeft: 720 },
    indent: '<w:ind w:left="720" w:right="720"/>',
  },
  ...[['start', 1440], ['leftChars', 200], ['startChars', 200]].map(([attribute, value]) => ({
    name: `keeps a left indent edit with inherited w:${attribute}`,
    style: `<w:ind w:left="720" w:${attribute}="${value}"/>`,
    attrs: { indentLeft: 720 },
    indent: '<w:ind w:left="720"/>',
  })),
]) {
  test(name, async () => {
    const xml = await repackAfter(fixture('', style), (session) => setFirst(session, attrs));
    expect(paragraphs(xml)[0]).toContain(indent);
  });
}

test('keeps an RTL right indent override over document defaults', async () => {
  const styles = `<w:styles xmlns:w="${W}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:right="720"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:pPr><w:bidi/><w:ind w:start="360"/></w:pPr></w:style>
</w:styles>`;
  const xml = await repackAfter(fixture('', '', '', { styles }), (session) => setFirst(session, { indentRight: 360 }));
  expect(paragraphs(xml)[0]).toContain('<w:ind w:left="360" w:right="360"/>');
});

test('leaves an untouched cell paragraph with an inherited zero indent', async () => {
  const bytes = fixture('', '<w:ind w:left="0"/>', '', { table: true });
  const xml = await repackAfter(bytes, editFirstText);
  const cell = paragraphs(xml).find((paragraph) => paragraph.includes('Cell QA'));
  expect(cell).toBeDefined();
  expect(cell).not.toContain('<w:ind');
});

test('writes inherited RTL start and right on rewrite (same as before)', async () => {
  const bytes = fixture('', '<w:bidi/><w:ind w:start="720" w:right="1440"/>');
  const xml = await repackAfter(bytes, editFirstText);
  expect(paragraphs(xml)[1]).toContain('<w:ind w:left="720" w:right="1440"/>');
});

test('a numbered paragraph keeps a direct indent equal to its style on rewrite', async () => {
  const bytes = fixture(
    '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720"/>',
    '<w:ind w:left="720"/>',
    '',
    { numbering: AUTO_SPACE_NUMBERING }
  );
  const xml = await repackAfter(bytes, editFirstText);
  expect(paragraphs(xml)[2]).toContain('<w:ind w:left="720"/>');
});

for (const attribute of ['firstLine', 'hanging']) {
  test(`the rewrite preserves the style w:${attribute} handling`, async () => {
    const bytes = fixture('', `<w:ind w:left="720" w:${attribute}="360"/>`);
    const xml = await repackAfter(bytes, editFirstText);
    expect(paragraphs(xml)[1]).toContain(`w:${attribute}="360"`);
  });
}

test('a numbered paragraph keeps an indent edit that equals its style indent', async () => {
  const numbering =
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const bytes = fixture('', '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:ind w:left="720"/>', '', {
    numbering,
  });
  const xml = await repackAfter(bytes, (session) => setFirst(session, { indentLeft: 720 }));
  expect(paragraphs(xml)[0]).toContain('w:left="720"');
});

test('an indent edit is kept on a paragraph whose new style is numbered', async () => {
  const numbering =
    '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
  const styles = `<w:styles xmlns:w="${W}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:left="720"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="List"><w:name w:val="List"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>
</w:styles>`;
  const xml = await repackAfter(fixture('', '', '', { styles, numbering }), (session) => {
    const first = session.paragraphs('body')[0]!;
    const position = { paraId: first.paraId, offset: 0 };
    session.applyParagraphStyle({ story: 'body', start: position, end: position }, 'List');
    setFirst(session, { indentLeft: 720 });
  });
  expect(paragraphs(xml)[0]).toContain('<w:pStyle w:val="List"/>');
  expect(paragraphs(xml)[0]).toContain('w:left="720"');
});

test('an indent edit is kept on a paragraph whose new style uses w:start', async () => {
  const styles = `<w:styles xmlns:w="${W}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:left="720"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:start="1440"/></w:pPr></w:style>
</w:styles>`;
  const xml = await repackAfter(fixture('', '', '', { styles }), (session) => {
    const first = session.paragraphs('body')[0]!;
    const position = { paraId: first.paraId, offset: 0 };
    session.applyParagraphStyle({ story: 'body', start: position, end: position }, 'Body');
    setFirst(session, { indentLeft: 720 });
  });
  expect(paragraphs(xml)[0]).toContain('<w:pStyle w:val="Body"/>');
  expect(paragraphs(xml)[0]).toContain('w:left="720"');
});

test('an indent edit is kept on a paragraph whose new style uses w:end', async () => {
  const styles = `<w:styles xmlns:w="${W}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:right="720"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:end="1440"/></w:pPr></w:style>
</w:styles>`;
  const xml = await repackAfter(fixture('', '', '', { styles }), (session) => {
    const first = session.paragraphs('body')[0]!;
    const position = { paraId: first.paraId, offset: 0 };
    session.applyParagraphStyle({ story: 'body', start: position, end: position }, 'Body');
    setFirst(session, { indentRight: 720 });
  });
  expect(paragraphs(xml)[0]).toContain('<w:pStyle w:val="Body"/>');
  expect(paragraphs(xml)[0]).toContain('w:right="720"');
});

test('an indent edit is kept when its new style inherits w:start from a basedOn ancestor', async () => {
  const styles = `<w:styles xmlns:w="${W}">
  <w:docDefaults><w:pPrDefault><w:pPr><w:ind w:left="720"/></w:pPr></w:pPrDefault></w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Indented"><w:name w:val="Indented"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:start="1440"/></w:pPr></w:style>
  <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:basedOn w:val="Indented"/></w:style>
</w:styles>`;
  const xml = await repackAfter(fixture('', '', '', { styles }), (session) => {
    const first = session.paragraphs('body')[0]!;
    const position = { paraId: first.paraId, offset: 0 };
    session.applyParagraphStyle({ story: 'body', start: position, end: position }, 'Body');
    setFirst(session, { indentLeft: 720 });
  });
  expect(paragraphs(xml)[0]).toContain('<w:pStyle w:val="Body"/>');
  expect(paragraphs(xml)[0]).toContain('w:left="720"');
});

const AUTO_SPACE_NUMBERING =
  '<w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
  '<w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
  '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';

const AUTO_SPACE_STYLES = `<w:styles xmlns:w="${W}">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="AutoSpaced"><w:name w:val="AutoSpaced"/><w:basedOn w:val="Normal"/><w:pPr><w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="0"/></w:pPr></w:style>
</w:styles>`;

function editThirdText(session: YrsSession): void {
  const paragraph = session.paragraphs('body')[2]!;
  session.insertText({ story: 'body', paraId: paragraph.paraId, offset: 0 }, 'Edited ');
}

test('a numbered paragraph keeps style auto-spacing inherited on save', async () => {
  const bytes = fixture(
    '<w:pStyle w:val="AutoSpaced"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
    '',
    '',
    { styles: AUTO_SPACE_STYLES, numbering: AUTO_SPACE_NUMBERING }
  );
  const xml = await repackAfter(bytes, editThirdText);
  const saved = paragraphs(xml)[2]!;
  expect(saved).toContain('Edited Override QA');
  expect(saved).not.toContain('<w:autoSpaceDE');
  expect(saved).not.toContain('<w:autoSpaceDN');
  expect(saved).toContain('<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>');
  expect(saved).not.toContain('<w:ind');
});

test('an unnumbered paragraph keeps style auto-spacing inherited on save', async () => {
  const bytes = fixture('<w:pStyle w:val="AutoSpaced"/>', '', '', { styles: AUTO_SPACE_STYLES });
  const xml = await repackAfter(bytes, editThirdText);
  const saved = paragraphs(xml)[2]!;
  expect(saved).toContain('Edited Override QA');
  expect(saved).not.toContain('<w:autoSpaceDE');
  expect(saved).not.toContain('<w:autoSpaceDN');
});

test('a direct auto-spacing opt-out survives a text edit', async () => {
  const bytes = fixture('<w:autoSpaceDE w:val="0"/>');
  const xml = await repackAfter(bytes, editThirdText);
  const saved = paragraphs(xml)[2]!;
  expect(saved).toContain('Edited Override QA');
  expect(saved).toContain('<w:autoSpaceDE w:val="0"/>');
});

test('adjustRightInd and a paragraph cnfStyle survive a text edit', async () => {
  const cnfStyle =
    '<w:cnfStyle w:val="010000000001" w:firstRow="1" w:lastRow="off" w:firstColumn="true" ' +
    'w:lastColumn="0" w:oddVBand="on" w:evenVBand="false" w:oddHBand="1" w:evenHBand="off" ' +
    'w:firstRowFirstColumn="true" w:firstRowLastColumn="0" w:lastRowFirstColumn="on" ' +
    'w:lastRowLastColumn="false"/>';
  const bytes = fixture(`<w:adjustRightInd w:val="0"/>${cnfStyle}`);
  const xml = await repackAfter(bytes, editThirdText);
  const saved = paragraphs(xml)[2]!;
  expect(saved).toContain('Edited Override QA');
  expect(saved).toContain('<w:adjustRightInd w:val="0"/>');
  expect(saved).toContain(cnfStyle);
});

test('a spacing edit is kept when the resolver synthesizes the paragraph defaults', async () => {
  const styles = `<w:styles xmlns:w="${W}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">
    <mc:AlternateContent><mc:Fallback><w:docDefaults/></mc:Fallback></mc:AlternateContent>
  </w:styles>`;
  const bytes = fixture('', '', '', { styles });
  const xml = await repackAfter(bytes, (session) => {
    expect(session.paragraphs('body')[0]!.properties.lineSpacing).toBe(259);
    setFirst(session, { spaceAfter: 160 });
  });
  expect(paragraphs(xml)[0]).toContain('w:after="160"');
});

test('explicit paragraph spacing preserves layout on repack when styles omit paragraph defaults', async () => {
  function snapshot(session: YrsSession, document: Document) {
    const { layout } = computeLayout({
      session, document, pageGap: 24, renderEnv: {},
      measurement: {
        fontChains: {}, defaults: { fontSize: 11, fontFamily: 'Calibri' },
        compat: { noLeading: false, doNotExpandShiftReturn: false },
        authoritativeShaping: true,
      },
    });
    const { measured } = getLayoutKernelInputs(layout)!;
    expect(measured).toHaveLength(50);
    expect(layout.pages.length).toBeGreaterThan(1);
    const spacing = measured.map(({ block }) => {
      if (block.kind !== 'paragraph') throw new Error('expected paragraph');
      return block.attrs?.spacing;
    });
    const positions = layout.pages.map(page => page.fragments.map(({ x, y }) => [x, y]));
    expect(positions.flat()).toHaveLength(measured.length);
    return { spacing, positions };
  }

  for (const styles of [`<w:styles xmlns:w="${W}"/>`, `<w:styles xmlns:w="${W}"><w:docDefaults/></w:styles>`]) {
    const bytes = fixture('', '', '', { styles, extraParagraphs: 48 });
    const layouts = [];
    for (const [after, line] of [[160, 278], [200, 300]] as const) {
      const session = await createYrsSession({ clientId: 66106 });
      const reopened = await createYrsSession({ clientId: 66107 });
      try {
        session.seedFromDocx(bytes);
        const base = session.materializeDocx()!;
        const { paraId } = session.paragraphs('body')[0]!;
        session.setParagraphAttr(paraId, 'spaceAfter', after);
        session.setParagraphAttr(paraId, 'lineSpacing', line);
        session.setParagraphAttr(paraId, 'lineSpacingRule', 'auto');
        const live = snapshot(session, base);
        layouts.push(live.positions);
        for (const [index, spacing] of live.spacing.entries()) {
          expect(spacing?.after).toBeCloseTo((index === 0 ? after : 160) / 15, 6);
          expect(spacing?.line).toBeCloseTo((index === 0 ? line : 278) / 240, 9);
          expect(spacing?.lineRule).toBe('auto');
        }
        const saved = new Uint8Array(await repackDocx(yrsToDocument(session, base)));
        const first = paragraphs(documentXml(saved))[0]!;
        expect(first).toContain('Finding QA');
        if (after === 160) {
          expect(first).not.toContain('<w:spacing');
        } else {
          expect(spacingTags(first)).toEqual(['<w:spacing w:after="200" w:line="300" w:lineRule="auto"/>']);
        }
        reopened.seedFromDocx(saved);
        expect(snapshot(reopened, reopened.materializeDocx()!)).toEqual(live);
      } finally {
        reopened.destroy();
        session.destroy();
      }
    }
    expect(layouts[1]).not.toEqual(layouts[0]);
  }
}, 20_000);

for (const edit of ['add numbering', 'clear spaceAfter', 'set spaceAfter to 160'] as const) {
  test(`${edit} on a bare paragraph saves the same properties with omitted and explicit defaults`, async () => {
    async function roundTrip(defaults: string) {
      const bytes = fixture('', '', '', {
        styles: `<w:styles xmlns:w="${W}">${defaults}</w:styles>`,
        numbering: edit === 'add numbering' ? numberingInstance(numberingLevel(0, 720)) : undefined,
      });
      const xml = await repackAfter(bytes, session => {
        expect(session.paragraphs('body')[0]!.properties).toMatchObject({
          spaceAfter: 160, lineSpacing: 278, lineSpacingRule: 'auto',
        });
        if (edit === 'add numbering') {
          setFirst(session, { numPr: { numId: 1, ilvl: 0 } });
        } else {
          const spaceAfter = edit === 'clear spaceAfter' ? null : 160;
          setFirst(session, { spaceAfter });
          expect(session.paragraphs('body')[0]!.properties.spaceAfter ?? null).toBe(spaceAfter);
        }
      });
      const first = paragraphs(xml)[0]!;
      expect(first).toContain('Finding QA');
      if (edit === 'add numbering') {
        expect(first).toContain('<w:numPr>');
        expect(first).toContain('w:after="160"');
        expect(first).toContain('w:line="278"');
      } else {
        expect(first).not.toContain('w:after=');
      }
      return first.replace(/^<w:p\b[^>]*>/, '');
    }
    const explicit = await roundTrip(`<w:docDefaults>${explicitDefaults}</w:docDefaults>`);
    expect(await roundTrip('')).toEqual(explicit);
  });
}

test('a text edit keeps alignment inherited from a named style without Normal', async () => {
  const styles = `<w:styles xmlns:w="${W}">
    <w:style w:type="paragraph" w:styleId="Right"><w:pPr><w:jc w:val="right"/></w:pPr></w:style>
  </w:styles>`;
  const bytes = fixture('<w:pStyle w:val="Right"/>', '', '', { styles });
  const xml = await repackAfter(bytes, session => {
    expect(session.paragraphs('body')[2]!.properties.alignment).toBe('right');
    editThirdText(session);
  });
  const saved = paragraphs(xml)[2]!;
  expect(saved).toContain('Edited Override QA');
  expect(saved).toContain('<w:pStyle w:val="Right"/>');
  expect(saved).not.toContain('<w:jc');
});

const DEFAULT_LEFT_INDENT = '<w:ind w:left="720"/>';
const LATENT_HEADING = '<w:latentStyles w:count="1"><w:lsdException w:name="heading 1"/></w:latentStyles>';
const INDENTED_TABLE_STYLE = '<w:style w:type="table" w:styleId="IndentedTable"><w:name w:val="Indented Table"/><w:pPr><w:ind w:left="1440"/></w:pPr></w:style>';

function indentTags(paragraph: string): string[] {
  return paragraph.match(/<w:ind\b[^>]*>/g) ?? [];
}

test('keeps an indent edit after applying an RTL, latent, or table style', async () => {
  for (const { styleId, normalProperties, extraStyles, latentStyles } of [
    {
      styleId: 'Rtl',
      extraStyles: '<w:style w:type="paragraph" w:styleId="Rtl"><w:basedOn w:val="Normal"/><w:pPr><w:bidi/><w:ind w:end="1440"/></w:pPr></w:style>',
    },
    { styleId: 'Heading1', normalProperties: '<w:ind w:start="1440"/>', latentStyles: LATENT_HEADING },
    { styleId: 'IndentedTable', extraStyles: INDENTED_TABLE_STYLE },
  ]) {
    const bytes = fixture('', normalProperties, extraStyles, { defaults: DEFAULT_LEFT_INDENT, latentStyles });
    const xml = await repackAfter(bytes, (session) => {
      const range = firstRange(session);
      session.applyParagraphStyle(range, styleId);
      session.setParagraphAttrs(range, { indentLeft: 720 });
    });
    expect(indentTags(paragraphs(xml)[0]!)).toEqual([DEFAULT_LEFT_INDENT]);
  }
});

test('keeps an indent edit through a case-variant or latent basedOn style', async () => {
  const child = '<w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Middle"/></w:style>';
  for (const { styles, latentStyles } of [
    {
      styles: '<w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:ind w:start="1440"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:styleId="Middle"><w:basedOn w:val="BASE"/></w:style>',
    },
    {
      styles: '<w:style w:type="paragraph" w:styleId="Middle"><w:basedOn w:val="Heading1"/><w:pPr><w:ind w:start="1440"/></w:pPr></w:style>',
      latentStyles: LATENT_HEADING,
    },
  ]) {
    const bytes = fixture('', '', styles + child, {
      defaults: DEFAULT_LEFT_INDENT, latentStyles, firstProperties: '<w:pStyle w:val="Child"/>',
    });
    const xml = await repackAfter(bytes, (session) => setFirst(session, { indentLeft: 720 }));
    expect(indentTags(paragraphs(xml)[0]!)).toEqual([DEFAULT_LEFT_INDENT]);
  }
});

test('preserves the saved indent when a logical or character indent is edited to zero', async () => {
  for (const { style, attrs, expected } of [
    { style: '<w:ind w:left="0" w:start="1440"/>', attrs: { indentLeft: 0 }, expected: [] },
    { style: '<w:ind w:left="0" w:leftChars="200"/>', attrs: { indentLeft: 0 }, expected: [] },
    { style: '<w:bidi/><w:ind w:start="1440" w:right="0"/>', attrs: { indentRight: 0 }, expected: ['<w:ind w:left="1440"/>'] },
  ]) {
    const bytes = fixture('', style, '', { defaults: '' });
    const xml = await repackAfter(bytes, (session) => setFirst(session, attrs));
    expect(indentTags(paragraphs(xml)[0]!)).toEqual(expected);
  }
});

function numberingLevel(level: number, left: number, styleId?: string): string {
  return `<w:lvl w:ilvl="${level}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>` +
    `${styleId ? `<w:pStyle w:val="${styleId}"/>` : ''}<w:lvlText w:val="%${level + 1}."/>` +
    `<w:pPr><w:ind w:left="${left}"/></w:pPr></w:lvl>`;
}

function numberingInstance(levels: string): string {
  return `<w:abstractNum w:abstractNumId="0">${levels}</w:abstractNum>` +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>';
}

async function expectHostNumberedInsertRoundTrip(
  styleId: string,
  level: number,
  numFmt: string,
  levels: string,
  styleName = styleId,
): Promise<void> {
  const style = `<w:style w:type="paragraph" w:styleId="${styleId}"><w:name w:val="${styleName}"/>` +
    `<w:pPr><w:numPr><w:ilvl w:val="${level}"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style>`;
  const bytes = fixture('', '', style, {
    defaults: '',
    numbering: numberingInstance(levels),
  });
  const session = await createYrsSession();
  const reopened = await createYrsSession();
  try {
    session.openDocx(bytes, true);
    const anchor = session.paragraphs('body')[0]!;
    const result = session.applyEdits({
      expectVersion: session.version(),
      source: 'host',
      steps: [{
        op: 'insertParagraphs',
        target: { story: 'body', paraId: anchor.paraId },
        at: 'end',
        paragraphs: [{ text: 'Numbered entry', styleId }],
      }],
    });
    expect(result).toMatchObject({ ok: true, applied: true });
    const live = session.paragraphs('body')[1]!;
    expect(live.text).toBe('Numbered entry');
    expect(live.properties).toMatchObject({
      pStyle: styleId,
      numPr: { numId: 1, ilvl: level },
      listNumFmt: numFmt,
    });

    const saved = await saveYrsDocx(session, { updateModifiedDate: false });
    reopened.openDocx(saved.bytes, true);
    const paragraph = reopened.paragraphs('body')[1]!;
    expect(paragraph.text).toBe(live.text);
    expect(paragraph.properties).toEqual(live.properties);
    const savedParagraph = paragraphs(documentXml(saved.bytes))[1]!;
    expect(savedParagraph).toContain('>Numbered entry</w:t>');
    expect(savedParagraph.match(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/)?.[0])
      .toBe(`<w:pPr><w:pStyle w:val="${styleId}"/></w:pPr>`);
  } finally {
    reopened.destroy();
    session.destroy();
  }
}

test('saveYrsDocx reopens a Host numbered insert with the same paragraph attributes', async () => {
  await expectHostNumberedInsertRoundTrip('ListNumber', 0, 'decimal', numberingLevel(0, 1440));
});

test('saveYrsDocx reopens a Host List Bullet insert with the same paragraph attributes', async () => {
  const level = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#x2022;"/>' +
    '<w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl>';
  await expectHostNumberedInsertRoundTrip('ListBullet', 0, 'bullet', level, 'List Bullet');
});

test('saveYrsDocx reopens a Host level-1 numbered insert with the same paragraph attributes', async () => {
  const levels = numberingLevel(0, 720) + numberingLevel(1, 1440);
  await expectHostNumberedInsertRoundTrip('ListLevelOne', 1, 'decimal', levels);
});

test('preserves the saved indent after zero edits in a styled cell and a numbered paragraph', async () => {
  const table = fixture('', '', INDENTED_TABLE_STYLE, { defaults: '', table: true, tableStyle: 'IndentedTable' });
  const tableXml = await repackAfter(table, (session) => setFirst(session, { indentLeft: 0 }, 'body:t0:r0c0'));
  const cell = paragraphs(tableXml).find((paragraph) => paragraph.includes('Cell QA'))!;
  expect(indentTags(cell)).toEqual([]);

  const numbered = fixture('', '', '', {
    defaults: '',
    firstProperties: '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
    numbering: numberingInstance(numberingLevel(0, 1440)),
  });
  const numberedXml = await repackAfter(numbered, (session) => setFirst(session, { indentLeft: 0 }));
  expect(indentTags(paragraphs(numberedXml)[0]!)).toEqual(['<w:ind w:left="0"/>']);
});

test('keeps the indent edit over direct startChars in an uppercase header part', async () => {
  const bytes = fixture('', DEFAULT_LEFT_INDENT, '', { defaults: '', headerProperties: '<w:ind w:startChars="200"/>' });
  const xml = await repackAfter(bytes, (session) => {
    setFirst(session, { indentLeft: 720 }, headerFooterStoryId(HEADER_RELATIONSHIP));
  }, HEADER_PART);
  expect(indentTags(paragraphs(xml)[0]!)).toEqual([DEFAULT_LEFT_INDENT]);
});

test('keeps a zero indent on a paragraph whose style selects a numbering level', async () => {
  const style = '<w:style w:type="paragraph" w:styleId="ListBound"><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>';
  const bytes = fixture('', '', style, {
    defaults: '',
    firstProperties: '<w:pStyle w:val="ListBound"/>',
    numbering: numberingInstance(numberingLevel(0, 720) + numberingLevel(1, 1440, 'ListBound')),
  });
  const xml = await repackAfter(bytes, (session) => setFirst(session, { indentLeft: 0 }));
  expect(indentTags(paragraphs(xml)[0]!)).toEqual(['<w:ind w:left="0"/>']);
});

test('a run typed in a row inserted into an opened bold table is not bold live or after save and reopen', async () => {
  const bytes = fixture('', '', '<w:style w:type="table" w:styleId="BoldTable"><w:name w:val="Bold Table"/><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:style>', {
    table: true,
    tableStyle: 'BoldTable',
  });
  const session = await createYrsSession({ clientId: 66108 });
  const reopened = await createYrsSession({ clientId: 66109 });
  try {
    session.openDocx(bytes, true);
    const inserted = session.insertRow({ story: 'body', tableIndex: 0, row: 0, column: 0 }, 'below');
    const story = inserted.createdStoryIds[0]!;
    session.insertText({ story, paraId: session.paragraphs(story)[0]!.paraId, offset: 0 }, 'X');
    type LoweredTable = {
      kind: 'table';
      rows: Array<{ cells: Array<{ blocks: Array<{ kind: string; runs?: Array<{ bold?: boolean }> }> }> }>;
    };
    const bold = (current: YrsSession) => {
      const table = (current.yrsBlocksForStory('body', {}) as LoweredTable[])
        .find(block => block.kind === 'table');
      const paragraph = table?.rows[1]?.cells[0]?.blocks[0];
      if (!paragraph || paragraph.kind !== 'paragraph') throw new Error('expected a cell paragraph');
      return paragraph.runs?.[0]?.bold;
    };
    const live = bold(session);
    reopened.openDocx((await saveYrsDocx(session)).bytes, true);
    expect(bold(reopened)).toBe(live);
    expect(live).not.toBe(true);
  } finally {
    reopened.destroy();
    session.destroy();
  }
});
