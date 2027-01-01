import { afterEach, beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { preloadEditWasm } from '../wasm/edit';
import { preloadOpcWasm, unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx, type YrsSession } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OFFICE = 'application/vnd.openxmlformats-officedocument';

const STYLES =
  `<w:styles xmlns:w="${W}">` +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
  '<w:pPr><w:spacing w:before="0" w:after="60" w:line="276" w:lineRule="auto"/><w:jc w:val="both"/></w:pPr>' +
  '<w:rPr><w:color w:val="1F3864"/><w:sz w:val="21"/></w:rPr></w:style></w:styles>';

const CELL_SPACING_STYLES = STYLES.replace(
  '</w:styles>',
  '<w:style w:type="table" w:styleId="CellSpacing">' +
  '<w:pPr><w:spacing w:afterLines="120"/></w:pPr></w:style></w:styles>'
);

const spacingTable = (content: string) =>
  '<w:tbl><w:tblPr><w:tblStyle w:val="CellSpacing"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc>' +
  content + '</w:tc></w:tr></w:tbl>';

const control = (tag: string, id: number, text: string) =>
  `<w:sdt><w:sdtPr><w:alias w:val="${tag}"/><w:tag w:val="${tag}"/><w:id w:val="${id}"/></w:sdtPr>` +
  `<w:sdtContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

const CONTROLS = [
  control('block-boundary', 1602, 'block control boundary text'),
  control('composition-control', 1603, 'Northstar Services'),
  control('composition-bound', 1604, 'bound composition value'),
];

const BODY =
  '<w:p><w:r><w:t xml:space="preserve">The annual fee covers support.</w:t></w:r></w:p>' +
  CONTROLS[0] +
  '<w:p><w:r><w:t xml:space="preserve">Plain paragraph between controls.</w:t></w:r></w:p>' +
  CONTROLS[1] + CONTROLS[2] +
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>';

function fixture(rewrite = false, content = BODY, styles = STYLES): Uint8Array {
  const body = rewrite ? content.replace('</w:p>', '</w:p><!-- no--te -->') : content;
  const parts: PartsMap = new Map();
  parts.set('[Content_Types].xml', toBytes(
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${OFFICE}.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${OFFICE}.wordprocessingml.styles+xml"/></Types>`
  ));
  parts.set('_rels/.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdDoc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
  ));
  parts.set('word/_rels/document.xml.rels', toBytes(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    `<Relationship Id="rIdStyles" Type="${R}/styles" Target="styles.xml"/></Relationships>`
  ));
  parts.set('word/styles.xml', toBytes(styles));
  parts.set('word/document.xml', toBytes(
    `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
  ));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

const owned: YrsSession[] = [];
afterEach(() => {
  for (const session of owned.splice(0)) session.destroy();
});

beforeAll(async () => {
  await preloadEditWasm(
    new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/edit/docx_edit_bg.wasm')))
  );
  await preloadOpcWasm(
    new Uint8Array(readFileSync(resolve(import.meta.dir, '../wasm/generated/opc/ooxml_opc_bg.wasm')))
  );
}, 30_000);

function documentXml(bytes: Uint8Array): string {
  return new TextDecoder().decode(unzipContainer(bytes)['word/document.xml']);
}

async function saveAfterReplace(bytes: Uint8Array, text: string, replacement: string): Promise<Uint8Array> {
  const session = await createYrsSession();
  owned.push(session);
  session.openDocx(bytes.slice(), true);
  const found = session.listStories().stories
    .map(({ story }) => session.findText({ text, within: { kind: 'story', story }, view: 'accepted' }))
    .find((result) => result.ok && result.matches.length > 0);
  if (!found?.ok) throw new Error(`no match for ${text}`);
  const result = session.applyEdits({
    expectVersion: found.version,
    steps: [{ op: 'replaceText', target: { kind: 'range', ...found.matches[0]!.range }, text: replacement }],
  });
  if (!result.ok) throw new Error(`edit refused: ${JSON.stringify(result)}`);
  return (await saveYrsDocx(session)).bytes;
}

const EDITS = {
  'a body paragraph edit': ['The annual fee covers support.', 'The annual fee covers support and hosting.'],
  'a body paragraph edit that rewrites the body': ['The annual fee covers support.', 'The annual fee covers support and hosting.'],
  'an edit inside a content control': ['Northstar Services', 'Northstar Services Ltd'],
} as const;

const paragraphs = (xml: string) => xml.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g) ?? [];
const plain = (paragraph: string) => paragraph.replace(/<w:t xml:space="preserve">/g, '<w:t>');

describe('paragraphs in block content controls keep inherited formatting on save', () => {
  describe.each(Object.keys(EDITS) as (keyof typeof EDITS)[])('after %s', (name) => {
    it('writes no direct paragraph or run properties from the Normal style', async () => {
      const [text, replacement] = EDITS[name];
      const rewritesBody = name === 'a body paragraph edit that rewrites the body';
      const xml = documentXml(await saveAfterReplace(fixture(rewritesBody), text, replacement));
      expect(xml).toContain(replacement);
      if (rewritesBody) expect(xml).not.toContain('<!-- no--te -->');
      const written = paragraphs(xml);
      expect(written).toHaveLength(5);
      for (const paragraph of written) {
        expect(paragraph).not.toContain('<w:pPr>');
        expect(paragraph).not.toContain('<w:rPr>');
      }
      for (const source of CONTROLS) {
        if (source.includes(`>${text}<`)) continue;
        const content = source.slice(source.indexOf('<w:sdtContent>'));
        expect(plain(xml)).toContain(content);
      }
    });
  });

  it('keeps table style paragraph spacing inherited in a cell control when rewriting the body', async () => {
    const text = 'Table introduction.';
    const replacement = 'Updated table introduction.';
    const controlText = 'Controlled cell text';
    const body =
      `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` +
      spacingTable(control('cell-control', 1605, controlText));
    const xml = documentXml(await saveAfterReplace(fixture(true, body, CELL_SPACING_STYLES), text, replacement));
    expect(xml).toContain(replacement);
    expect(xml).not.toContain('<!-- no--te -->');
    const content = xml.match(/<w:sdtContent>([\s\S]*?)<\/w:sdtContent>/)?.[1];
    expect(content).toContain(controlText);
    expect(content).not.toMatch(/<w:pPr\b/);
  });

  it.each(['the body', 'a styled table cell'])(
    'writes no direct paragraph or run properties in nested controls in %s when rewriting the body',
    async (location) => {
      const inCell = location === 'a styled table cell';
      const text = 'Nested control introduction.';
      const replacement = 'Updated nested control introduction.';
      const innerText = 'Inner control text';
      const outerText = 'Outer control paragraph';
      const controls =
        '<w:sdt><w:sdtPr><w:alias w:val="outer-control"/><w:tag w:val="outer-control"/><w:id w:val="1606"/></w:sdtPr>' +
        '<w:sdtContent>' +
        control('inner-control', 1607, innerText) +
        `<w:p><w:r><w:t>${outerText}</w:t></w:r></w:p>` +
        '</w:sdtContent></w:sdt>';
      const body =
        `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` +
        (inCell ? spacingTable(controls) : controls);
      const styles = inCell ? CELL_SPACING_STYLES : STYLES;
      const xml = documentXml(await saveAfterReplace(fixture(true, body, styles), text, replacement));
      expect(xml).toContain(replacement);
      expect(xml).not.toContain('<!-- no--te -->');
      const container = inCell ? xml.match(/<w:tc\b[^>]*>[\s\S]*?<\/w:tc>/)?.[0] ?? '' : xml;
      expect(container.match(/<w:sdt\b/g)).toHaveLength(2);
      const content = container.match(/<w:sdtContent>\s*<w:sdt\b[\s\S]*?<\/w:sdt>[\s\S]*?<\/w:sdtContent>/)?.[0];
      const written = paragraphs(content ?? '');
      expect(written).toHaveLength(2);
      expect(written[0]).toContain(innerText);
      expect(written[1]).toContain(outerText);
      for (const paragraph of written) {
        expect(paragraph).not.toMatch(/<w:[pr]Pr\b/);
      }
    }
  );
});
