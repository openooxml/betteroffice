import { expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx } from './index';

const STRICT = 'http://purl.oclc.org/ooxml', OPC = 'http://schemas.openxmlformats.org/package/2006', WORD = 'application/vnd.openxmlformats-officedocument';
const NAMES = `xmlns:w="${STRICT}/wordprocessingml/main" xmlns:r="${STRICT}/officeDocument/relationships" xmlns:wp="${STRICT}/drawingml/wordprocessingDrawing" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14"`;
const line = (id: number, text: string) => `<w:p w14:paraId="1000000${id}"><w:r><w:t>${text}</w:t></w:r></w:p>`;
const chart = `<w:p w14:paraId="10000009"><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="5486400" cy="3200400"/><wp:docPr id="6" name="Chart 1"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="${STRICT}/drawingml/main"><a:graphicData uri="${STRICT}/drawingml/chart"><c:chart xmlns:c="${STRICT}/drawingml/chart" r:id="rId3"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

/** A Strict file with a header, a footer and a chart; `kinds` stands in the types of its relationships. */
const file = (kinds = `${STRICT}/officeDocument/relationships`) => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${OPC}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="${WORD}.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="${WORD}.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="${WORD}.wordprocessingml.footer+xml"/><Override PartName="/word/charts/chart1.xml" ContentType="${WORD}.drawingml.chart+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${OPC}/relationships"><Relationship Id="rId1" Type="${STRICT}/officeDocument/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/_rels/document.xml.rels': `<Relationships xmlns="${OPC}/relationships"><Relationship Id="rId1" Type="${kinds}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${kinds}/footer" Target="footer1.xml"/><Relationship Id="rId3" Type="${kinds}/chart" Target="charts/chart1.xml"/></Relationships>`,
  'word/document.xml': `<w:document ${NAMES} w:conformance="strict"><w:body>${line(1, 'First')}${chart}${line(2, 'Last')}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/><w:pgSz w:w="595.30pt" w:h="841.90pt"/></w:sectPr></w:body></w:document>`,
  'word/header1.xml': `<w:hdr ${NAMES}>${line(3, 'At the top')}</w:hdr>`,
  'word/footer1.xml': `<w:ftr ${NAMES}>${line(4, 'At the bottom')}</w:ftr>`,
  'word/charts/chart1.xml': `<c:chartSpace xmlns:c="${STRICT}/drawingml/chart" xmlns:a="${STRICT}/drawingml/main"><c:chart><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>`,
}).map(([path, xml]) => [path, toBytes(xml)]))));

type Session = Awaited<ReturnType<typeof createYrsSession>>;
const part = (bytes: Uint8Array, path: string) => new TextDecoder().decode(unzipContainer(bytes)[path]!);
const shown = (session: Session) => session.storyIds().filter((id) => id.startsWith('hf:')).map((id) => session.paragraphs(id).map((at) => at.text).join('')).sort();
const type = (session: Session, story: string, text: string) => { const at = session.paragraphs(story)[0]!; session.insertText({ story, paraId: at.paraId, offset: at.text.length }, text); };

test('a Strict file shows its header and footer and keeps its chart after a letter', async () => {
  const session = await createYrsSession({ clientId: 9801 });
  try {
    session.openDocx(file(), true);
    expect(shown(session)).toEqual(['At the bottom', 'At the top']);
    type(session, 'body', '!');
    const { bytes } = await saveYrsDocx(session);
    expect(part(bytes, 'word/document.xml')).toMatch(/<c:chart [^>]*r:id="rId3"/);
    for (const path of ['word/header1.xml', 'word/footer1.xml', 'word/_rels/document.xml.rels']) expect(part(bytes, path)).toBe(part(file(), path));
  } finally { session.destroy(); }
});

test('a letter typed into the header of a Strict file is saved', async () => {
  const session = await createYrsSession({ clientId: 9802 });
  try {
    session.openDocx(file(), true);
    type(session, session.storyIds().find((id) => id.startsWith('hf:') && session.paragraphs(id)[0]!.text === 'At the top')!, '!');
    const { bytes } = await saveYrsDocx(session);
    expect(part(bytes, 'word/header1.xml')).toContain('At the top!');
    expect(part(bytes, 'word/footer1.xml')).toBe(part(file(), 'word/footer1.xml'));
  } finally { session.destroy(); }
});

test('headers and footers a shared document was opened without keep their bytes', async () => {
  // An earlier version reads no header where the type of its relationship is unknown to it.
  const earlier = await createYrsSession({ clientId: 9803 }), joined = await createYrsSession({ clientId: 9804 });
  try {
    earlier.openDocx(file('urn:unknown'), true);
    joined.openDocx(file(), false);
    joined.loadState(earlier.encodeState());
    expect(shown(joined)).toEqual([]);
    type(joined, 'body', '!');
    const { bytes } = await saveYrsDocx(joined);
    expect(part(bytes, 'word/document.xml')).toContain('First!');
    expect((part(bytes, 'word/document.xml').match(/<w:(?:header|footer)Reference /g) ?? []).length).toBe(2);
    for (const path of ['word/header1.xml', 'word/footer1.xml']) expect(part(bytes, path)).toBe(part(file(), path));
  } finally { joined.destroy(); earlier.destroy(); }
});
