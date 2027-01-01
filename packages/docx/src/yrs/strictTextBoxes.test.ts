import { expect, test } from 'bun:test';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../wasm/opc';
import { createYrsSession, saveYrsDocx } from './index';

const STRICT = 'http://purl.oclc.org/ooxml', OPC = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = `xmlns:w="${STRICT}/wordprocessingml/main" xmlns:r="${STRICT}/officeDocument/relationships" xmlns:wp="${STRICT}/drawingml/wordprocessingDrawing" xmlns:wne="http://schemas.microsoft.com/office/word/2006/wordml" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14 wne"`;
let ids = 0;
const line = (text: string, settings = '') => `<w:p w14:paraId="${(++ids + 0x10000000).toString(16).toUpperCase()}">${settings && `<w:pPr>${settings}</w:pPr>`}<w:r><w:t>${text}</w:t></w:r></w:p>`;

/** A text box with the names Word gives it in a file saved as "Strict Open XML Document". */
const box = (text: string) => `<w:p w14:paraId="${(++ids + 0x20000000).toString(16).toUpperCase()}"><w:r><w:drawing>` + '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="2000000" cy="900000"/><wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/>' +
  `<a:graphic xmlns:a="${STRICT}/drawingml/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wp:wsp><wp:cNvSpPr txBox="1"/>` +
  '<wp:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="900000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wp:spPr>' +
  `<wp:txbx><wne:txbxContent>${line(text)}</wne:txbxContent></wp:txbx><wp:bodyPr/></wp:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;

const source = () => new Uint8Array(rezipPartsToArrayBuffer(new Map(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${OPC}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>` +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>',
  '_rels/.rels': `<Relationships xmlns="${OPC}/relationships"><Relationship Id="rId1" Type="${STRICT}/officeDocument/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/_rels/document.xml.rels': `<Relationships xmlns="${OPC}/relationships"><Relationship Id="rId1" Type="${STRICT}/officeDocument/relationships/header" Target="header1.xml"/></Relationships>`,
  'word/document.xml': `<w:document ${NAMES} w:conformance="strict"><w:body>${line('First', '<w:jc w:val="start"/>')}${box('In the box')}${line('Last')}<w:sectPr><w:headerReference w:type="default" r:id="rId1"/><w:pgSz w:w="595.30pt" w:h="841.90pt"/></w:sectPr></w:body></w:document>`,
  'word/header1.xml': `<w:hdr ${NAMES}>${box('In the box above')}</w:hdr>`,
}).map(([path, xml]) => [path, toBytes(xml)]))));

const xml = (bytes: Uint8Array, part = 'word/document.xml') => new TextDecoder().decode(unzipContainer(bytes)[part]!);
const texts = (bytes: Uint8Array, part?: string) => [...xml(bytes, part).matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((match) => match[1]);
type Session = Awaited<ReturnType<typeof createYrsSession>>;

/** Saves a Strict file after `edit`, by the person who opened it or by one who joined. */
async function saved(joined: boolean, edit: (session: Session) => void) {
  const bytes = source(), opened = await createYrsSession({ clientId: 9701 }), peer = joined ? await createYrsSession({ clientId: 9702 }) : opened;
  try {
    opened.openDocx(bytes.slice(), true);
    if (joined) {
      const host = peer.openDocx(bytes.slice(), false), state = opened.encodeState();
      peer.bootstrapPeerWithProvenance(state, opened.encodePeerMetadata(), bytes.slice(), host, opened.encodeEditProvenanceForTransfer(state));
    }
    edit(peer);
    return { once: (await saveYrsDocx(peer)).bytes, again: (await saveYrsDocx(peer)).bytes };
  } finally {
    if (peer !== opened) peer.destroy();
    opened.destroy();
  }
}
const first = (session: Session) => session.paragraphs('body')[0]!;
const type = (text: string) => (session: Session) => { const at = first(session); session.insertText({ story: 'body', paraId: at.paraId, offset: at.text.length }, text); };

const edits: Array<[string, (session: Session) => void]> = [
  ['a letter', type('!')],
  ['a letter and new margins', (session) => {
    type('!')(session);
    session.setSectionProperties(session.listSections().length, { margins: { left: 2880 } });
  }],
];
for (const joined of [false, true]) for (const [name, edit] of edits) test(`text boxes of a Strict file keep their text after ${name}, ${joined ? 'joined' : 'opened'}`, async () => {
  const { once, again } = await saved(joined, edit);
  for (const bytes of [once, again]) {
    expect(texts(bytes)).toEqual(['First!', 'In the box', 'Last']);
    expect(texts(bytes, 'word/header1.xml')).toEqual(['In the box above']);
  }
});
