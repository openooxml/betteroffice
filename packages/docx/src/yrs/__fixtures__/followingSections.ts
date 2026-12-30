import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';
import type { Document } from '../../types/document';
import { unzipContainer } from '../../wasm/opc';
import type { ResidentEngineSession } from '../residentEngineSession';
import { DocxSourceWorkerClient } from '../residentSourceWorkerClient';
import type { residentWorkerFactory } from './residentWorker';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const NAMES = `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:r="${REL}"`;
export const reference = (kind: 'header' | 'footer', id: string) => `<w:${kind}Reference w:type="default" r:id="${id}"/>`;
export const BOTH = reference('header', 'rIdHeader') + reference('footer', 'rIdFooter');
/** Form protection and the smart tag below are not in the model: a text written from it has neither. */
const mark = (references = '') => `<w:sectPr>${references}<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/><w:formProt w:val="0"/></w:sectPr>`;


/**
 * Three sections: the first names a header and a footer, or what `first` says, the second takes them over, and so does the last unless `last` names some.
 * Without `headers` the package has none.
 */
export function sections({ first = BOTH, second = '', last = '', comment = false, headers = true } = {}) {
  const closing = (id: number, section: string, text: string) => `<w:p w14:paraId="0000000${id}"><w:pPr>${section}</w:pPr><w:smartTag w:uri="urn:x" w:element="place"><w:r><w:t>${text}</w:t></w:r></w:smartTag></w:p>`;
  const noted = comment ? '<w:commentRangeStart w:id="0"/><w:r><w:t>Noted</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' : '<w:r><w:t>First</w:t></w:r>';
  const source = `<w:document ${NAMES}><w:body><w:p w14:paraId="00000001">${noted}</w:p>${closing(2, mark(first), 'Names a header')}${closing(3, mark(second), 'Second')}<w:p w14:paraId="00000004"><w:r><w:t>Tail</w:t></w:r></w:p>${mark(last)}</w:body></w:document>`;
  const type = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const story = (root: string, id: number, text: string) => toBytes(`<w:${root} ${NAMES}><w:p w14:paraId="0000001${id}"><w:r><w:t>${text}</w:t></w:r></w:p></w:${root}>`);
  const bytes = new Uint8Array(rezipPartsToArrayBuffer(new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(`<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="${type}.document.main+xml"/>${headers ? `<Override PartName="/word/header1.xml" ContentType="${type}.header+xml"/><Override PartName="/word/header2.xml" ContentType="${type}.header+xml"/>` : ''}<Override PartName="/word/footer1.xml" ContentType="${type}.footer+xml"/>${comment ? `<Override PartName="/word/comments.xml" ContentType="${type}.comments+xml"/>` : ''}</Types>`)],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${PACKAGE}/relationships">${headers ? `<Relationship Id="rIdHeader" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rIdOther" Type="${REL}/header" Target="header2.xml"/>` : ''}<Relationship Id="rIdFooter" Type="${REL}/footer" Target="footer1.xml"/>${comment ? `<Relationship Id="rIdComments" Type="${REL}/comments" Target="comments.xml"/>` : ''}</Relationships>`)],
    ...headers ? [['word/header1.xml', story('hdr', 1, 'Header')], ['word/header2.xml', story('hdr', 2, 'Other header')]] as const : [], ['word/footer1.xml', story('ftr', 3, 'Footer')],
    ...comment ? [['word/comments.xml', toBytes(`<w:comments ${NAMES}><w:comment w:id="0" w:author="Reader" w:date="2026-01-01T00:00:00Z"><w:p w14:paraId="00000014"><w:r><w:t>Remark</w:t></w:r></w:p></w:comment></w:comments>`)]] as const : [],
    ['word/document.xml', toBytes(source)],
  ])));
  return { bytes, source };
}

/** The headers and footers each section of `xml` names itself. */
export const named = (xml: string) => Array.from(xml.matchAll(/<w:sectPr\b(?:[^>]*\/>|[\s\S]*?<\/w:sectPr>)/g), ([section]) =>
  Array.from(section.matchAll(/<w:(?:header|footer)Reference\b[^>]*r:id="([^"]*)"/g), match => match[1]!));

export async function openPage(start: Awaited<ReturnType<typeof residentWorkerFactory>>, bytes: Uint8Array) {
  const worker = start(9302), client = new DocxSourceWorkerClient(worker);
  await client.openSource({ bytes: bytes.slice(), collaboration: { clientId: 9302 } });
  const engine = worker.sessions[0]!;
  const files = async (host?: Document) => unzipContainer(new Uint8Array((await client.save({ ...(host ? { host } : {}), comments: engine.partDocument().package.document.comments ?? [] })).bytes));
  return { client, engine, files, text: async (host?: Document) => new TextDecoder().decode((await files(host))['word/document.xml']!) };
}

export const CHANGES = {
  margins: { apply: (engine: ResidentEngineSession) => engine.setSectionMargins('final', { marginLeft: 2880 }), to: 'w:left="2880"' },
  'page width': { apply(engine: ResidentEngineSession) {
    const document = engine.propertyDocument(), body = document.package.document;
    return engine.setPropertyDocument({ ...document, package: { ...document.package, document: { ...body, finalSectionProperties: { ...body.finalSectionProperties, pageWidth: 10000 } } } });
  }, to: 'w:w="10000"' },
};
