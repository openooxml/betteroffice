import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
export const SMART_TAG = '<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Place</w:t></w:r></w:smartTag>';
export const TARGET = `<w:p><w:r><w:rPr><w:snapToGrid w:val="0"/></w:rPr><w:t>Target</w:t></w:r>${SMART_TAG}</w:p>`;

export const makeDocx = (body: string, comments = '', names = '') => new Uint8Array(rezipPartsToArrayBuffer(new Map([
  ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' + (comments && '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>') + '</Types>')],
  ['_rels/.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
  ...(comments ? [
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="comments" Type="${R}/comments" Target="comments.xml"/></Relationships>`)],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${W}">${comments}</w:comments>`)],
  ] as const : []),
  ['word/document.xml', toBytes(`<w:document xmlns:w="${W}" xmlns:r="${R}"${names}><w:body>${body}${SECT}</w:body></w:document>`)],
])));

export const structureKeptDocx = () => makeDocx(`<w:p><w:r><w:t>Before</w:t></w:r></w:p>${TARGET}<w:p><w:r><w:t>After</w:t></w:r></w:p>`);
