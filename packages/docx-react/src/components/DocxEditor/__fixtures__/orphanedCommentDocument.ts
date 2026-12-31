import { rezipPartsToArrayBuffer, toBytes } from '@betteroffice/docx/docx/rezip/parts';

const word = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const mime = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const relationships = (children: string) =>
  `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${children}</Relationships>`;
const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (children: string) => `<w:p>${children}</w:p>`;
const range = (id: number, text: string) =>
  `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`;

export function orphanedCommentDocument({ reply = false, bodyComment = false, multiRange = false } = {}): ArrayBuffer {
  const comments: [number, string][] = [[0, 'Table comment']];
  if (!multiRange) comments.unshift([2, 'Never anchored']);
  if (reply) comments.push([1, 'Reply']);
  if (bodyComment || multiRange) comments.push([3, 'Body comment']);
  const cells = [paragraph(range(0, 'Anchored text'))];
  if (multiRange) cells.push(paragraph(range(0, 'Second cell')) + paragraph(range(3, 'Cell text')));
  return rezipPartsToArrayBuffer(new Map([
    ['[Content_Types].xml', toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${mime}.document.main+xml"/>` +
      `<Override PartName="/word/comments.xml" ContentType="${mime}.comments+xml"/></Types>`)],
    ['_rels/.rels', toBytes(relationships(`<Relationship Id="main" Type="${rel}/officeDocument" Target="word/document.xml"/>`))],
    ['word/_rels/document.xml.rels', toBytes(relationships(`<Relationship Id="notes" Type="${rel}/comments" Target="comments.xml"/>`))],
    ['word/document.xml', toBytes(`<w:document xmlns:w="${word}"><w:body>` +
      paragraph(bodyComment || multiRange ? range(3, 'Head seed tail') : run('Head seed tail')) +
      '<w:tbl><w:tblPr/><w:tblGrid>' + '<w:gridCol w:w="1440"/>'.repeat(cells.length) + '</w:tblGrid><w:tr>' +
      cells.map(cell => `<w:tc>${cell}</w:tc>`).join('') + '</w:tr></w:tbl>' +
      paragraph(run('After')) + '<w:sectPr/></w:body></w:document>')],
    ['word/comments.xml', toBytes(`<w:comments xmlns:w="${word}">` + comments.map(([id, name]) =>
      `<w:comment w:id="${id}" w:author="Ada"${id === 1 ? ' w:parentId="0"' : ''}>${paragraph(run(name))}</w:comment>`
    ).join('') + '</w:comments>')],
  ]));
}
