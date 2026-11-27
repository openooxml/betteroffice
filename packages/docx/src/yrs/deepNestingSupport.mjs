import assert from 'node:assert/strict';
import JSZip from 'jszip';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const paragraph = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const wrappers = {
  sdt: (body) => `<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent>${body}</w:sdtContent></w:sdt>`,
  tbl: (body) => `<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>${body}<w:p/></w:tc></w:tr></w:tbl>`,
  txbx: (body, level) =>
    '<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>' +
    `<wp:docPr id="${level + 1}" name="Text Box"/><a:graphic>` +
    '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">' +
    '<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>' +
    `<w:txbxContent>${body}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
    '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>',
};

export const shapes = [...Object.keys(wrappers), 'mix'];
export const depths = [26, 27, 31, 64];

async function packageAt(shape, depth) {
  let body = paragraph('Hello');
  for (let level = depth - 1; level >= 0; level--) {
    const wrapper = shape === 'mix' ? ['sdt', 'tbl', 'txbx'][level % 3] : shape;
    body = wrappers[wrapper](body, level);
  }
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
  zip.file('_rels/.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file('word/document.xml',
    `<w:document xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">` +
    `<w:body>${paragraph('Top')}${body}<w:sectPr/></w:body></w:document>`);
  return zip.generateAsync({ type: 'uint8array' });
}

const layout = JSON.stringify({
  options: {
    pageSize: { w: 816, h: 1056 },
    margins: { top: 96, bottom: 96, left: 96, right: 96 },
  },
});

function paragraphIn(session, text) {
  for (const story of session.storyIds()) {
    const match = session.paragraphs(story).find((paragraph) => paragraph.text === text);
    if (match) return { story, paraId: match.paraId, offset: 0 };
  }
  assert.fail(`Missing paragraph "${text}"`);
}

export async function editAndReopen(yrs, shape, depth) {
  const session = await yrs.createYrsSession();
  try {
    session.openDocx(await packageAt(shape, depth), true);
    assert.ok(JSON.parse(session.layoutDocumentWithRegionsJson(layout)).pages.length > 0);
    for (const text of ['Top', 'Hello']) {
      session.insertText(paragraphIn(session, text), 'Edited ');
    }
    const { bytes } = await yrs.saveYrsDocx(session, { updateModifiedDate: false });
    const reopened = await yrs.createYrsSession();
    try {
      reopened.openDocx(bytes, true);
      for (const text of ['Edited Top', 'Edited Hello']) paragraphIn(reopened, text);
    } finally {
      reopened.destroy();
    }
  } finally {
    session.destroy();
  }
}

export async function refuseAndRecover(yrs, shape) {
  const session = await yrs.createYrsSession();
  try {
    const overLimit = await packageAt(shape, 65);
    assert.throws(() => session.openDocx(overLimit, true),
      (error) => error instanceof Error && error.code === 'nestingDepth');
    session.openDocx(await packageAt(shape, 1), true);
    paragraphIn(session, 'Hello');
  } finally {
    session.destroy();
  }
}
