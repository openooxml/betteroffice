import { beforeAll, expect, test } from 'bun:test';
import { toBytes } from '../docx/rezip/parts';
import { createYrsSession } from './index';
import { buildDocxFromParts, preloadSeedParityWasm } from './projectionParity.support';

const NAMESPACES = Object.entries({
  w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
  a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
  wps: 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape',
}).map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`).join(' ');
const SHAPE = '<w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="41" name="Rectangle 1"/>' +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr>' +
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>';
const REFUSED = 'one that came with the file can be changed in a document you edit alone';

/** Beside the shape, whose text has a style: a sequence field and a table whose cells take the spacing of a style. */
const SPACED = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>';
const FIELD = '<w:p><w:r><w:t xml:space="preserve">Figure </w:t></w:r><w:fldSimple w:instr=" SEQ Figure \\* ARABIC "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>';
const STYLES = `<w:styles ${NAMESPACES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:contextualSpacing/></w:pPr></w:style></w:styles>`;

let source: Uint8Array;
beforeAll(async () => {
  await preloadSeedParityWasm();
  source = buildDocxFromParts(new Map([
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${['styles', 'comments'].map(part =>
      `<Relationship Id="${part}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${part}" Target="${part}.xml"/>`).join('')}</Relationships>`)],
    ['word/styles.xml', toBytes(STYLES)],
    ['word/comments.xml', toBytes(`<w:comments ${NAMESPACES}><w:comment w:id="3" w:author="Grace"><w:p><w:r><w:t>Why?</w:t></w:r></w:p></w:comment></w:comments>`)],
    ['word/document.xml', toBytes(`<w:document ${NAMESPACES}><w:body><w:p><w:commentRangeStart w:id="3"/><w:r><w:t>Text</w:t></w:r><w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r></w:p>` +
      `<w:p><w:r>${SHAPE}</w:r></w:p>${FIELD}${SPACED}<w:sectPr/></w:body></w:document>`)],
  ]));
});

async function two() {
  const [first, second] = [await createYrsSession({ clientId: 1 }), await createYrsSession({ clientId: 2 })];
  first.openDocx(source, true);
  second.openDocx(source, false);
  second.loadState(first.encodeState());
  return { first, second };
}

test('one person alone changes a shape from the file, also after typing', async () => {
  const session = await createYrsSession();
  try {
    session.openDocx(source, true);
    session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'Typed ');
    session.setShape({ id: '41' }, { width: 1371600 });
    expect(session.shapeProperties({ id: '41' }).width).toBe(1371600);
  } finally { session.destroy(); }
});

test('one person alone changes it in an editor that gets the document from its own worker', async () => {
  const [worker, session] = [await createYrsSession(), await createYrsSession()];
  try {
    worker.openDocx(source, true);
    session.bootstrapPeer(worker.encodeState(), worker.encodePeerMetadata(), source, session.openDocx(source, false));
    session.setShape({ id: '41' }, { width: 1371600 });
    worker.insertText({ story: 'body', paraId: worker.paragraphs('body')[0]!.paraId, offset: 0 }, 'Typed ');
    session.applyLocalUpdate(worker.encodeState());
    session.setShape({ id: '41' }, { width: 1828800 });
    expect(session.shapeProperties({ id: '41' }).width).toBe(1828800);
  } finally { worker.destroy(); session.destroy(); }
});

test('one person alone goes on changing it in a session that takes over the state of an earlier one', async () => {
  const [earlier, session] = [await createYrsSession(), await createYrsSession()];
  try {
    earlier.openDocx(source, true);
    earlier.insertText({ story: 'body', paraId: earlier.paragraphs('body')[0]!.paraId, offset: 0 }, 'Typed ');
    earlier.setShape({ id: '41' }, { width: 1371600 });
    session.openDocx(source, false);
    session.loadState(earlier.encodeState());
    session.setShape({ id: '41' }, { width: 1828800 });
    expect(session.shapeProperties({ id: '41' }).width).toBe(1828800);
  } finally { earlier.destroy(); session.destroy(); }
});

test('a shape from the file changes for each of two people until the edit of the other comes in', async () => {
  const { first, second } = await two();
  try {
    for (const session of [first, second]) {
      session.setShape({ id: '41' }, { width: 1371600 });
      expect(session.shapeProperties({ id: '41' }).width).toBe(1371600);
      session.insertText({ story: 'body', paraId: session.paragraphs('body')[0]!.paraId, offset: 0 }, 'Typed ');
    }
    first.applyUpdate(second.encodeState());
    second.applyUpdate(first.encodeState());
    for (const session of [first, second]) {
      expect(() => session.setShape({ id: '41' }, { width: 1828800 })).toThrow(REFUSED);
      expect(session.shapeProperties({ id: '41' }).width).toBe(1371600);
    }
  } finally { first.destroy(); second.destroy(); }
});

test('another person counts whose only edit deletes a letter, an echo of the own edits does not', async () => {
  const { first, second } = await two();
  try {
    const { paraId } = first.paragraphs('body')[0]!;
    first.applyUpdate(second.encodeState());
    first.setShape({ id: '41' }, { width: 1371600 });
    second.deleteRange({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 1 } });
    first.applyUpdate(second.encodeState());
    expect(first.paragraphs('body')[0]!.text).toContain('ext');
    expect(() => first.setShape({ id: '41' }, { width: 1828800 })).toThrow(REFUSED);
  } finally { first.destroy(); second.destroy(); }
});

test('a new shape is put in and changed whoever edited before', async () => {
  const { first, second } = await two();
  try {
    const { paraId } = first.paragraphs('body')[0]!;
    const at = { story: 'body', paraId, offset: 0 };
    first.insertText(at, 'Typed ');
    second.applyUpdate(first.encodeState());
    expect(() => second.setShape({ id: '41' }, { width: 1828800 })).toThrow(REFUSED);
    second.insertShape({ story: 'body', start: { paraId, offset: 0 }, end: { paraId, offset: 0 } }, { preset: 'rect', width: 914400, height: 457200 });
    second.setShape(at, { width: 1828800 });
    expect(second.shapeProperties(at).width).toBe(1828800);
  } finally { first.destroy(); second.destroy(); }
});
