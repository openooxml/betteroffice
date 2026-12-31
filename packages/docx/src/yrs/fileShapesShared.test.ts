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
  '<a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing>';
const REFUSED = 'one that came with the file can be changed in a document you edit alone';

let source: Uint8Array;
beforeAll(async () => {
  await preloadSeedParityWasm();
  source = buildDocxFromParts(new Map([['word/document.xml', toBytes(
    `<w:document ${NAMESPACES}><w:body><w:p><w:r><w:t>Text</w:t></w:r></w:p><w:p><w:r>${SHAPE}</w:r></w:p><w:sectPr/></w:body></w:document>`
  )]]));
});

async function two() {
  const [first, second] = [await createYrsSession({ clientId: 7 }), await createYrsSession({ clientId: 8 })];
  first.openDocx(source, true);
  second.openDocx(source, false);
  second.loadState(first.encodeState());
  return { first, second };
}

test('a shape from the file changes for each of two people until the edit of the other comes in', async () => {
  const { first, second } = await two();
  try {
    for (const session of [first, second]) {
      session.setShape({ id: '41' }, { width: 1371600 });
      expect(session.shapeProperties({ id: '41' }).width).toBe(1371600);
    }
    first.applyUpdate(second.encodeState());
    second.applyUpdate(first.encodeState());
    for (const session of [first, second]) {
      expect(() => session.setShape({ id: '41' }, { width: 1828800 })).toThrow(REFUSED);
      expect(session.shapeProperties({ id: '41' }).width).toBe(1371600);
    }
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
