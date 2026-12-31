import { expect, test } from 'bun:test';
import { buildResidentRegionLayoutRequest } from '../editor/computeLayout';
import type { Document, Watermark } from '../types/document';
import { headerFooterSaveEntries } from './headerFooterAliasProjection';
import { layoutWatermarks } from './layoutWatermarks';
import { getDocumentWatermark, getHeaderWatermarks, setDocumentWatermark } from './watermarkApi';

const draft: Watermark = {
  kind: 'text', text: 'DRAFT', font: 'Calibri', color: '#C0C0C0',
  semitransparent: false, layout: 'horizontal',
};
const final = { ...draft, text: 'FINAL' };
const box = { widthPt: 240, heightPt: 72, rotation: 315 };

function documentWith(paint: object): Document {
  const header = {
    type: 'header' as const, hdrFtrType: 'default' as const, content: [],
    watermark: draft, watermarkBox: { widthPt: 120, heightPt: 30, rotation: 0, paint },
  };
  return {
    package: {
      document: {
        content: [],
        finalSectionProperties: {
          headerReferences: [{ type: 'default', rId: 'h1' }], watermark: { ...draft },
        },
      },
      headers: new Map([['h1', header]]),
    },
    originalBuffer: new ArrayBuffer(0),
  };
}

test('a skipped header mark stays in the dialog and out of both layout requests', () => {
  const doc = documentWith({});
  expect(getDocumentWatermark(doc)).toEqual(draft);
  expect(getHeaderWatermarks(doc)).toBeUndefined();
  const { regions } = buildResidentRegionLayoutRequest(doc, 24, {});
  expect(regions.headerWatermarks).toBeUndefined();
  expect(regions.watermark).toBeUndefined();
  expect(regions.sections[0].properties.watermark).toBeUndefined();
  expect(layoutWatermarks(doc, [], getDocumentWatermark(doc)).watermark).toBeUndefined();
  expect(doc.package.document.finalSectionProperties?.watermark).toEqual(draft);
  expect(getHeaderWatermarks(setDocumentWatermark(doc, final))).toEqual({ h1: final });
});

test('a later visible watermark uses its own box and leaves the first mark editable', () => {
  const doc = documentWith({ watermark: final, watermarkBox: box });
  const expected = { h1: { ...final, box } };
  expect(getDocumentWatermark(doc)).toEqual(draft);
  expect(getHeaderWatermarks(doc)).toEqual(expected);
  const { regions } = buildResidentRegionLayoutRequest(doc, 24, {});
  expect(regions.headerWatermarks).toEqual(expected);
  expect(regions.watermark).toBeUndefined();
  const saved = {
    type: 'header' as const, hdrFtrType: 'default' as const, content: [], watermark: draft,
    watermarkBox: { widthPt: 120, heightPt: 30, rotation: 0 },
  };
  expect(headerFooterSaveEntries(doc.package.headers)).toEqual([['h1', saved]]);
  expect(getHeaderWatermarks(setDocumentWatermark(doc, null))).toBeUndefined();
});
