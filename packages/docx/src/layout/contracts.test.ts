import { expect, test } from 'bun:test';
import type { Document, HeaderFooter, SectionProperties } from '../types/document';
import { resolveHeaderFooter } from './contracts';

for (const [kind, parts, firstBand] of [
  ['header', 'headers', 'firstHeader'],
  ['footer', 'footers', 'firstFooter'],
] as const) {
  const band: HeaderFooter = { type: kind, hdrFtrType: 'first', content: [] };
  const reference = { type: 'first' as const, rId: 'rIdFirst' };
  const resolvedFinal: SectionProperties =
    kind === 'header' ? { headerReferences: [reference] } : { footerReferences: [reference] };

  function documentWithFinalSection(
    previous: SectionProperties,
    authoredFinal: SectionProperties
  ): Document {
    return {
      package: {
        document: {
          content: [],
          sections: [
            { properties: previous, content: [] },
            { properties: resolvedFinal, content: [] },
          ],
          finalSectionProperties: authoredFinal,
        },
        [parts]: new Map([[reference.rId, band]]),
      },
    };
  }

  test(`an authored first ${kind} fills a missing default without a title page`, () => {
    const document = documentWithFinalSection({}, { ...resolvedFinal });
    const result = resolveHeaderFooter(document, resolvedFinal);

    expect(result[firstBand]).toBe(band);
    expect(result[kind]).toBe(band);
  });

  test(`an inherited first ${kind} leaves the default empty without a title page`, () => {
    const document = documentWithFinalSection({ ...resolvedFinal, titlePg: true }, {});
    const result = resolveHeaderFooter(document, resolvedFinal);

    expect(result[firstBand]).toBe(band);
    expect(result[kind]).toBeNull();
  });
}
