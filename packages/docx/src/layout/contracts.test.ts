import { expect, test } from 'bun:test';
import JSZip from 'jszip';
import type { Document, HeaderFooter, Paragraph, SectionProperties } from '../types/document';
import { createYrsSession } from '../yrs';
import { sectionPackage } from '../yrs/sectionTestPackage';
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

  test(`a missing first ${kind} inherits only a live first-page part`, () => {
    const key = kind === 'header' ? 'headerReferences' : 'footerReferences';
    const previous = { [key]: [reference] };
    const current: SectionProperties = {
      titlePg: true, [key]: [{ type: 'first', rId: 'missing' }],
    };
    const document = documentWithFinalSection(previous, current);
    document.package.document.sections![1]!.properties = current;
    const resolve = () => resolveHeaderFooter(document, current)[firstBand];
    expect(resolve()).toBe(band);
    document.package[parts]!.clear();
    expect(resolve()).toBeNull();
    const own = { ...band };
    document.package[parts]!.set(reference.rId, band).set('missing', own);
    expect(resolve()).toBe(own);
  });
}

test('a live default header after a missing reference wins over an earlier section', () => {
  const first: HeaderFooter = { type: 'header', hdrFtrType: 'default', content: [] };
  const last = { ...first };
  const section = (...ids: string[]): SectionProperties => ({
    headerReferences: ids.map(rId => ({ type: 'default', rId })),
  });
  const current = section('missing');
  const document: Document = { package: {
    document: { content: [], sections: [section('first'), section('absent'), current]
      .map(properties => ({ properties, content: [] })) },
    headers: new Map([['first', first], ['last', last]]),
  } };
  expect(resolveHeaderFooter(document, current).header).toBe(first);
  current.headerReferences!.push({ type: 'default', rId: 'last' });
  expect(resolveHeaderFooter(document, current).header).toBe(last);
});

const firstReference = { type: 'first', rId: 'rIdFirst' } as const;
const firstHeader: HeaderFooter = { type: 'header', hdrFtrType: 'first', content: [] };

test.skip('review_p1_inherited_first_header_skips_body_pages_and_reaches_the_next_title_page', () => {
  const first: SectionProperties = { titlePg: true, headerReferences: [firstReference] };
  const middle: SectionProperties = { headerReferences: [firstReference] };
  const last: SectionProperties = { titlePg: true, headerReferences: [firstReference] };
  const cover: Paragraph = { type: 'paragraph', content: [], sectionProperties: first };
  const body: Paragraph = { type: 'paragraph', content: [], sectionProperties: {} };
  const lastCover: Paragraph = { type: 'paragraph', content: [] };
  const document: Document = {
    package: {
      document: {
        content: [cover, body, lastCover],
        sections: [
          { properties: first, content: [cover] },
          { properties: middle, content: [body] },
          { properties: last, content: [lastCover] },
        ],
        finalSectionProperties: { titlePg: true },
      },
      headers: new Map([[firstReference.rId, firstHeader]]),
    },
  };

  expect({
    middleHeader: resolveHeaderFooter(document, middle).header,
    lastFirstHeader: resolveHeaderFooter(document, last).firstHeader,
  }).toEqual({ middleHeader: null, lastFirstHeader: firstHeader });
});

test('review_p2_the_final_section_object_and_body_metadata_determine_first_header_authorship', () => {
  const first: SectionProperties = { titlePg: true, headerReferences: [firstReference] };
  const resolvedFinal: SectionProperties = { headerReferences: [firstReference] };
  const cover: Paragraph = { type: 'paragraph', content: [], sectionProperties: first };
  const outcomes = [true, false].map((ownsFirst) => {
    const closing: Paragraph = {
      type: 'paragraph',
      content: [],
      sectionProperties: ownsFirst ? { headerReferences: [firstReference] } : {},
    };
    return [undefined, {}, { ...resolvedFinal }].map((finalSectionProperties) => {
      const document: Document = {
        package: {
          document: {
            content: [cover, closing],
            sections: [
              { properties: first, content: [cover] },
              { properties: resolvedFinal, content: [closing] },
            ],
            finalSectionProperties,
          },
          headers: new Map([[firstReference.rId, firstHeader]]),
        },
      };
      return {
        section: resolveHeaderFooter(document, resolvedFinal).header,
        copy: resolveHeaderFooter(document, { ...resolvedFinal }).header,
      };
    });
  });

  const fallback = { section: firstHeader, copy: firstHeader };
  const inherited = { section: null, copy: firstHeader };
  const expected = [fallback, inherited, fallback];
  expect(outcomes).toEqual([expected, expected]);
});

test('review_p5_splitting_the_final_section_keeps_first_header_fallback_for_the_new_section', async () => {
  const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const referenceXml = `<w:headerReference w:type="first" r:id="${firstReference.rId}"/>`;
  for (const ownsFirst of [true, false]) {
    const zip = await JSZip.loadAsync(await sectionPackage());
    zip.file('word/document.xml', `<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body>` +
      `<w:p><w:pPr><w:sectPr>${referenceXml}<w:titlePg/></w:sectPr></w:pPr><w:r><w:t>Cover</w:t></w:r></w:p>` +
      '<w:p><w:r><w:t>Section B</w:t></w:r></w:p>' +
      `<w:sectPr>${ownsFirst ? referenceXml : ''}</w:sectPr></w:body></w:document>`);
    zip.file('word/_rels/document.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="${firstReference.rId}" Type="${r}/header" Target="header.xml"/></Relationships>`);
    zip.file('word/header.xml', `<w:hdr xmlns:w="${w}"><w:p><w:r><w:t>First header</w:t></w:r></w:p></w:hdr>`);
    const types = await zip.file('[Content_Types].xml')!.async('string');
    zip.file('[Content_Types].xml', types.replace('</Types>',
      '<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>'));

    const session = await createYrsSession();
    try {
      const { document } = session.seedFromDocx(await zip.generateAsync({ type: 'uint8array' }));
      const band = document.package.headers!.get(firstReference.rId)!;
      expect(band).toBeDefined();
      expect(session.listSections()).toHaveLength(2);
      const paraId = session.paragraphs('body')[1]!.paraId;
      session.insertSectionBreak({ story: 'body', paraId, offset: 4 }, 'nextPage');

      const sections = session.listSections();
      expect(sections).toHaveLength(3);
      const split = sections[1]!;
      const final = sections[2]!;
      expect(split.authored.headerReferences ?? []).toEqual([firstReference]);
      expect(final.authored.headerReferences ?? []).toEqual(ownsFirst ? [firstReference] : []);
      for (const section of sections.slice(1)) {
        expect(section.resolved.headerReferences).toEqual([firstReference]);
      }
      const splitDocument: Document = {
        package: {
          ...document.package,
          document: {
            content: [],
            sections: sections.map(({ resolved }) => ({ properties: resolved, content: [] })),
            finalSectionProperties: final.authored,
          },
        },
      };
      expect(resolveHeaderFooter(splitDocument, split.resolved).header).toBe(band);
      expect(resolveHeaderFooter(splitDocument, final.resolved).header).toBe(ownsFirst ? band : null);
    } finally { session.destroy(); }
  }
});
