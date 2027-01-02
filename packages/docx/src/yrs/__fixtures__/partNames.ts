import { rezipPartsToArrayBuffer, toBytes } from '../../docx/rezip/parts';
import { unzipContainer } from '../../wasm/opc';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
export const NAMES = `xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${REL}"`;
const TYPE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const run = (text: string, mark = '') => `<w:r><w:t>${text}</w:t>${mark}</w:r>`;
const line = (content: string, style = '') => `<w:p>${style && `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}${content}</w:p>`;
export const SEPARATORS = ['separator', 'continuationSeparator'].map((type, id) => `<w:footnote w:type="${type}" w:id="${id - 1}"><w:p><w:r><w:${type}/></w:r></w:p></w:footnote>`).join('');

export const PARTS: Record<string, [name: string, type: string, xml: string]> = {
  styles: ['styles.xml', `${TYPE}.styles+xml`, `<w:styles ${NAMES}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:rPr><w:b/><w:color w:themeColor="accent1" w:val="000000"/><w:sz w:val="40"/></w:rPr></w:style></w:styles>'],
  numbering: ['numbering.xml', `${TYPE}.numbering+xml`, `<w:numbering ${NAMES}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="4"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1)"/>` +
    '<w:pPr><w:ind w:left="900" w:hanging="500"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'],
  theme: ['theme/theme1.xml', 'application/vnd.openxmlformats-officedocument.theme+xml', '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="M"><a:accent1><a:srgbClr val="12AB34"/></a:accent1></a:clrScheme></a:themeElements></a:theme>'],
  settings: ['settings.xml', `${TYPE}.settings+xml`, `<w:settings ${NAMES}><w:defaultTabStop w:val="2800"/><w:evenAndOddHeaders/></w:settings>`],
  footnotes: ['footnotes.xml', `${TYPE}.footnotes+xml`, `<w:footnotes ${NAMES}>${SEPARATORS}<w:footnote w:id="1">${line(run('The note'))}</w:footnote></w:footnotes>`],
  comments: ['comments.xml', `${TYPE}.comments+xml`, `<w:comments ${NAMES}><w:comment w:id="0" w:author="Ann" w:date="2026-01-01T00:00:00Z">${line(run('The remark'))}</w:comment></w:comments>`],
};
const BODY = line(run('Heading'), 'Heading1') + line(`<w:commentRangeStart w:id="0"/>${run('Text')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:footnoteReference w:id="1"/></w:r>`) +
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>${run('Point')}</w:p>` + line(`<w:r><w:tab/></w:r>${run('Behind')}`);

/** One document, its parts under the names Word gives them or under others. */
export function partNamesDocx(other: boolean, more: Record<string, string> = {}): Uint8Array {
  const named = (name: string) => other ? name.replace(/1?\.xml$/, '7.xml') : name;
  const main = other ? 'document2.xml' : 'document.xml';
  return new Uint8Array(rezipPartsToArrayBuffer(new Map<string, Uint8Array>([
    ['[Content_Types].xml', `<Types xmlns="${PACKAGE}/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Override PartName="/word/${main}" ContentType="${TYPE}.document.main+xml"/>${Object.values(PARTS).map(([name, type]) => `<Override PartName="/word/${named(name)}" ContentType="${type}"/>`).join('')}</Types>`],
    ['_rels/.rels', `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="r1" Type="${REL}/officeDocument" Target="word/${main}"/></Relationships>`],
    [`word/_rels/${main}.rels`, `<Relationships xmlns="${PACKAGE}/relationships">${Object.entries(PARTS).map(([kind, [name]]) => `<Relationship Id="r${kind}" Type="${REL}/${kind}" Target="${named(name)}"/>`).join('')}</Relationships>`],
    [`word/${main}`, `<w:document ${NAMES}><w:body>${BODY}</w:body></w:document>`],
    ...Object.values(PARTS).map(([name, , xml]): [string, string] => [`word/${named(name)}`, xml]), ...Object.entries(more),
  ].map(([name, xml]) => [name!, toBytes(xml!)]))));
}

type Held = [links: number, parts: number, xml: string];

/** What a saved file holds of each kind: how many links and parts there are, and the part the first link leads to. */
export function heldByParts(bytes: Uint8Array): { document: string; kinds: Record<string, Held> } {
  const parts = unzipContainer(bytes), text = (name: string) => new TextDecoder().decode(parts[name]);
  const main = parts['word/document.xml'] ? 'document.xml' : 'document2.xml', links = text(`word/_rels/${main}.rels`);
  const kinds = Object.keys(PARTS).map((kind): [string, Held] => {
    const targets = [...links.matchAll(new RegExp(`/${kind}" Target="([^"]*)"`, 'g'))].map(([, target]) => target!.replace('/word/', ''));
    const alike = Object.keys(parts).filter((name) => new RegExp(`^word/(theme/)?${kind}\\d*\\.xml$`).test(name));
    return [kind, [targets.length, alike.length, text(`word/${targets[0]}`)]];
  });
  return { document: text(`word/${main}`), kinds: Object.fromEntries(kinds) };
}
