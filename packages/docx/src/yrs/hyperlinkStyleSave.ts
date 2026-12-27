import type { Document } from '../types/document';

/** The `Hyperlink` character style Word adds to a document that has none when it links text. */
const WORD_HYPERLINK_STYLE = '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>' +
  '<w:basedOn w:val="DefaultParagraphFont"/><w:uiPriority w:val="99"/><w:unhideWhenUsed/>' +
  '<w:rPr><w:color w:val="0563C1" w:themeColor="hyperlink"/><w:u w:val="single"/></w:rPr></w:style>';

function refersTo(node: unknown, styleId: string, seen = new Set<object>()): boolean {
  if (node === null || typeof node !== 'object' || ArrayBuffer.isView(node) || node instanceof ArrayBuffer || seen.has(node)) return false;
  seen.add(node);
  if (node instanceof Map) return [...node.values()].some(entry => refersTo(entry, styleId, seen));
  if (Array.isArray(node)) return node.some(entry => refersTo(entry, styleId, seen));
  if ('styleId' in node && node.styleId === styleId) return true;
  return Object.values(node).some(entry => refersTo(entry, styleId, seen));
}

/**
 * Whether `output` refers to the `Hyperlink` style while the styles of `document` define no style
 * of that id: links the editor added to a document without one.
 * @internal
 */
export function needsWordHyperlinkStyle(document: Document, output: Document): boolean {
  const styles = document.package.styles;
  if (!styles || styles.styles.some(style => style.styleId === 'Hyperlink')) return false;
  return refersTo(output.package.document, 'Hyperlink');
}

/**
 * `styles` with Word's `Hyperlink` character style added, unchanged when it already defines a
 * style of that id or its root carries no namespace prefix.
 * @internal
 */
export function withWordHyperlinkStyle(styles: string): string {
  const prefix = styles.match(/<([\w.-]+):styles\b/)?.[1];
  if (!prefix || new RegExp(`\\b${prefix}:styleId="Hyperlink"`).test(styles)) return styles;
  const close = styles.lastIndexOf(`</${prefix}:styles>`);
  if (close < 0) return styles;
  return styles.slice(0, close) + WORD_HYPERLINK_STYLE.replace(/\bw:/g, `${prefix}:`) + styles.slice(close);
}
