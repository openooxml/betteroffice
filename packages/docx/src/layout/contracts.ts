import type { Document, HeaderFooter, SectionProperties } from '../types/document';

export const DEFAULT_PAGE_HEIGHT_PX = 1056;

export function resolveHeaderFooter(
  document: Document | null,
  section: SectionProperties | null | undefined
): {
  header: HeaderFooter | null;
  footer: HeaderFooter | null;
  firstHeader: HeaderFooter | null;
  firstFooter: HeaderFooter | null;
} {
  const headers = document?.package.headers;
  const footers = document?.package.footers;
  const body = document?.package.document;
  const sections = body?.sections ?? [];
  function resolve(key: 'headerReferences' | 'footerReferences', type: 'default' | 'first') {
    const parts = key === 'headerReferences' ? headers : footers;
    if (!parts || !section) return;
    const find = (props: SectionProperties) =>
      props[key]?.find((ref) => ref.type === type && parts.has(ref.rId));
    const own = find(section);
    if (own || !section[key]?.some((ref) => ref.type === type)) return own;
    const index = section === body?.finalSectionProperties
      ? sections.length - 1
      : sections.findIndex((entry) => entry.properties === section);
    for (let i = index - 1; i >= 0; i--) {
      const inherited = find(sections[i]!.properties);
      if (inherited) return inherited;
    }
  }
  const headerRef = resolve('headerReferences', 'default');
  const firstHeaderRef = resolve('headerReferences', 'first');
  const footerRef = resolve('footerReferences', 'default');
  const firstFooterRef = resolve('footerReferences', 'first');
  let header = headerRef ? (headers?.get(headerRef.rId) ?? null) : null;
  let footer = footerRef ? (footers?.get(footerRef.rId) ?? null) : null;
  const firstHeader = firstHeaderRef ? (headers?.get(firstHeaderRef.rId) ?? null) : null;
  const firstFooter = firstFooterRef ? (footers?.get(firstFooterRef.rId) ?? null) : null;
  if (!section?.titlePg) {
    const authored =
      sections.length > 1 && section === sections.at(-1)?.properties
        ? (body?.finalSectionProperties ?? section)
        : section;
    if (
      authored?.headerReferences?.some((ref) => ref.type === 'first' && ref.rId === firstHeaderRef?.rId)
    ) {
      header ??= firstHeader;
    }
    if (
      authored?.footerReferences?.some((ref) => ref.type === 'first' && ref.rId === firstFooterRef?.rId)
    ) {
      footer ??= firstFooter;
    }
  }
  return { header, footer, firstHeader, firstFooter };
}
