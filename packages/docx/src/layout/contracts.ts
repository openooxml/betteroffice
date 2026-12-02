import type { Document, HeaderFooter, SectionProperties } from '../types/document';
import { sectionPropertiesEqual } from '../yrs/sections';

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
  const headerRef = section?.headerReferences?.find((ref) => ref.type === 'default');
  const firstHeaderRef = section?.headerReferences?.find((ref) => ref.type === 'first');
  const footerRef = section?.footerReferences?.find((ref) => ref.type === 'default');
  const firstFooterRef = section?.footerReferences?.find((ref) => ref.type === 'first');
  let header = headerRef ? (headers?.get(headerRef.rId) ?? null) : null;
  let footer = footerRef ? (footers?.get(footerRef.rId) ?? null) : null;
  const firstHeader = firstHeaderRef ? (headers?.get(firstHeaderRef.rId) ?? null) : null;
  const firstFooter = firstFooterRef ? (footers?.get(firstFooterRef.rId) ?? null) : null;
  if (section && !section.titlePg) {
    const body = document?.package.document;
    const final = body?.sections?.at(-1);
    const closing = body?.content.at(-1);
    const authoredFinal =
      (closing?.type === 'paragraph' ? closing.sectionProperties : undefined) ??
      body?.finalSectionProperties;
    const isFinal = final
      ? section.sectionId === undefined
        ? sectionPropertiesEqual(section, final.properties)
        : section.sectionId === (final.properties.sectionId ?? final.id)
      : authoredFinal !== undefined;
    const authored = isFinal ? authoredFinal : section;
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
