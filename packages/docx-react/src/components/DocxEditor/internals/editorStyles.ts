import type { Document } from '@betteroffice/docx/types/document';

export function editorStyles(document: Document | null | undefined) {
  const styles = document?.package.styles;
  const run = styles?.docDefaults?.rPr;
  return styles?.styles?.length === 0 && run && Object.keys(run).length === 0 ? undefined : styles;
}
