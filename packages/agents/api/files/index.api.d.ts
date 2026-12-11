// @betteroffice/agents declaration index.d.ts
// Regenerate: bun scripts/api-surface.ts --write agents
export { DocxAgentDocument, openDocx, attachDocx, type DocxOutlinePage } from './document';
export { detectFormat, engineInfo, openDocument, type OfficeDocument } from './open-document';
export * from './types';
export { XlsxAgentWorkbook, openXlsx, attachXlsx, type CellEdit, type CellChange, type CellsPage, type XlsxOptions, type XlsxOutline } from './xlsx';
export { PptxAgentPresentation, openPptx, attachPptx, type PptxOutline, type SlideTextChange } from './pptx';
export type { DocxExportOptions } from '@betteroffice/docx/yrs';
export type { XlsxMarkdownOptions } from '@betteroffice/xlsx';
export type { PptxExportOptions } from '@betteroffice/pptx';
export type { AgentProposal, PrototypeOptions } from './prototype';
export type { XlsxProtectionOptions, XlsxScalar, XlsxWriteEdit, XlsxGridEdit, XlsxSheetEdit, XlsxDefinedNameEdit, XlsxFormatEdit } from './xlsx-operations';
export type { PptxAgentEdit, PptxAgentBatch, PptxProposalSlideEdit, PptxProposalShapeEdit, PptxProposalEdit } from './pptx-schema';
export type { DocxAgentEdit, DocxAgentBatch, DocxAgentEditInput, DocxAgentBatchInput, DocxEditOutcome } from './docx-schema';
export { renderPptxSlide } from './pptx-render';
export type { XlsxChartEdit, XlsxChartTextField, XlsxChartTextRead } from './xlsx-charts';
