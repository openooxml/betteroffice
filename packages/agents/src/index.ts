export { DocxAgentDocument, openDocx, attachDocx } from './document';
export * from './types';
export { XlsxAgentWorkbook, openXlsx, attachXlsx, type CellEdit, type CellChange, type XlsxOptions } from './xlsx';
export { PptxAgentPresentation, openPptx, attachPptx, type SlideTextChange } from './pptx';
export type { AgentProposal, PrototypeOptions } from './prototype';
export type { XlsxProtectionOptions, XlsxScalar, XlsxWriteEdit, XlsxGridEdit, XlsxSheetEdit, XlsxDefinedNameEdit, XlsxFormatEdit } from './xlsx-operations';
export type { PptxAgentEdit, PptxAgentBatch, PptxProposalSlideEdit, PptxProposalShapeEdit, PptxProposalEdit } from './pptx-schema';
export type { DocxAgentEdit, DocxAgentBatch, DocxAgentEditInput, DocxAgentBatchInput, DocxAgentInsertParagraph, DocxAgentPlainParagraph, DocxAgentRunsParagraph, DocxAgentParagraphRun, DocxEditOutcome } from './docx-schema';
export { renderPptxSlide } from './pptx-render';

export type { XlsxChartEdit, XlsxChartTextField, XlsxChartTextRead } from './xlsx-charts';
