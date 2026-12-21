import { z } from 'zod';
import { dateSchema } from './tool-input';
import type { YrsKeptReason } from '@betteroffice/docx/yrs';
import { editLimit } from './edit-limits';

const ref = z.string().min(1).max(128);
const text = z.string().max(16000);
const style = z.string().min(1).max(256).describe('Paragraph style ID or name defined in the document, such as Heading2.');
const twips = z.number().int().nonnegative();
const sectionProperties = {
  orientation: z.enum(['portrait', 'landscape']).optional(),
  pageWidth: z.number().int().positive().optional(),
  pageHeight: z.number().int().positive().optional(),
  margins: z.object({ top: twips.optional(), bottom: twips.optional(), left: twips.optional(), right: twips.optional(), header: twips.optional(), footer: twips.optional(), gutter: twips.optional() }).strict().optional(),
};
const languageTag = z.string().max(35).regex(/^[A-Za-z]{2,8}(-[A-Za-z0-9]{1,8})*$/).nullable().optional().describe('BCP-47 language tag; null clears, omitted keeps.');
const mark = z.boolean().optional().describe('true sets, false clears, omitted keeps.');
const THEME_COLORS = ['dark1', 'light1', 'dark2', 'light2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hyperlink', 'followedHyperlink', 'background1', 'text1', 'background2', 'text2'] as const;
const HIGHLIGHT_COLORS = ['black', 'blue', 'cyan', 'green', 'magenta', 'red', 'yellow', 'white', 'darkBlue', 'darkCyan', 'darkGreen', 'darkMagenta', 'darkRed', 'darkYellow', 'darkGray', 'lightGray'] as const;
const insertParagraphRun = z.object({ text, bold: mark, italic: mark, underline: mark }).strict();
const insertPlainShape = { text: text.describe('Plain paragraph text. Supply text or runs, not both.'), style: style.optional() };
const insertRunsShape = {
  runs: z.array(insertParagraphRun).min(1).max(256).describe('Formatted text runs instead of text, in order; marks apply on top of the paragraph formatting. Empty text only as the only run.'),
  style: style.optional(),
};
const insertPlainParagraph = z.object(insertPlainShape).strict();
const insertRunsParagraph = z.object(insertRunsShape).strict();
const insertParagraph = z.union([insertPlainParagraph, insertRunsParagraph]);
const insertInputParagraph = z.union([
  z.object({ ...insertPlainShape, runs: z.never().optional() }).strict(),
  z.object({ ...insertRunsShape, text: z.never().optional() }).strict(),
]);
const insertParagraphsEdit = <T extends z.ZodType>(paragraph: T) => z.object({
  op: z.literal('insert_paragraphs'),
  after: ref.optional().describe('Insert after this paragraph.'),
  before: ref.optional().describe('Insert before this paragraph instead, copying its paragraph style and formatting like pressing Enter at its start in Word.'),
  paragraphs: z.array(paragraph).min(1).max(100),
  runFormat: z.enum(['style', 'anchor']).optional().describe("Text formatting: style (default), or anchor copies the after/before paragraph's first plain run; incompatible with list."),
  list: z.enum(['continue']).optional().describe('continue: after a list item, the new paragraphs join its list at its level with its style and paragraph formatting.'),
}).strict();

const otherDocxEdits = [
  z.object({ op: z.literal('set_runs'), paragraph: ref, revision: z.number().int().nonnegative(), runs: z.array(z.object({ run: ref, text }).strict()).min(1) }).strict(),
  z.object({ op: z.literal('insert_section_break'), before: ref.optional(), after: ref.optional(), kind: z.enum(['nextPage', 'continuous', 'evenPage', 'oddPage']) }).strict(),
  z.object({ op: z.literal('set_section'), section: z.number().int().positive(), ...sectionProperties }).strict(),
  z.object({ op: z.literal('set_paragraph_style'), paragraph: ref, style }).strict(),
  z.object({ op: z.literal('set_language'), paragraph: ref.optional(), match: ref.optional().describe('Match ID from office_grep.'), style: style.optional().describe('Paragraph or character style ID or name defined in the document.'), defaults: z.literal(true).optional(), lang: languageTag, eastAsia: languageTag, bidi: languageTag }).strict(),
  z.object({
    op: z.literal('format_text'), match: ref.describe('Match ID from office_grep.'), bold: mark, italic: mark, underline: mark,
    strike: z.union([z.boolean(), z.enum(['sngStrike', 'dblStrike', 'noStrike'])]).optional().describe('true or sngStrike single, dblStrike double, false or noStrike off; omitted keeps.'),
    verticalAlign: z.enum(['superscript', 'subscript']).optional(),
    color: z.union([z.string().regex(/^[0-9A-Fa-f]{6}$/u), z.object({ themeColor: z.enum(THEME_COLORS) }).strict()]).optional().describe('RRGGBB or a theme colour.'),
    highlight: z.enum(HIGHLIGHT_COLORS).optional(),
    fontSizePt: z.number().min(1).max(1638).multipleOf(0.5).optional(),
    fontFamily: z.string().min(1).max(255).optional(),
  }).strict(),
  z.object({
    op: z.literal('add_comment'), match: ref.describe('Match ID from office_grep.'), author: z.string().min(1).max(200),
    text: text.min(1).describe('Plain text; each line becomes a comment paragraph.'), date: dateSchema.optional().describe('ISO timestamp or YYYY-MM-DD (midnight UTC); defaults to now.'),
  }).strict(),
  z.object({
    op: z.literal('reply_comment'), comment: ref.describe("Comment ID from office_outline story 'comments'."), author: z.string().min(1).max(200),
    text: text.min(1), date: dateSchema.optional(),
  }).strict(),
  z.object({ op: z.literal('resolve_comment'), comment: ref.describe("Comment ID from office_outline story 'comments'."), done: z.boolean().optional().describe('Defaults to true; false reopens the thread.') }).strict(),
  z.object({
    op: z.literal('replace_comment_text'), comment: ref.describe("Comment ID from office_outline story 'comments'."),
    find: z.string().min(1).max(16000).describe('Literal text in that comment, case-sensitive; every occurrence is replaced.'), replace: text,
  }).strict(),
  z.object({ op: z.literal('delete_comment'), comment: ref.describe("Comment ID from office_outline story 'comments'.") }).strict(),
  z.object({ op: z.literal('delete_paragraph'), paragraph: ref }).strict(),
  z.object({ op: z.literal('insert_table'), after: ref.describe('Insert after this body paragraph.'), rows: z.array(z.array(text).min(1).max(64)).min(1).max(100).describe('Cell texts per row; the widest row sets the column count and shorter rows get empty cells.'), style: z.string().min(1).max(256).optional().describe('Table style ID or name defined in the document; without it, cells get single borders.') }).strict(),
  z.object({ op: z.literal('insert_table_row'), row: ref.describe('Ref of any paragraph in the anchor row.'), position: z.enum(['before', 'after']), cells: z.array(text).min(1).max(64).describe('One text per table column.') }).strict(),
  z.object({ op: z.literal('delete_table_row'), row: ref.describe('Ref of any paragraph in the row.') }).strict(),
  z.object({ op: z.literal('merge_cells'), from: ref.describe('Ref of any paragraph in one corner cell.'), to: ref.describe('Ref of any paragraph in the opposite corner cell of the same table.') }).strict(),
] as const;

const docxPlainEditSchema = z.discriminatedUnion('op', [...otherDocxEdits, insertParagraphsEdit(insertPlainParagraph)]);
const docxInputEditSchema = z.discriminatedUnion('op', [...otherDocxEdits, insertParagraphsEdit(insertInputParagraph)]);
export const docxEditSchema = z.discriminatedUnion('op', [...otherDocxEdits, insertParagraphsEdit(insertParagraph)]).superRefine((edit, context) => {
  if (edit.op === 'insert_section_break' && Number(edit.before !== undefined) + Number(edit.after !== undefined) !== 1) context.addIssue({ code: 'custom', message: 'Supply exactly one before or after paragraph ref.' });
  if (edit.op === 'insert_paragraphs' && Number(edit.before !== undefined) + Number(edit.after !== undefined) !== 1) context.addIssue({ code: 'custom', message: 'Supply exactly one before or after paragraph ref.' });
  if (edit.op === 'insert_paragraphs') edit.paragraphs.forEach((paragraph, index) => {
    if ('runs' in paragraph) {
      if (paragraph.runs.length > 1 && paragraph.runs.some(run => run.text === '')) context.addIssue({ code: 'custom', path: ['paragraphs', index, 'runs'], message: 'Run text can be empty only when it is the only run.' });
      if (paragraph.runs.reduce((length, run) => length + run.text.length, 0) > 16000) context.addIssue({ code: 'custom', path: ['paragraphs', index, 'runs'], message: 'Paragraph text is at most 16000 characters.' });
    }
  });
  if (edit.op === 'set_language') {
    if ([edit.paragraph, edit.match, edit.style, edit.defaults].filter(value => value !== undefined).length !== 1) context.addIssue({ code: 'custom', message: 'Supply exactly one paragraph, match, style or defaults target.' });
    if ([edit.lang, edit.eastAsia, edit.bidi].every(value => value === undefined)) context.addIssue({ code: 'custom', message: 'Supply at least one language slot.' });
  }
  if (edit.op === 'set_section' && edit.orientation === undefined && edit.pageWidth === undefined && edit.pageHeight === undefined && !Object.keys(edit.margins ?? {}).length) context.addIssue({ code: 'custom', message: 'Supply at least one section property.' });
});
export const docxVersionSchema = z.number().int().nonnegative().describe('version from office_outline, office_grep or docx_read_runs; refresh after each edit.');
const batchOf = <T extends z.ZodType>(edit: T, maxEdits = 32) => z.object({ version: docxVersionSchema, edits: z.array(edit).min(1).max(editLimit(maxEdits)) }).strict();
const docxPlainBatchSchema = batchOf(docxPlainEditSchema);
const docxInputBatchSchema = batchOf(docxInputEditSchema);
export const createDocxBatchSchema = (maxEdits = 32) => batchOf(docxEditSchema, maxEdits);
export const docxBatchSchema = createDocxBatchSchema();
export type DocxAgentEdit = z.infer<typeof docxPlainEditSchema>;
export type DocxAgentBatch = z.infer<typeof docxPlainBatchSchema>;
export type DocxAgentEditInput = z.infer<typeof docxInputEditSchema>;
export type DocxAgentBatchInput = z.infer<typeof docxInputBatchSchema>;

/** What one edit did: its target ref, the resolved style, the formatted or commented range, the new comment ID, new paragraph refs, or whether the table went with its last row. */
export interface DocxEditOutcome {
  index: number;
  op: DocxAgentEdit['op'];
  ref?: string;
  style?: string;
  start?: number;
  end?: number;
  comment?: string;
  parentId?: string | null;
  done?: boolean;
  deleted?: string[];
  replacements?: number;
  refs?: Array<string | null>;
  deletedTable?: boolean;
  rowSpan?: number;
  colSpan?: number;
  /** format_text: paragraphs inside a table or content control left unformatted because saving them rewritten would drop content, by reason. */
  keptUnchanged?: Partial<Record<YrsKeptReason, number>>;
}
