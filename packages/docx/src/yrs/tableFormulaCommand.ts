import type { YrsCellLoc, YrsLoc, YrsStoryRange, YrsStorySegment, YrsTableRange } from './index';
import type { DocxTableFormulaPatch, DocxTableFormulasPatch, DocxWorkerCommandEngine } from './residentCommandProtocol';
import { embedPlainText, type TablePayload } from './storyPlainText';
import { describeFormula, FormulaError, formulaSwitches, TableFormulas, type FormulaCellPart } from './tableFormula';
import { isUnavailableTablePayload } from './tableUnavailable';
import { xmlText } from '../utils/xmlText';

/** An instruction and result for the formula at `at`. */
export interface FormulaWrite {
  at: YrsLoc;
  instruction: string;
  result: string;
}

/** `over` is the text the inserted formula takes the place of. */
export type FormulaEdit = { insert: FormulaWrite; over: YrsStoryRange | null } | { update: FormulaWrite[] };

interface FormulaField {
  instruction: string;
  result: string;
  locked: boolean;
  /** Another field, a paragraph mark or a control stands in its code or result. */
  nested: boolean;
}

const NESTED = ['resultProjection', 'fieldResultBlocks', 'fieldCodeMarks', 'fieldCodeTarget'];

function formulaOf(part: YrsStorySegment): FormulaField | null {
  if (part.kind !== 'embed' || part.embedKind !== 'field' || part.attributes.del) return null;
  const { instruction, displayText, fldLock, fieldData } = part.payload;
  if (typeof instruction !== 'string' || !/^\s*=/.test(instruction)) return null;
  const fields = typeof fieldData === 'string' ? fieldData.match(/"type":"(?:complex|simple)Field"/g) : null;
  return {
    instruction, result: typeof displayText === 'string' ? displayText : '', locked: fldLock === true,
    nested: (fields?.length ?? 0) > 1 || NESTED.some((key) => part.payload[key] !== undefined),
  };
}

/** The formulas of a cell, without any suggested for deletion. */
function cellFormulas(engine: DocxWorkerCommandEngine, story: string): (FormulaField & { at: YrsLoc })[] {
  const formulas: (FormulaField & { at: YrsLoc })[] = [];
  let paragraph: (FormulaField & { offset: number })[] = [];
  let offset = 0;
  for (const part of engine.geometryReader.storySegments(story)) {
    if (part.kind === 'pilcrow') {
      formulas.push(...paragraph.map(({ offset: at, ...formula }) => ({ ...formula, at: { story, paraId: part.paraId, offset: at } })));
      paragraph = [];
      offset = 0;
      continue;
    }
    const formula = formulaOf(part);
    if (formula) paragraph.push({ ...formula, offset });
    offset += part.kind === 'text' ? part.text.length : 1;
  }
  return formulas;
}

/** The formula of a cell, or of several the one that `selected` touches; `ambiguous` when it touches none or more of them. */
function selectedFormula(engine: DocxWorkerCommandEngine, { story, start, end }: YrsStoryRange) {
  const formulas = cellFormulas(engine, story);
  if (formulas.length < 2) return formulas[0] ?? null;
  const order = engine.geometryReader.storySegments(story).flatMap((part) => part.kind === 'pilcrow' ? [part.paraId] : []);
  const before = (a: { paraId: string; offset: number }, b: { paraId: string; offset: number }) =>
    a.paraId === b.paraId ? a.offset <= b.offset : order.indexOf(a.paraId) < order.indexOf(b.paraId);
  const touched = formulas.filter(({ at }) => before(at, end) && before(start, { ...at, offset: at.offset + 1 }));
  return touched.length === 1 ? touched[0]! : 'ambiguous';
}

/** The formula a command would change and its number format. */
export function cellFormula(engine: DocxWorkerCommandEngine, selected: YrsStoryRange): { formula: string; format: string | null } | null {
  const formula = selectedFormula(engine, selected);
  return formula && formula !== 'ambiguous' ? describeFormula(formula.instruction) : null;
}

/** What a cell shows, without text suggested for deletion. */
function cellParts(engine: DocxWorkerCommandEngine, story: string): FormulaCellPart[] {
  return engine.geometryReader.storySegments(story).flatMap((part) => {
    if (part.kind === 'pilcrow') return ['\n'];
    if (part.attributes.del) return [];
    if (part.kind === 'text') return [part.text];
    const formula = formulaOf(part);
    return [formula ? formula.locked ? formula.result : { ...formula, unreadable: formula.nested } : embedPlainText(engine.geometryReader, part.embedKind, part.payload)];
  });
}

const reasonOf = ({ code }: FormulaError) => ({ reason: `formula-${code}` });

/** Calculates the new formula of a cell, or every formula of its table, or says why it cannot. */
export function prepareFormulas(
  engine: DocxWorkerCommandEngine,
  { focused, range }: { focused: YrsCellLoc; range: YrsTableRange },
  patch: DocxTableFormulaPatch | DocxTableFormulasPatch,
  selected: YrsStoryRange,
): FormulaEdit | { reason: string } {
  const { language = 'en', errors } = patch;
  const table = engine.tablePayload(focused.story, focused.tableIndex) as TablePayload | null;
  if (!table || isUnavailableTablePayload(table) || !table.rows?.length) return { reason: 'invalid-cell-target' };
  if ('formula' in patch && (range.head.row !== range.anchor.row || range.head.column !== range.anchor.column)) return { reason: 'single-cell-required' };
  const current = 'formula' in patch ? selectedFormula(engine, selected) : null;
  if (current === 'ambiguous') return { reason: 'formula-choice-required' };
  let kept = '';
  try {
    // A switch that cannot be calculated would be lost with the old code.
    if (current && !current.locked) ({ kept } = formulaSwitches(current.instruction));
  } catch (error) {
    if (!(error instanceof FormulaError)) throw error;
    return reasonOf(error);
  }
  const instruction = 'formula' in patch ? ` ${patch.formula.trim()}${patch.format ? ` \\# "${patch.format}"` : ''} ${kept}` : null;
  // Cells that read the edited one meet its new formula, so that a circle through it is found.
  const formulas = new TableFormulas(table, (story) => instruction !== null && story === selected.story
    ? [{ instruction, result: '' }] : cellParts(engine, story), language);
  if (instruction !== null) {
    const { story } = selected;
    if (current?.locked) return { reason: 'formula-locked' };
    if (current?.nested) return { reason: 'formula-unsupported' };
    let result: string;
    try {
      result = formulas.calculate(story, instruction);
    } catch (error) {
      if (!(error instanceof FormulaError)) throw error;
      const text = error.dependsOnValues ? error.text(errors) : null;
      if (text === null) return reasonOf(error);
      result = text;
    }
    // An error can show text of a cell.
    result = xmlText(result);
    if (current) return { update: [{ at: current.at, instruction, result }] };
    const { start, end } = selected;
    return { insert: { at: { story, ...end }, instruction, result },
      over: start.paraId === end.paraId && start.offset === end.offset ? null : selected };
  }
  const update: FormulaWrite[] = [];
  let found = false;
  for (const { story } of table.rows.filter((row) => !row.trPr?.trDel).flatMap((row) => row.cells)) {
    for (const { at, instruction, result: shown, locked, nested } of cellFormulas(engine, story)) {
      if (locked) continue;
      if (nested) return { reason: 'formula-unsupported' };
      found = true;
      let result: string;
      try {
        result = formulas.calculate(story, instruction);
      } catch (error) {
        if (!(error instanceof FormulaError)) throw error;
        const text = error.text(errors);
        if (text === null) return reasonOf(error);
        result = text;
      }
      result = xmlText(result);
      if (result !== shown) update.push({ at, instruction, result });
    }
  }
  return found ? { update } : { reason: 'no-formulas' };
}
