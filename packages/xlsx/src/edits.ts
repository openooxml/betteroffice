/**
 * Versioned reads and version-checked edit batches over one workbook. Every shape here is plain
 * JSON; the semantics live in Rust.
 *
 * Rows and columns are zero-based and ranges inclusive. Sheet ids come from the current catalog:
 * `sheet:{index}` standalone, the replica's sheet keys in collaboration. Versions and sheet ids
 * are session-scoped; neither survives save and reopen. Standalone ids are positional, so each is
 * valid only for the version it was read at.
 */

import type {
  EditSuccess,
  OperationFailure,
  OperationRefusal,
  ValidationSuccess,
} from '@betteroffice/shared/host-contracts/edits';
import type { XlsxSheetVisibility } from './exports';
import type { ConditionalFormatRuleInput, DataValidationRule, DifferentialFormatInput, NumberFormatMutation, RangeStylePatch } from './wasm/loader';

export type {
  EditSuccess,
  OperationFailure,
  OperationRefusal,
  ValidationSuccess,
} from '@betteroffice/shared/host-contracts/edits';

/** Provenance only: it neither grants permission nor selects history. */
export type XlsxEditSource = 'host' | 'agent';

/**
 * `separate`: exactly one undo step. `none`: no undo step, existing entries kept; standalone
 * undo replays inverse operations, so undoing an older step that wrote the same cell still
 * overwrites it.
 *
 * @experimental `none` only: its interaction with standalone undo may change in a minor release.
 */
export type XlsxEditHistory = 'separate' | 'none';

export interface XlsxCellPosition {
  row: number;
  col: number;
}

/**
 * An A1 cell or `A1:B2` range (`$` allowed), or zero-based corners. Sheet-qualified, union,
 * whole-row/column and named references are refused.
 */
export type XlsxRangeAddress =
  | { kind: 'a1'; a1: string }
  | { kind: 'rowCol'; start: XlsxCellPosition; end: XlsxCellPosition };

export interface XlsxRangeTarget {
  sheetId: string;
  range: XlsxRangeAddress;
}

/** One cell in canonical form. */
export interface XlsxCellAddress {
  sheetId: string;
  row: number;
  col: number;
  a1: string;
}

export type XlsxErrorValue =
  | '#DIV/0!'
  | '#N/A'
  | '#NAME?'
  | '#NULL!'
  | '#NUM!'
  | '#REF!'
  | '#VALUE!'
  | '#SPILL!'
  | '#CALC!';

export type XlsxCellValue =
  | { kind: 'empty' }
  | { kind: 'number'; value: number }
  | { kind: 'text'; value: string }
  | { kind: 'bool'; value: boolean }
  | { kind: 'error'; value: XlsxErrorValue };

/** Conditions on a cell's pre-batch state; an absent field imposes none. */
export interface XlsxCellGuard {
  /** The stored value, a formula's current result included. */
  value?: XlsxCellValue;
  /** Formula source without the leading `=`; `null` asserts there is no formula. */
  formula?: string | null;
  /** The formatted text or the structured export's display text. */
  displayText?: string;
}

/** Matrices are row-major and exactly the target's shape. */
export type XlsxEditOperation =
  | {
      /** What a user would type, parsed against each cell's current number format. */
      op: 'setCellInputs';
      target: XlsxRangeTarget;
      inputs: string[][];
      /** Source of the top-left entry. All formulas shift by the same source-to-target offset. */
      copyFrom?: XlsxCellAddress;
    }
  | {
      op: 'setCellValues';
      target: XlsxRangeTarget;
      values: XlsxCellValue[][];
    }
  | {
      /** Formula source without the leading `=`, stored as a formula whatever the format. */
      op: 'setFormulas';
      target: XlsxRangeTarget;
      formulas: string[][];
      /** Source of the top-left entry. All formulas shift by the same source-to-target offset. */
      copyFrom?: XlsxCellAddress;
    }
  | {
      /** Relative mutations resolve against each cell's current format. */
      op: 'setNumberFormat';
      target: XlsxRangeTarget;
      format: NumberFormatMutation;
    }
  | { op: 'patchStyle'; target: XlsxRangeTarget; patch: RangeStylePatch }
  | { op: 'applyFormat'; target: XlsxRangeTarget; source: XlsxRangeTarget }
  | { op: 'fillRange'; source: XlsxRangeTarget; target: XlsxRangeTarget }
  | { op: 'moveRange'; source: XlsxRangeTarget; target: XlsxRangeTarget }
  | {
      /**
       * Copies stored values, shifted formulas, formats and contained merges, once for each time the source
       * fits into the target. Refuses `history: 'none'`.
       */
      op: 'copyRange';
      source: XlsxRangeTarget;
      target: XlsxRangeTarget;
    }
  | { op: 'setColumnWidth'; target: XlsxRangeTarget; width: number | null }
  | { op: 'setRowHeight'; target: XlsxRangeTarget; height: number | null }
  | { op: 'setColumnsHidden'; target: XlsxRangeTarget; hidden: boolean }
  | { op: 'setRowsHidden'; target: XlsxRangeTarget; hidden: boolean }
  | {
      /** Uses the target's sheet; the range does not position the pane. */
      op: 'setFreezePanes';
      target: XlsxRangeTarget;
      rows: number;
      columns: number;
    }
  | { op: 'mergeCells'; target: XlsxRangeTarget; across?: boolean }
  | { op: 'unmergeCells'; target: XlsxRangeTarget }
  | { op: 'setAutoFilter'; target: XlsxRangeTarget; enabled: boolean }
  | {
      /**
       * Makes a table of `target`, header and totals rows included. Header cells name the
       * columns and become unique text. `style` is a built-in style, `null` for none;
       * default `TableStyleMedium2`.
       */
      op: 'addTable';
      target: XlsxRangeTarget;
      name: string;
      /** Default true. */
      headerRow?: boolean;
      /** Default false. */
      totalsRow?: boolean;
      style?: string | null;
    }
  | {
      op: 'addConditionalFormat';
      target: XlsxRangeTarget;
      rule: ConditionalFormatRuleInput & { format: DifferentialFormatInput };
    }
  | { op: 'removeConditionalFormat'; sheetId: string; ruleId: string }
  /** Puts `rule` on `target`; a rule already on some of its cells keeps the others. */
  | { op: 'addDataValidation'; target: XlsxRangeTarget; rule: DataValidationRule }
  /** Leaves the cells of `target` without a rule. */
  | { op: 'removeDataValidation'; target: XlsxRangeTarget }
  | { op: 'setDefinedName'; name: string; refersTo: string; scope?: string | null; hidden?: boolean }
  | { op: 'deleteDefinedName'; name: string; scope?: string | null }
  | {
      /**
       * Literal replacement in each cell's entered text inside `target`, case-insensitive
       * unless `matchCase`; the result is entered as if typed, as `setCellInputs` does.
       *
       * `values` reports formula cells as skipped; `formulas` rewrites them too. Dates,
       * booleans, errors, merged-follower, array-filled and locked cells are skipped; a rich
       * text cell or an entry that would not parse is refused alone while the rest applies.
       * Limit exhaustion refuses the whole batch. It takes no `expect` guards.
       */
      op: 'replaceText';
      target: XlsxRangeTarget;
      query: string;
      replacement: string;
      /** Match only a cell whose whole searched text equals `query`. */
      entireCell?: boolean;
      /** Defaults to `values`. */
      lookIn?: 'values' | 'formulas';
      /** Match letter case exactly. */
      matchCase?: boolean;
      /** Defaults to `sheet`. `workbook` skips a hidden, very hidden or non-worksheet target. */
      within?: 'sheet' | 'workbook';
    }
  | { op: 'insertRows'; target: XlsxRangeTarget; position: 'above' | 'below' }
  | { op: 'insertColumns'; target: XlsxRangeTarget; position: 'left' | 'right' }
  | { op: 'deleteRows'; target: XlsxRangeTarget }
  | { op: 'deleteColumns'; target: XlsxRangeTarget }
  | { op: 'addSheet'; name?: string; index?: number }
  | { op: 'removeSheet'; sheetId: string }
  | { op: 'moveSheet'; sheetId: string; index: number }
  | { op: 'renameSheet'; sheetId: string; name: string };

export type XlsxEditStep = XlsxEditOperation & {
  expect?: {
    cells?: XlsxCellGuard[][];
    /** For `copyRange` alone: the inputs its source must still show, exactly the source's shape. */
    sourceInputs?: string[][];
  };
};

/** Requests above 16 MiB and results above 64 MiB are refused with `limit-exceeded`. */
export interface XlsxEditRequest {
  /** The version the targets were read at; a changed workbook refuses with `stale-version`. */
  expectVersion: string;
  /** Defaults to `host`. */
  source?: XlsxEditSource;
  /** Defaults to `separate`. */
  history?: XlsxEditHistory;
  /** Overrides the handle clock for this request; without either clock, NOW() has no clock. */
  calculation?: {
    /** Current local date and time as a 1900 date-system serial (days since 1899-12-30), also in 1904 workbooks. */
    nowSerial?: number;
  };
  steps: readonly XlsxEditStep[];
}

/**
 * `locked-target` covers any write to merged-cell followers, array-formula cells and locked
 * cells of protected sheets, formats on protected sheets that do not allow formatting cells, and
 * sheets added, removed, moved or renamed in a workbook whose structure is protected.
 * `read-only` comes only from an editor that does not accept edits.
 */
export type XlsxEditFailureCode =
  | 'stale-version'
  | 'missing-target'
  | 'content-mismatch'
  | 'overlapping-steps'
  | 'locked-target'
  | 'read-only'
  | 'unsupported'
  | 'invalid-step'
  | 'limit-exceeded';

export type XlsxEditFailure = OperationFailure<XlsxEditFailureCode, XlsxRangeTarget>;

export type XlsxEditRefusal = OperationRefusal<XlsxEditFailure>;

/** Counts for one `replaceText` step; omitted for other operations. */
export interface XlsxReplaceStats {
  /** Cells whose searched text matched, including cells that could not be rewritten. */
  matched: number;
  /** Cells whose stored input changed. */
  replaced: number;
  /** Formula results that matched in `values` mode; their formulas are untouched. */
  skippedFormulas: number;
  /** Matches on merged followers, array fills or locked cells of a protected sheet. */
  skippedLocked: number;
  /** Dates, booleans and errors whose displayed or entered text matched; they are untouched. */
  skippedValues?: number;
  /** A1 references of the first skipped values, at most 10,000. */
  skippedCells?: string[];
  /** Matched cells left unchanged because their new entry cannot be stored, at most 10,000. */
  refusedCells?: { cell: string; reason: string }[];
  /** Every refused cell, including those past the `refusedCells` cap. */
  refused?: number;
}

export interface XlsxEditReceipt {
  stepIndex: number;
  changed: boolean;
  target: XlsxRangeTarget;
  /** Row-major. Empty for layout steps and `copyRange`. */
  changedCells: XlsxCellAddress[];
  replace?: XlsxReplaceStats;
  sheetId?: string;
  /** The committed rule ID from `addConditionalFormat`. */
  ruleId?: string;
}

/** What one step would do; it cannot be committed later. */
export interface XlsxEditPreview {
  stepIndex: number;
  target: XlsxRangeTarget;
  wouldChange: boolean;
  changedCellCount: number;
  replace?: XlsxReplaceStats;
}

export interface XlsxEditCalculation {
  /** Dependents whose value moved. */
  changed: XlsxCellAddress[];
  cycleCells: XlsxCellAddress[];
  limitedCells: XlsxCellAddress[];
  /** Whether a list stopped at 10,000 cells. */
  truncated: boolean;
}

export type XlsxEditResult =
  | (EditSuccess<XlsxEditReceipt> & {
      source: XlsxEditSource;
      /** Sheets the batch or its recalculation changed, as ids in sheet order. */
      changedSheets: string[];
      calculation: XlsxEditCalculation;
    })
  | XlsxEditRefusal;

export type XlsxValidationResult = ValidationSuccess<XlsxEditPreview> | XlsxEditRefusal;

export interface XlsxReadRequest {
  /** Empty reads only the sheet catalog. */
  ranges: readonly XlsxRangeTarget[];
  include?: 'input'[];
}

/** Stored text with xstring escapes decoded; printable sections use dialog field tokens and normalized line breaks. */
export interface XlsxHeaderFooterText {
  raw: string;
  left: string;
  center: string;
  right: string;
}

/** Absent or empty header and footer parts are null. */
export interface XlsxHeaderFooterPair {
  header: XlsxHeaderFooterText | null;
  footer: XlsxHeaderFooterText | null;
}

/** Printable variants; even and first are null unless their respective flags are enabled. */
export interface XlsxSheetHeaderFooter {
  differentFirst: boolean;
  differentOddEven: boolean;
  scaleWithDoc: boolean;
  alignWithMargins: boolean;
  odd: XlsxHeaderFooterPair;
  even: XlsxHeaderFooterPair | null;
  first: XlsxHeaderFooterPair | null;
}

export interface XlsxSheetEntry {
  /** Null means known absent or empty; omitted means source facts are unknown. */
  headerFooter?: XlsxSheetHeaderFooter | null;
  frozen?: { rows: number; columns: number };
  autoFilter?: string | null;
  visibility?: XlsxSheetVisibility;
  /** The source part's sheet type; `worksheet` for sheets without a source. */
  kind?: 'worksheet' | 'chartsheet' | 'dialogsheet' | 'macrosheet' | 'other';
  sheetId: string;
  name: string;
  /**
   * False for non-worksheets, which batches refuse to write, and protected worksheets, which take
   * content only in unlocked cells and formats only when they allow formatting cells.
   */
  editable: boolean;
}

export interface XlsxCellRead {
  a1: string;
  value: XlsxCellValue;
  formula: string | null;
  displayText: string;
  input?: string;
}

export interface XlsxRangeRead {
  target: XlsxRangeTarget;
  /** Row-major. */
  cells: XlsxCellRead[][];
}

/**
 * A formula cell the engine could not compute: it keeps Excel's saved value.
 * When the file saved none, an uncomputable function leaves it blank, an
 * unknown function shows what the engine answered (`#NAME?`, or what a handler
 * like `IFERROR` made of it), and an engine gap alone shows its error.
 */
export interface XlsxUnevaluatedCell extends XlsxCellAddress {
  /** Functions involved, sorted: uncomputable ones (`WEBSERVICE`, `RTD`, an add-in) and names the engine does not know (a VBA function, a typo); empty when only engine gaps were. */
  functions: string[];
}

export interface XlsxReadCalculation {
  cycleCells: XlsxCellAddress[];
  limitedCells: XlsxCellAddress[];
  /** Formula cells the engine could not compute; omitted by cores built before the list. */
  unevaluatedCells?: XlsxUnevaluatedCell[];
  /** Whether a list stopped at 10,000 cells. */
  truncated: boolean;
}

export type XlsxReadResult =
  | {
      ok: true;
      version: string;
      sheets: XlsxSheetEntry[];
      ranges: XlsxRangeRead[];
      calculation: XlsxReadCalculation;
    }
  | XlsxEditRefusal;

/** A literal substring search over formatted text, case-insensitive unless `matchCase`. */
export interface XlsxFindRequest {
  text: string;
  /** Defaults to every sheet. */
  sheetIds?: readonly string[];
  /** Restricts the search to one rectangle. Takes precedence over `sheetIds`. */
  range?: XlsxRangeTarget;
  /**
   * Omit or pass `values` to search the formatted text of every stored cell; `formulas`
   * searches the entered text the formula bar shows, which is what `replaceText` edits.
   */
  lookIn?: 'values' | 'formulas';
  /** Match only cells whose whole searched text equals `text`. */
  entireCell?: boolean;
  /** Match letter case exactly. */
  matchCase?: boolean;
  /** Defaults to 100; at most 10,000. */
  limit?: number;
}

export interface XlsxFindMatch {
  cell: XlsxCellAddress;
  /** The cell's whole formatted text. */
  text: string;
}

export type XlsxFindResult =
  | { ok: true; version: string; matches: XlsxFindMatch[]; truncated: boolean }
  | XlsxEditRefusal;
