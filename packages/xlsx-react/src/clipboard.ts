import { randomId } from '../../../shared/randomId';
import { fromTsv, toTsv } from '@betteroffice/xlsx';
import { pasteInput } from '../../../shared/office-session/xlsxClipboard';
import type { CellInputEdit, CellPoint, CellRange, XlsxEditStep, XlsxRangeTarget } from '@betteroffice/xlsx';
import { WorkerInputRefusal } from './commands/workerInputErrors';
import { XLSX_MAX_COLUMNS, XLSX_MAX_ROWS } from './sheetLimits';

const MAX_CLIPBOARD_CELLS = 100_000;
export const MAX_CLIPBOARD_BYTES = 16 * 1024 * 1024;

type ClipboardCells = { input: string; isFormula: boolean; isArrayFormula?: boolean; isPicture?: boolean }[][];

/** Whether one of `cells` holds a picture, which a cut would lose. */
export function holdsPicture(cells: readonly (readonly { isPicture?: boolean }[])[]): boolean {
  return cells.some((row) => row.some((cell) => cell.isPicture));
}
type Capture = { owner: object; sheet: number; sheetId?: string; sheetKey?: number; version?: string; range: CellRange; block?: CellRange; cells: ClipboardCells; cut: boolean; cleared?: boolean };
type Token = { revision: number; cancellation: number; escapes: number; marker: string };
export type CellCapture = Capture & { text: string; marker: string };
export type CellPaste = Capture & { edits: CellInputEdit[]; top: number; left: number; bottom: number; right: number };

/** The block a copied merged cell covers once it is pasted on one cell, if it fits there. */
export function pastedBlock({ block, top, left, bottom, right }: CellPaste): CellRange | undefined {
  if (!block || bottom !== top || right !== left) return;
  const whole = { top, left, bottom: top + block.bottom - block.top, right: left + block.right - block.left };
  return whole.bottom < XLSX_MAX_ROWS && whole.right < XLSX_MAX_COLUMNS &&
    (whole.bottom - top + 1) * (whole.right - left + 1) <= MAX_CLIPBOARD_CELLS ? whole : undefined;
}

/** The blank cells a merged cell over `block` hides. */
function* hiddenCells({ top, left, bottom, right }: CellRange): Iterable<CellInputEdit> {
  for (let row = top; row <= bottom; row++) {
    for (let col = left; col <= right; col++) if (row !== top || col !== left) yield { row, col, input: '' };
  }
}

/** The cells of a paste that it leaves as they are, a picture pasted onto itself. */
function keptCells({ cells, edits, top, left, bottom, right }: CellPaste): CellPoint[] {
  if (!holdsPicture(cells) || edits.length === (bottom - top + 1) * (right - left + 1)) return [];
  const written = new Set(edits.map(({ row, col }) => `${row}:${col}`));
  const kept: CellPoint[] = [];
  for (let row = top; row <= bottom; row++) {
    for (let col = left; col <= right; col++) if (!written.has(`${row}:${col}`)) kept.push({ row, col });
  }
  return kept;
}

/**
 * The step that pastes `paste` with its formats and merged cells, or undefined where only the inputs
 * can be written. `unasked` are the cells whose input the paste leaves, `formatsEditable` whether plugins
 * let their formats and merged cells change, and `pastesBlock` whether a merged cell can be pasted whole.
 */
export function copyRangeStep(
  paste: CellPaste, written: CellInputEdit[], sourceId: string | undefined, targetId: string,
  unasked: readonly CellInputEdit[], formatsEditable: (cells: Iterable<CellInputEdit>) => boolean,
  pastesBlock: (step: Extract<XlsxEditStep, { op: 'copyRange' }>) => boolean = () => true
): { step: Extract<XlsxEditStep, { op: 'copyRange' }>; inputs: string[][]; kept: CellPoint[] } | undefined {
  if (paste.cut || paste.cleared || !sourceId || !written.length) return;
  const { range, block, top, left, bottom, right } = paste;
  const rows = range.bottom - range.top + 1;
  const cols = range.right - range.left + 1;
  const width = right - left + 1;
  if (bottom >= XLSX_MAX_ROWS || right >= XLSX_MAX_COLUMNS) return;
  if ((bottom - top + 1) % rows || width % cols) return;
  if (written.length !== paste.edits.length || written.some((edit, i) =>
    edit.input !== paste.edits[i].input || !!edit.copyFrom !== !!paste.edits[i].copyFrom)) return;
  if (paste.cells.some((row) => row.some((cell) => cell.isFormula !== cell.input.startsWith('=')))) return;
  const inputs = paste.cells.map((row) => row.map((cell) => cell.input));
  const target = (sheetId: string, area: CellRange): XlsxRangeTarget => ({
    sheetId, range: { kind: 'rowCol', start: { row: area.top, col: area.left }, end: { row: area.bottom, col: area.right } },
  });
  const copy = (from: CellRange, to: CellRange) => ({
    inputs, kept: keptCells(paste), step: { op: 'copyRange' as const, source: target(sourceId, from), target: target(targetId, to) },
  });
  if (!formatsEditable(unasked)) return;
  const whole = pastedBlock(paste);
  const pasted = block && whole && copy(block, whole);
  if (whole && pasted && pastesBlock(pasted.step) && formatsEditable(hiddenCells(whole))) return pasted;
  return copy(range, { top, left, bottom, right });
}

// Firefox returns CRLF and CR as LF, WebKit returns no-break spaces as spaces,
// and all browsers drop a leading byte order mark.
function normalizeClipboardText(text: string): string {
  return text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').replace(/\u00A0/g, ' ');
}

export class CellClipboard {
  pending: Promise<unknown> = Promise.resolve();
  private revision = 0;
  private cancellation = 0;
  private escapes = 0;
  private watching: Token | null = null;
  private captured: CellCapture | null = null;

  get escaped(): number {
    return this.escapes;
  }

  get current(): CellCapture | null {
    return this.captured;
  }

  begin(escapes = this.escapes, marker = newClipboardMarker()): Token {
    this.captured = null;
    this.watching = null;
    return { revision: ++this.revision, cancellation: this.cancellation, escapes, marker };
  }

  capture(token: Token, capture: Capture, marked = false): void {
    if (!marked || token.revision !== this.revision ||
      capture.cut && (token.cancellation !== this.cancellation || token.escapes !== this.escapes)) return;
    const { owner, ...data } = capture;
    this.captured = { ...structuredClone(data), owner, text: toTsv(capture.cells), marker: token.marker };
  }

  watch(token: Token): void {
    if (token.revision === this.revision) this.watching = token;
  }

  changed(): void {
    if (this.captured?.cut || this.watching) this.cancelCut();
  }

  escape(): void {
    this.escapes++;
    this.cancelCut();
  }

  cancelCut(): void {
    this.cancellation++;
    this.watching = null;
    if (this.captured?.cut) this.captured = null;
  }

  paste(
    owner: object, text: string, target: CellRange, html?: string | null, sheet?: number, accepted?: CellCapture | null
  ): CellPaste | null {
    const matches = (capture: CellCapture | null | undefined): capture is CellCapture => Boolean(capture &&
      capture.owner === owner && capture.marker && html?.includes(capture.marker) &&
      (capture.text === text || normalizeClipboardText(capture.text) === normalizeClipboardText(text)));
    const source = [accepted?.cut ? null : accepted, this.captured].find(matches);
    if (!source) {
      this.cancelCut();
      return null;
    }
    if (source.cleared) {
      const inputs = parseCellClipboardText(text);
      const edits: CellInputEdit[] = [];
      let right = target.left;
      inputs.forEach((row, dr) => {
        right = Math.max(right, target.left + row.length - 1);
        row.forEach((input, dc) => edits.push({ row: target.top + dr, col: target.left + dc,
          input: pasteInput(source.cells[dr]?.[dc]?.input, input) }));
      });
      return { ...source, edits, top: target.top, left: target.left, bottom: target.top + Math.max(0, inputs.length - 1), right };
    }
    if (source.cut && sheet !== undefined && source.sheet !== sheet) {
      this.cancelCut();
      throw new WorkerInputRefusal('Moving cells between worksheets is unavailable');
    }
    if (!source.cut && source.cells.some((row) => row.some((cell) => cell.isArrayFormula))) {
      throw new WorkerInputRefusal('Copying array or spill formula cells is unavailable');
    }
    const rows = source.range.bottom - source.range.top + 1;
    const cols = source.range.right - source.range.left + 1;
    const height = source.cut ? rows : Math.max(rows, target.bottom - target.top + 1);
    const width = source.cut ? cols : Math.max(cols, target.right - target.left + 1);
    if (height * width > MAX_CLIPBOARD_CELLS) throw new WorkerInputRefusal('Paste exceeds the 100000-cell limit');
    const inputs = parseCellClipboardText(source.text);
    const edits: CellInputEdit[] = [];
    const inPlace = !source.cut && source.sheet === sheet;
    for (let dr = 0; dr < height; dr++) {
      for (let dc = 0; dc < width; dc++) {
        const row = dr % rows;
        const col = dc % cols;
        const cell = source.cells[row]?.[col];
        // The text of a picture written over the picture itself would end it.
        if (inPlace && cell?.isPicture && target.top + dr === source.range.top + row &&
          target.left + dc === source.range.left + col) continue;
        const input = pasteInput(cell?.input, inputs[row]?.[col] ?? '');
        edits.push({ row: target.top + dr, col: target.left + dc, input,
          ...(cell?.isFormula ? {
            copyFrom: { row: source.range.top + row, col: source.range.left + col },
          } : {}),
        });
      }
    }
    return { ...source, edits, top: target.top, left: target.left, bottom: target.top + height - 1, right: target.left + width - 1 };
  }

  consume(paste: CellPaste, applied: boolean): void {
    if (applied && paste.cut && this.captured?.owner === paste.owner && this.captured.cells === paste.cells) this.cancelCut();
  }
}

export function newClipboardMarker(): string {
  return `betteroffice-${randomId()}`;
}

export function clipboardMarker(token: Pick<Token, 'marker'>, text = ''): Blob {
  const escape = (value: string) => value.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const rows = fromTsv(text).map((row) => `<tr>${row.map((cell) => `<td>${escape(cell)}</td>`).join('')}</tr>`).join('');
  return new Blob([`<table data-betteroffice-clipboard="${token.marker}">${rows}</table>`], { type: 'text/html' });
}

export function clipboardHtml(token: Pick<Token, 'marker'>, text: Promise<Blob>): Promise<Blob> {
  const html = text.then(async (blob) => clipboardMarker(token, await blob.text()));
  void html.catch(() => {});
  return html;
}

function validateClipboardText(text: string): string {
  if (text.length > MAX_CLIPBOARD_BYTES || new TextEncoder().encode(text).byteLength > MAX_CLIPBOARD_BYTES) {
    throw new WorkerInputRefusal('Clipboard exceeds the 16 MiB limit');
  }
  return text;
}

export function parseCellClipboardText(text: string): string[][] {
  validateClipboardText(text);
  let quoted = false;
  let fields = 0;
  for (let at = 0; at < text.length; at++) {
    const ch = text[at];
    if (ch === '"') {
      if (!quoted) quoted = at === 0 || '\t\r\n'.includes(text[at - 1]);
      else if (text[at + 1] === '"') at++;
      else quoted = false;
    } else if (!quoted && (ch === '\t' || ch === '\r' || ch === '\n')) {
      if (++fields > MAX_CLIPBOARD_CELLS) throw new WorkerInputRefusal('Paste exceeds the 100000-cell limit');
      if (ch === '\r' && text[at + 1] === '\n') at++;
    }
  }
  const rows = fromTsv(text);
  if (rows.reduce((count, row) => count + row.length, 0) > MAX_CLIPBOARD_CELLS) {
    throw new WorkerInputRefusal('Paste exceeds the 100000-cell limit');
  }
  return rows;
}

export async function readCellPaste(data: Pick<DataTransfer, 'types' | 'getData'> | null) {
  const text = validateClipboardText(data?.getData('text/plain') ?? '');
  const html = data?.types.includes('text/plain') && data.types.includes('text/html')
    ? validateClipboardText(data.getData('text/html')) : null;
  return { text, html };
}

/** The async clipboard, refused like a denied one where the page has none, as without a secure context. */
export function asyncClipboard(): Clipboard {
  if (!navigator.clipboard) throw new DOMException('Clipboard unavailable', 'NotAllowedError');
  return navigator.clipboard;
}

/** What the clipboard holds: cells as text, or a picture when there is no text beside it. */
export async function readCellClipboard(): Promise<{ text: string; html?: string | null; picture?: Blob }> {
  const reading = asyncClipboard().readText().then(validateClipboardText);
  void reading.catch(() => {});
  if (typeof navigator.clipboard.read !== 'function') return { text: await reading };
  let blob: Blob | null = null;
  try {
    const items = await navigator.clipboard.read();
    const item = items.find((item) => item.types.includes('text/plain'));
    if (item?.types.includes('text/html')) blob = await item.getType('text/html');
    for (const held of item ? [] : items) {
      const type = held.types.find((name) => name.startsWith('image/'));
      if (type) return { text: '', html: null, picture: await held.getType(type) };
    }
  } catch {}
  if (blob && blob.size > MAX_CLIPBOARD_BYTES) throw new WorkerInputRefusal('Clipboard exceeds the 16 MiB limit');
  const html = blob ? await blob.text() : null;
  return { text: await reading, html };
}
