import { numberMarks } from '../utils/numberMarks';
import {
  absolute, add, approximate, compareExact, divide, ExactSizeError, exactNumber, InexactError, multiply, negated, ONE, power as raise, remainder, roundedTo, scaledTo, signOf,
  truncated, ZERO, type Exact,
} from './exactNumber';
import { tableAnchors, type TableCellAnchor, type TablePayload } from './storyPlainText';
import { isBelowZero, latinDigits, readTableNumber, writtenOtherwise, type TableNumber } from './tableNumber';

/**
 * Word's table formulas (`=SUM(ABOVE) \# "0.00"`), read with the separators of a language: where
 * the decimal mark is a comma, arguments are separated by `;` or by a comma not between digits.
 */

/** Errors that a cell can show; {@link FormulaErrorCode} has the others, which are only returned. */
export const FORMULA_ERRORS = {
  'missing-cell': 'Not In Table', 'no-cells': 'No Cells', cycle: 'Circular Reference',
  'divide-by-zero': 'Zero Divide', 'not-a-number': 'Not a Number', 'too-large': 'Number Too Large',
} as const;
export type FormulaCellError = keyof typeof FORMULA_ERRORS;

export type FormulaErrorCode =
  | FormulaCellError
  | 'syntax' | 'unknown-function' | 'argument-count' | 'picture' | 'unsupported' | 'ambiguous-number' | 'too-complex' | 'inexact';

/** Characters of a field code and of a number format, and brackets, signs or calls in one another. */
const MAX_CODE = 2000;
const MAX_PICTURE = 100;
const MAX_NESTING = 32;
/** Formulas that wait for one another. */
const MAX_CHAIN = 50;
/** Cells read and characters of code calculated for one table. */
const MAX_WORK = 10_000_000;

export class FormulaError extends Error {
  constructor(readonly code: FormulaErrorCode, private readonly detail = '') {
    super(detail ? `${code}: ${detail}` : code);
  }

  /** It comes from the values in the table, which can be corrected without touching the formula. */
  get dependsOnValues(): boolean {
    return this.code === 'divide-by-zero' || this.code === 'not-a-number' || this.code === 'too-large';
  }

  /** What the cell shows, or `null` when the formula or a number it needs could not be read. */
  text(errors: Partial<Record<FormulaCellError, string>> = {}): string | null {
    if (!Object.hasOwn(FORMULA_ERRORS, this.code)) return null;
    const code = this.code as FormulaCellError;
    return `!${errors[code] ?? FORMULA_ERRORS[code]}${this.detail && `: ${this.detail}`}`;
  }
}

type Side = 'LEFT' | 'RIGHT' | 'ABOVE' | 'BELOW';

/** What a formula reads from its table; a cell is `null` past the end of a row. */
interface FormulaScope {
  number(cell: FormulaCell): Exact | null;
  /** The number of a cell named alone: nothing is 0, and text is an error. */
  only(cell: FormulaCell): Exact;
  cellAt(row: number, column: number): FormulaCell;
  area(top: number, left: number, bottom: number, right: number): FormulaCell[];
  side(side: Side): Iterable<FormulaCell>;
  digits(count: number): void;
}

interface FormulaCell {
  name: string;
  /** Absent where a cell merged from above continues. */
  story: string | null;
}

type Evaluate = (scope: FormulaScope) => Exact;
interface Operand {
  value: Evaluate;
  /** The numbers of a cell reference, for the functions that take a list. */
  list?: (scope: FormulaScope) => Exact[];
}

interface TableFormula {
  evaluate: Evaluate;
  picture: string | null;
}

const truth = (holds: boolean) => holds ? ONE : ZERO;
const isTrue = (value: Exact) => signOf(value) !== 0;

const LISTS: Record<string, (values: Exact[]) => Exact> = {
  SUM: (values) => values.reduce(add, ZERO),
  PRODUCT: (values) => values.length ? values.reduce(multiply) : ZERO,
  COUNT: (values) => exactNumber(values.length),
  AVERAGE: (values) => quotient(LISTS.SUM!(values), exactNumber(values.length)),
  MIN: (values) => values.length ? values.reduce((least, value) => compareExact(value, least) < 0 ? value : least) : ZERO,
  MAX: (values) => values.length ? values.reduce((most, value) => compareExact(value, most) > 0 ? value : most) : ZERO,
};

const FUNCTIONS: Record<string, { count: number; run: (args: (() => Exact)[]) => Exact }> = {
  ABS: { count: 1, run: ([x]) => absolute(x!()) },
  INT: { count: 1, run: ([x]) => truncated(x!()) },
  SIGN: { count: 1, run: ([x]) => exactNumber(signOf(x!())) },
  NOT: { count: 1, run: ([x]) => truth(!isTrue(x!())) },
  MOD: { count: 2, run: ([x, y]) => remainder(x!(), divisor(y!())) },
  ROUND: { count: 2, run: ([x, digits]) => roundedTo(x!(), approximate(truncated(digits!()))) },
  AND: { count: 2, run: ([x, y]) => truth(isTrue(x!()) && isTrue(y!())) },
  OR: { count: 2, run: ([x, y]) => truth(isTrue(x!()) || isTrue(y!())) },
  IF: { count: 3, run: ([test, then, otherwise]) => isTrue(test!()) ? then!() : otherwise!() },
  DEFINED: { count: 1, run: ([x]) => {
    try {
      x!();
      return ONE;
    } catch (error) {
      const failure = formulaError(error);
      if (failure.text() !== null) return ZERO;
      throw failure;
    }
  } },
};

/** `error` as one of a formula; any other is thrown on. */
function formulaError(error: unknown): FormulaError {
  if (error instanceof FormulaError) return error;
  if (error instanceof InexactError) return new FormulaError('inexact');
  if (error instanceof ExactSizeError) return new FormulaError(error.large ? 'too-large' : 'too-complex');
  throw error;
}

function divisor(by: Exact): Exact {
  if (!isTrue(by)) throw new FormulaError('divide-by-zero');
  return by;
}

const quotient = (value: Exact, by: Exact) => divide(value, divisor(by));

const COMPARISONS: Record<string, (order: number) => boolean> = {
  '=': (order) => order === 0, '<>': (order) => order !== 0, '<': (order) => order < 0,
  '<=': (order) => order <= 0, '>': (order) => order > 0, '>=': (order) => order >= 0,
};

const tokenAfter = (fraction: string) =>
  new RegExp(String.raw`\s*(?:\d+(?:${fraction}\d+)?|[\p{L}_][\p{L}\p{N}_]*|<=|>=|<>|[-+*/%^=<>():;,])`, 'uy');
const TOKEN = { '.': tokenAfter(String.raw`\.`), ',': tokenAfter('[.,]') };

function tokenize(source: string, language: string): string[] {
  const { decimal, group } = numberMarks(language);
  const token = TOKEN[decimal];
  const tokens: string[] = [];
  const text = source.trim();
  token.lastIndex = 0;
  while (token.lastIndex < text.length) {
    const from = token.lastIndex;
    const match = token.exec(text);
    if (!match) throw new FormulaError('syntax', text.slice(from).trim().slice(0, 20));
    tokens.push(match[0].trim());
  }
  const digit = (at: number) => /^\d/.test(tokens[at] ?? '');
  // `1,5;2` and `1,2,3` were not written with the separators of one language, so any reading is a guess.
  const mixed = decimal === '.'
    ? tokens.includes(';') && tokens.some((entry, at) => entry === ',' && digit(at - 1) && digit(at + 1))
    : tokens.includes(',') && tokens.some((entry) => /^\d+,/.test(entry));
  const thousand = group === '.' && tokens.find((entry) => /^\d{1,3}\.\d{3}$/.test(entry));
  if (mixed || thousand) throw new FormulaError('syntax', thousand || ',');
  return tokens;
}

/** Zero-based column of `A`, `Z`, `AA`. */
function columnIndex(letters: string): number {
  return [...letters.toUpperCase()].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
}

function columnName(column: number): string {
  let name = '';
  for (let rest = column + 1; rest > 0; rest = Math.floor((rest - 1) / 26)) name = String.fromCharCode(65 + (rest - 1) % 26) + name;
  return name;
}

/** `3:3` or `C:C`. */
const wholeRange = (name: string | number) => `${name}:${name}`;

/**
 * The number format of a field code, and the switches that keep the look of its result. Any other
 * switch is `unsupported`.
 */
export function formulaSwitches(instruction: string): { picture: string | null; kept: string } {
  const from = instruction.indexOf('\\');
  let picture: string | null = null;
  let kept = '';
  let rest = from < 0 ? '' : instruction.slice(from).trim();
  while (rest) {
    const match = /^\\([#*])\s*(?:"([^"]*)"|(\S+))\s*/.exec(rest);
    if (!match) throw new FormulaError('unsupported', rest);
    if (match[1] === '#') picture = match[2] ?? match[3]!;
    else if (/^(?:MERGEFORMAT|CHARFORMAT)$/i.test(match[2] ?? match[3]!)) kept += `${match[0].trim()} `;
    else throw new FormulaError('unsupported', match[0].trim());
    rest = rest.slice(match[0].length);
  }
  return { picture, kept };
}

/** Parses a field code that starts with `=`. Bookmarks and switches other than {@link formulaSwitches} are `unsupported`. */
function parseTableFormula(instruction: string, language: string): TableFormula {
  if (instruction.length > MAX_CODE) throw new FormulaError('too-complex');
  const code = instruction.split('\\')[0]!.trim();
  if (!code.startsWith('=')) throw new FormulaError('syntax');
  const { picture } = formulaSwitches(instruction);
  if (picture !== null) formatNumber(0, picture, language);
  return { evaluate: parseExpression(tokenize(code.slice(1), language)), picture };
}

/** The formula of a field code without its switches, and its numeric picture. */
export function describeFormula(instruction: string): { formula: string; format: string | null } {
  const picture = /\\#\s*(?:"([^"]*)"|(\S+))/.exec(instruction);
  return { formula: instruction.split('\\')[0]!.trim(), format: picture?.[1] ?? picture?.[2] ?? null };
}

function parseExpression(tokens: string[]): Evaluate {
  let at = 0;
  let nesting = 0;
  const nested = (parse: () => Operand): Operand => {
    if (++nesting > MAX_NESTING) throw new FormulaError('too-complex');
    const operand = parse();
    nesting -= 1;
    return operand;
  };
  const peek = () => tokens[at];
  const take = (...options: string[]) => options.includes(tokens[at]!) ? tokens[at++] : undefined;
  const unexpected = (): never => {
    throw new FormulaError('syntax', tokens[at] ?? 'unexpected end');
  };
  const expect = (token: string) => { if (!take(token)) unexpected(); };

  const reference = (first: string): Operand | null => {
    const cell = /^([A-Z]{1,3})([1-9]\d{0,8})$/i;
    const parse = (token: string | undefined) => {
      const a1 = token === undefined ? null : cell.exec(token);
      if (a1) return { row: Number(a1[2]) - 1, column: columnIndex(a1[1]!) };
      const rc = token === undefined ? null : /^R([1-9]\d{0,8})C([1-9]\d{0,8})$/i.exec(token);
      return rc ? { row: Number(rc[1]) - 1, column: Number(rc[2]) - 1 } : null;
    };
    const numbers = (cells: (scope: FormulaScope) => FormulaCell[]): Operand => ({
      list: (scope) => cells(scope).map((entry) => scope.number(entry)).filter((value) => value !== null),
      value: () => unexpected(),
    });
    if (peek() === ':') {
      const second = tokens[at + 1];
      const from = parse(first);
      const to = parse(second);
      const line = (token: string | undefined) => /^[1-9]\d{0,8}$/.test(token ?? '') ? Number(token) - 1 : null;
      const column = (token: string | undefined) => /^[A-Z]{1,3}$/i.test(token ?? '') ? columnIndex(token!) : null;
      let area: [number, number, number, number] | null = null;
      if (from && to) area = [from.row, from.column, to.row, to.column];
      else if (line(first) !== null && line(second) !== null) area = [line(first)!, 0, line(second)!, Infinity];
      else if (column(first) !== null && column(second) !== null) area = [0, column(first)!, Infinity, column(second)!];
      if (!area) return null;
      at += 2;
      const [top, left, bottom, right] = area;
      return numbers((scope) => scope.area(Math.min(top, bottom), Math.min(left, right), Math.max(top, bottom), Math.max(left, right)));
    }
    const single = parse(first);
    if (single) {
      const found = (scope: FormulaScope) => scope.cellAt(single.row, single.column);
      return { ...numbers((scope) => [found(scope)]), value: (scope) => scope.only(found(scope)) };
    }
    const side = first.toUpperCase();
    if (side !== 'LEFT' && side !== 'RIGHT' && side !== 'ABOVE' && side !== 'BELOW') return null;
    return {
      value: () => unexpected(),
      // Word starts beside the formula, looks for the first number, and stops at the first empty
      // cell or text after it.
      list: (scope) => {
        const values: Exact[] = [];
        for (const entry of scope.side(side)) {
          const value = scope.number(entry);
          if (value !== null) values.push(value);
          else if (values.length) break;
        }
        return values;
      },
    };
  };

  const call = (name: string): Operand => {
    const args: Operand[] = [];
    if (!take(')')) {
      do args.push(nested(expression)); while (take(';', ','));
      expect(')');
    }
    const list = Object.hasOwn(LISTS, name) ? LISTS[name] : undefined;
    if (list) {
      if (!args.length) throw new FormulaError('argument-count', name);
      return { value: (scope) => list(args.flatMap((arg) => arg.list ? arg.list(scope) : [arg.value(scope)])) };
    }
    if (name === 'TRUE' || name === 'FALSE') {
      if (args.length) throw new FormulaError('argument-count', name);
      return { value: () => truth(name === 'TRUE') };
    }
    const called = Object.hasOwn(FUNCTIONS, name) ? FUNCTIONS[name] : undefined;
    if (!called) throw new FormulaError('unknown-function', name);
    if (args.length !== called.count) throw new FormulaError('argument-count', name);
    return { value: (scope) => called.run(args.map((arg) => () => arg.value(scope))) };
  };

  const primary = (): Operand => {
    if (take('(')) {
      const { value } = nested(expression);
      expect(')');
      return { value };
    }
    const token = peek();
    if (token === undefined || !/^[\p{L}\p{N}_]/u.test(token)) return unexpected();
    at += 1;
    const referred = reference(token);
    if (referred) return referred;
    if (/^\d/.test(token)) {
      const fraction = token.split(/[.,]/)[1] ?? '';
      const value = exactNumber(token.replace(',', '.'));
      return { value: (scope) => { scope.digits(fraction.length); return value; } };
    }
    const name = token.toUpperCase();
    if (take('(')) return call(name);
    if (name === 'TRUE' || name === 'FALSE') return { value: () => truth(name === 'TRUE') };
    throw new FormulaError('unsupported', token);
  };

  const unary = (): Operand => {
    const sign = take('-', '+');
    if (sign) {
      const { value } = nested(unary);
      return { value: sign === '-' ? (scope) => negated(value(scope)) : value };
    }
    const operand = primary();
    let percents = 0;
    while (take('%')) percents += 1;
    const by = { above: 100n ** BigInt(percents), below: 1n };
    return percents === 0 ? operand : { value: (scope) => { scope.digits(2); return divide(operand.value(scope), by); } };
  };

  const binary = (next: () => Operand, operators: Record<string, (a: Exact, b: Exact) => Exact>) => (): Operand => {
    const first = next();
    const rest: { run: (a: Exact, b: Exact) => Exact; value: Evaluate }[] = [];
    for (let operator = take(...Object.keys(operators)); operator; operator = take(...Object.keys(operators))) {
      rest.push({ run: operators[operator]!, value: next().value });
    }
    return rest.length ? { value: (scope) => rest.reduce((left, { run, value }) => run(left, value(scope)), first.value(scope)) } : first;
  };
  const power = binary(unary, { '^': (a, b) => raise(signOf(b) < 0 ? divisor(a) : a, b) });
  const product = binary(power, { '*': multiply, '/': quotient });
  const sum = binary(product, { '+': add, '-': (a, b) => add(a, negated(b)) });
  const expression = binary(sum, Object.fromEntries(Object.entries(COMPARISONS)
    .map(([operator, holds]) => [operator, (a: Exact, b: Exact) => truth(holds(compareExact(a, b)))])));

  const { value } = expression();
  if (at < tokens.length) unexpected();
  return value;
}

/** Writes `value` as Word's numeric picture says; a missing `#` digit takes no room. */
export function formatNumber(number: Exact | number, picture: string, language: string): string {
  const value = typeof number === 'number' ? exactNumber(number) : number;
  const { decimal } = numberMarks(language);
  const sections = picture.match(/(?:'[^']*'|[^;'])+/g) ?? [''];
  const [positive = '', negative, zero] = sections;
  if (sections.length > 3 || picture.length > MAX_PICTURE) throw new FormulaError('picture', picture);
  const sign = sections.length > 1 ? signOf(value) : 0;
  if (zero !== undefined && sign === 0) return section(value, zero, false, decimal);
  return sign < 0 && negative !== undefined ? section(negated(value), negative, false, decimal) : section(value, positive, true, decimal);
}

function section(value: Exact, picture: string, signed: boolean, decimal: '.' | ','): string {
  const literals: string[] = [];
  const masked = picture.replace(/'([^']*)'/g, (_, text: string) => {
    literals.push(text);
    return '\ue000';
  });
  const shown = (text: string) => text.replace(/\ue000/g, () => literals.shift()!);
  const run = /,?[0#x](?:[0#x., \u00a0\u202f]*[0#x])?/i.exec(masked);
  if (!run) {
    if (/[0#]/.test(masked)) throw new FormulaError('picture', picture);
    return shown(masked);
  }
  const before = masked.slice(0, run.index);
  const after = masked.slice(run.index + run[0].length);
  if (/[0#]/.test(after)) throw new FormulaError('picture', picture);
  const marks = run[0].match(/[.,]/g) ?? [];
  const last = Math.max(run[0].lastIndexOf(','), run[0].lastIndexOf('.'));
  // A lone `,` or `.` is the decimal mark, except where it groups thousands: in `#,##0`, and before
  // any three digits in a language with a decimal point, where a lone `.` never does.
  const grouping = marks.length === 0 || run[0].startsWith(',') && marks.length === 1 ||
    marks.length > 1 && new Set(marks).size === 1 || marks.length === 1 && (decimal === '.' ? /,[0#x]{3}$/i : /^#[.,]##[0#]$/).test(run[0]);
  const whole = grouping ? run[0] : run[0].slice(0, last);
  const fraction = grouping ? '' : run[0].slice(last + 1);
  const group = /[., \u00a0\u202f]/.exec(whole)?.[0];
  const digits = String(scaledTo(absolute(value), fraction.length)).padStart(fraction.length + 1, '0');
  const point = digits.length - fraction.length;
  let units = digits.slice(0, point);
  if (/^x/i.test(whole)) units = units.slice(-whole.replace(/[^0#x]/gi, '').length);
  units = units.padStart(whole.replace(/^[^0]*/, '').replace(/[^0]/g, '').length, '0');
  if (units === '0' && !whole.includes('0')) units = '';
  if (group) units = units.replace(/\B(?=(\d{3})+$)/g, /[.,]/.test(group) ? group : '\u00a0');
  let part = digits.slice(point);
  while (part.endsWith('0') && fraction[part.length - 1] === '#') part = part.slice(0, -1);
  const isZero = !/[1-9]/.test(digits);
  const below = !isZero && signOf(value) < 0;
  let drawn = false;
  const signs = (text: string) => text.replace(/[-+]/g, (sign) => {
    drawn = true;
    return below ? '-' : sign === '+' && !isZero ? '+' : ' ';
  });
  const [head, tail] = signed ? [signs(before), signs(after)] : [before, after];
  const number = `${units}${part && `${run[0][last]}${part}`}`;
  return shown(`${head}${below && !drawn ? '-' : ''}${number}${tail}`);
}

/** Text of a cell, and its formulas as they stand in it; one that is `unreadable` holds more than its code. */
export type FormulaCellPart = string | { instruction: string; result: string; unreadable?: boolean };

/** The value of a cell by its digits. */
function exactValue(read: TableNumber): Exact {
  const { digits: [whole, fraction], unit } = read;
  const size = exactNumber(`${whole || '0'}${fraction && `.${fraction}`}`);
  const number = unit === '%' ? divide(size, { above: 100n, below: 1n }) : size;
  return isBelowZero(read) ? negated(number) : number;
}

interface RowCell {
  cell: FormulaCell;
  anchor: TableCellAnchor;
}

/** Calculates the formulas of one table; a formula another one reads is calculated first. */
export class TableFormulas {
  private readonly rows: RowCell[][];
  private readonly places = new Map<string, { row: number; anchor: TableCellAnchor }>();
  private readonly headers: number;
  private readonly parts = new Map<string, readonly FormulaCellPart[]>();
  private readonly shown = new Map<string, { text: string; value?: number } | FormulaError>();
  private readonly numbers = new Map<string, { value: Exact; decimals: number } | Extract<ReturnType<typeof readTableNumber>, string | null>>();
  private readonly reading = new Set<string>();
  private work = 0;
  private mixed?: boolean;

  constructor(table: TablePayload, private readonly read: (story: string) => readonly FormulaCellPart[], private readonly language: string) {
    const rows: TableCellAnchor[][] = table.rows.map(() => []);
    for (const anchor of tableAnchors(table).anchors) {
      this.places.set(anchor.story, { row: anchor.row, anchor });
      for (let row = anchor.row; row < anchor.row + anchor.rowspan; row += 1) rows[row]!.push(anchor);
    }
    // A cell merged down counts once, in the row that holds its text, and a row suggested for deletion not at all.
    this.rows = rows.map((anchors, row) => anchors.sort((a, b) => a.column - b.column).map((anchor, index) => ({
      anchor, cell: { name: `${columnName(index)}${row + 1}`, story: anchor.row === row && !table.rows[row]!.trPr?.trDel ? anchor.story : null },
    })));
    const body = table.rows.findIndex((row) => row.trPr?.isHeader !== true);
    this.headers = body < 0 ? table.rows.length : body;
  }

  /** What `instruction` shows in the cell of `story`. Throws a {@link FormulaError}. */
  calculate(story: string, instruction: string): string {
    if (this.mixed === undefined) {
      this.mixed = this.otherwise();
      // From the top, so that a column of formulas that each read the one above never waits in a chain.
      for (const { cell } of this.rows.flat()) {
        try {
          if (cell.story !== null) this.show(cell.story);
        } catch (error) {
          if (!(error instanceof FormulaError)) throw error;
        }
      }
    }
    return this.evaluate(story, instruction).text;
  }

  private spend(work: number): void {
    this.work += work;
    if (this.work > MAX_WORK) throw new FormulaError('too-complex');
  }

  private evaluate(story: string, instruction: string): { text: string; value: number } {
    try {
      return this.result(story, instruction);
    } catch (error) {
      throw formulaError(error);
    }
  }

  private result(story: string, instruction: string): { text: string; value: number } {
    this.spend(instruction.length);
    const formula = parseTableFormula(instruction, this.language);
    const at = this.places.get(story);
    if (!at) throw new FormulaError('missing-cell');
    let digits = 2;
    // Its picture shows how the numbers it reads are written, and so do the cells of the table.
    const mixed = this.mixed || (formula.picture !== null &&
      writtenOtherwise(formatNumber(1234567.5, formula.picture, this.language), this.language));
    const number = (cell: FormulaCell) => {
      const found = this.number(cell, mixed);
      if (found) digits = Math.max(digits, found.decimals);
      return found?.value ?? null;
    };
    const value = formula.evaluate({
      digits: (count) => { digits = Math.max(digits, count); },
      number,
      only: (cell) => {
        const text = cell.story === null ? '' : this.show(cell.story).text;
        if (!text.trim()) return ZERO;
        const found = number(cell);
        if (found === null) throw new FormulaError('not-a-number', described(cell, text));
        return found;
      },
      cellAt: (row, column) => {
        const found = this.rows[row]?.[column]?.cell;
        if (!found) throw new FormulaError('missing-cell', `${columnName(column)}${row + 1}`);
        if (found.story === story) throw new FormulaError('cycle', found.name);
        return found;
      },
      area: (top, left, bottom, right) => {
        if (top >= this.rows.length || (bottom !== Infinity && bottom >= this.rows.length)) {
          throw new FormulaError('missing-cell', wholeRange((top >= this.rows.length ? top : bottom) + 1));
        }
        const rows = this.rows.slice(top, bottom + 1);
        const width = rows.reduce((most, cells) => Math.max(most, cells.length), 0);
        if (left >= width || (right !== Infinity && right >= width)) {
          throw new FormulaError('missing-cell', wholeRange(columnName(left >= width ? left : right)));
        }
        const others = rows.flatMap((cells) => cells.slice(left, right + 1)).map(({ cell }) => cell).filter((cell) => cell.story !== story);
        if (!others.length) throw new FormulaError('no-cells');
        return others;
      },
      side: (side) => this.side(side, at),
    });
    if (compareExact(absolute(value), exactNumber(1e15)) >= 0) throw new FormulaError('too-large');
    const picture = formula.picture ?? `0${numberMarks(this.language).decimal}${'#'.repeat(Math.min(digits, 10))}`;
    return { text: formatNumber(value, picture, this.language), value: approximate(value) };
  }

  /** The cells on one side of a formula, from the one beside it on. */
  private *side(side: Side, { row, anchor }: { row: number; anchor: TableCellAnchor }): Iterable<FormulaCell> {
    let any = false;
    if (side === 'LEFT' || side === 'RIGHT') {
      const cells = this.rows[row]!.filter((other) => side === 'LEFT' ? other.anchor.column < anchor.column : other.anchor.column > anchor.column);
      for (const { cell } of side === 'LEFT' ? cells.reverse() : cells) {
        any = true;
        yield cell;
      }
    } else {
      const step = side === 'ABOVE' ? -1 : 1;
      const from = side === 'ABOVE' ? row - 1 : Math.max(row + anchor.rowspan, this.headers);
      for (let at = from; at >= this.headers && at < this.rows.length; at += step) {
        const cell = this.rows[at]!.find((other) => other.anchor.column <= anchor.column &&
          anchor.column < other.anchor.column + other.anchor.colspan)?.cell;
        if (!cell || cell.story === null) continue;
        any = true;
        yield cell;
      }
    }
    if (!any) throw new FormulaError('no-cells');
  }

  private number(cell: FormulaCell, mixed: boolean) {
    this.spend(1);
    if (cell.story === null) return null;
    const key = `${mixed} ${cell.story}`;
    let number = this.numbers.get(key);
    if (number === undefined) {
      const { text, value } = this.show(cell.story);
      const read = readTableNumber(text, this.language, mixed, value);
      number = read === null || typeof read === 'string' ? read : { value: exactValue(read), decimals: read.decimals };
      this.numbers.set(key, number);
    }
    if (typeof number === 'string') throw new FormulaError(number, described(cell, this.show(cell.story).text));
    return number;
  }

  private partsOf(story: string): readonly FormulaCellPart[] {
    let parts = this.parts.get(story);
    if (!parts) this.parts.set(story, parts = this.read(story));
    return parts;
  }

  /** Whether a cell of the table is {@link writtenOtherwise}, by the results stored in it. */
  private otherwise(): boolean {
    return this.rows.flat().some(({ cell: { story } }) => story !== null && writtenOtherwise(
      this.partsOf(story).map((part) => typeof part === 'string' ? part : part.result).join(''), this.language));
  }

  /** The text of a cell, and its value where one formula makes all its digits. */
  private show(story: string): { text: string; value?: number } {
    const known = this.shown.get(story);
    if (known instanceof FormulaError) throw known;
    if (known !== undefined) return known;
    if (this.reading.has(story)) throw new FormulaError('cycle');
    if (this.reading.size >= MAX_CHAIN) throw new FormulaError('too-complex');
    this.reading.add(story);
    try {
      const parts = this.partsOf(story).map((part): { text: string; value?: number } => {
        if (typeof part === 'string') return { text: part };
        // Its stored result may be that of other values, so nothing is calculated from it.
        if (part.unreadable) throw new FormulaError('unsupported');
        return this.evaluate(story, part.instruction);
      });
      const digits = parts.filter(({ text }) => /\d/.test(latinDigits(text)));
      const shown = { text: parts.map(({ text }) => text).join(''), ...(digits.length === 1 && { value: digits[0]!.value }) };
      this.shown.set(story, shown);
      return shown;
    } catch (error) {
      // The others depend on the formula that is being calculated.
      if (error instanceof FormulaError && error.code !== 'cycle' && error.code !== 'too-complex') this.shown.set(story, error);
      throw error;
    } finally {
      this.reading.delete(story);
    }
  }
}

/** A cell and the start of its text on one line, as an error names it. */
const described = ({ name }: FormulaCell, text: string) =>
  `${name} ${[...text.trim().replace(/\s+/g, ' ')].slice(0, 40).join('')}`;
