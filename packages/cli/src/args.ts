import { extname } from 'node:path';
import { parseArgs } from 'node:util';
import type { OfficeFormat } from '@betteroffice/agents';
import { usage } from './errors';

export const formats = ['docx', 'xlsx', 'pptx'] as const;

const commands = {
  outline: ['Read', '<file>', 'Structure: headings / sheets / slides', 'outline report.docx', 1, []],
  text: ['Read', '<file>', 'Markdown (default) or plain text; --format md|txt, --accepted', 'text report.docx > report.md', 1, ['accepted']],
  grep: ['Read', '<file> <pattern>', 'Find text; -i, -F, --max N', 'grep budget.xlsx "Total" -i', 2, ['ignore-case', 'fixed-strings', 'max']],
  read: ['Read', '<file> <ref>', 'One paragraph, table, sheet range or slide', 'read deck.pptx slide:3', 2, []],
  cells: ['Read', '<file> <sheet>[!<range>]', 'Cell values as a table (A1 range); --csv', 'cells budget.xlsx "Q1!A1:D20"', 2, ['csv']],
  review: ['Read', '<file>', 'Tracked changes and comments', 'review contract.docx', 1, []],
  verify: ['Read', '<file>', 'Check the package opens and round-trips', 'verify report.docx', 1, []],
  replace: ['Write', '<file> <find> <with>', 'Replace text; --all, --track --author A', 'replace contract.docx "ACME" "Acme Ltd" --all --track --author Legal -o out.docx', 3, ['all', 'track', 'author']],
  set: ['Write', '<file> <sheet>!<cell> <value>', 'Set one cell (value or =formula)', 'set budget.xlsx "Q1!B4" "=SUM(B1:B3)" --in-place', 3, []],
  edit: ['Write', '<file> --edits <json|->', 'Apply an edit batch (structured data)', 'edit report.docx --edits edits.json -o out.docx', 1, ['edits']],
  accept: ['Write', '<file> [--id ID|--all]', 'Accept tracked changes', 'accept contract.docx --all -o clean.docx', 1, ['id', 'all']],
  reject: ['Write', '<file> [--id ID|--all]', 'Reject tracked changes', 'reject contract.docx --id 1 -o original.docx', 1, ['id', 'all']],
  render: ['Render', '<file> -o out.png', 'Page / sheet range / slide to PNG; --page N | --sheet S --range R | --slide N, --scale', 'render deck.pptx --slide 2 -o slide2.png', 1, ['page', 'sheet', 'range', 'slide', 'scale']],
  engines: ['Info', '', 'Which engine each format would use', 'engines', 0, []],
  help: ['Info', '[command]', 'Show command help', 'help cells', 0, []],
} as const;

export type Command = keyof typeof commands;
const globals = ['output', 'in-place', 'force', 'json', 'engine', 'quiet', 'no-color', 'help', 'version'] as const;
const globalHelp = 'Global: -o/--output PATH  --in-place  --force  --json  --engine native|wasm|auto\n        --quiet  --no-color  -h/--help  -V/--version';
const pipingHelp = 'Use - for a document on stdin. Add --format docx|xlsx|pptx to specify its format. Use -o - for binary output to a pipe.';

const options = {
  output: { type: 'string', short: 'o' },
  'in-place': { type: 'boolean' },
  force: { type: 'boolean' },
  json: { type: 'boolean' },
  engine: { type: 'string' },
  quiet: { type: 'boolean' },
  'no-color': { type: 'boolean' },
  help: { type: 'boolean', short: 'h' },
  version: { type: 'boolean', short: 'V' },
  format: { type: 'string', multiple: true },
  accepted: { type: 'boolean' },
  'ignore-case': { type: 'boolean', short: 'i' },
  'fixed-strings': { type: 'boolean', short: 'F' },
  max: { type: 'string' },
  csv: { type: 'boolean' },
  all: { type: 'boolean' },
  track: { type: 'boolean' },
  author: { type: 'string' },
  edits: { type: 'string' },
  id: { type: 'string' },
  page: { type: 'string' },
  sheet: { type: 'string' },
  range: { type: 'string' },
  slide: { type: 'string' },
  scale: { type: 'string' },
} as const;

function parse(args: string[]) {
  return parseArgs({ args, options, allowPositionals: true, tokens: true });
}

function modes(values: Record<string, unknown>) {
  return { json: values.json === true, quiet: values.quiet === true, noColor: values['no-color'] === true };
}

export function parseOptions(args: string[]) {
  try {
    const parsed = parse(args);
    return { parsed, error: undefined, mode: modes(parsed.values) } as const;
  } catch (error) {
    const { values } = parseArgs({ args, options, allowPositionals: true, strict: false });
    return { parsed: undefined, error: error instanceof Error ? error.message : 'Check the command options.', mode: modes(values) } as const;
  }
}

export type Values = ReturnType<typeof parse>['values'];

export function binaryOutput(command: Command) {
  return ['Write', 'Render'].includes(commands[command][0]);
}

function commandName(value: string): Command {
  if (!Object.hasOwn(commands, value)) usage('Unknown command. Run betteroffice --help for the available commands.');
  return value as Command;
}

export function help(command?: Command) {
  if (command) {
    const [, syntax, description, example] = commands[command];
    return [
      `betteroffice ${command}${syntax ? ` ${syntax}` : ''} [options]`,
      description,
      `Example: betteroffice ${example}`,
      ...(command !== 'engines' && command !== 'help' ? [pipingHelp] : []),
      globalHelp,
    ].join('\n\n');
  }

  const groups = new Map<string, string[]>();
  for (const [name, [group, syntax, description]] of Object.entries(commands)) {
    const rows = groups.get(group) ?? [];
    const invocation = syntax ? `${name} ${syntax}` : name;
    rows.push(`  ${invocation.padEnd(35)}${description}`);
    groups.set(group, rows);
  }
  return [
    'betteroffice <command> [options]',
    ...Array.from(groups, ([group, rows]) => [group === 'Write' ? 'Write (always to -o, or --in-place)' : group, ...rows].join('\n')),
    globalHelp,
    pipingHelp,
    'Example: betteroffice outline report.docx',
  ].join('\n\n');
}

export function helpJson(command?: Command) {
  const entry = command === undefined ? undefined : commands[command];
  const syntax = entry?.[1];
  return {
    command: command ?? null,
    usage: `betteroffice ${command ?? '<command>'}${syntax ? ` ${syntax}` : ''} [options]`,
    options: [...globals, ...(entry?.[5] ?? []), ...(command === 'engines' || command === 'help' ? [] : ['format'])].map(flag => `--${flag}`),
    examples: [`betteroffice ${entry?.[3] ?? 'outline report.docx'}`],
  };
}

export function fileFormat(file: string) {
  const extension = extname(file).slice(1).toLowerCase();
  return formats.find(format => format === extension);
}

function positiveInteger(value: string | undefined, flag: string) {
  if (value === undefined) return undefined;
  const number = Number(value);
  if (!/^\d+$/.test(value) || !Number.isSafeInteger(number) || number < 1) usage(`${flag} requires a positive integer.`);
  return number;
}

export function parseCommand({ values, positionals: [name, ...operands], tokens }: ReturnType<typeof parse>) {
  if (values.version) return { action: 'version' } as const;
  if (!name) {
    if (tokens.length === 0 || values.help) return { action: 'help' } as const;
    usage('Choose a command. Run betteroffice --help for the available commands.');
  }
  const command = commandName(name);
  if (values.help) return { action: 'help', command } as const;
  if (command === 'help') {
    if (operands.length > 1) usage('Supply at most one command to help.');
    return { action: 'help', command: operands[0] === undefined ? undefined : commandName(operands[0]) } as const;
  }
  const [, syntax, , , count, flags] = commands[command];
  const allowed = new Set<string>([...globals, ...flags, ...(command === 'engines' ? [] : ['format'])]);
  for (const token of tokens) {
    if (token.kind === 'option' && !allowed.has(token.name)) usage(`${token.rawName} is unavailable for ${command}.`);
  }
  if (operands.length !== count) usage(`Expected betteroffice ${command}${syntax ? ` ${syntax}` : ''}.`);
  const engine = values.engine ?? 'auto';
  if (engine !== 'auto' && engine !== 'native' && engine !== 'wasm') usage('--engine requires native, wasm, or auto.');
  if (command === 'engines') {
    if (values.output !== undefined || values['in-place'] || values.force) usage('engines writes its result to stdout.');
    return { action: 'engines', engine } as const;
  }

  let format: OfficeFormat | undefined;
  let textFormat: 'md' | 'txt' | undefined;
  for (const value of values.format ?? []) {
    if (command === 'text' && (value === 'md' || value === 'txt') && !textFormat) textFormat = value;
    else if (formats.some(candidate => candidate === value) && !format) format = value as OfficeFormat;
    else usage(command === 'text' ? '--format requires one of md or txt and optionally a document format.' : '--format requires docx, xlsx, or pptx.');
  }
  const [file] = operands;
  if (binaryOutput(command)) {
    if (values.output === undefined && !values['in-place']) usage('Supply -o PATH or --in-place.');
    if (values.output === '' || (values.output !== undefined && values['in-place'])) usage('Choose one output path or --in-place.');
    if (values['in-place'] && (file === '-' || command === 'render')) usage('--in-place requires a document file and a document edit.');
    if (command === 'render' && values.output === '-' && values.json) usage('Choose a PNG file for render with --json.');
    if (values.output === '-' && process.stdout.isTTY) usage('Pipe -o - to a file or another command for binary output.', 'TTY_OUTPUT');
  } else if (values.output !== undefined || values['in-place'] || values.force) {
    usage(`${command} writes its result to stdout.`);
  }

  if (command === 'edit' && (!values.edits || (file === '-' && values.edits === '-'))) usage('Supply --edits PATH or --edits -, and use stdin for at most one input.');
  if ((command === 'accept' || command === 'reject') && (values.id === '' || (values.id !== undefined && values.all))) usage('Choose either --id ID or --all.');
  if (command === 'replace' && (!operands[1] || values.author === '')) usage('Supply nonempty text to find and a nonempty author if specified.');
  const max = positiveInteger(values.max, '--max');
  const page = positiveInteger(values.page, '--page');
  const slide = positiveInteger(values.slide, '--slide');
  const scale = values.scale === undefined ? undefined : Number(values.scale);
  if (scale !== undefined && (!Number.isFinite(scale) || scale < 0.25 || scale > 3)) usage('--scale must be from 0.25 to 3.');
  return { action: 'document', command, operands, values, format, textFormat: textFormat ?? 'md', engine, max, page, slide, scale } as const;
}

export type DocumentArgs = Extract<ReturnType<typeof parseCommand>, { action: 'document' }>;

export function validateDocumentOptions(args: DocumentArgs, format: OfficeFormat) {
  const { command, values, page, slide, scale } = args;
  const { sheet, range } = values;
  if (values.track && format !== 'docx') usage('--track requires a DOCX file.');
  if (values.accepted && format !== 'docx') usage('--accepted requires a DOCX file.');
  if (command === 'render') {
    if (format === 'docx') {
      if (slide !== undefined || sheet !== undefined || range !== undefined) usage('Use --page for DOCX rendering.');
      if (scale !== undefined) usage('--scale is not supported for DOCX.');
    } else if (format === 'pptx') {
      if (page !== undefined || sheet !== undefined || range !== undefined) usage('Use --slide for PPTX rendering.');
    } else {
      if (page !== undefined || slide !== undefined) usage('Use --sheet and --range for XLSX rendering.');
      if (sheet === '' || range === '') usage('Supply a sheet name and an A1 range.');
    }
  }
}
