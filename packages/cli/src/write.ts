import type { DocxAgentBatchInput, OfficeDocument, PptxAgentBatch, XlsxScalar } from '@betteroffice/agents';
import type { DocumentArgs, Values } from './args';
import { CliError, usage } from './errors';
import type { EditBatch } from './io';
import { joinText, sheetRange, sheetReference, slideAt } from './read';

type Workbook = Extract<OfficeDocument, { format: 'xlsx' }>;

function unsupported(message: string): never {
  usage(message, 'UNSUPPORTED');
}

function noMatch(): never {
  throw new CliError('NO_MATCH', 'The text to replace was not found.');
}

function replaceCells(book: Workbook, query: string, replacement: string, all: boolean) {
  const found = book.findReplace({ query, caseSensitive: true, limit: 1 });
  if (!found.matches?.length) noMatch();
  const replace = { query, caseSensitive: true, replacement, version: found.version };
  const { sheet, a1 } = found.matches[0];
  if (!all) {
    const { cells: [cell] } = book.readCells({ sheet, range: a1, limit: 1 });
    if (!cell.formula && cell.value.kind === 'text') {
      const text = joinText(start => book.read(cell.ref, { field: 'value', start, length: 16000 }));
      const first = text.indexOf(query);
      if (first >= 0 && text.indexOf(query, first + query.length) >= 0) {
        book.writeRanges({ version: found.version, edits: [{ sheet, range: a1, values: [[text.replace(query, () => replacement)]] }] });
        return 1;
      }
    }
  }
  const receipt = book.findReplace(all ? replace : { ...replace, sheet, range: a1 });
  if (!('replacedCells' in receipt)) throw new Error('Expected an XLSX replacement receipt.');
  return receipt.replacedCells ?? 0;
}

async function replace(document: OfficeDocument, query: string, replacement: string, values: Values) {
  if (document.format === 'xlsx') {
    const count = replaceCells(document, query, replacement, !!values.all);
    return `Replaced text in ${count} cell${count === 1 ? '' : 's'}.`;
  }
  const edits: { match: string; newText: string }[] = [];
  let cursor: string | undefined;
  do {
    const page = document.grep({ query, caseSensitive: true, limit: values.all ? 100 : 1, cursor });
    for (const hit of page.matches) edits.push({ match: hit.match, newText: replacement });
    cursor = page.nextCursor ?? undefined;
  } while (values.all && cursor && edits.length <= 32);
  if (!edits.length) noMatch();
  const proposal = document.propose({ author: values.author ?? 'BetterOffice', edits });
  await document.accept(proposal.id, { tracked: !!values.track });
  return `Replaced ${edits.length} occurrence${edits.length === 1 ? '' : 's'}${values.track ? ' with tracked changes' : ''}.`;
}

function cellValue(input: string): XlsxScalar {
  if (input === '') return null;
  if (/^(?:true|false)$/i.test(input)) return input.toLowerCase() === 'true';
  if (/^[+-]?(?:0|[1-9]\d*)(?:\.\d+)?(?:e[+-]?\d+)?$/i.test(input) && Number.isFinite(Number(input))) return Number(input);
  return input;
}

function set(book: Workbook, reference: string, input: string) {
  const { sheet, range } = sheetReference(reference);
  if (!range || !/^\$?[a-z]{1,3}\$?[1-9]\d*$/i.test(range)) usage('Supply one cell as SHEET!CELL.');
  const edit = input.startsWith('=')
    ? { sheet, range, formulas: [[input]] }
    : { sheet, range, values: [[cellValue(input)]] };
  book.writeRanges({ version: book.overview().version, edits: [edit] });
  return `Set ${reference}.`;
}

async function edit(document: OfficeDocument, batch: EditBatch) {
  if (document.format === 'docx') {
    await document.edit({ ...batch, version: document.overview().version } as DocxAgentBatchInput);
  } else if (document.format === 'pptx') {
    await document.edit({ ...batch, version: document.overview().version } as PptxAgentBatch);
  } else {
    document.writeRanges({ ...batch, version: document.overview().version } as Parameters<Workbook['writeRanges']>[0]);
  }
  return `Applied ${batch.edits.length} edit${batch.edits.length === 1 ? '' : 's'}.`;
}

function decide(document: OfficeDocument, command: 'accept' | 'reject', id?: string) {
  if (document.format !== 'docx') unsupported('Accepting and rejecting tracked changes requires a DOCX file.');
  const { session } = document;
  const listed = () => new Set(session.listRevisions().map(revision => revision.revisionId));
  const pending = listed();
  if (id !== undefined && !pending.has(id)) throw new CliError('UNKNOWN_REVISION', 'Choose a tracked change ID from review.');
  const chosen = id === undefined ? [...pending] : [id];
  const resolved = new Set<string>();
  const decideOne = (revisionId: string) => {
    try {
      const result = command === 'accept' ? session.acceptChange({ revisionId }) : session.rejectChange({ revisionId });
      for (const changed of result.revisionIds) resolved.add(changed);
    } catch (error) {
      // Text or a row that an earlier change removed takes its own changes along.
      const left = listed();
      const message = error instanceof Error ? error.message : String(error);
      if (left.has(revisionId) || !/^tracked change ".*" was not found$/.test(message)) throw error;
      for (const gone of pending) if (!left.has(gone)) resolved.add(gone);
    }
  };
  for (const revisionId of chosen) {
    if (!resolved.has(revisionId)) decideOne(revisionId);
    if (id !== undefined || revisionId !== chosen.at(-1)) continue;
    // What somebody else wrote in a new fraction of an equation is listed once that one is decided.
    for (const next of listed()) {
      if (pending.has(next)) continue;
      pending.add(next);
      chosen.push(next);
    }
  }
  const left = listed();
  const undecided = chosen.filter(revisionId => left.has(revisionId)).length;
  if (undecided) throw new CliError('FAILED', `${undecided} of ${chosen.length} tracked changes could not be ${command}ed.`);
  const more = [...left].filter(revisionId => !pending.has(revisionId)).length;
  return `${command === 'accept' ? 'Accepted' : 'Rejected'} ${resolved.size} tracked change${resolved.size === 1 ? '' : 's'}.${more ? ` ${more} more ${more === 1 ? 'is' : 'are'} listed now.` : ''}`;
}

async function render(document: OfficeDocument, args: DocumentArgs, values: Values) {
  const { page, slide, scale } = args;
  const { sheet, range } = values;
  if (document.format === 'docx') {
    return document.render(page ?? 1);
  }
  if (document.format === 'pptx') {
    return document.preview(slideAt(document, slide ?? 1).id, { scale });
  }

  const target = sheet ?? document.list({ limit: 1 }).items[0]?.name;
  if (!target) throw new CliError('UNKNOWN_SHEET', 'Choose a sheet to render.');
  return document.previewRange({ sheet: target, range: sheetRange(document, target, range), scale });
}

export async function writeDocument(document: OfficeDocument, args: DocumentArgs, values: Values, batch?: EditBatch) {
  const [, operand, value] = args.operands;
  let summary: string;
  switch (args.command) {
    case 'replace':
      summary = await replace(document, operand, value, values);
      break;
    case 'set':
      if (document.format !== 'xlsx') unsupported('set requires an XLSX file.');
      summary = set(document, operand, value);
      break;
    case 'edit':
      summary = await edit(document, batch!);
      break;
    case 'accept':
    case 'reject':
      summary = decide(document, args.command, values.id);
      break;
    case 'render': {
      const { png, warnings } = await render(document, args, values);
      return { bytes: png, warnings, summary: undefined };
    }
    default:
      throw new Error('Expected a write command.');
  }
  return { bytes: await document.export(), summary, warnings: [] };
}
