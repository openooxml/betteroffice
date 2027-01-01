import type { OfficeDocument } from '@betteroffice/agents';
import type { DocumentArgs, Values } from './args';
import { CliError, usage } from './errors';
import { csv, markdownToText, oneLine, table, type Presentation } from './presentation';

type Workbook = Extract<OfficeDocument, { format: 'xlsx' }>;
type Deck = Extract<OfficeDocument, { format: 'pptx' }>;
type TextDocument = Exclude<OfficeDocument, Workbook>;

function* pages<T>(read: (offset: number) => { items: T[]; nextOffset: number | null }) {
  let offset: number | null = 0;
  while (offset !== null) {
    const page: { items: T[]; nextOffset: number | null } = read(offset);
    yield* page.items;
    offset = page.nextOffset;
  }
}

function* paragraphs(document: TextDocument) {
  yield* pages<{ ref: string; slideId?: string }>(offset => document.list({ offset, limit: 100 }));
}

function* sheets(book: Workbook) {
  yield* pages(offset => book.outline({ offset, limit: 100 }));
}

function* slides(deck: Deck) {
  yield* pages(offset => {
    const page = deck.outline({ offset, limit: 100 });
    return { items: page.slides, nextOffset: page.nextOffset };
  });
}

export function slideAt(deck: Deck, number: number) {
  const slide = number <= deck.overview().slides ? deck.outline({ offset: number - 1, limit: 1 }).slides[0] : undefined;
  if (!slide) usage(`Slide ${number} does not exist.`, 'UNKNOWN_SLIDE');
  return slide;
}

export function sheetReference(reference: string) {
  const bang = reference.lastIndexOf('!');
  const name = bang < 0 ? reference : reference.slice(0, bang);
  const sheet = name.startsWith("'") && name.endsWith("'") ? name.slice(1, -1).replaceAll("''", "'") : name;
  const range = bang < 0 ? undefined : reference.slice(bang + 1);
  if (!sheet || range === '') usage('Supply a sheet name and, after !, an A1 range.');
  return { sheet, range };
}

export function sheetRange(book: Workbook, sheet: string, range?: string) {
  if (range) return range;
  return book.outline({ sheet, limit: 1 }).items[0]?.usedRange ?? 'A1';
}

function outline(document: OfficeDocument): Presentation {
  const { format, version } = document.overview();
  if (document.format === 'docx') {
    const items = [...pages(offset => document.list({ offset, limit: 100, headingsOnly: true }))];
    const direct = (item: typeof items[number]) => `${'  '.repeat(Math.max(0, (item.headingLevel ?? 1) - 1))}${item.ref}  ${oneLine(item.text)}`;
    const human = items.length ? items.map(direct).join('\n') : 'No headings';
    return { json: { format, version, items }, human };
  }
  if (document.format === 'xlsx') {
    const items = [...sheets(document)];
    const human = items.map(sheet => [
      `  ${oneLine(sheet.name)}${sheet.usedRange ? `  ${sheet.usedRange}` : ''}`,
      ...sheet.tables.map(item => `    ${oneLine(item.name)}${item.range ? `  ${item.range}` : ''}`),
    ].join('\n')).join('\n');
    return { json: { format, version, items }, human };
  }

  const items = [...slides(document)];
  const human = items.map(slide => [
    `  slide:${slide.index}  ${oneLine(slide.title)}`.trimEnd(),
    ...slide.shapes.map(shape => `${'  '.repeat(shape.depth + 2)}${oneLine(shape.name)}`),
  ].join('\n')).join('\n');
  return { json: { format, version, items }, human };
}

type TextWindow = { text: string; nextStart: number | null };

export function joinText(read: (start: number) => TextWindow) {
  let start: number | null = 0;
  const chunks: string[] = [];
  while (start !== null) {
    const chunk: TextWindow = read(start);
    chunks.push(chunk.text);
    start = chunk.nextStart;
  }
  return chunks.join('');
}

function readText(document: OfficeDocument, ref: string) {
  return joinText(start => document.read(ref, { start }));
}

function* readCells(book: Workbook, sheet: string, range: string) {
  yield* pages(offset => {
    const page = book.readCells({ sheet, range, offset, limit: 100 });
    return { items: page.cells, nextOffset: page.nextOffset };
  });
}

function cells(book: Workbook, reference: string, asCsv: boolean): Presentation {
  const { sheet, range } = sheetReference(reference);
  const address = sheetRange(book, sheet, range);
  const entries = Array.from(readCells(book, sheet, address), cell => {
    const { ref, a1, truncated } = cell;
    const value = truncated && cell.value.kind === 'text'
      ? { kind: 'text', value: joinText(start => book.read(ref, { start, field: 'value' })) }
      : cell.value;
    const formula = truncated && cell.formula !== null
      ? joinText(start => book.read(ref, { start, field: 'formula' }))
      : cell.formula;
    return { ref, a1, value, formula, displayText: truncated ? readText(book, ref) : cell.displayText };
  });
  const rows = new Map<string, string[]>();
  for (const cell of entries) {
    const row = cell.a1.replace(/^[A-Z]+/i, '');
    const values = rows.get(row) ?? [];
    values.push(cell.displayText);
    rows.set(row, values);
  }
  const lines = [...rows.values()];
  return { json: { format: book.format, sheet, range: address, cells: entries }, human: asCsv ? csv(lines) : table(lines) };
}

function read(document: OfficeDocument, ref: string): Presentation {
  if (document.format === 'xlsx') {
    const { range } = sheetReference(ref);
    if (!range) usage('Supply the sheet and A1 range as SHEET!RANGE.');
    return cells(document, ref, false);
  }
  if (document.format === 'pptx' && /^slide:\d+$/.test(ref)) {
    const number = Number(ref.slice('slide:'.length));
    if (!Number.isSafeInteger(number) || number < 1) usage('Use a positive slide number, such as slide:1.');
    const { id } = slideAt(document, number);
    const text = [...paragraphs(document)].filter(item => item.slideId === id).map(item => readText(document, item.ref)).join('\n');
    return { json: { format: document.format, ref, text }, human: text };
  }
  if (document.format === 'docx' && /^table:\d+$/.test(ref)) {
    const index = Number(ref.slice('table:'.length));
    const entries = [...pages(offset => document.list({ offset, limit: 100 }))].filter(item => item.table?.index === index);
    const target = entries[0]?.table;
    if (!target) throw new CliError('UNKNOWN_REF', `Table ${index} does not exist.`);
    const rows = Array.from({ length: target.rows }, () => Array<string>(target.columns).fill(''));
    for (const entry of entries) {
      const cell = entry.table!;
      if (cell.story !== target.story) continue;
      const row = rows[cell.row - 1];
      const column = cell.column - 1;
      const text = readText(document, entry.ref);
      row[column] = row[column] ? `${row[column]}\n${text}` : text;
    }
    return { json: { format: document.format, ref, rows }, human: table(rows) };
  }
  const text = readText(document, ref);
  return { json: { format: document.format, ref, text }, human: text };
}

async function text(document: OfficeDocument, args: DocumentArgs): Promise<Presentation> {
  const exported = document.format === 'docx'
    ? await document.exportMarkdown({ revisionView: args.values.accepted ? 'accepted' : 'markup' })
    : await document.exportMarkdown();
  if (!exported.ok) throw new CliError(exported.failure.code, exported.failure.message, 1, exported.failure);
  const { markdown } = exported.content;
  const content = args.textFormat === 'txt'
    ? markdownToText(document.format === 'xlsx' ? markdown.replaceAll('<br>', ' ') : markdown)
    : markdown;
  const json = { format: args.textFormat, text: content };
  if (document.format !== 'xlsx') return { json, human: content };
  const { truncated, diagnostics } = exported.content;
  const reason = diagnostics.find(item => item.code === 'truncated')?.message
    ?? diagnostics.find(item => /only part of this sheet|cell limit was reached/.test(item.message))?.message
    ?? 'Workbook exceeds the Markdown export limits.';
  return {
    json: { ...json, truncated, diagnostics },
    human: content,
    warning: truncated ? `output truncated: ${oneLine(reason)}` : undefined,
  };
}

type SearchHit = { ref: string; text: string; line: string; start?: number };

function* literalMatches(document: OfficeDocument, query: string, caseSensitive: boolean, limit: number): Generator<SearchHit> {
  if (document.format === 'xlsx') {
    yield* pages<SearchHit>(offset => {
      const page = document.findReplace({ query, caseSensitive, offset, limit });
      return {
        items: (page.matches ?? []).map(hit => ({ ref: `${hit.sheet}!${hit.a1}`, text: hit.text, line: hit.text })),
        nextOffset: page.nextOffset ?? null,
      };
    });
    return;
  }
  let cursor: string | undefined;
  do {
    const page = document.grep({ query, caseSensitive, limit, cursor });
    for (const hit of page.matches) yield { ref: hit.ref, text: hit.text, line: hit.context, start: hit.start };
    cursor = page.nextCursor ?? undefined;
  } while (cursor);
}

function* searchable(document: OfficeDocument) {
  if (document.format !== 'xlsx') {
    for (const item of paragraphs(document)) yield { ref: item.ref, text: readText(document, item.ref) };
    return;
  }
  for (const sheet of sheets(document)) {
    if (!sheet.usedRange) continue;
    for (const item of readCells(document, sheet.sheetId, sheet.usedRange)) {
      if (item.displayText) yield { ref: item.ref, text: item.truncated ? readText(document, item.ref) : item.displayText };
    }
  }
}

function* regexMatches(document: OfficeDocument, pattern: RegExp): Generator<SearchHit> {
  for (const { ref, text } of searchable(document)) {
    let offset = 0;
    for (const line of text.split('\n')) {
      for (const match of line.matchAll(pattern)) yield { ref, text: match[0], line, start: offset + match.index };
      offset += line.length + 1;
    }
  }
}

function grep(document: OfficeDocument, query: string, max: number, values: Values): Presentation {
  if (!query) usage('Supply a search pattern.');
  let results: Iterable<SearchHit>;
  if (values['fixed-strings'] || !/[.*+?^${}()|[\]\\]/u.test(query)) {
    results = literalMatches(document, query, !values['ignore-case'], Math.min(max, 100));
  } else {
    let pattern: RegExp;
    try {
      pattern = new RegExp(query, values['ignore-case'] ? 'giu' : 'gu');
    } catch {
      usage('Supply a valid regular expression or use -F for literal matching.', 'INVALID_PATTERN');
    }
    results = regexMatches(document, pattern);
  }
  const matches: SearchHit[] = [];
  for (const hit of results) {
    matches.push(hit);
    if (matches.length >= max) break;
  }
  const human = matches.map(hit => `${oneLine(hit.ref)}: ${oneLine(hit.line)}`).join('\n');
  return { json: { format: document.format, matches }, human };
}

function review(document: OfficeDocument): Presentation {
  if (document.format === 'xlsx') usage('Review is available for DOCX and PPTX files.', 'UNSUPPORTED');
  const revisions = document.format === 'docx' ? document.session.listRevisions().map(revision => ({
    id: revision.revisionId, kind: revision.kind, author: revision.author, date: revision.date, text: revision.preview,
  })) : [];
  const listed = document.format === 'docx'
    ? [...pages(offset => document.list({ story: 'comments', offset, limit: 100 }))]
    : [...pages(offset => {
      const { items, nextOffset } = document.list({ story: 'comments', offset, limit: 100 });
      return { nextOffset, items: items.filter(item => 'id' in item) };
    })];
  const comments = listed.map(comment => ({
    id: comment.id, kind: 'comment', author: comment.author, date: comment.date, text: comment.text,
  }));
  const items = [...revisions, ...comments];
  const human = table([['id', 'kind', 'author', 'date', 'text'], ...items.map(item => [item.id, item.kind, item.author, item.date ?? '', item.text])]);
  return { json: { format: document.format, items }, human };
}

async function verify(document: OfficeDocument): Promise<Presentation> {
  if (document.format === 'docx') {
    const report = await document.verify();
    if (report.structure && !report.structure.ok) {
      const problems = report.structure.lost.map(loss => `${loss.part} (${loss.name}, retained ${loss.saved} of ${loss.source})`);
      throw new CliError('VERIFY_FAILED', `Round-trip problems were found in ${problems.join(', ')}.`, 1, report.structure);
    }
    return { json: { ok: true, ...report }, human: 'ok' };
  }
  return { json: { ok: true, ...await document.verify() }, human: 'ok' };
}

export async function readDocument(document: OfficeDocument, args: DocumentArgs, values: Values): Promise<Presentation> {
  const [, operand] = args.operands;
  switch (args.command) {
    case 'outline': return outline(document);
    case 'text': return text(document, args);
    case 'grep': return grep(document, operand, args.max ?? Infinity, values);
    case 'read': return read(document, operand);
    case 'cells': {
      if (document.format !== 'xlsx') usage('cells requires an XLSX file.', 'UNSUPPORTED');
      return cells(document, operand, !!values.csv);
    }
    case 'review': return review(document);
    case 'verify': return verify(document);
    default: throw new Error('Expected a read command.');
  }
}
