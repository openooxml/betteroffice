import { beforeAll, expect, test } from 'bun:test';
import { toBytes } from '../docx/rezip/parts';
import { rezipContainer, unzipContainer } from '../wasm/opc';
import { editorSaveStructureDropped, saveEditorDocument } from './editorSave';
import { createYrsSession, saveYrsDocx, yrsToDocument, type YrsSession } from './index';
import { preloadEngines } from './renderPngTestSupport';

const DEPTH = 2;
type Row = { label: string; ins?: string; del?: string };
const rules = {
  insert: { label: '', ins: 'Alice' },
  acceptIns: ({ label, del }: Row) => [{ label, del }],
  rejectIns: () => [],
  acceptDel: () => [],
  rejectDel: ({ label, ins }: Row) => [{ label, ins }],
  acceptAll: ({ label, del }: Row) => del ? [] : [{ label }],
  rejectAll: ({ label, ins }: Row) => ins ? [] : [{ label }],
};
const starts: Record<string, Row> = {
  plain: { label: 'B' },
  insertion: { label: 'B', ins: 'Alice' },
  deletion: { label: 'B', del: 'Carol' },
  both: { label: 'B', ins: 'Alice', del: 'Carol' },
  same: { label: 'B', ins: 'Alice', del: 'Alice' },
};
const marked = (row: Row) => row.ins || row.del;
type Op = keyof typeof rules | 'deleteAlice' | 'deleteCarol' | 'undo' | 'redo' | 'reopen';
type Step = { op: Op; rows: Row[] };

function* sequences(rows: Row[], path: Step[] = [], undo: Row[][] = [], redo: Row[][] = []): Generator<Step[]> {
  yield path;
  if (path.length === DEPTH) return;
  const edits: Step[] = [];
  if (!path.some(s => s.op === 'insert')) edits.push({ op: 'insert', rows: [rows[0]!, rules.insert, ...rows.slice(1)] });
  const middle = rows.slice(1, -1)[0];
  if (middle) {
    const replace = (op: Op, ...next: Row[]) => edits.push({ op, rows: [rows[0]!, ...next, ...rows.slice(2)] });
    for (const del of ['Alice', 'Carol'] as const) {
      const op = `delete${del}` as const;
      if (!middle.del) replace(op, { ...middle, del });
      // An earlier suggestion stays, so this step changes nothing and undo skips it.
      else yield* sequences(rows, [...path, { op, rows }], undo, redo);
    }
    if (middle.ins) for (const op of ['acceptIns', 'rejectIns'] as const) replace(op, ...rules[op](middle));
    if (middle.del) for (const op of ['acceptDel', 'rejectDel'] as const) replace(op, ...rules[op](middle));
  }
  for (const op of ['acceptAll', 'rejectAll'] as const) {
    if (rows.some(marked)) edits.push({ op, rows: rows.flatMap(rules[op]) });
  }
  for (const edit of edits) yield* sequences(edit.rows, [...path, edit], [...undo, rows]);
  const back = undo.at(-1), forward = redo.at(-1);
  if (back) yield* sequences(back, [...path, { op: 'undo', rows: back }], undo.slice(0, -1), [...redo, rows]);
  if (forward) yield* sequences(forward, [...path, { op: 'redo', rows: forward }], [...undo, rows], redo.slice(0, -1));
  yield* sequences(rows, [...path, { op: 'reopen', rows }]);
}

const main = 'word/document.xml';
const date = '2026-01-07T10:00:00Z';
beforeAll(preloadEngines, 30_000);

function source(rows: Row[]) {
  const paragraph = (label: string) => `<w:p><w:r><w:t>${label}</w:t></w:r></w:p>`;
  const table = rows.map(({ label, ins, del }) => {
    const insertion = ins ? `<w:ins w:id="32" w:author="${ins}" w:date="${date}"/>` : '';
    const deletion = del ? `<w:del w:id="33" w:author="${del}" w:date="${date}"/>` : '';
    const props = ins || del ? `<w:trPr>${insertion}${deletion}</w:trPr>` : '';
    return `<w:tr>${props}<w:tc>${paragraph(label)}</w:tc></w:tr>`;
  }).join('');
  return rezipContainer({
    '[Content_Types].xml': toBytes('<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      `<Override PartName="/${main}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`),
    '_rels/.rels': toBytes('<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${main}"/></Relationships>`),
    [main]: toBytes('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      `${paragraph('Before')}<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>${table}</w:tbl>${paragraph('After')}<w:sectPr/></w:body></w:document>`),
  });
}

type Mark = { author: string; id?: string; revisionId?: number };
type LiveRow = { cells: { story: string }[]; trPr: { trIns?: Mark; trDel?: Mark } };
function liveRows(session: YrsSession) {
  const rows = session.tablePayload('body', 0)!.rows as LiveRow[];
  return rows.map(({ cells, trPr }) => ({ label: session.paragraphs(cells[0]!.story)[0]!.text, trPr }));
}

type Report = (issue: string) => void;
function apply(session: YrsSession, op: Exclude<Op, 'reopen'>, rows: Row[], report: Report) {
  session.addUndoBoundary();
  const first = { story: 'body', tableIndex: 0, row: 0, column: 0 };
  if (op === 'undo' || op === 'redo') {
    if (!session[op]()) report(`${op} refused`);
  } else if (op === 'insert') {
    session.insertRow(first, 'below', { name: 'Alice', date });
  } else if (op === 'acceptAll' || op === 'rejectAll') {
    const body = session.paragraphs('body');
    const start = { paraId: body[0]!.paraId, offset: 0 };
    const end = { paraId: body.at(-1)!.paraId, offset: body.at(-1)!.text.length };
    session[op === 'acceptAll' ? 'acceptChange' : 'rejectChange']({ story: 'body', start, end });
  } else {
    const live = liveRows(session);
    const row = live.findIndex(r => r.label === rows[1]!.label);
    if (row < 0) return report('missing row');
    if (op === 'deleteAlice' || op === 'deleteCarol') {
      const anchor = { ...first, row };
      session.deleteRow({ anchor, head: anchor }, { name: op === 'deleteAlice' ? 'Alice' : 'Carol', date });
    } else {
      const mark = live[row]!.trPr[op.endsWith('Ins') ? 'trIns' : 'trDel'];
      if (!mark) return report(`missing mark for ${op}`);
      session[op.startsWith('accept') ? 'acceptChange' : 'rejectChange']({ revisionId: String(mark.id ?? mark.revisionId) });
    }
  }
}

function checkRows(actual: Row[], rows: Row[], report: Report) {
  if (actual.length !== rows.length) return report(`${actual.length} rows, expected ${rows.length}`);
  const i = rows.findIndex((r, i) => (['label', 'ins', 'del'] as const).some(key => r[key] !== actual[i]![key]));
  if (i >= 0) report(`row ${i + 1} ${JSON.stringify(actual[i])}`);
}
function checkSession(session: YrsSession, rows: Row[], report: Report) {
  const actual = liveRows(session).map(({ label, trPr }) => ({ label, ins: trPr.trIns?.author, del: trPr.trDel?.author }));
  checkRows(actual, rows, report);
  const wanted = rows.flatMap(r => [r.ins && 'trIns/' + r.ins, r.del && 'trDel/' + r.del].filter(Boolean)).sort();
  const revisions = session.listRevisions().map(r => r.kind + '/' + r.author).sort();
  if (String(revisions) !== String(wanted)) report(`revisions [${revisions}]`);
}

function checkXml(part: Uint8Array, rows: Row[], report: Report) {
  const xml = new TextDecoder().decode(part);
  const ids = [...xml.matchAll(/<w:(?:ins|del|moveFrom|moveTo|\w+Change)\b[^>]*>/g)].map(m => /\bw:id="([^"]+)"/.exec(m[0])?.[1]);
  if (ids.includes(undefined) || new Set(ids).size !== ids.length) report(`change ids [${ids}]`);
  const properties: string[] = [];
  const actual = [...xml.matchAll(/<w:tr\b[^>]*>([\s\S]*?)<\/w:tr>/g)].map(([tr], i) => {
    const label = [...tr.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(m => m[1]).join('');
    const props = tr.match(/<w:trPr\b[^>]*>[\s\S]*<\/w:trPr>/)?.[0] ?? '';
    if (rows[i] && marked(rows[i])) properties.push(props.replace(/ w:id="[^"]*"/g, ''));
    const row: Row = { label };
    let depth = 0;
    for (const [tag, close, name] of props.matchAll(/<(\/?)([^\s/>]+)[^>]*>/g)) {
      if (close) { depth--; continue; }
      if (depth === 1 && (name === 'w:ins' || name === 'w:del')) {
        const key = name === 'w:ins' ? 'ins' : 'del';
        if (row[key] || (key === 'ins' && row.del)) report('duplicate or out-of-order mark');
        row[key] = /w:author="([^"]*)"/.exec(tag)?.[1] ?? '?';
      }
      if (!tag.endsWith('/>')) depth++;
    }
    return row;
  });
  checkRows(actual, rows, issue => report('XML ' + issue));
  return JSON.stringify(properties);
}

const save = (session: YrsSession) => saveYrsDocx(session, { updateModifiedDate: false });
async function run(bytes: Uint8Array, initial: Row[], path: Step[]) {
  const issues = new Set<string>();
  let route = 'live', rows = initial;
  const report: Report = issue => issues.add(`${route} ${issue}`);
  let session: YrsSession | undefined;
  async function open(bytes: Uint8Array) {
    session?.destroy();
    session = await createYrsSession({ clientId: 411 });
    session.openDocx(bytes, true);
    session.beginUndoCapture();
    return session;
  }
  try {
    let current = await open(bytes);
    for (const step of [...path, undefined]) {
      route = 'live';
      if (step && step.op !== 'reopen') {
        apply(current, step.op, rows, report);
        rows = step.rows;
        continue;
      }
      checkSession(current, rows, report);
      route = 'minimal';
      const minimal = await save(current);
      route = 'full';
      const projected = yrsToDocument(current, current.materializeDocx()!);
      const full = new Uint8Array(await saveEditorDocument(current, { ...projected, originalBuffer: undefined }, []));
      const saves = [{ bytes: full, structureDropped: editorSaveStructureDropped(current) }, minimal];
      let properties: string | undefined;
      for (const saved of saves) {
        route = saved === minimal ? 'minimal' : 'full';
        if (rows.some(r => r.del) && saved.structureDropped?.some(entry => entry.dropped.includes('w:del'))) report('dropped w:del');
        const part = unzipContainer(saved.bytes)[main]!;
        const props = checkXml(part, rows, report);
        if (properties !== undefined && properties !== props) report('trPr differs from full');
        properties = props;
        route += ' reopened';
        current = await open(saved.bytes);
        checkSession(current, rows, report);
        const again = unzipContainer((await save(current)).bytes)[main]!;
        if (part.length !== again.length || part.some((byte, i) => byte !== again[i])) report('XML bytes changed');
      }
    }
  } catch (error) {
    report(String(error).split('\n')[0]!.slice(0, 100));
  } finally {
    session?.destroy();
  }
  return [...issues].join(', ');
}

for (const [start, middle] of Object.entries(starts)) {
  test(`tracked row pairs from ${start}`, async () => {
    const initial = [{ label: 'A' }, middle, { label: 'C' }];
    const bytes = source(initial);
    const groups = { paired: [] as string[], unpaired: [] as string[] };
    let count = 0;
    for (const path of sequences(initial)) {
      count++;
      const issues = await run(bytes, initial, path);
      const group = (path.at(-1)?.rows ?? initial).some(r => r.ins && r.del) ? 'paired' : 'unpaired';
      if (issues) groups[group].push(`${start}/${group} ${path.map(s => s.op).join(' ') || 'open'}: ${issues}`);
    }
    const failures = [...groups.paired, ...groups.unpaired];
    console.log(`ROWPAIRS ${start} sequences=${count} failed=${failures.length}`);
    expect(failures).toEqual([]);
  }, 120_000);
}
