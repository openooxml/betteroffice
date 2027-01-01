import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { mkdir, readdir, readFile, readlink, rm, symlink, writeFile } from 'node:fs/promises';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import JSZip from 'jszip';
import type { OfficeDocument } from '@betteroffice/agents';
import { cliEnv } from '../../agents/test/cli-env';
import { commentFixture, fixture } from '../../agents/test/fixture';
import { implicitFontWorkbook, pptxFixture } from '../../agents/test/format-fixtures';
import { scratchDirectory } from '../../../scripts/test-scratch';
import manifest from '../package.json';
import type { DocumentArgs, Values } from '../src/args';
import { prepareOutput, writeOutput } from '../src/io';
import { markdownToText } from '../src/presentation';
import { writeDocument } from '../src/write';

const entry = resolve(import.meta.dir, '../src/cli.ts');
const preload = resolve(import.meta.dir, 'source-preload.ts');
const agentsEntry = JSON.stringify(resolve(import.meta.dir, '../../agents/src/index.ts'));
const native = Reflect.get(globalThis, Symbol.for('betteroffice.testEngine')) === 'native';
const expectedEngine = native ? 'native' : 'wasm';
const pngSignature = '89504e470d0a1a0a';
const timeout = 60_000;

type Settings = { stdin?: Uint8Array; noAgents?: boolean; env?: Record<string, string>; evaluate?: string; auto?: boolean };

function invoke(args: string[], settings: Settings = {}) {
  const result = Bun.spawnSync(
    [process.execPath, '--preload', preload, ...(settings.evaluate ? ['-e', settings.evaluate] : [entry]), ...args],
    {
      env: {
        ...cliEnv(),
        BETTEROFFICE_CLI_TEST_OFFLINE: '1',
        ...(settings.noAgents && { BETTEROFFICE_CLI_TEST_NO_AGENTS: '1' }),
        ...settings.env,
      },
      stdin: settings.stdin,
      stdout: 'pipe',
      stderr: 'pipe',
    },
  );
  const stderr = result.stderr.toString();
  const network = /\nBETTEROFFICE_CLI_TEST_NETWORK_ATTEMPTS=(\d+)\n/.exec(stderr);
  expect(network?.[1], stderr).toBe('0');
  return { code: result.exitCode, stdout: result.stdout.toString(), stderr: stderr.slice(0, network!.index) + stderr.slice(network!.index + network![0].length), bytes: result.stdout };
}

function run(args: string[], settings?: Settings) {
  return invoke(settings?.auto ? args : [...args, '--engine', expectedEngine], settings);
}

function ok(result: ReturnType<typeof run>) {
  expect(result.code, result.stderr).toBe(0);
  return result;
}

function readJson<T>(args: string[], settings?: Settings): T {
  return JSON.parse(ok(run([...args, '--json'], settings)).stdout) as T;
}

function sha256(bytes: Uint8Array) {
  return createHash('sha256').update(bytes).digest('hex');
}

async function withFile(format: string, bytes: Uint8Array, check: (file: string, directory: string) => Promise<void>) {
  const directory = scratchDirectory('betteroffice-cli-test-');
  const file = join(directory, `literal [report]~.${format}`);
  try {
    await writeFile(file, bytes);
    await check(file, directory);
    expect(sha256(await readFile(file))).toBe(sha256(bytes));
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

function edited(args: string[], summary: string) {
  const { stdout, stderr } = ok(run(args));
  expect(stdout).toBe('');
  expect(stderr).toBe(`${summary}\n`);
}

test('plain text keeps a table row on one line and other line breaks', () => {
  expect(markdownToText('| <br>a_b<br>c | d_e<br> | f_g |\n| --- | --- | --- |\n> | h<br><br>i | j |'))
    .toBe('a_b c\td_e\tf_g\n\nh i\tj');
  const nested = '<table>\n<tr><td><p>user_id|user_name|</p><table>\n<tr><td><p>b|c</p></td></tr>\n</table>\n<p>d|e</p></td></tr>\n</table>';
  expect(markdownToText(nested.replaceAll('|', '<br>'))).toBe(nested.replaceAll('|', ' '));
  expect(markdownToText('| **$x$b$y$**<br>1$z$ | a_<br>_b |')).toBe('$x$b$y$ 1$z$\ta_ _b');
  expect(markdownToText('# Title<br>second line\n\n- **Ann**: one<br>two')).toBe('Title\nsecond line\n\nAnn: one\ntwo');
  expect(markdownToText('<table>\n<tr><td>a<br>b</td></tr>\n</table>\n\n<u>First</u><br>Second'))
    .toBe('<table>\n<tr><td>a b</td></tr>\n</table>\n\n<u>First</u>\nSecond');
  expect(markdownToText('| First<br>Second')).toBe('| First\nSecond');
  expect(markdownToText('# First<br/>Second')).toBe('First\nSecond');
  expect(markdownToText('First\vSecond')).toBe('First\vSecond');
});

test('plain text keeps equations as written and shows escaped dollar signs', () => {
  const equation = String.raw`$x_{1}\text{\_}y_{2}=\{4\}\text{ a*b*c}$`;
  expect(markdownToText(String.raw`**Pay** \$5 when ${equation} and $$a\ast b\ast c$$`))
    .toBe(`Pay $5 when ${equation} and ${String.raw`$$a\ast b\ast c$$`}`);
  expect(markdownToText(String.raw`$5 \* _two_ and $6`)).toBe('$5 * two and $6');
  expect(markdownToText(String.raw`$first\_name$, US$**5** and A$, $\\alpha$`))
    .toBe(String.raw`$first_name$, US$5 and A$, $\alpha$`);
  expect(markdownToText(String.raw`a\\$x_{1}+y_{2}$ \$$x_{1}+y_{2}$`)).toBe(String.raw`a\$x_{1}+y_{2}$ $$x_{1}+y_{2}$`);
  expect(markdownToText(String.raw`$\text{A<br>B}$`)).toBe(`${String.raw`$\text{A`}\nB}$`);
});

test('entry import, help and version leave the engine loader untouched', () => {
  const opts = { noAgents: true };
  const eager = invoke([], { ...opts, evaluate: `import ${agentsEntry};` });
  expect(eager.code).toBe(1);
  expect(eager.stderr).toContain('The CLI loaded agents during startup.');
  const entryUrl = JSON.stringify(pathToFileURL(entry).href);
  const imported = ok(invoke([], { ...opts, evaluate: `await import(${entryUrl});` }));
  expect(imported.stdout).toBe('');
  expect(ok(invoke(['--version'], opts)).stdout.trim()).toBe(manifest.version);
  expect(JSON.parse(ok(invoke(['--version', '--json'], opts)).stdout)).toEqual({ version: manifest.version });
  expect(ok(invoke(['-V'], opts)).stdout.trim()).toBe(manifest.version);
  expect(ok(invoke(['--help'], opts)).stdout).toContain('betteroffice <command> [options]');
  for (const command of ['outline', 'text', 'grep', 'read', 'cells', 'review', 'verify', 'replace', 'set', 'edit', 'accept', 'reject', 'render', 'engines', 'help']) {
    expect(ok(invoke([command, '-h'], opts)).stdout).toContain(`Example: betteroffice ${command}`);
  }
  expect(ok(invoke(['help', 'grep'], opts)).stdout).toContain('--max N');
  expect(JSON.parse(ok(invoke(['help', 'grep', '--json'], opts)).stdout)).toEqual({
    command: 'grep',
    usage: 'betteroffice grep <file> <pattern> [options]',
    options: expect.arrayContaining(['--max']),
    examples: ['betteroffice grep budget.xlsx "Total" -i'],
  });
  expect(JSON.parse(ok(invoke(['help', '--json'], opts)).stdout)).toMatchObject({ command: null });
  const missing = invoke(['replace', 'a.docx', 'old', 'new', '--author', '--json'], opts);
  expect(missing.code).toBe(2);
  expect(missing.stderr).not.toMatch(/^\{/);
  const invalid = invoke(['outline', 'a.docx', '--json', '--unrecognized'], opts);
  expect(invalid.code).toBe(2);
  expect(JSON.parse(invalid.stderr)).toMatchObject({ code: 'USAGE' });
}, timeout);

const cases = [
  { format: 'docx', input: fixture, pattern: 'draft', replacement: 'final', summary: 'Replaced 2 occurrences.', text: 'Executive summary', ref: 'table:1', read: 'Table target: approved', render: ['--page', '1'] },
  { format: 'xlsx', input: implicitFontWorkbook, pattern: 'Revenue', replacement: 'Sales Q1', summary: 'Replaced text in 1 cell.', text: 'Revenue', ref: 'Sales!A1:C2', read: 'Revenue', render: ['--sheet', 'Sales', '--range', 'A1:C2', '--scale', '0.5'] },
  { format: 'pptx', input: pptxFixture, pattern: 'Risk', replacement: 'Opportunity', summary: 'Replaced 1 occurrence.', text: 'Revenue', ref: 'slide:1', read: 'Keep this paragraph.', render: ['--slide', '1', '--scale', '0.5'] },
];

for (const sample of cases) {
  test(`${sample.format} reads, edits and renders offline without changing the source`, async () => {
    await withFile(sample.format, await sample.input(), async (file, directory) => {
      const outline = readJson<{ format: string; items: Array<{ ref?: string; id?: string }> }>(['outline', file]);
      expect(outline.format).toBe(sample.format);
      expect(outline.items.length).toBeGreaterThan(0);
      expect(ok(run(['outline', file], { auto: true })).stdout.trim()).not.toBe('');

      const markdown = readJson<{ text: string; format: string }>(['text', file]);
      expect(markdown.format).toBe('md');
      expect(markdown.text).toContain(sample.text);
      expect(ok(run(['text', file], { auto: true })).stdout).toContain(sample.text);
      expect(readJson<{ text: string }>(['text', file, '--format', 'txt']).text).toContain(sample.text);

      const search = readJson<{ matches: Array<{ ref: string; text: string }> }>(['grep', file, sample.pattern.toUpperCase(), '-i', '-F', '--max', '1']);
      expect(search.matches).toHaveLength(1);
      expect(ok(run(['grep', file, sample.pattern])).stdout).toContain(`${search.matches[0].ref}:`);
      expect(ok(run(['read', file, sample.ref])).stdout).toContain(sample.read);
      expect(readJson<object>(['read', file, sample.ref])).toBeDefined();
      expect(readJson<{ ok: boolean }>(['verify', file]).ok).toBe(true);
      expect(ok(run(['verify', file])).stdout.trim()).toBe('ok');

      if (sample.format !== 'xlsx') {
        expect(Array.isArray(readJson<{ items: unknown[] }>(['review', file]).items)).toBe(true);
        expect(ok(run(['review', file])).stdout).toMatch(/id +kind +author +date +text/);
      }

      const replaced = join(directory, `replaced.${sample.format}`);
      edited(['replace', file, sample.pattern, sample.replacement, '--all', '-o', replaced], sample.summary);
      expect(ok(run(['text', replaced])).stdout).toContain(sample.replacement);

      const batch = sample.format === 'docx'
        ? { edits: [{ op: 'insert_paragraphs', after: outline.items[0].ref, paragraphs: [{ text: 'Batch content' }] }] }
        : sample.format === 'xlsx'
          ? { sheet: 'Sales', edits: [{ range: 'A1', values: [['Batch content']] }] }
          : { edits: [{ op: 'add_comment', slide: outline.items[0].id, author: 'Reviewer', text: 'Batch content' }] };
      const edits = join(directory, 'edits.json');
      await writeFile(edits, JSON.stringify(batch));
      const editedFile = join(directory, `edited.${sample.format}`);
      edited(['edit', file, '--edits', edits, '-o', editedFile], 'Applied 1 edit.');
      expect(readJson<{ ok: boolean }>(['verify', editedFile]).ok).toBe(true);
      if (sample.format === 'pptx') expect(ok(run(['review', editedFile])).stdout).toContain('Batch content');
      else expect(ok(run(['text', editedFile])).stdout).toContain('Batch content');

      const image = join(directory, 'preview.png');
      const rendered = ok(run(['render', file, ...sample.render, '-o', image]));
      expect(rendered.stdout).toBe('');
      expect((await readFile(image)).subarray(0, 8).toString('hex')).toBe(pngSignature);
    });
  }, timeout);
}

test('DOCX revisions and comments expose IDs and survive one-at-a-time and all decisions', async () => {
  await withFile('docx', await fixture(), async (file, directory) => {
    const tracked = join(directory, 'tracked.docx');
    edited(['replace', file, 'draft', 'final', '--all', '--track', '--author', 'Legal', '-o', tracked], 'Replaced 2 occurrences with tracked changes.');
    const changes = readJson<{ items: Array<{ id: string; kind: string; author: string }> }>(['review', tracked]).items;
    expect(changes.some(item => item.kind === 'insertion' && item.author === 'Legal')).toBe(true);
    const markup = ok(run(['text', tracked])).stdout;
    const acceptedText = ok(run(['text', tracked, '--accepted'])).stdout;
    expect(markup).toMatch(/<del\b/);
    expect(markup).toMatch(/<ins\b/);
    expect(acceptedText).toContain('final');
    expect(acceptedText).not.toMatch(/<\/?(?:del|ins)\b/);
    expect(markup).not.toBe(acceptedText);
    const one = join(directory, 'one.docx');
    edited(['accept', tracked, '--id', changes[0].id, '-o', one], 'Accepted 1 tracked change.');
    expect(readJson<{ items: Array<{ id: string }> }>(['review', one]).items.some(item => item.id === changes[0].id)).toBe(false);
    const accepted = join(directory, 'accepted.docx');
    const count = new Set(changes.map(change => change.id)).size;
    edited(['accept', tracked, '--all', '-o', accepted], `Accepted ${count} tracked changes.`);
    expect(readJson<{ items: unknown[] }>(['review', accepted]).items).toHaveLength(0);
    expect(ok(run(['text', accepted])).stdout).toContain('final');
    const rejected = join(directory, 'rejected.docx');
    edited(['reject', tracked, '--all', '-o', rejected], `Rejected ${count} tracked changes.`);
    expect(readJson<{ items: unknown[] }>(['review', rejected]).items).toHaveLength(0);
    expect(ok(run(['text', rejected])).stdout).toContain('draft');
    const comments = join(directory, 'comments.docx');
    await writeFile(comments, await commentFixture());
    expect(readJson<{ items: Array<{ kind: string; text: string }> }>(['review', comments]).items)
      .toContainEqual(expect.objectContaining({ kind: 'comment', text: 'Keep this note.' }));
    expect(run(['render', file, '-o', join(directory, 'scaled.png'), '--scale', '2']).code).toBe(2);
    expect(readJson<{ matches: unknown[] }>(['grep', file, 'draf[t]']).matches).toHaveLength(2);
  });
}, timeout);

test('DOCX decisions on all changes pass over those that went with an earlier one', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  const by = 'w:author="Editor" w:date="2026-01-01T10:00:00Z"';
  const mark = (tag: string, id: number, content = '') => `<w:${tag} w:id="${id}" ${by}>${content}</w:${tag}>`;
  const text = (value: string, tag = 't') => `<w:r><w:${tag}>${value}</w:${tag}></w:r>`;
  const row = (content: string, change = '') => `<w:tr><w:trPr>${change}</w:trPr><w:tc><w:tcPr/><w:p>${content}</w:p></w:tc></w:tr>`;
  const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${row(text('Kept row'))}${row(mark('ins', 61, text('Added to the removed row')), mark('del', 60))}${row(mark('del', 63, text('Cut from the added row', 'delText')) + text('Added row'), mark('ins', 62))}</w:tbl><w:p>${mark('ins', 64, text('Last addition'))}</w:p>`;
  zip.file('word/document.xml', xml.replace('<w:sectPr>', () => `${table}<w:sectPr>`));
  await withFile('docx', await zip.generateAsync({ type: 'uint8array' }), async (file, directory) => {
    expect(new Set(readJson<{ items: Array<{ id: string }> }>(['review', file]).items.map(item => item.id)).size).toBe(5);
    for (const [command, summary, kept, gone] of [
      ['accept', 'Accepted 5 tracked changes.', ['Kept row', 'Added row', 'Last addition'], ['removed row', 'Cut from']],
      ['reject', 'Rejected 5 tracked changes.', ['Kept row'], ['removed row', 'added row', 'Added row', 'Last addition']],
    ] as const) {
      const output = join(directory, `${command}.docx`);
      edited([command, file, '--all', '-o', output], summary);
      expect(readJson<{ items: unknown[] }>(['review', output]).items).toHaveLength(0);
      const left = ok(run(['text', output])).stdout;
      for (const words of kept) expect(left).toContain(words);
      for (const words of gone) expect(left).not.toContain(words);
      const unknown = run([command, file, '--id', '99', '-o', join(directory, 'unknown.docx')]);
      expect(unknown.code).toBe(1);
      expect(unknown.stderr).toContain('UNKNOWN_REVISION');
    }
    expect((await readdir(directory)).sort()).toEqual(['accept.docx', 'literal [report]~.docx', 'reject.docx']);
  });
}, timeout);

test('DOCX decisions on all changes go on with what somebody else wrote in a new root of an equation', async () => {
  const zip = await JSZip.loadAsync(await fixture());
  const xml = await zip.file('word/document.xml')!.async('string');
  const mark = (id: number, author: string, content = '') => `<w:ins w:id="${id}" w:author="${author}" w:date="2026-01-01T10:00:00Z">${content}</w:ins>`;
  const letter = (id: number, author: string, value: string) => `<m:r>${mark(id, author, `<m:t>${value}</m:t>`)}</m:r>`;
  const equation = `<w:p><w:r><w:t>Sum </w:t></w:r><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:rad><m:radPr><m:ctrlPr>${mark(71, 'Ada')}</m:ctrlPr></m:radPr><m:deg/><m:e>${letter(72, 'Ada', 'x')}${letter(73, 'Ben', 'y')}</m:e></m:rad></m:oMath></w:p>`;
  zip.file('word/document.xml', xml.replace('<w:sectPr>', () => `${equation}<w:sectPr>`));
  await withFile('docx', await zip.generateAsync({ type: 'uint8array' }), async (file, directory) => {
    const [{ id }] = readJson<{ items: [{ id: string }] }>(['review', file]).items;
    const one = join(directory, 'one.docx');
    edited(['accept', file, '--id', id, '-o', one], 'Accepted 1 tracked change. 1 more is listed now.');
    expect(readJson<{ items: unknown[] }>(['review', one]).items).toHaveLength(1);
    for (const [command, summary, left] of [['accept', 'Accepted 2 tracked changes.', true], ['reject', 'Rejected 1 tracked change.', false]] as const) {
      const output = join(directory, `${command}.docx`);
      edited([command, file, '--all', '-o', output], summary);
      expect(readJson<{ items: unknown[] }>(['review', output]).items).toHaveLength(0);
      const saved = await (await JSZip.loadAsync(await readFile(output))).file('word/document.xml')!.async('string');
      expect(saved).not.toContain('<w:ins');
      expect([saved.includes('<m:t>x</m:t>'), saved.includes('<m:t>y</m:t>')]).toEqual([left, left]);
    }
  });
}, timeout);

test('DOCX decisions on all changes fail when one is refused or still open', async () => {
  const decide = (command: 'accept' | 'reject', settle: (revisionId: string, open: Set<string>) => string[]) => {
    const open = new Set(['1', '2', '3']);
    const change = ({ revisionId }: { revisionId: string }) => ({ revisionIds: settle(revisionId, open) });
    const session = { listRevisions: () => [...open].map(revisionId => ({ revisionId })), acceptChange: change, rejectChange: change };
    const document = { format: 'docx', session, export: async () => new Uint8Array(1) } as unknown as OfficeDocument;
    return writeDocument(document, { command, operands: [] } as unknown as DocumentArgs, { all: true } as Values);
  };
  const missing = (revisionId: string) => new Error(`tracked change "${revisionId}" was not found`);
  for (const command of ['accept', 'reject'] as const) {
    const { summary } = await decide(command, (revisionId, open) => {
      if (!open.delete(revisionId)) throw missing(revisionId);
      open.delete('2');
      return [revisionId];
    });
    expect(summary).toBe(`${command === 'accept' ? 'Accepted' : 'Rejected'} 3 tracked changes.`);
    await expect(decide(command, (revisionId, open) => {
      if (revisionId === '2') throw missing(revisionId);
      open.delete(revisionId);
      return [revisionId];
    })).rejects.toThrow('tracked change "2" was not found');
    await expect(decide(command, (revisionId, open) => {
      open.delete(revisionId);
      if (revisionId === '2') throw new Error('the engine stopped');
      return [revisionId];
    })).rejects.toThrow('the engine stopped');
    await expect(decide(command, (revisionId, open) => {
      if (revisionId !== '2') open.delete(revisionId);
      return [revisionId];
    })).rejects.toThrow(`1 of 3 tracked changes could not be ${command}ed.`);
  }
});

test('XLSX replacement refuses results over the cell edit limit', async () => {
  const tail = 'x'.repeat(16000) + '😀 tail';
  const original = 'cat cat ' + tail;
  const zip = await JSZip.loadAsync(await implicitFontWorkbook());
  const sheet = 'xl/worksheets/sheet1.xml';
  zip.file(sheet, (await zip.file(sheet)!.async('string')).replace('>Item<', `>${original}<`));
  await withFile('xlsx', await zip.generateAsync({ type: 'uint8array' }), async (file, directory) => {
    for (const all of [false, true]) {
      const target = join(directory, `long-${all}.xlsx`);
      const refused = run(['replace', file, 'cat', 'dog', '-o', target, '--json', ...(all ? ['--all'] : [])]);
      expect(refused.code).toBe(1);
      expect(refused.stdout).toBe('');
      expect(JSON.parse(refused.stderr)).toMatchObject({ code: 'EDIT_LIMIT' });
    }
    expect(await readdir(directory)).toEqual(['literal [report]~.xlsx']);
  });
}, timeout);

test('XLSX text reports the engine truncation and quiet suppresses its warning', async () => {
  const zip = await JSZip.loadAsync(await implicitFontWorkbook());
  const sheet = 'xl/worksheets/sheet1.xml';
  zip.file(sheet, (await zip.file(sheet)!.async('string')).replace('</sheetData>', '<row r="201"><c r="A201" t="inlineStr"><is><t>Last row</t></is></c></row></sheetData>'));
  await withFile('xlsx', await zip.generateAsync({ type: 'uint8array' }), async file => {
    const plain = ok(run(['text', file]));
    expect(plain.stdout).not.toContain('Last row');
    expect(plain.stderr.trim().split('\n')).toEqual([expect.stringMatching(/^output truncated: .+/)]);
    expect(readJson<object>(['text', file])).toMatchObject({ truncated: true, diagnostics: expect.arrayContaining([expect.objectContaining({ code: 'markdown-lossy' })]) });
    expect(ok(run(['text', file, '--quiet'])).stderr).toBe('');
  });
}, timeout);

test('XLSX plain text keeps the column names of a table on one line', async () => {
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const zip = await JSZip.loadAsync(await implicitFontWorkbook());
  const sheet = 'xl/worksheets/sheet1.xml';
  const xml = (await zip.file(sheet)!.async('string')).replace('>Item<', '>Sold&#10;item<');
  zip.file(sheet, xml.replace('</worksheet>', `<tableParts count="1"><tablePart xmlns:r="${rels}" r:id="rId1"/></tableParts></worksheet>`));
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${rels}/table" Target="../tables/table1.xml"/></Relationships>`);
  zip.file('xl/tables/table1.xml', `<table xmlns="${main}" id="1" name="Orders" displayName="Orders" ref="A1:C4"><tableColumns count="3"><tableColumn id="1" name="Sold&#10;item"/><tableColumn id="2" name="Revenue"/><tableColumn id="3" name="Cost"/></tableColumns></table>`);
  await withFile('xlsx', await zip.generateAsync({ type: 'uint8array' }), async file => {
    expect(ok(run(['text', file])).stdout).toContain('columns Sold<br>item, Revenue, Cost');
    expect(ok(run(['text', file, '--format', 'txt'])).stdout).toContain('columns Sold item, Revenue, Cost');
  });
}, timeout);

test('XLSX cells, CSV, single-cell formulas and literal values', async () => {
  await withFile('xlsx', await implicitFontWorkbook(), async (file, directory) => {
    const output = readJson<{ cells: Array<{ a1: string; displayText: string }> }>(['cells', file, 'Sales']);
    expect(output.cells.find(cell => cell.a1 === 'B1')?.displayText).toBe('Revenue');
    expect(ok(run(['cells', file, 'Sales!A1:C1', '--csv'])).stdout.trim()).toBe('Item,Revenue,Cost');
    expect(readJson<{ cells: unknown[] }>(['cells', file, 'Sales!A1:C1', '--csv']).cells).toHaveLength(3);
    const target = join(directory, 'set.xlsx');
    edited(['set', file, 'Sales!B4', '=SUM(B2:B3)', '-o', target], 'Set Sales!B4.');
    expect(readJson<{ cells: Array<{ formula: string }> }>(['cells', target, 'Sales!B4']).cells[0].formula).toContain('SUM(B2:B3)');
    edited(['set', target, 'Sales!A1', 'A, "quoted" title', '--in-place'], 'Set Sales!A1.');
    expect(ok(run(['cells', target, 'Sales!A1', '--csv'])).stdout.trim()).toBe('"A, ""quoted"" title"');
    edited(['set', target, 'Sales!A1', 'cat cat', '--in-place'], 'Set Sales!A1.');
    edited(['replace', target, 'cat', 'dog', '--in-place'], 'Replaced text in 1 cell.');
    expect(ok(run(['read', target, 'Sales!A1'])).stdout.trim()).toBe('dog cat');
    edited(['set', target, 'Sales!A1', '\nSold\nitem', '--in-place'], 'Set Sales!A1.');
    expect(ok(run(['text', target])).stdout).toContain('| <br>Sold<br>item | Revenue |');
    expect(ok(run(['text', target, '--format', 'txt'])).stdout).toContain('\tSold item\tRevenue\t');
  });
}, timeout);

test('file output is explicit, guarded, and clean after refusals and failed edits', async () => {
  await withFile('docx', await fixture(), async (file, directory) => {
    const target = join(directory, 'out.docx');
    expect(run(['replace', file, 'draft', 'final']).code).toBe(2);
    const before = await readdir(directory);
    const failed = run(['replace', file, 'absent phrase', 'final', '-o', target, '--json']);
    expect(failed.code).toBe(1);
    expect(failed.stdout).toBe('');
    expect(JSON.parse(failed.stderr).code).toBe('NO_MATCH');
    expect(await readdir(directory)).toEqual(before);

    const otherFormat = run(['replace', file, 'draft', 'final', '-o', join(directory, 'out.xlsx')]);
    expect(otherFormat.code).toBe(2);
    await writeFile(target, 'existing target');
    const collision = run(['replace', file, 'draft', 'final', '-o', target, '--json']);
    expect(collision.code).toBe(2);
    expect(JSON.parse(collision.stderr).code).toBe('OUTPUT_EXISTS');
    expect(await readFile(target, 'utf8')).toBe('existing target');
    edited(['replace', file, 'draft', 'final', '-o', target, '--force'], 'Replaced 1 occurrence.');
    expect(run(['replace', target, 'final', 'done', '-o', target]).code).toBe(2);
    edited(['replace', target, 'final', 'done', '--in-place'], 'Replaced 1 occurrence.');
    expect(ok(run(['grep', target, 'done'])).stdout).toContain('done');

    const link = join(directory, 'linked.docx');
    await symlink(file, link);
    const dangling = join(directory, 'dangling.docx');
    await symlink(join(directory, 'absent.docx'), dangling);
    const jsonSymlink = run(['replace', file, 'draft', 'final', '-o', link, '--force', '--json']);
    expect(jsonSymlink.code).toBe(2);
    expect(jsonSymlink.stdout).toBe('');
    expect(JSON.parse(jsonSymlink.stderr)).toEqual({
      code: 'OUTPUT_SYMLINK',
      message: `Output ${JSON.stringify(link)} is a symbolic link. Choose a regular file path.`,
    });
    for (const args of [
      ['replace', link, 'draft', 'final', '--in-place'],
      ['replace', file, 'draft', 'final', '-o', dangling],
      ['replace', dangling, 'draft', 'final', '--in-place'],
    ]) {
      const refused = run(args);
      expect(refused.code).toBe(2);
      expect(refused.stderr).toMatch(/^[^{].*symbolic link.*\(OUTPUT_SYMLINK\)\n$/i);
    }
    expect(await readlink(link)).toBe(file);
    const alias = join(directory, 'alias');
    await symlink(directory, alias, 'dir');
    const aliased = run(['replace', file, 'draft', 'final', '-o', join(alias, 'literal [report]~.docx'), '--force', '--json']);
    expect(aliased.code).toBe(2);
    expect(JSON.parse(aliased.stderr).code).toBe('OUTPUT_ALIAS');

    const path = join(directory, 'loop.docx');
    await symlink(path, path);
    for (const badPath of [directory, path, join(directory, 'missing.docx')]) {
      const error = run(['outline', badPath]);
      expect(error.code).toBe(1);
      expect(error.stderr.trim().split('\n')).toHaveLength(1);
      expect(error.stderr).not.toContain('Error:');
    }
    const names = await readdir(directory);
    const badBatch = run(['edit', file, '--edits', '-', '-o', join(directory, 'failed.docx'), '--json'], {
      stdin: Buffer.from('{ DO_NOT_ECHO_THIS'),
    });
    expect(badBatch.code).toBe(2);
    expect(JSON.parse(badBatch.stderr)).toEqual({ code: 'INVALID_JSON', message: 'The edit batch must contain valid UTF-8 JSON.' });
    expect(badBatch.stderr).not.toContain('DO_NOT_ECHO_THIS');
    const oversized = run(['edit', file, '--edits', '-', '-o', join(directory, 'huge.docx'), '--json'], {
      stdin: Buffer.alloc(8 * 1024 * 1024 + 1, 0x20),
    });
    expect(oversized.code).toBe(2);
    expect(JSON.parse(oversized.stderr).code).toBe('INPUT_LIMIT');
    expect(await readdir(directory)).toEqual(names);

    const obstructed = join(directory, 'obstructed.docx');
    const prepared = await prepareOutput(obstructed, file, { force: true, render: false, format: 'docx' });
    await mkdir(obstructed);
    const obstructedNames = await readdir(directory);
    await expect(writeOutput(prepared, await readFile(file))).rejects.toThrow();
    expect(await readdir(directory)).toEqual(obstructedNames);

    const collisionPath = join(directory, 'race.docx');
    const contenders = await Promise.all([
      prepareOutput(collisionPath, file, { render: false, format: 'docx' }),
      prepareOutput(collisionPath, file, { render: false, format: 'docx' }),
    ]);
    const racing = await Promise.allSettled(contenders.map((output, index) => writeOutput(output, Buffer.from(String(index)))));
    const winner = racing.findIndex(result => result.status === 'fulfilled');
    expect(winner).toBeGreaterThanOrEqual(0);
    expect(racing[1 - winner]).toMatchObject({ status: 'rejected', reason: { code: 'OUTPUT_EXISTS', exitCode: 1 } });
    expect(await readFile(collisionPath, 'utf8')).toBe(String(winner));
    expect((await readdir(directory)).some(name => name.endsWith('.tmp'))).toBe(false);
  });
}, timeout);

test('file extensions choose the engine, while an explicit format overrides the path', async () => {
  await withFile('DOCX', await fixture(), async (file, directory) => {
    const alias = join(directory, 'bytes.bin');
    await symlink(file, alias);
    expect(readJson<{ format: string }>(['outline', file]).format).toBe('docx');
    expect(readJson<{ format: string }>(['outline', alias, '--format', 'docx']).format).toBe('docx');
    expect(JSON.parse(run(['outline', alias, '--json']).stderr).code).toBe('UNSUPPORTED_FORMAT');
  });
}, timeout);

test('explicit native and WASM requests succeed only when the chosen engine is available', async () => {
  const probe = ok(invoke([], { evaluate: `
    const { engineInfo } = await import(${agentsEntry});
    const available = {};
    for (const engine of ['native', 'wasm']) {
      try { available[engine] = (await engineInfo('docx', engine)).engine; }
      catch (error) {
        if (error.code !== 'ENGINE_UNAVAILABLE') throw error;
        available[engine] = null;
      }
    }
    console.log(JSON.stringify(available));
  ` }));
  const available = JSON.parse(probe.stdout);
  await withFile('docx', await fixture(), async file => {
    for (const engine of ['native', 'wasm']) {
      const requested = invoke(['outline', file, '--json', '--engine', engine]);
      if (available[engine]) {
        expect(available[engine]).toBe(engine);
        expect(JSON.parse(ok(requested).stdout).format).toBe('docx');
      } else {
        expect(requested.code).toBe(1);
        expect(requested.stdout).toBe('');
        expect(JSON.parse(requested.stderr).code).toBe('ENGINE_UNAVAILABLE');
      }
    }
  });
}, timeout);

test('format-specific option errors exit 2 before producing output', async () => {
  for (const sample of cases) {
    await withFile(sample.format, await sample.input(), async (file, directory) => {
      const png = join(directory, 'preview.png');
      for (const scale of ['0.1', '3.01']) {
        expect(run(['render', file, '-o', png, '--scale', scale]).code).toBe(2);
      }
      if (sample.format === 'docx') {
        expect(run(['render', file, '-o', png, '--scale', '1']).code).toBe(2);
      } else {
        expect(run(['text', file, '--accepted']).code).toBe(2);
        expect(run(['replace', file, sample.pattern, sample.replacement, '--track', '-o', join(directory, `changed.${sample.format}`)]).code).toBe(2);
      }
    });
  }
}, timeout);

test('stdin sniffing, binary stdout, structured stderr and TTY handling', async () => {
  const bytes = await fixture();
  expect(readJson<{ format: string }>(['outline', '-'], { stdin: bytes }).format).toBe('docx');
  expect(readJson<{ format: string }>(['text', '-', '--format', 'docx', '--format', 'txt'], { stdin: bytes }).format).toBe('txt');
  const piped = ok(run(['replace', '-', 'draft', 'final', '-o', '-', '--quiet'], { stdin: bytes }));
  expect(piped.stderr).toBe('');
  expect(ok(run(['text', '-'], { stdin: piped.bytes })).stdout).toContain('final');
  const engineInfo = readJson<{ items: Array<{ engine: string; version: string }> }>(['engines']);
  expect(engineInfo.items.map(item => item.engine)).toEqual(Array(3).fill(expectedEngine));
  expect(engineInfo.items.every(item => item.version.length > 0)).toBe(true);
  expect(ok(run(['engines'])).stdout).toMatch(/format +engine +version/);

  await withFile('docx', bytes, async file => {
    const conflict = run(['render', file, '--json', '-o', '-']);
    expect(conflict.code).toBe(2);
    expect(conflict.stdout).toBe('');
    const png = ok(run(['render', file, '--page', '1', '-o', '-', '--quiet']));
    expect(png.bytes.subarray(0, 8).toString('hex')).toBe(pngSignature);

    const args = ['replace', file, 'draft', 'final', '-o', '-', '--engine', expectedEngine];
    const evaluate = (options = args) => `
      const { run } = await import(${JSON.stringify(pathToFileURL(entry).href)});
      Object.defineProperty(process.stdout, 'isTTY', { value: true });
      Object.defineProperty(process.stderr, 'isTTY', { value: true });
      process.exitCode = await run(${JSON.stringify(options)});
    `;
    const tty = invoke([], { evaluate: evaluate() });
    expect(tty.code).toBe(2);
    expect(tty.stdout).toBe('');
    expect(tty.stderr).toContain('\u001b[31mTTY_OUTPUT\u001b[0m');
    expect(invoke([], { evaluate: evaluate(), env: { NO_COLOR: '' } }).stderr).not.toContain('\u001b[');
    expect(invoke([], { evaluate: evaluate([...args, '--no-color']) }).stderr).not.toContain('\u001b[');
  });
}, timeout);

test('only warnings and errors reach plain stderr, and typed failures keep their exact JSON', () => {
  const expression = (args: string[], fail: boolean) => `
    const { run } = await import(${JSON.stringify(pathToFileURL(entry).href)});
    process.exitCode = await run(${JSON.stringify(args)}, async () => ({
      async engineInfo(format) {
        console.debug('debug diagnostic');
        console.log('log diagnostic');
        console.info('info diagnostic');
        console.warn('console warning');
        console.error('console error');
        process.stdout.write('stdout diagnostic\\n');
        process.stderr.write('stderr diagnostic\\n');
        setTimeout(() => {
          console.debug('late debug diagnostic');
          console.log('late log diagnostic');
          console.info('late info diagnostic');
          console.warn('late console warning');
          console.error('late console error');
          process.stdout.write('late stdout diagnostic\\n');
          process.emitWarning('late process warning');
        }, 20);
        ${fail ? "throw Object.assign(new Error('Engine refusal.'), { code: 'REFUSAL', details: { id: 7 } });" : "return { format, engine: 'wasm', version: 'test' };"}
      }
    }));
  `;
  const noisy = ok(invoke([], { evaluate: expression(['engines'], false) }));
  expect(noisy.stdout).toMatch(/^format +engine +version/);
  expect(noisy.stderr).toBe('console warning\nconsole error\n'.repeat(3) + 'late console warning\nlate console error\nlate process warning\n'.repeat(3));
  const json = ok(invoke([], { evaluate: expression(['engines', '--json'], false) }));
  expect(JSON.parse(json.stdout).items).toHaveLength(3);
  expect(json.stderr).toBe('');
  expect(ok(invoke([], { evaluate: expression(['engines', '--quiet'], false) })).stderr).toBe('');
  const failed = invoke([], { evaluate: expression(['engines', '--json'], true) });
  expect(failed.code).toBe(1);
  expect(failed.stdout).toBe('');
  expect(JSON.parse(failed.stderr)).toEqual({ code: 'REFUSAL', message: 'Engine refusal.', details: { id: 7 } });
});
