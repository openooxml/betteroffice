import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { mkdir, mkdtemp, readdir, readFile, rm, symlink, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';
import { cliEnv } from '../../agents/test/cli-env';
import { commentFixture, fixture } from '../../agents/test/fixture';
import { implicitFontWorkbook, pptxFixture } from '../../agents/test/format-fixtures';
import manifest from '../package.json';
import { prepareOutput, writeOutput } from '../src/io';

const entry = resolve(import.meta.dir, '../src/cli.ts');
const preload = resolve(import.meta.dir, 'source-preload.ts');
const native = Reflect.get(globalThis, Symbol.for('betteroffice.testEngine')) === 'native';
const expectedEngine = native ? 'native' : 'wasm';
const pngSignature = '89504e470d0a1a0a';
const timeout = 60_000;

type Settings = { stdin?: Uint8Array; noAgents?: boolean; env?: Record<string, string>; evaluate?: string };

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
  return { code: result.exitCode, stdout: result.stdout.toString(), stderr: result.stderr.toString(), bytes: result.stdout };
}

function run(args: string[], settings?: Settings) {
  return invoke([...args, '--engine', expectedEngine], settings);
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
  const directory = await mkdtemp(join(tmpdir(), 'betteroffice-cli-test-'));
  const file = join(directory, `literal [report]~.${format}`);
  try {
    await writeFile(file, bytes);
    await check(file, directory);
    expect(sha256(await readFile(file))).toBe(sha256(bytes));
  } finally {
    await rm(directory, { recursive: true, force: true });
  }
}

function edited(args: string[], settings?: Settings) {
  const { stdout, stderr } = ok(run(args, settings));
  expect(stdout).toBe('');
  expect(stderr.trim().split('\n')).toHaveLength(1);
}

test('entry import, help and version leave the engine loader untouched', () => {
  const opts = { noAgents: true };
  const entryUrl = JSON.stringify(pathToFileURL(entry).href);
  const imported = ok(invoke([], { ...opts, evaluate: `await import(${entryUrl});` }));
  expect(imported.stdout).toBe('');
  expect(ok(invoke(['--version'], opts)).stdout.trim()).toBe(manifest.version);
  expect(ok(invoke(['-V'], opts)).stdout.trim()).toBe(manifest.version);
  expect(ok(invoke(['--help'], opts)).stdout).toContain('betteroffice <command> [options]');
  for (const command of ['outline', 'text', 'grep', 'read', 'cells', 'review', 'verify', 'replace', 'set', 'edit', 'accept', 'reject', 'render', 'engines', 'help']) {
    expect(ok(invoke([command, '-h'], opts)).stdout).toContain(`Example: betteroffice ${command}`);
  }
  expect(ok(invoke(['help', 'grep'], opts)).stdout).toContain('--max N');
}, timeout);

const cases = [
  { format: 'docx', input: fixture, pattern: 'draft', replacement: 'final', text: 'Executive summary', ref: 'table:1', read: 'Table target: approved', render: ['--page', '1'] },
  { format: 'xlsx', input: implicitFontWorkbook, pattern: 'Revenue', replacement: 'Sales Q1', text: 'Revenue', ref: 'Sales!A1:C2', read: 'Revenue', render: ['--sheet', 'Sales', '--range', 'A1:C2', '--scale', '0.5'] },
  { format: 'pptx', input: pptxFixture, pattern: 'Risk', replacement: 'Opportunity', text: 'Revenue', ref: 'slide:1', read: 'Keep this paragraph.', render: ['--slide', '1', '--scale', '0.5'] },
];

for (const sample of cases) {
  test(`${sample.format} reads, edits and renders offline without changing the source`, async () => {
    await withFile(sample.format, await sample.input(), async (file, directory) => {
      const outline = readJson<{ format: string; items: Array<{ ref?: string; id?: string }> }>(['outline', file]);
      expect(outline.format).toBe(sample.format);
      expect(outline.items.length).toBeGreaterThan(0);
      expect(ok(run(['outline', file])).stdout.trim()).not.toBe('');

      const markdown = readJson<{ text: string; format: string }>(['text', file]);
      expect(markdown.format).toBe('md');
      expect(markdown.text).toContain(sample.text);
      expect(ok(run(['text', file])).stdout).toContain(sample.text);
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
      edited(['replace', file, sample.pattern, sample.replacement, '--all', '-o', replaced]);
      expect(ok(run(['text', replaced])).stdout).toContain(sample.replacement);

      const batch = sample.format === 'docx'
        ? { edits: [{ op: 'insert_paragraphs', after: outline.items[0].ref, paragraphs: [{ text: 'Batch content' }] }] }
        : sample.format === 'xlsx'
          ? { sheet: 'Sales', edits: [{ range: 'A1', values: [['Batch content']] }] }
          : { edits: [{ op: 'add_comment', slide: outline.items[0].id, author: 'Reviewer', text: 'Batch content' }] };
      const edits = join(directory, 'edits.json');
      await writeFile(edits, JSON.stringify(batch));
      const editedFile = join(directory, `edited.${sample.format}`);
      edited(['edit', file, '--edits', edits, '-o', editedFile]);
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
    edited(['replace', file, 'draft', 'final', '--all', '--track', '--author', 'Legal', '-o', tracked]);
    const changes = readJson<{ items: Array<{ id: string; kind: string; author: string }> }>(['review', tracked]).items;
    expect(changes.some(item => item.kind === 'insertion' && item.author === 'Legal')).toBe(true);
    expect(ok(run(['text', tracked, '--accepted'])).stdout).toContain('final');
    const one = join(directory, 'one.docx');
    edited(['accept', tracked, '--id', changes[0].id, '-o', one]);
    expect(readJson<{ items: Array<{ id: string }> }>(['review', one]).items.some(item => item.id === changes[0].id)).toBe(false);
    const accepted = join(directory, 'accepted.docx');
    edited(['accept', tracked, '--all', '-o', accepted]);
    expect(readJson<{ items: unknown[] }>(['review', accepted]).items).toHaveLength(0);
    expect(ok(run(['text', accepted])).stdout).toContain('final');
    const rejected = join(directory, 'rejected.docx');
    edited(['reject', tracked, '--all', '-o', rejected]);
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

test('XLSX cells, CSV, single-cell formulas and literal values', async () => {
  await withFile('xlsx', await implicitFontWorkbook(), async (file, directory) => {
    const output = readJson<{ cells: Array<{ a1: string; displayText: string }> }>(['cells', file, 'Sales']);
    expect(output.cells.find(cell => cell.a1 === 'B1')?.displayText).toBe('Revenue');
    expect(ok(run(['cells', file, 'Sales!A1:C1', '--csv'])).stdout.trim()).toBe('Item,Revenue,Cost');
    expect(readJson<{ cells: unknown[] }>(['cells', file, 'Sales!A1:C1', '--csv']).cells).toHaveLength(3);
    const target = join(directory, 'set.xlsx');
    edited(['set', file, 'Sales!B4', '=SUM(B2:B3)', '-o', target]);
    expect(readJson<{ cells: Array<{ formula: string }> }>(['cells', target, 'Sales!B4']).cells[0].formula).toContain('SUM(B2:B3)');
    edited(['set', target, 'Sales!A1', 'A, "quoted" title', '--in-place']);
    expect(ok(run(['cells', target, 'Sales!A1', '--csv'])).stdout.trim()).toBe('"A, ""quoted"" title"');
    edited(['set', target, 'Sales!A1', 'cat cat', '--in-place']);
    edited(['replace', target, 'cat', 'dog', '--in-place']);
    expect(ok(run(['read', target, 'Sales!A1'])).stdout.trim()).toBe('dog cat');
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
    edited(['replace', file, 'draft', 'final', '-o', target, '--force']);
    edited(['replace', target, 'final', 'done', '-o', target]);
    expect(ok(run(['grep', target, 'done'])).stdout).toContain('done');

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
  });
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

test('library console and stdout are diverted and typed failures keep their exact JSON', () => {
  const expression = (args: string[], fail: boolean) => `
    const { run } = await import(${JSON.stringify(pathToFileURL(entry).href)});
    process.exitCode = await run(${JSON.stringify(args)}, async () => ({
      async engineInfo(format) {
        console.log('console diagnostic');
        process.stdout.write('stdout diagnostic\\n');
        ${fail ? "throw Object.assign(new Error('Engine refusal.'), { code: 'REFUSAL', details: { id: 7 } });" : "return { format, engine: 'wasm', version: 'test' };"}
      }
    }));
  `;
  const noisy = ok(invoke([], { evaluate: expression(['engines', '--json'], false) }));
  expect(JSON.parse(noisy.stdout).items).toHaveLength(3);
  expect(noisy.stderr).toContain('console diagnostic');
  expect(noisy.stderr).toContain('stdout diagnostic');
  expect(ok(invoke([], { evaluate: expression(['engines', '--json', '--quiet'], false) })).stderr).toBe('');
  const failed = invoke([], { evaluate: expression(['engines', '--json'], true) });
  expect(failed.code).toBe(1);
  expect(failed.stdout).toBe('');
  expect(JSON.parse(failed.stderr)).toEqual({ code: 'REFUSAL', message: 'Engine refusal.', details: { id: 7 } });
});
