import { randomUUID } from 'node:crypto';
import { lstat, open, realpath, rename, stat, unlink } from 'node:fs/promises';
import { basename, dirname, extname, join, sep } from 'node:path';
import type { OfficeFormat } from '@betteroffice/agents';
import { CliError, usage } from './errors';

const editsLimit = 8 * 1024 * 1024;

function fileProblem(error: unknown, path: string, operation: string): never {
  if (error instanceof CliError) throw error;
  const code = error instanceof Error && 'code' in error ? error.code : undefined;
  const name = JSON.stringify(path);
  if (code === 'ENOENT') throw new CliError('FILE_NOT_FOUND', `Cannot find ${name}.`);
  if (code === 'ENOTDIR') throw new CliError('NOT_A_DIRECTORY', `A directory in ${name} could not be opened.`);
  if (code === 'ELOOP') throw new CliError('SYMLINK_LOOP', `A symbolic link loop prevents access to ${name}.`);
  if (code === 'EACCES' || code === 'EPERM') throw new CliError('ACCESS_DENIED', `Permission denied for ${name}.`);
  throw new CliError('FILE_ERROR', `Cannot ${operation} ${name}.`);
}

async function collect(stream: AsyncIterable<Uint8Array>, limit: number) {
  const chunks: Uint8Array[] = [];
  let length = 0;
  for await (const chunk of stream) {
    length += chunk.byteLength;
    if (length > limit) usage('The edit batch exceeds 8 MiB.', 'INPUT_LIMIT');
    chunks.push(chunk);
  }
  return Buffer.concat(chunks, length);
}

export async function readInput(path: string, edits = false): Promise<{ bytes: Uint8Array; source?: string }> {
  if (path === '-') return { bytes: await collect(process.stdin, edits ? editsLimit : Infinity) };
  try {
    const source = await realpath(path);
    const info = await stat(source);
    if (!info.isFile()) throw new CliError('NOT_A_FILE', `${JSON.stringify(path)} must be a regular file.`);
    const file = await open(source, 'r');
    try {
      if (edits && info.size > editsLimit) usage('The edit batch exceeds 8 MiB.', 'INPUT_LIMIT');
      const bytes = edits ? await collect(file.createReadStream({ autoClose: false }), editsLimit) : await file.readFile();
      return { bytes, source };
    } finally {
      await file.close();
    }
  } catch (error) {
    fileProblem(error, path, 'read');
  }
}

export type EditBatch = Record<string, unknown> & { edits: unknown[] };

export async function readBatch(path: string): Promise<EditBatch> {
  const { bytes } = await readInput(path, true);
  let batch: unknown;
  try {
    batch = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes));
  } catch {
    usage('The edit batch must contain valid UTF-8 JSON.', 'INVALID_JSON');
  }
  if (Array.isArray(batch)) return { edits: batch };
  if (batch && typeof batch === 'object' && Array.isArray(Reflect.get(batch, 'edits'))) return batch as EditBatch;
  usage('The edit batch must contain an edits array.', 'INVALID_BATCH');
}

async function existingOutput(path: string) {
  try {
    await lstat(path);
  } catch (error) {
    if (error instanceof Error && 'code' in error && error.code === 'ENOENT') return undefined;
    throw error;
  }
  const canonical = await realpath(path);
  const info = await stat(canonical);
  if (!info.isFile()) throw new CliError('NOT_A_FILE', `${JSON.stringify(path)} must be a regular file.`);
  return { canonical, mode: info.mode & 0o777 };
}

export async function prepareOutput(
  path: string, source: string | undefined,
  options: { force?: boolean; inPlace?: boolean; render: boolean; format: OfficeFormat },
) {
  if (path === '-') return { path };
  try {
    if (path.endsWith('/') || path.endsWith(sep)) throw new CliError('NOT_A_FILE', `${JSON.stringify(path)} must be a regular file.`);
    const existing = await existingOutput(path);
    const sameInput = existing !== undefined && existing.canonical === source;
    if (sameInput && options.render) usage('Choose an output path distinct from the document.', 'OUTPUT_FORMAT');
    const extension = extname(path).toLowerCase();
    const expected = options.render ? '.png' : `.${options.format}`;
    if (extension && extension !== expected && !options.inPlace) usage(`Use a ${expected} output path.`, 'OUTPUT_FORMAT');
    if (existing && !sameInput && !options.force) usage(`Output ${JSON.stringify(path)} already exists. Use --force to overwrite it.`, 'OUTPUT_EXISTS');
    const parent = await realpath(dirname(path));
    if (!(await stat(parent)).isDirectory()) throw new CliError('NOT_A_DIRECTORY', 'The output parent must be a directory.');
    const destination = sameInput ? existing.canonical : join(parent, basename(path));
    return { path: destination, mode: existing?.mode, overwrite: !!existing || !!options.force };
  } catch (error) {
    fileProblem(error, path, 'prepare output at');
  }
}

export async function writeOutput(output: Awaited<ReturnType<typeof prepareOutput>>, bytes: Uint8Array) {
  const temporary = join(dirname(output.path), `.betteroffice-${randomUUID()}.tmp`);
  let created = false;
  try {
    const file = await open(temporary, 'wx', output.mode ?? 0o666);
    created = true;
    try {
      if (output.mode !== undefined) await file.chmod(output.mode);
      await file.writeFile(bytes);
      await file.sync();
    } finally {
      await file.close();
    }
    if (!output.overwrite && await existingOutput(output.path)) usage('The output appeared while the command was running. Use --force to overwrite it.', 'OUTPUT_EXISTS');
    await rename(temporary, output.path);
    created = false;
  } catch (error) {
    fileProblem(error, output.path, 'write');
  } finally {
    if (created) await unlink(temporary);
  }
}

export function nameOf(file: string) {
  return file === '-' ? undefined : basename(file);
}
