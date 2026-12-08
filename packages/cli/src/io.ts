import { randomUUID } from 'node:crypto';
import { constants, linkSync, lstatSync, renameSync, type BigIntStats, type Stats } from 'node:fs';
import { lstat, open, realpath, stat, unlink } from 'node:fs/promises';
import { basename, dirname, extname, join, sep } from 'node:path';
import type { OfficeFormat } from '@betteroffice/agents';
import { CliError, usage } from './errors';

const editsLimit = 8 * 1024 * 1024;

function systemCode(error: unknown) {
  return error instanceof Error && 'code' in error ? error.code : undefined;
}

function fileProblem(error: unknown, path: string, operation: string): never {
  if (error instanceof CliError) throw error;
  const code = systemCode(error);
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

export async function readInput(path: string, { edits = false, inPlace = false } = {}): Promise<{ bytes: Uint8Array; source?: string }> {
  if (path === '-') return { bytes: await collect(process.stdin, edits ? editsLimit : Infinity) };
  try {
    if (inPlace) checkOutputEntry(path, await lstat(path));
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
  const { bytes } = await readInput(path, { edits: true });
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
  let info;
  try {
    info = await lstat(path);
  } catch (error) {
    if (systemCode(error) === 'ENOENT') return undefined;
    throw error;
  }
  checkOutputEntry(path, info);
  return { canonical: await realpath(path), mode: info.mode & 0o777 };
}

function checkOutputEntry(path: string, info: Stats) {
  if (info.isSymbolicLink()) usage(`Output ${JSON.stringify(path)} is a symbolic link. Choose a regular file path.`, 'OUTPUT_SYMLINK');
  if (!info.isFile()) throw new CliError('NOT_A_FILE', `${JSON.stringify(path)} must be a regular file.`);
}

function sameDirectory(left: BigIntStats, right: BigIntStats) {
  return right.isDirectory() && left.dev === right.dev && left.ino === right.ino;
}

function directoryChanged(): never {
  throw new CliError('OUTPUT_DIRECTORY_CHANGED', 'The output directory changed while the command was running.');
}

export async function prepareOutput(
  path: string, source: string | undefined,
  options: { force?: boolean; inPlace?: boolean; render: boolean; format: OfficeFormat; inputPath?: string },
) {
  if (path === '-') return { path };
  try {
    if (path.endsWith('/') || path.endsWith(sep)) throw new CliError('NOT_A_FILE', `${JSON.stringify(path)} must be a regular file.`);
    const existing = await existingOutput(path);
    const sameInput = source !== undefined && existing?.canonical === source;
    if (sameInput && path !== (options.inputPath ?? source)) {
      usage('The output path is an alias of the input. Choose a different output file or use --in-place.', 'OUTPUT_ALIAS');
    }
    if (sameInput && options.render) usage('Choose an output path distinct from the document.', 'OUTPUT_FORMAT');
    const extension = extname(path).toLowerCase();
    const expected = options.render ? '.png' : `.${options.format}`;
    if (extension && extension !== expected && !options.inPlace) usage(`Use a ${expected} output path.`, 'OUTPUT_FORMAT');
    if (existing && !sameInput && !options.force) usage(`Output ${JSON.stringify(path)} already exists. Use --force to overwrite it.`, 'OUTPUT_EXISTS');
    const parent = await realpath(dirname(path));
    const directory = await stat(parent, { bigint: true });
    if (!directory.isDirectory()) throw new CliError('NOT_A_DIRECTORY', 'The output parent must be a directory.');
    return { path: join(parent, basename(path)), mode: existing?.mode, overwrite: !!existing || !!options.force, directory };
  } catch (error) {
    fileProblem(error, path, 'prepare output at');
  }
}

export async function writeOutput(output: Awaited<ReturnType<typeof prepareOutput>>, bytes: Uint8Array) {
  if (!output.directory) throw new Error('Expected file output.');
  const parent = dirname(output.path);
  try {
    const directory = await open(parent, constants.O_RDONLY | constants.O_DIRECTORY);
    try {
      const identity = await directory.stat({ bigint: true });
      if (!sameDirectory(output.directory, identity)) directoryChanged();
      const descriptor = `/proc/self/fd/${directory.fd}`;
      const anchored = process.platform === 'linux' ? await stat(descriptor, { bigint: true }).catch(error => {
        if (systemCode(error) !== 'ENOENT') throw error;
      }) : undefined;
      const base = anchored && sameDirectory(identity, anchored) ? descriptor : parent;
      const temporary = join(base, `.betteroffice-${randomUUID()}.tmp`);
      const target = join(base, basename(output.path));
      const file = await open(temporary, 'wx', output.mode ?? 0o666);
      let renamed = false;
      try {
        try {
          if (output.mode !== undefined) await file.chmod(output.mode);
          await file.writeFile(bytes);
          await file.sync();
        } finally {
          await file.close();
        }
        const current = await stat(parent, { bigint: true }).catch(error => {
          if (systemCode(error) === 'ENOENT') directoryChanged();
          throw error;
        });
        if (!sameDirectory(identity, current)) directoryChanged();
        const existing = lstatSync(target, { throwIfNoEntry: false });
        if (existing?.isSymbolicLink() || existing && output.overwrite) checkOutputEntry(output.path, existing);
        if (output.overwrite) {
          renameSync(temporary, target);
          renamed = true;
        } else {
          try { linkSync(temporary, target); }
          catch (error) {
            if (systemCode(error) !== 'EEXIST') throw error;
            const appeared = lstatSync(target, { throwIfNoEntry: false });
            if (appeared?.isSymbolicLink()) checkOutputEntry(output.path, appeared);
            throw new CliError('OUTPUT_EXISTS', 'The output appeared while the command was running. Use --force to overwrite it.');
          }
        }
      } finally {
        if (!renamed) await unlink(temporary);
      }
    } finally {
      await directory.close();
    }
  } catch (error) {
    fileProblem(error, output.path, 'write');
  }
}

export function nameOf(file: string) {
  return file === '-' ? undefined : basename(file);
}
