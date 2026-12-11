import { Console } from 'node:console';
import { Writable } from 'node:stream';
import { formatWithOptions } from 'node:util';
import { oneLine } from './presentation';

export const writeStdout = process.stdout.write.bind(process.stdout);
export const writeStderr = process.stderr.write.bind(process.stderr);

export function writeLine(write: (value: string) => unknown, line: string) {
  if (line) write(line.endsWith('\n') ? line : `${line}\n`);
}

export function paint(value: string, style: number, stream: { isTTY?: boolean }, disabled: boolean) {
  return !disabled && process.env.NO_COLOR === undefined && stream.isTTY
    ? `\u001b[${style}m${value}\u001b[0m`
    : value;
}

export async function captureDiagnostics<T>(run: () => Promise<T>, muted: boolean) {
  const { stdout, stderr } = process;
  let lines: string[] | undefined = [];
  let discard = muted;

  const drop = ((_chunk: string | Uint8Array, encoding?: BufferEncoding | (() => void), callback?: () => void) => {
    const done = typeof encoding === 'function' ? encoding : callback;
    if (done) queueMicrotask(done);
    return true;
  }) as typeof stdout.write;
  const sink = new Writable({ write(_chunk, _encoding, done) { done(); } });
  const capture = (line: string) => {
    if (discard) return;
    if (lines) lines.push(line);
    else writeStderr(line);
  };
  const warn = (...values: unknown[]) => {
    if (!discard) capture(`${formatWithOptions({ colors: false }, ...values)}\n`);
  };

  stdout.write = drop;
  stderr.write = drop;
  globalThis.console = Object.assign(new Console({ stdout: sink, colorMode: false }), {
    debug() {},
    log() {},
    info() {},
    warn,
    error: warn,
    write(...values: unknown[]) {
      let size = 0;
      for (const value of values) {
        size += ArrayBuffer.isView(value) || value instanceof ArrayBuffer || value instanceof SharedArrayBuffer
          ? value.byteLength : Buffer.byteLength(String(value));
      }
      return size;
    },
  });
  process.emitWarning = ((warning: string | Error) => {
    const message = typeof warning === 'string' ? warning : warning.message;
    writeLine(capture, oneLine(message));
  }) as typeof process.emitWarning;
  try {
    const result = await run();
    return { result, diagnostics: lines.join('') };
  } catch (error) {
    discard = true;
    throw error;
  } finally {
    lines = undefined;
  }
}
