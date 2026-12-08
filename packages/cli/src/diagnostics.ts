import { Console } from 'node:console';
import { Writable } from 'node:stream';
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

export async function captureDiagnostics<T>(run: () => Promise<T>, quiet: boolean) {
  const { stdout, stderr } = process;
  let chunks: Buffer[] | undefined = [];
  let discard = quiet;

  const capture = ((chunk: string | Uint8Array, encoding?: BufferEncoding | (() => void), callback?: () => void) => {
    const done = typeof encoding === 'function' ? encoding : callback;
    if (!discard) {
      const bytes = typeof chunk === 'string' ? Buffer.from(chunk, typeof encoding === 'string' ? encoding : undefined) : Buffer.from(chunk);
      if (!chunks) return writeStderr(bytes, done);
      chunks.push(bytes);
    }
    if (done) queueMicrotask(done);
    return true;
  }) as typeof stdout.write;
  const sink = new Writable({ write(chunk: Buffer, _encoding, done) { capture(chunk); done(); } });

  stdout.write = capture;
  stderr.write = capture;
  globalThis.console = Object.assign(new Console({ stdout: sink, stderr: sink, colorMode: false }), {
    write(...values: unknown[]) {
      let size = 0;
      for (const value of values) {
        const bytes = ArrayBuffer.isView(value) ? Buffer.from(value.buffer, value.byteOffset, value.byteLength)
          : value instanceof ArrayBuffer || value instanceof SharedArrayBuffer ? Buffer.from(value)
          : Buffer.from(String(value));
        capture(bytes);
        size += bytes.byteLength;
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
    return { result, diagnostics: Buffer.concat(chunks).toString('utf8') };
  } catch (error) {
    discard = true;
    throw error;
  } finally {
    chunks = undefined;
  }
}
