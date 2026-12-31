import { useEffect, useMemo, useState, type CSSProperties, type ReactNode } from 'react';
import { readInput } from './readInput';

type Request = { pending?: Promise<Uint8Array>; reported?: boolean };
type Result = { request: Request } & ({ bytes: Uint8Array } | { error: Error });

export default function BlobFile({ file, load, legacySyncApi, experimentalWorkerOpen, fallback, onError, Failure, className, style, children }: {
  file: Blob;
  /** Loads the default editor, which starts beside the read when this document will use it. */
  load?: () => Promise<unknown>;
  legacySyncApi?: boolean;
  experimentalWorkerOpen?: boolean;
  fallback?: ReactNode;
  onError?: (error: Error) => void;
  Failure: (props: { kind: 'open'; details: string; className?: string; style?: CSSProperties }) => ReactNode;
  className?: string;
  style?: CSSProperties;
  children: (file: Uint8Array) => ReactNode;
}) {
  useState(() => {
    if (!legacySyncApi && experimentalWorkerOpen !== false) load?.().catch(() => {});
  });
  const request = useMemo<Request>(() => ({}), [file]);
  const [result, setResult] = useState<Result>();
  if (result && result.request !== request) setResult(undefined);
  useEffect(() => {
    let active = true;
    request.pending ??= readInput(file).then((buffer) => new Uint8Array(buffer));
    void request.pending.then((bytes) => {
      if (active) setResult({ request, bytes });
    }, (reason: unknown) => {
      if (!active) return;
      const error = reason instanceof Error || (reason && typeof (reason as Error).message === 'string')
        ? reason as Error : new Error(String(reason));
      setResult({ request, error });
    });
    return () => { active = false; };
  }, [file, request]);
  const error = result?.request === request && 'error' in result ? result.error : undefined;
  useEffect(() => {
    if (!error || request.reported) return;
    request.reported = true;
    try { onError?.(error); } catch {}
  }, [request, error, onError]);
  if (!result || result.request !== request) return fallback ?? null;
  return 'bytes' in result ? children(result.bytes) : <Failure kind="open" details={result.error.message}
    className={className} style={{ position: 'relative', width: '100%', height: '100%', ...style }} />;
}
