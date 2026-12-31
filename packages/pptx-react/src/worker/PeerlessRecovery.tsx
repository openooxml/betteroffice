import { useId, useState } from 'react';
import { PptxWorkerEditorDisposedError } from '@betteroffice/pptx/worker';
import { useTranslation } from '../i18n';
import { presentationFailureAction } from '../components/PresentationFailure';
import type { PeerlessPresentation } from './usePeerlessPresentation';

/** Hours and minutes, and the date when it is not today's. */
function timeOf(at: number, lang: string): string {
  const date = new Date(at);
  const time = date.toLocaleTimeString(lang, { hour: 'numeric', minute: '2-digit' });
  return date.toDateString() === new Date().toDateString() ? time
    : `${time} (${date.toLocaleDateString(lang, { dateStyle: 'medium' })})`;
}

/** The name with the time in it, as `Budget 2026-12-31 17-05.pptx`, so that nobody takes the file for the newest. */
function olderName(name: string, at: number): string {
  const [, stem, type = ''] = /^(.*?)(\.\w{1,8})?$/s.exec(name)!;
  const end = ` ${new Date(at).toLocaleString('sv').slice(0, 16).replace(':', '-')}${type}`;
  const encoder = new TextEncoder();
  const room = Math.max(0, 255 - encoder.encode(end).length);
  return new TextDecoder().decode(encoder.encode(stem).subarray(0, room), { stream: true }) + end;
}

function download(bytes: Uint8Array, name: string): void {
  const url = URL.createObjectURL(new Blob([new Uint8Array(bytes)], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
  const link = document.createElement('a');
  link.href = url; link.download = name; link.click(); URL.revokeObjectURL(url);
}

export function PeerlessRecovery({ run, fileName }: {
  run: Pick<PeerlessPresentation, 'recover' | 'lastFile'>; fileName?: string | null;
}) {
  const { t, lang } = useTranslation();
  const noteId = useId();
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState<'worker.recoveryFailed' | 'worker.recoveryIncomplete' | null>(null);
  const [olderAt, setOlderAt] = useState<number>();
  const time = olderAt && timeOf(olderAt, lang);
  const text = note ? t(note) : time && t('worker.recoveryOlder', { time });
  const name = fileName ?? 'presentation-recovery.pptx';
  return <>
    <button type="button" disabled={busy} aria-describedby={text ? noteId : undefined} style={presentationFailureAction} onClick={() => {
      setBusy(true);
      setNote(null);
      void run.recover().then((result) => {
        setOlderAt(undefined);
        download(result.bytes, name);
        if (result.unrecoveredIntents?.length) setNote('worker.recoveryIncomplete');
      }, () => {
        const file = run.lastFile;
        if (!file) setNote('worker.recoveryFailed');
        else if (olderAt) download(file.bytes, olderName(name, file.at));
        else setOlderAt(file.at);
      }).catch((error: unknown) => {
        if (!(error instanceof PptxWorkerEditorDisposedError)) setNote('worker.recoveryFailed');
      }).finally(() => setBusy(false));
    }}>{time ? `${t('worker.recovery')}: ${time}` : t('worker.recovery')}</button>
    {text && <span id={noteId} dir="auto" style={{ maxWidth: 420 }}>{text}</span>}
  </>;
}
