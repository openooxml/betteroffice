import { useState } from 'react';
import { useTranslation } from '../i18n';
import { presentationFailureAction } from '../components/PresentationFailure';
import type { PeerlessPresentation } from './usePeerlessPresentation';

export function PeerlessRecovery({ run, fileName }: { run: PeerlessPresentation; fileName?: string }) {
  const { t } = useTranslation();
  const [busy, setBusy] = useState(false);
  const [note, setNote] = useState<'worker.recoveryFailed' | 'worker.recoveryIncomplete' | null>(null);
  return <>
    <button type="button" disabled={busy} style={presentationFailureAction} onClick={() => {
      setBusy(true);
      setNote(null);
      void run.recover().then((result) => {
        const url = URL.createObjectURL(new Blob([new Uint8Array(result.bytes)], { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }));
        const link = document.createElement('a');
        link.href = url; link.download = fileName ?? 'presentation-recovery.pptx'; link.click(); URL.revokeObjectURL(url);
        if (result.unrecoveredIntents?.length) setNote('worker.recoveryIncomplete');
      }).catch(() => setNote('worker.recoveryFailed')).finally(() => setBusy(false));
    }}>{t('worker.recovery')}</button>
    {note && <span dir="auto" style={{ maxWidth: 420 }}>{t(note)}</span>}
  </>;
}
