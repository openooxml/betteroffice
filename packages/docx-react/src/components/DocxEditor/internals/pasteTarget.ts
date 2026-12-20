import type { YrsSession } from '@betteroffice/docx/yrs';
import { readSessionVersion } from './layoutProvenance';

export function capturePasteTarget(session: YrsSession | null, documentVersion?: { readonly current: number }) {
  const target = () => {
    const version = readSessionVersion(session);
    if (!session || (version === null && !documentVersion)) return null;
    return JSON.stringify([documentVersion?.current, version, session.selection(), session.cellSelection()]);
  };
  const opened = target();
  return (current: YrsSession | null) => current !== session || opened === null || target() !== opened;
}
