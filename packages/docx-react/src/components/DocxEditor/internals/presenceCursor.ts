import type { YrsSession } from '@betteroffice/docx/yrs';

type Cursor = ReturnType<YrsSession['encodeSelection']>;

/** The selection that other peers are shown, and a key that changes with the places it has here or with the two positions sent. */
export function presenceCursor(session: Pick<YrsSession, 'selection' | 'encodeSelection'>): { cursor: Cursor; key: string | null } {
  const selection = session.selection();
  let cursor: Cursor = null;
  try {
    cursor = session.encodeSelection();
  } catch {}
  return { cursor, key: selection ? JSON.stringify([selection.anchor, selection.head, cursor && [...cursor.anchor], cursor && [...cursor.head]]) : null };
}
