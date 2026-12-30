import { createYrsSession, saveYrsDocx, type YrsSession } from "@betteroffice/docx/yrs";

export interface Change {
  id: string;
  kind: string;
  author: string;
  date: string;
  text: string;
}

export type Decision = "accept" | "reject";

export async function withDocument<T>(bytes: Uint8Array, work: (session: YrsSession) => T | Promise<T>): Promise<T> {
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, true);
    return await work(session);
  } finally {
    session.destroy();
  }
}

function read(session: YrsSession): Change[] {
  const changes = new Map<string, Change>();
  for (const { revisionId: id, kind, author, date, preview } of session.listRevisions()) {
    const change = changes.get(id);
    if (change) change.text += preview;
    else changes.set(id, { id, kind, author: author ?? "", date: date ?? "", text: preview });
  }
  return [...changes.values()];
}

export const listChanges = (bytes: Uint8Array) => withDocument(bytes, read);

/** Settles every change, or those of one author, and returns the new file. */
export const settle = (bytes: Uint8Array, decision: Decision, author?: string) =>
  withDocument(bytes, async (session) => {
    const chosen = read(session).filter((change) => !author || change.author === author);
    for (const { id } of chosen) {
      if (decision === "accept") session.acceptChange({ revisionId: id });
      else session.rejectChange({ revisionId: id });
    }
    const saved = await saveYrsDocx(session);
    return { bytes: new Uint8Array(saved.bytes), settled: chosen.length, left: read(session) };
  });
