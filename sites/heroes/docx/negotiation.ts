import type { DocxEditorRef as Editor } from "@betteroffice/docx-react";
import type { DocxEditRequest, YrsSession } from "@betteroffice/docx/yrs";

/** The engine picks an author’s colour by name; this one is blue on the page, like the values the visitor drags. */
export const YOU = "You (the Band)";

export const initial = { fee: 800, sets: 2, minutes: 45 };
export type Field = keyof typeof initial;
export const sets = ["two", "three", "four"];
export const fee = (value: number) => value.toLocaleString("en-US");
const format = { fee, sets: (value: number) => sets[value - 2], minutes: String };
const prefix = { fee: "The Club pays the Band EUR ", sets: "The Band plays ", minutes: "sets of " };

export const drinks = {
  find: "one warm meal and free drinks",
  replaceWith: "one warm meal and two drinks",
  says: "Fine. But two drinks, not free drinks.",
};

export function reply(field: Field, value: number, base: number) {
  if (field === "fee") return value > 800 ? drinks : value < 800 ? {
    find: "The Club may cancel at any time and pays nothing.",
    replaceWith: "The Club may cancel until 14 days before the concert and pays nothing.",
    says: "Then we can cancel up to 14 days before the show.",
  } : null;
  const time = value > base ? "20:00" : "21:00";
  return {
    find: "The first set starts at 20:30.",
    replaceWith: `The first set starts at ${time}.`,
    says: `Then we start at ${time}.`,
  };
}

export type Peer = Editor | YrsSession;
export type Change = { ids: string[]; author: string; paraId: string; find: string; replaceWith: string };
type Revisions = Awaited<ReturnType<Editor["readRevisions"]>>["revisions"];

export function intact(change: Change, revisions: Revisions) {
  const owned = revisions.filter(({ id }) => change.ids.includes(id));
  const sites = owned.flatMap(({ sites }) => sites);
  return owned.length === change.ids.length && owned.every(({ author }) => author === change.author)
    && sites.length === 2 && sites.every(({ range }) => range.story === "body" &&
      range.start.paraId === change.paraId && range.end.paraId === change.paraId)
    && sites.some(({ kind, preview }) => kind === "insertion" && preview === change.replaceWith)
    && sites.some(({ kind, preview }) => kind === "deletion" && preview === change.find);
}

export async function settle(editor: Editor, changes: Change[], accept: boolean) {
  const { revisions } = await editor.readRevisions();
  if (!changes.every(change => intact(change, revisions))) throw new Error("The changes have moved.");
  for (const { ids } of changes) {
    for (const revisionId of ids) {
      const result = await editor.commands.execute(accept ? "reviewAccept" : "reviewReject", { revisionId });
      if (!result.ok || result.status !== "executed") throw new Error("Could not finish the review.");
    }
  }
}

export async function suggest(
  editor: Peer, author: string, find: string, replaceWith: string, before = "", after = "",
): Promise<Change | null> {
  const text = before + find + after;
  const within = { kind: "story", story: "body" } as const;
  const accepted = await editor.findText({ text, within, view: "accepted", limit: 2 });
  const original = await editor.findText({ text, within, view: "original", limit: 2 });
  if (!accepted.ok || !original.ok || accepted.version !== original.version ||
      accepted.matches.length !== 1 || original.matches.length !== 1) return null;
  const range = accepted.matches[0].range;
  const { paraId } = range.start;
  if (original.matches[0].range.start.paraId !== paraId) return null;
  const target = {
    kind: "range", ...range,
    start: { paraId, offset: range.start.offset + before.length },
    end: { paraId, offset: range.end.offset - after.length },
  } as const;
  const request: DocxEditRequest = {
    expectVersion: accepted.version,
    history: author === YOU ? "separate" : "none",
    steps: [{ op: "replaceText", target, expect: { text: find }, text: replaceWith,
      suggest: { author, date: new Date().toISOString() } }],
  };
  // Identical words in both views can still be a deletion followed by an insertion.
  const check = await editor.validateEdits(request);
  if (!check.ok) return null;
  const result = await editor.applyEdits(request);
  if (!result.ok || !result.applied) return null;
  const ids = [...new Set(result.receipts[0].revisionIds)];
  if (!ids.length) throw new Error("Missing revisions.");
  return { ids, author, paraId, find, replaceWith };
}

export function changeValue(editor: Editor, field: Field, base: number, value: number) {
  return suggest(editor, YOU, format[field](base), format[field](value), prefix[field], " ");
}

export async function wasAccepted(editor: Editor, field: Field, change: Change) {
  const found = await editor.findText({
    text: prefix[field] + change.replaceWith + " ",
    within: { kind: "paragraph", story: "body", paraId: change.paraId },
    view: "original",
  });
  return found.ok && found.matches.length === 1;
}
