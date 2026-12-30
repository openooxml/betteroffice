import { createYrsSession, saveYrsDocx, type YrsSession } from "@betteroffice/docx/yrs";
import { unzipSync } from "fflate";
import { drinks } from "../heroes/docx/negotiation";

export interface Line {
  text: string;
  /** Text after saving; only for paragraphs that are not the same byte for byte. */
  after?: string;
}

export interface Proof {
  edit: string;
  lines: Line[];
  parts: { total: number; identical: number };
  removed?: number;
}

const PARAGRAPH = /<w:p(?:\s[^>]*?)?(?:\/>|>[\s\S]*?<\/w:p>)/g;
const decoder = new TextDecoder("utf-8", { fatal: true });
const NAMED: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

const plain = (xml: string) =>
  [...xml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(([, text]) => text.replace(/&(\w+);/g, (all, name) => NAMED[name] ?? all)).join("");

const same = (a: Uint8Array, b: Uint8Array | undefined) => !!b && a.length === b.length && a.every((byte, index) => byte === b[index]);

export function compare(before: Uint8Array, after: Uint8Array, live = false): Omit<Proof, "edit"> {
  const [old, next] = [unzipSync(before), unzipSync(after)];
  const split = (files: typeof old) => decoder.decode(files["word/document.xml"]).match(PARAGRAPH) ?? [];
  const [was, is] = [split(old), split(next)];
  if (!was.length || (!live && was.length !== is.length) || [...was, ...is].some((xml) => /<w:p[\s/>]/.test(xml.slice(1)))) {
    throw new Error("Could not match the paragraphs in the two files.");
  }
  const names = Object.keys(old);
  const id = (xml: string) => xml.match(/\bw14:paraId="([^"]+)"/)?.[1];
  const originals = new Map(was.map(xml => [id(xml), xml]));
  const lines = is.map((xml, index) => {
    const source = live ? originals.get(id(xml)) : was[index];
    if (live) originals.delete(id(xml));
    return source === xml ? { text: plain(xml) } : { text: plain(source ?? ""), after: plain(xml) };
  });
  return {
    lines,
    ...(live && { removed: originals.size }),
    parts: { total: names.length, identical: names.filter((name) => same(old[name], next[name])).length },
  };
}

type Edit = (session: YrsSession) => string;

export const reviewSample: Edit = (session) => {
  const changes = [{ find: "EUR 800", replaceWith: "EUR 1,000" }, drinks];
  const result = session.applyEdits({
    expectVersion: session.version(),
    steps: changes.map(({ find, replaceWith }) => ({
      op: "replaceText",
      target: { kind: "search", text: find, within: { kind: "story", story: "body" }, view: "accepted" },
      text: replaceWith,
    } as const)),
  });
  if (!result.ok) throw new Error(result.failure.message);
  if (result.receipts.length !== 2 || !result.applied || result.receipts.some((step) => !step.changed)) {
    throw new Error("Could not change both clauses.");
  }
  return "Changed the fee and the drinks clause";
};

export const addOneWord: Edit = (session) => {
  const read = session.readParagraphs({ view: "accepted", story: "body" });
  const longest = read.ok && read.paragraphs.reduce((a, b) => (b.text.length > a.text.length ? b : a), read.paragraphs[0]);
  if (!longest) throw new Error("There is no paragraph to edit in this file.");
  const result = session.applyEdits({
    expectVersion: session.version(),
    steps: [{ op: "insertText", target: { kind: "paragraph", story: "body", paraId: longest.paraId }, at: "end", text: " Checked." }],
  });
  if (!result.ok) throw new Error(`The editor refused the edit: ${result.failure.message}`);
  return "Added the word “Checked.” to the longest paragraph";
};

export async function prove(bytes: Uint8Array, change: Edit): Promise<Proof> {
  const session = await createYrsSession();
  try {
    session.openDocx(bytes, true);
    const edit = change(session);
    const saved = new Uint8Array((await saveYrsDocx(session)).bytes);
    return { edit, ...compare(bytes, saved) };
  } finally {
    session.destroy();
  }
}
