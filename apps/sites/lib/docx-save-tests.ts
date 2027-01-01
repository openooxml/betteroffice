import { parseDocx, repackDocx } from "@betteroffice/docx";
import { createYrsSession, saveYrsDocx } from "@betteroffice/docx/yrs";
import { strFromU8, unzipSync } from "fflate";
import { addOneWord } from "./docx-proof";

export interface Way {
  /** Elements of the text part that the saved file has fewer of, by name. */
  missing: [name: string, before: number, after: number][];
  parts: { total: number; identical: number };
}

export interface SaveTest {
  elements: number;
  editor: Way;
  model: Way;
}

const TEXT = "word/document.xml";

function count(xml: string): Map<string, number> {
  const counts = new Map<string, number>();
  for (const [, name] of xml.matchAll(/<([A-Za-z_][\w:.-]*)/g)) counts.set(name, (counts.get(name) ?? 0) + 1);
  return counts;
}

function compare(before: Uint8Array, after: Uint8Array): Way {
  const [old, next] = [unzipSync(before), unzipSync(after)];
  const [was, is] = [count(strFromU8(old[TEXT])), count(strFromU8(next[TEXT]))];
  const names = Object.keys(old);
  const same = (name: string) => old[name].length === next[name]?.length && old[name].every((byte, index) => byte === next[name][index]);
  return {
    missing: [...was].map(([name, n]) => [name, n, is.get(name) ?? 0] as [string, number, number]).filter(([, n, now]) => now < n),
    parts: { total: names.length, identical: names.filter(same).length },
  };
}

/** Compares the editor save and its rebuild with the original. */
export async function testSaving(bytes: Uint8Array): Promise<SaveTest> {
  const session = await createYrsSession();
  let edited: Uint8Array;
  try {
    session.openDocx(bytes, true);
    addOneWord(session);
    edited = new Uint8Array((await saveYrsDocx(session)).bytes);
  } finally {
    session.destroy();
  }
  const model = new Uint8Array(await repackDocx(await parseDocx(edited.slice().buffer)));
  return {
    elements: [...count(strFromU8(unzipSync(bytes)[TEXT])).values()].reduce((sum, n) => sum + n, 0),
    editor: compare(bytes, edited),
    model: compare(bytes, model),
  };
}
