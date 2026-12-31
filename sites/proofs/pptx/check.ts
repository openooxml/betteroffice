import { initWasm, openPresentation, type PptxStoryText } from "@betteroffice/pptx";
import { unzipSync } from "fflate";

export interface Parts {
  partsTotal: number;
  partsIdentical: number;
  partsChanged: string[];
  partsAdded: string[];
  partsRemoved: string[];
}

export type Edit = { slide: number; label: string; to: string; from?: string };

export interface Check extends Parts {
  edit: string;
  ms: number;
  identical: string[];
}

function compare(before: Uint8Array, after: Uint8Array) {
  const unpack = (bytes: Uint8Array) => unzipSync(bytes, { filter: ({ name }) => !name.endsWith("/") });
  const old = unpack(before);
  const next = unpack(after);
  const names = Object.keys(old);
  const identical: string[] = [];
  const partsChanged: string[] = [];
  const partsRemoved: string[] = [];
  for (const name of names) {
    const a = old[name];
    const b = next[name];
    if (!Object.hasOwn(next, name)) partsRemoved.push(name);
    else if (a.length === b.length && a.every((byte, i) => byte === b[i])) identical.push(name);
    else partsChanged.push(name);
  }
  return {
    partsTotal: names.length,
    partsIdentical: identical.length,
    partsChanged,
    partsRemoved,
    partsAdded: Object.keys(next).filter((name) => !Object.hasOwn(old, name)),
    identical,
  };
}

function word(stories: PptxStoryText[]) {
  for (const story of stories) {
    for (const paragraph of story.paragraphs) {
      if (!paragraph.editable) continue;
      const text = story.text.slice(paragraph.start, paragraph.end);
      for (const match of text.matchAll(/[\p{L}\p{M}]+/gu)) {
        const from = match[0];
        const start = paragraph.start + match.index;
        const end = start + from.length;
        if (paragraph.fields.some((field) => field.start < end && field.end > start)) continue;
        return { story, start, end, from, to: from === "Checked" ? "Reviewed" : "Checked" };
      }
    }
  }
  throw new Error("Could not find an editable word on a slide.");
}

function change(bytes: Uint8Array, edit?: Edit) {
  const deck = openPresentation(bytes);
  try {
    const read = deck.readContent();
    if (!read.ok) throw new Error(read.failure.message);
    if (edit) {
      const slide = edit.slide - 1;
      const slideId = read.slides[slide].id;
      const { from, to } = edit;
      const story = from && read.stories.find((s) => s.slideId === slideId && s.text.includes(from));
      if (from && !story) throw new Error("Could not find the recorded text.");
      const result = deck.applyEdits({
        expectVersion: read.version,
        steps: [story && from ? {
          op: "replaceText",
          target: { kind: "search", within: { slideId, shapeId: story.shapeId, storyId: story.storyId }, text: from },
          text: to,
        } : { op: "setSlideNotes", target: { slideId }, text: to }],
      });
      if (!result.ok) throw new Error(result.failure.message);
      if (!result.applied || !result.receipts[0]?.changed) throw new Error("The slide did not change.");
      return { saved: deck.save(), slide, edit: edit.label, expected: to, from, notes: !from };
    }
    const { story, start, end, from, to } = word(read.stories);
    const { slideId, shapeId, storyId, text } = story;
    const slide = read.slides.findIndex((s) => s.id === slideId);
    const result = deck.applyEdits({
      expectVersion: read.version,
      steps: [{
        op: "replaceText",
        target: { kind: "range", slideId, shapeId, storyId, start, end },
        expect: { text: from },
        text: to,
      }],
    });
    if (!result.ok) throw new Error(`The editor refused the change. ${result.failure.message}`);
    if (!result.applied || !result.receipts[0]?.changed) throw new Error("The word did not change.");
    const expected = text.slice(0, start) + to + text.slice(end);
    const matches = read.stories.filter((s) => s.slideId === slideId && s.text === expected).length;
    return { saved: deck.save(), slide, expected, matches, edit: `Slide ${slide + 1} · “${from}” → “${to}”` };
  } finally {
    deck.dispose();
  }
}

export async function check(bytes: Uint8Array, signal: AbortSignal, sample?: Edit): Promise<Check> {
  await initWasm();
  signal.throwIfAborted();
  const start = performance.now();
  const { saved, slide, expected, matches, edit, notes, from } = change(bytes, sample);
  const reopened = openPresentation(saved);
  try {
    const read = reopened.readContent();
    if (!read.ok) throw new Error(read.failure.message);
    const page = read.slides[slide];
    const stories = read.stories.filter((s) => s.slideId === page?.id);
    const found = notes ? page?.notes === expected
      : from ? stories.some((s) => s.text.includes(expected)) && !stories.some((s) => s.text.includes(from))
      : stories.filter((s) => s.text === expected).length > (matches ?? 0);
    if (!found) throw new Error("Could not find the change after reopening the file.");
  } finally {
    reopened.dispose();
  }
  return { ...compare(bytes, saved), edit, ms: performance.now() - start };
}
