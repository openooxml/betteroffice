import { createYrsSession, saveYrsDocx, type YrsSession } from "@betteroffice/docx/yrs";

function signature(session: YrsSession) {
  const read = session.readStories({ view: "accepted", stories: ["tableCell"] });
  if (!read.ok) throw new Error(read.failure.message);
  for (const cell of read.stories) {
    if (!cell.ok) continue;
    const label = cell.paragraphs.findIndex((p) => p.text.trim() === "For the Band");
    if (label > 0) return cell.paragraphs[label - 1];
  }
  throw new Error("Missing signature line.");
}

export async function sign(file: Uint8Array, name: string) {
  const session = await createYrsSession();
  try {
    session.openDocx(file, true);
    const { story, paraId, text } = signature(session);
    if (!/^_+$/.test(text)) throw new Error("The signature line is occupied.");
    const result = session.applyEdits({
      expectVersion: session.version(),
      steps: [{
        op: "replaceText",
        target: { kind: "paragraph", story, paraId },
        expect: { text },
        runs: [{
          text: name,
          marks: { italic: true, fontFamily: "Georgia", fontSizePt: Math.max(12, Math.min(24, Math.floor(340 / name.length))), color: "1F45D6" },
        }],
      }],
    });
    if (!result.ok || !result.applied) throw new Error("Could not sign the agreement.");
    const { bytes } = await saveYrsDocx(session);
    const check = await createYrsSession();
    try {
      check.openDocx(bytes, true);
      if (signature(check).text !== name) throw new Error("The saved name did not match.");
    } finally {
      check.destroy();
    }
    return bytes;
  } finally {
    session.destroy();
  }
}
