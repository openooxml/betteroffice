import { saveYrsDocx, type YrsSession } from "@betteroffice/docx/yrs";
import { listChanges, settle, withDocument } from "@/lib/docx-review";

const clause = "The first set starts at 20:30.";

export default async function suggestChange(session: YrsSession, sentence: string, author: string) {
  const result = session.applyEdits({
    expectVersion: session.version(),
    steps: [{
      op: "insertText",
      target: {
        kind: "search", text: clause,
        within: { kind: "story", story: "body" }, view: "accepted",
      },
      at: "end", text: " " + sentence,
      suggest: { author, date: new Date().toISOString() },
    }],
  });
  if (!result.ok) throw new Error(result.failure.message);

  const bytes = new Uint8Array((await saveYrsDocx(session)).bytes);
  const [change] = await listChanges(bytes);
  if (!change) throw new Error("Could not read the change.");
  return {
    notes: [{ author: change.author, text: change.text.trim(), date: change.date }],
    async decide(accept: boolean) {
      const result = await settle(bytes, accept ? "accept" : "reject", change.author);
      if (result.left.length || result.settled !== 1) throw new Error("Could not finish the review.");
      return withDocument(result.bytes, copy => {
        const read = copy.readParagraphs({ view: "accepted" });
        const text = read.ok ? read.paragraphs.find(item => item.text.includes(clause))?.text : undefined;
        if (!text) throw new Error("Could not read the clause.");
        return text.slice(text.indexOf(clause));
      });
    },
  };
}
