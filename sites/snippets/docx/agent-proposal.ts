import type { DocxEditorRef } from "@betteroffice/docx-react";

export default async function agentProposal(editor: DocxEditorRef) {
  const search = "Booking agreement";
  const replaceWith = "Concert agreement";
  const { version, paragraph } = await findTitle(editor, search);
  const id = crypto.randomUUID();
  const proposed = await editor.proposeChanges({
    expectVersion: version,
    proposals: [{
      id, paragraph, op: "replaceText", search, replaceWith,
      suggest: { author: "Agent", date: new Date().toISOString() },
    }],
  });
  if (!proposed.ok) throw new Error(proposed.failure.message);
  const change = proposed.snapshot.proposals.find(item => item.id === id);
  if (!change?.changed) throw new Error("The title stayed the same.");
  return {
    notes: [{ author: "Agent", text: replaceWith }],
    async decide(accept: boolean) {
      const before = await editor.getProposals();
      const state = accept ? "accepted" : "rejected";
      const result = await editor.setProposalStates({
        expectVersion: before.version, expectPreviewVersion: before.previewVersion,
        changes: [{ id, state }],
      });
      if (!result.ok) throw new Error(result.failure.message);
      const settled = await editor.withdrawProposals({
        expectVersion: result.snapshot.version,
        expectPreviewVersion: result.snapshot.previewVersion,
        ids: [id],
      });
      if (!settled.ok) throw new Error(settled.failure.message);
      return titleText(editor, paragraph.paraId);
    },
  };
}

async function findTitle(editor: DocxEditorRef, text: string) {
  const within = { kind: "story", story: "body" } as const;
  const title = await editor.findText({ text, within, view: "accepted" });
  const original = await editor.findText({ text, within, view: "original" });
  if (!title.ok || !original.ok || title.version !== original.version ||
      title.matches.length !== 1 || original.matches.length !== 1 ||
      title.matches[0].range.start.paraId !== original.matches[0].range.start.paraId) {
    throw new Error("The title changed. Start again at the top.");
  }
  const paraId = title.matches[0].range.start.paraId;
  if (await titleText(editor, paraId) !== text) throw new Error("The title changed. Start again at the top.");
  const { sessionId } = await editor.getParagraphIdentities();
  return {
    version: title.version,
    paragraph: { kind: "session", sessionId, story: "body", paraId } as const,
  };
}

async function titleText(editor: DocxEditorRef, paraId: string) {
  const read = await editor.readParagraphs({ paraIds: [paraId], view: "accepted" });
  if (!read.ok) throw new Error("Could not read the title.");
  return read.paragraphs[0]?.text ?? "";
}
