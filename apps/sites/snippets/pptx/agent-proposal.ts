import type { PptxAsyncEditorApi } from "@betteroffice/pptx-react";

export default async function recolorStar(editor: PptxAsyncEditorApi) {
  const deck = await editor.handleAsync();
  if (!(await deck.isProposalsAvailable())) return "Proposals are unavailable.";
  const agent = "Color agent";
  let proposal = (await deck.listProposals()).find((p) => p.agentId === agent);
  if (!proposal) {
    const { slides } = await deck.snapshot();
    const slide = slides.find((s) => s.shapes.some((item) => item.name === "Star"));
    const star = slide?.shapes.find((item) => item.name === "Star");
    if (!slide || !star) return "The star is missing from this deck.";

    const orange = star.resolvedFillColor?.toUpperCase() === "#FF5A1F";
    const note = orange ? "Turn the star white." : "Turn the star orange.";
    proposal = await deck.propose(agent, note, [{
      type: "setShapeFill", slideId: slide.id, shapeId: star.id,
      color: orange ? "#FFFFFF" : "#FF5A1F",
    }]);
  }
  const selected = await editor.commands.execute("proposalSelect", { proposalId: proposal.id });
  if (!selected.ok) return selected.failure.message;
  if (proposal.staleTargets.length) return "The star changed. Reject this proposal and run again.";
  const change = proposal.changes[0];
  const color = (fill?: string | null) => {
    const hex = fill?.toUpperCase();
    if (hex === "#FF5A1F") return "Orange #FF5A1F";
    if (hex === "#FFFFFF") return "White #FFFFFF";
    return hex ?? "No solid fill";
  };
  return `Star · ${color(change.before?.resolvedFillColor)} → ${color(change.after?.resolvedFillColor)}`;
}
