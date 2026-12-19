import { yrsIdToNumericId } from '@betteroffice/docx/layout/render';
import type { DocxProposalSnapshot } from '@betteroffice/docx/yrs';

export function proposalAnchorKeys(proposals: DocxProposalSnapshot['proposals']): Set<string> {
  const keys = new Set<string>();
  for (const proposal of proposals) {
    for (const id of proposal.revisionIds) keys.add(`revision-${yrsIdToNumericId(id)}`);
  }
  return keys;
}

export function countsForSidebarAutoOpen(
  anchor: string | undefined,
  owned: ReadonlySet<string>,
  withdrawn?: ReadonlyMap<string, number>
): boolean {
  return !anchor || (!owned.has(anchor) && !withdrawn?.has(anchor));
}
