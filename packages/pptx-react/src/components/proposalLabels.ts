import type { Proposal, ProposalChange } from '@betteroffice/pptx';
import type { TFunction } from '@betteroffice/pptx-i18n';

export function proposalSlideLabels(change: ProposalChange, proposal: Proposal | undefined, t: TFunction): string[] {
  if (!proposal || change.shapeId === null && change.kind === 'deleted') return [];
  const labels: string[] = [];
  for (const edit of proposal.edits) {
    if (!('slideId' in edit)) continue;
    const slideId = edit.slideId.startsWith('@') ? proposal.refs?.[edit.slideId.slice(1)] : edit.slideId;
    if (slideId !== change.slideId) continue;
    if (edit.type === 'reorderShape') {
      const shapeId = edit.shapeId.startsWith('@') ? proposal.refs?.[edit.shapeId.slice(1)] : edit.shapeId;
      if (shapeId !== change.shapeId) continue;
      const key = edit.to === 'front' ? 'proposals.broughtToFront'
        : edit.to === 'back' ? 'proposals.sentToBack'
          : edit.to === 'forward' ? 'proposals.broughtForward' : 'proposals.sentBackward';
      labels.push(t(key));
    } else if (edit.type === 'insertTableRow' || edit.type === 'deleteTableRow' || edit.type === 'insertTableColumn' || edit.type === 'deleteTableColumn') {
      const shapeId = edit.shapeId.startsWith('@') ? proposal.refs?.[edit.shapeId.slice(1)] : edit.shapeId;
      if (shapeId !== change.shapeId) continue;
      const key = edit.type === 'insertTableRow' ? 'proposals.rowInserted'
        : edit.type === 'deleteTableRow' ? 'proposals.rowDeleted'
          : edit.type === 'insertTableColumn' ? 'proposals.columnInserted' : 'proposals.columnDeleted';
      labels.push(t(key));
    } else if (change.shapeId === null && (edit.type === 'setSlideLayout' || edit.type === 'setSlideBackground' || edit.type === 'setSlideHidden' ||
      edit.type === 'setSlideTransition')) {
      const label = t(edit.type === 'setSlideLayout' ? 'proposals.layoutChanged'
        : edit.type === 'setSlideBackground' ? 'proposals.backgroundChanged'
          : edit.type === 'setSlideTransition' ? 'proposals.transitionChanged'
            : edit.hidden ? 'proposals.slideHidden' : 'proposals.slideShown');
      if (!labels.includes(label)) labels.push(label);
    }
  }
  return labels;
}
