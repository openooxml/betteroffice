import type { ProjectionAllowance } from './projectionParity.allowlist';

export const markers: readonly ProjectionAllowance[] = [
  { kind: 'field', path: 'deferred', reason: 'Comment references use retained source runs.' },
  { kind: 'unsourcedCommentReference', path: 'deferred', reason: 'A comment reference with no source run is not written natively.' },
  { kind: 'commentRanges', path: 'deferred', reason: 'Comment ranges await native lowering.' },
  { kind: 'bookmarks', path: 'deferred', reason: 'Bookmarks await native lowering.' },
  { kind: 'ins', path: 'deferred', reason: 'Insertion marks await native lowering.' },
  { kind: 'del', path: 'deferred', reason: 'Deletion marks await native lowering.' },
  { kind: 'trackedMoves', path: 'deferred', reason: 'Tracked move marks and range anchors await native lowering.' },
  { kind: 'rPrChange', path: 'deferred', reason: 'Run property revisions await native lowering.' },
  { kind: 'pPrChange', path: 'deferred', reason: 'Paragraph property revisions await native lowering.' },
  { kind: 'pPrIns', path: 'deferred', reason: 'Paragraph mark insertions await native lowering.' },
  { kind: 'pPrDel', path: 'deferred', reason: 'Paragraph mark deletions await native lowering.' },
  { kind: 'field', path: 'blocks[].content[].content[]', reason: 'Comment reference lowering is deferred.' },
  { kind: 'commentRanges', path: 'blocks[].content[]', reason: 'Comment side ranges are deferred.' },
  { kind: 'bookmarks', path: 'blocks[].content[]', reason: 'Bookmark markers are deferred.' },
  { kind: 'ins', path: 'blocks[].content[]', reason: 'Insertion marks are deferred.' },
  { kind: 'del', path: 'blocks[].content[]', reason: 'Deletion marks are deferred.' },
  { kind: 'rPrChange', path: 'blocks[].content[].propertyChanges', reason: 'Run property revisions are deferred.' },
];
