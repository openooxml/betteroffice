import type { YrsSession, YrsStorySegment } from './index';
import { tableAnchors } from './storyPlainText';

/**
 * Whether `error` is the engine's refusal of an operation inside a content control that locks its contents.
 * The engine refuses it before any mutation; callers still check that nothing was written.
 * @internal
 */
export function isLockedContentRefusal(error: unknown): boolean {
  return error instanceof Error && 'code' in error && error.code === 'locked-target';
}

/** Whether `story` lies in a block content control whose contents are locked. @internal */
export function storyInsideLockedBlockControl(session: Pick<YrsSession, 'hasStory' | 'storySegments'>, story: string): boolean {
  const parts = story.split(':');
  const prefixes = parts.map((_, index) => parts.slice(0, index + 1).join(':'))
    .filter((prefix) => session.hasStory(prefix));
  const locks = (segment: YrsStorySegment) => segment.kind === 'embed' && segment.embedKind === 'blockSdt' &&
    (segment.payload.lock === 'contentLocked' || segment.payload.lock === 'sdtContentLocked');
  if (prefixes.slice(1).some((child, index) => {
    const parent = prefixes[index]!;
    if (!child.slice(parent.length + 1).startsWith('sdt')) return false;
    return session.storySegments(parent).some((segment) => locks(segment) && segment.kind === 'embed' && segment.payload.story === child);
  })) return true;
  // The stories of an added repeating item are named after the place of the item, not after each other.
  const copies = story.indexOf(':repeat:');
  const seen = new Set<string>();
  const lockedBelow = (parent: string, locked: boolean): boolean => session.storySegments(parent).some((segment) => {
    if (segment.kind !== 'embed') return false;
    const children = segment.embedKind === 'table' && Array.isArray(segment.payload.rows)
      ? tableAnchors({ rows: segment.payload.rows }).anchors.map((anchor) => anchor.story) : [segment.payload.story];
    return children.some((child) => {
      if (typeof child !== 'string' || !child.startsWith(story.slice(0, copies + 8)) || seen.has(child)) return false;
      seen.add(child);
      return child === story ? locked || locks(segment) : lockedBelow(child, locked || locks(segment));
    });
  });
  return copies >= 0 && lockedBelow(story.slice(0, copies), false);
}
