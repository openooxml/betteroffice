import type { CollaborationCursor } from '../collaboration/types';
import type { YrsKeptSelection, YrsLoc, YrsSelection, YrsSession, YrsStandingSelection, YrsStickyPosition } from './index';

interface StickySelections {
  encode_sticky_selection(story: string, anchorPara: string, anchorOffset: number, headPara: string, headOffset: number): string;
  resolve_sticky_selection(story: string, anchor: Uint8Array, head: Uint8Array, age: number, clock: number): string;
}

export function encodeStickySelection(session: StickySelections, anchor: YrsLoc, head: YrsLoc): YrsKeptSelection {
  const { story } = anchor;
  if (story !== head.story) throw new Error('yrs selection must stay inside one story');
  const ends = JSON.parse(session.encode_sticky_selection(story, anchor.paraId, anchor.offset, head.paraId, head.offset)) as
    Record<'anchor' | 'head', number[]> & { since: [number, number] | null };
  return { anchor: { story, encoded: Uint8Array.from(ends.anchor) }, head: { story, encoded: Uint8Array.from(ends.head) },
    ...(ends.since === null ? {} : { since: ends.since }) };
}

export function resolveStickySelection(session: StickySelections, { anchor, head, since = [0, 0] }: YrsKeptSelection): YrsStandingSelection | null {
  try {
    const now = JSON.parse(session.resolve_sticky_selection(anchor.story, anchor.encoded, head.encoded, ...since)) as YrsSelection & Record<'emptied' | 'cut', boolean>;
    return { anchor: now.anchor, head: now.head, ...(now.emptied ? { emptied: true } : {}), ...(now.cut ? { cut: true } : {}) };
  } catch {
    return null;
  }
}

type KeepsSelections = Pick<YrsSession, 'encodeStickyPosition' | 'encodeStickySelection' | 'resolveStickyPosition' | 'resolveStickySelection'>;

/** @internal Both ends of a selection, to come back to it with `keptSelection`. */
export function keepSelection(session: KeepsSelections, anchor: YrsLoc, head: YrsLoc): YrsKeptSelection {
  return session.encodeStickySelection?.(anchor, head) ?? { anchor: session.encodeStickyPosition(anchor), head: session.encodeStickyPosition(head) };
}

/** @internal Where a selection from `keepSelection` stands now; what other peers put at the edges of a range since then is not part of it. */
export function keptSelection(session: KeepsSelections, kept: YrsKeptSelection): YrsStandingSelection | null {
  if (kept.since !== undefined && session.resolveStickySelection) return session.resolveStickySelection(kept);
  const at = (position: YrsStickyPosition) => session.resolveStickyPosition(position);
  const anchor = at(kept.anchor), head = at(kept.head);
  return anchor && head ? { anchor, head } : null;
}

/** A session's `encoded_selection()` JSON as binary sticky positions. */
export function decodeEncodedSelection(json: string): CollaborationCursor | null {
  const encoded = JSON.parse(json) as { story: string; anchor: number[]; head: number[] } | null;
  return encoded
    ? {
        story: encoded.story,
        anchor: Uint8Array.from(encoded.anchor),
        head: Uint8Array.from(encoded.head),
      }
    : null;
}
