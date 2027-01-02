import { tableAnchors } from './storyPlainText';
import type { YrsLoc, YrsSession } from './index';

/** One native paragraph in the yrs-backed display-position projection. */
export interface YrsInputParagraphSpan {
  paraId: string;
  /** Offset units before the paragraph's pilcrow, as in `YrsParagraphLength.length`. */
  length: number;
  /** Block start emitted by the yrs display-position projection. */
  displayStart: number;
}

/**
 * Live converter between display-list positions and public yrs Locs.
 *
 * A native paragraph of length N occupies N+2 display positions (open token,
 * content, close token), so this map can be rebuilt directly from the live yrs
 * paragraph spans after every structural edit.
 */
export interface YrsInputPositionMap {
  story: string;
  paragraphs: readonly YrsInputParagraphSpan[];
}

export interface YrsInputParagraphSeed {
  paraId: string;
  length: number;
}

export function createYrsInputPositionMap(
  story: string,
  seeds: readonly YrsInputParagraphSeed[]
): YrsInputPositionMap {
  let displayStart = 0;
  const paragraphs = seeds.map((seed) => {
    const paragraph = {
      paraId: seed.paraId,
      length: Math.max(0, Math.trunc(seed.length)),
      displayStart,
    };
    displayStart += paragraph.length + 2;
    return paragraph;
  });
  return { story, paragraphs };
}

/** Convert a live yrs location to the position used by display-list geometry. */
export function yrsLocToDisplayPosition(map: YrsInputPositionMap, loc: YrsLoc): number {
  const paragraph = map.paragraphs.find((entry) => entry.paraId === loc.paraId);
  if (!paragraph || loc.story !== map.story) return map.paragraphs[0]?.displayStart ?? 0;
  return paragraph.displayStart + 1 + Math.min(Math.max(0, loc.offset), paragraph.length);
}

/** Convert a display-list hit position to a paragraph-keyed yrs location. */
export function displayPositionToYrsLoc(map: YrsInputPositionMap, position: number): YrsLoc | null {
  if (map.paragraphs.length === 0) return null;
  const pos = Math.max(0, Math.trunc(position));
  let paragraph = map.paragraphs[0];
  for (const candidate of map.paragraphs) {
    if (candidate.displayStart > pos) break;
    paragraph = candidate;
  }
  return {
    story: map.story,
    paraId: paragraph.paraId,
    offset: Math.min(Math.max(0, pos - (paragraph.displayStart + 1)), paragraph.length),
  };
}

/** Compare two Locs in document order using one live map. */
export function compareYrsLocs(map: YrsInputPositionMap, a: YrsLoc, b: YrsLoc): number {
  return yrsLocToDisplayPosition(map, a) - yrsLocToDisplayPosition(map, b);
}

/**
 * @internal Where the text of `story` begins or ends. A header, a footer or a note may end with a table or a control, with no
 * paragraph behind it, or hold nothing else: then the edge is in there.
 */
export function storyEdge(
  read: Pick<YrsSession, 'storyIds' | 'storySegments'> & { spans(story: string): readonly { paraId: string; length: number }[] },
  story: string,
  backward: boolean
): YrsLoc | null {
  let stories: ReadonlySet<string> | undefined;
  const edgeOf = (story: string): YrsLoc | null => {
    const own = read.spans(story).at(backward ? 0 : -1);
    const edge = own ? { story, paraId: own.paraId, offset: backward ? 0 : own.length } : null;
    if (edge && (backward || story === 'body')) return edge;
    const segments = read.storySegments(story);
    for (const segment of backward ? segments : [...segments].reverse()) {
      if (segment.kind !== 'embed') break;
      const { embedKind, payload } = segment;
      const held = embedKind === 'table' && Array.isArray(payload.rows) ? tableAnchors({ rows: payload.rows }).anchors.map((cell) => cell.story)
        : embedKind === 'blockSdt' ? [payload.story] : [];
      for (const child of backward ? held : held.reverse()) {
        // A cell can have lost its text, and then it takes no letter.
        stories ??= new Set(read.storyIds());
        const at = typeof child === 'string' && stories.has(child) ? edgeOf(child) : null;
        if (at) return at;
      }
    }
    return edge;
  };
  return edgeOf(story);
}
