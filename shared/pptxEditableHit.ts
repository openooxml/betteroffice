interface Entry { primitive: { shapeId?: string } }
interface Hit { kind: string; shapeId: string; storyId?: string }

/**
 * Runs a hit test for an edit. Artwork from the layout or master is out of its
 * reach, and inherited text, as in SmartArt, has no story to edit.
 */
export function hitEditable<E extends Entry, H extends Hit>(
  index: { hits: E[] }, hitTest: (index: { hits: E[] }) => H | null,
): H | { kind: 'shape'; shapeId: string } | null {
  const hit = hitTest({ hits: index.hits.filter(({ primitive }) => !/^(?:layout|master):/.test(primitive.shapeId ?? '')) });
  return hit?.storyId?.startsWith('inherited:') ? { kind: 'shape', shapeId: hit.shapeId } : hit;
}
