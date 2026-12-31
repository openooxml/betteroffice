import type { DeckSnapshot, ShapeSnapshot, SlideSnapshot } from '../types';
import type { PresentationCommandAck } from './commandProtocol';

type Change = NonNullable<PresentationCommandAck['change']>;

/**
 * The deck as a change to the one the page holds. `texts` holds the JSON of the deck without its slides, then of
 * each slide in `changed`; a picture in them is named by the id its text arrived under.
 */
export interface ChangeParts {
  state: number;
  base?: number;
  slideIds: string[];
  changed: string[];
  pictures: number[];
  added: [number, string][];
  texts: string[];
}

/** A change on the wire: whole, or in parts for a page that asked for them. */
export type WireChange = Omit<Change, 'snapshot'> & { snapshot?: DeckSnapshot; parts?: ChangeParts };

export function changeParts(published: string): ChangeParts {
  const [head, ...texts] = published.split('\n');
  return { ...JSON.parse(head!) as Omit<ChangeParts, 'texts'>, texts };
}

/** Holds the deck as it was last published and gives each change its own copy, built when it is first read. */
export function createChangeReader() {
  let held: { state: number; slides: Map<string, string>; pictures: Map<number, string> } | undefined;

  function hold(parts: ChangeParts): typeof held {
    const base = parts.base === undefined ? undefined : held;
    if (parts.base !== base?.state) return undefined;
    const arrived = new Map(parts.changed.map((id, index) => [id, parts.texts[index + 1]]));
    const added = new Map(parts.added);
    const slides = new Map<string, string>();
    const pictures = new Map<number, string>();
    for (const id of parts.slideIds) {
      const text = arrived.has(id) ? arrived.get(id) : base?.slides.get(id);
      if (text === undefined) return undefined;
      slides.set(id, text);
    }
    for (const id of parts.pictures) {
      const text = added.get(id) ?? base?.pictures.get(id);
      if (text === undefined) return undefined;
      pictures.set(id, text);
    }
    return { state: parts.state, slides, pictures };
  }

  return {
    /** Undefined when the parts do not continue the held deck; nothing is put together from them then. */
    read({ parts, snapshot, ...identity }: WireChange): Change | undefined {
      if (!parts) {
        held = undefined;
        return snapshot && { ...identity, snapshot };
      }
      const next = hold(parts);
      if (!next) return undefined;
      held = next;
      const { slides, pictures } = next;
      const [deck] = parts.texts;
      let built: DeckSnapshot | undefined;
      return {
        ...identity,
        get snapshot() { return built ??= build(deck!, slides, pictures); },
        set snapshot(value) { built = value; },
      };
    },
  };
}

function build(deck: string, slides: Map<string, string>, pictures: Map<number, string>): DeckSnapshot {
  const snapshot = JSON.parse(deck) as DeckSnapshot;
  snapshot.slides = Array.from(slides.values(), (text) => JSON.parse(text) as SlideSnapshot);
  const restore = (shapes: ShapeSnapshot[]): void => {
    for (const shape of shapes) {
      if (shape.pendingMedia) shape.pendingMedia.base64 = pictures.get(Number(shape.pendingMedia.base64))!;
      restore(shape.children);
    }
  };
  if (pictures.size) for (const slide of snapshot.slides) restore(slide.shapes);
  return snapshot;
}
