import type { DeckSnapshot, ShapeSnapshot } from '../types';
import { readDeck } from '../wasm/deckMessages';
import type { PresentationCommandAck } from './commandProtocol';

type Change = NonNullable<PresentationCommandAck['change']>;

/** Which state a change makes out of which. */
export interface ChangeHead {
  state: number;
  base?: number;
  slideIds: string[];
  changed: string[];
  pictures: number[];
  added: [number, string][];
}

/** A deck as the engine gives it: a message, or JSON text of the native one. */
export type DeckPart = Uint8Array | string;

/**
 * The deck as a change to the one the page holds. `parts` holds the deck without its slides, then a deck with each
 * slide in `changed`; a picture in them is named by the id its text arrived under.
 */
export interface ChangeParts extends ChangeHead {
  parts: DeckPart[];
}

/** A change on the wire: whole, or in parts for a page that asked for them. */
export type WireChange = Omit<Change, 'snapshot'> & { snapshot?: DeckSnapshot; parts?: ChangeParts };

export const readPart = (part: DeckPart): DeckSnapshot => typeof part === 'string' ? JSON.parse(part) as DeckSnapshot : readDeck(part);

/** A part is read later than it came, when its transport may have given the bytes away. */
const ownPart = (part: DeckPart): DeckPart => (typeof part === 'string' ? part : new Uint8Array(part));

/** Holds the deck as it was last published and gives each change its own copy, built when it is first read. */
export function createChangeReader() {
  let held: { state: number; slides: Map<string, DeckPart>; pictures: Map<number, string> } | undefined;

  function hold(parts: ChangeParts): typeof held {
    const base = parts.base === undefined ? undefined : held;
    if (parts.base !== base?.state) return undefined;
    const arrived = new Map(parts.changed.map((id, index) => [id, parts.parts[index + 1]]));
    const added = new Map(parts.added);
    const slides = new Map<string, DeckPart>();
    const pictures = new Map<number, string>();
    for (const id of parts.slideIds) {
      const part = arrived.has(id) ? arrived.get(id) : base?.slides.get(id);
      if (part === undefined) return undefined;
      slides.set(id, part);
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
      const own = { ...parts, parts: parts.parts.map(ownPart) };
      const next = hold(own);
      if (!next) return undefined;
      held = next;
      const { slides, pictures } = next;
      const [deck] = own.parts;
      let built: DeckSnapshot | undefined;
      return {
        ...identity,
        get snapshot() { return built ??= build(deck!, slides, pictures); },
        set snapshot(value) { built = value; },
      };
    },
  };
}

function build(deck: DeckPart, slides: Map<string, DeckPart>, pictures: Map<number, string>): DeckSnapshot {
  const snapshot = readPart(deck);
  snapshot.slides = Array.from(slides.values(), (part) => readPart(part).slides[0]!);
  const restore = (shapes: ShapeSnapshot[]): void => {
    for (const shape of shapes) {
      if (shape.pendingMedia) shape.pendingMedia.base64 = pictures.get(Number(shape.pendingMedia.base64))!;
      restore(shape.children);
    }
  };
  if (pictures.size) for (const slide of snapshot.slides) restore(slide.shapes);
  return snapshot;
}
