// Commands and their receipts as Hyperfly messages. editMessages.json is written by the test of
// crates/pptx-edit/src/engine/messages.rs from the Rust types.
import type {
  EditProfile, ParagraphAlignment, ParagraphBullet, Profiled, StorySnapshot, TextParagraphDraft, TextReceipt, TextStyle, TextStylePatch,
} from '../types';
import schemas from './editMessages.json';
import type { PptxDocument } from './generated/pptx_wasm.js';
import { answerReader, asJson, requestWriter, unknownField } from './messages';

type Range = { storyId: string; start: number; end: number };

/** What each command takes and what it answers. */
export interface Commands {
  /** With `replaceEnd` the text takes the place of what lies between it and `index`. */
  insertText: [{ storyId: string; index: number; text: string; style?: TextStyle; replaceEnd?: number; colorChosen?: boolean }, TextReceipt];
  deleteText: [Range & { allowParagraphJoin?: boolean }, TextReceipt];
  formatText: [Range & { patch: TextStylePatch }, TextReceipt];
  setParagraphBullet: [Range & { bullet: ParagraphBullet | null }, TextReceipt];
  setParagraphAlignment: [Range & { alignment: ParagraphAlignment | null }, TextReceipt];
  insertParagraphBreak: [{ storyId: string; index: number }, TextReceipt];
  setStoryParagraphs: [{ storyId: string; paragraphs: readonly TextParagraphDraft[] }, StorySnapshot];
}
export type CommandKind = keyof Commands;
/** The commands that are also asked for with the time each stage took. */
export type ProfiledKind = 'insertText' | 'deleteText';

const write = requestWriter(schemas.command);
const read = answerReader<{ receipt: { value: unknown }; profile?: EditProfile }>(schemas.receipt);

/** Where a command refuses a field it does not know. */
const CLOSED: { readonly [K in CommandKind]?: readonly string[] } = {
  setStoryParagraphs: ['paragraphs.*', 'paragraphs.*.runs.*'],
};

function run(doc: PptxDocument, command: CommandKind, args: object, profiled: boolean) {
  const request = { ...asJson(args), command };
  const refusal = CLOSED[command] && unknownField(schemas.command, CLOSED[command], request);
  if (refusal) throw refusal;
  return read(doc.commandMessage(write(request), profiled));
}

export const runCommand = <K extends CommandKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Commands[K][1] =>
  run(doc, command, args, false).receipt.value as Commands[K][1];

/** {@link runCommand} with the time each stage took. */
export function runProfiledCommand<K extends ProfiledKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Profiled<Commands[K][1]> {
  const { receipt, profile } = run(doc, command, args, true);
  return { receipt: receipt.value as Commands[K][1], profile: profile! };
}
