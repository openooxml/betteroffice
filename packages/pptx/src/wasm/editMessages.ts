// Commands and their receipts as Hyperfly messages. editMessages.json is written by the test of
// crates/pptx-edit/src/engine/messages.rs from the Rust types.
import { messageRefusal } from '../../../../shared/messageRefusal';
import type {
  CommentFlavor, CommentReceipt, EditProfile, LineDraft, ParagraphAlignment, ParagraphBullet, PictureDraft, PresetShapeDraft, Profiled, ShapeAdjustReceipt,
  ShapeDraft, ShapeFillReceipt, ShapeReceipt, ShapeRect, ShapeRotationReceipt, ShapeStroke, ShapeStrokeReceipt, ShapeZOrderReceipt, SlideHiddenReceipt,
  SlideReceipt, SlideSize, SlideSizeReceipt, SlideTransition, SlideTransitionReceipt, StorySnapshot, TableDraft, TableReceipt, TextParagraphDraft,
  TextReceipt, TextStyle, TextStylePatch, TransformReceipt, UngroupReceipt,
} from '../types';
import schemas from './editMessages.json';
import type { PptxDocument } from './generated/pptx_wasm.js';
import { answerReader, asJson, requestWriter, schemaOf, unknownField } from './messages';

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
  bringShapeToFront: [{ slideId: string; shapeId: string }, ShapeZOrderReceipt];
  sendShapeToBack: [{ slideId: string; shapeId: string }, ShapeZOrderReceipt];
  bringShapeForward: [{ slideId: string; shapeId: string }, ShapeZOrderReceipt];
  sendShapeBackward: [{ slideId: string; shapeId: string }, ShapeZOrderReceipt];
  moveShape: [{ slideId: string; shapeId: string; x: number; y: number }, TransformReceipt];
  resizeShape: [{ slideId: string; shapeId: string; width: number; height: number }, TransformReceipt];
  setShapeRect: [{ slideId: string; shapeId: string; rect: ShapeRect }, TransformReceipt];
  setShapeFill: [{ slideId: string; shapeId: string; color: string | null }, ShapeFillReceipt];
  setShapeStroke: [{ slideId: string; shapeId: string; stroke: ShapeStroke }, ShapeStrokeReceipt];
  setShapeAdjust: [{ slideId: string; shapeId: string; adjustments: Record<string, number> }, ShapeAdjustReceipt];
  setShapeRotation: [{ slideId: string; shapeId: string; degrees: number }, ShapeRotationReceipt];
  removeShape: [{ slideId: string; shapeId: string }, ShapeReceipt];
  groupShapes: [{ slideId: string; shapeIds: string[] }, ShapeReceipt];
  ungroupShapes: [{ slideId: string; shapeId: string }, UngroupReceipt];
  insertSlide: [{ index: number; layoutPartPath?: string | null; instantiatePlaceholders?: boolean }, SlideReceipt];
  duplicateSlide: [{ slideId: string; toIndex: number }, SlideReceipt];
  deleteSlide: [{ slideId: string }, SlideReceipt];
  moveSlide: [{ slideId: string; toIndex: number }, SlideReceipt];
  setSlideLayout: [{ slideId: string; layoutPartPath: string; mapping: Array<[string, number]> }, undefined];
  setSlideNotes: [{ slideId: string; text: string }, undefined];
  setSlideSize: [SlideSize, SlideSizeReceipt];
  setSlideHidden: [{ slideId: string; hidden: boolean }, SlideHiddenReceipt];
  setSlideTransition: [{ slideIds: readonly string[]; transition: SlideTransition | null }, SlideTransitionReceipt];
  addComment: [{ slideId: string; author: string; initials: string; text: string; created: string; xEmu: number; yEmu: number }, CommentReceipt];
  replyToComment: [{ commentId: string; author: string; initials: string; text: string; created: string }, CommentReceipt];
  setCommentPosition: [{ commentId: string; xEmu: number; yEmu: number }, CommentReceipt];
  setCommentStatus: [{ commentId: string; resolved: boolean }, CommentReceipt];
  removeComment: [{ commentId: string }, CommentReceipt];
  setCommentFlavor: [{ flavor: CommentFlavor }, CommentFlavor];
  addTextBox: [{ slideId: string; draft: ShapeDraft }, ShapeReceipt];
  addShape: [{ slideId: string; draft: PresetShapeDraft }, ShapeReceipt];
  addLine: [{ slideId: string; draft: LineDraft }, ShapeReceipt];
  addPicture: [{ slideId: string } & PictureDraft, ShapeReceipt];
  addTable: [{ slideId: string; draft: TableDraft }, ShapeReceipt];
  insertTableRow: [{ slideId: string; shapeId: string; index: number; position: 'before' | 'after'; cells?: readonly string[] }, TableReceipt];
  deleteTableRow: [{ slideId: string; shapeId: string; index: number }, TableReceipt];
  insertTableColumn: [{ slideId: string; shapeId: string; index: number; position: 'before' | 'after'; cells?: readonly string[]; width?: 'split' | 'copy' }, TableReceipt];
  deleteTableColumn: [{ slideId: string; shapeId: string; index: number }, TableReceipt];
}
export type CommandKind = keyof Commands;
/** The commands that are also asked for with the time each stage took. */
export type ProfiledKind = 'insertText' | 'deleteText' | 'moveShape' | 'insertSlide' | 'addTextBox';

const commands = schemaOf(schemas.command);
const write = requestWriter(commands);
const read = answerReader<{ receipt: { value: unknown }; profile?: EditProfile }>(schemas.receipt);

/** Where a command refuses a field it does not know. */
const CLOSED: { readonly [K in CommandKind]?: readonly string[] } = {
  setStoryParagraphs: ['paragraphs.*', 'paragraphs.*.runs.*'],
  setSlideTransition: ['transition', 'transition.effect'],
  addTextBox: ['draft.textInsets'],
  addLine: ['draft', 'draft.from', 'draft.to'],
  addTable: ['draft'],
};

/** The message of a layout mapping says only that each place of a pair holds text or a number. */
function wrongPair(request: object): string | undefined {
  const { mapping } = request as Commands['setSlideLayout'][0];
  if (!Array.isArray(mapping) || !mapping.every(Array.isArray)) return undefined;
  const refusal = messageRefusal({ kind: 'array', element: { kind: 'string' } }, mapping.map(([shape]) => shape));
  return refusal?.replace(/^\d+/, 'mapping.$&.0');
}

function run(doc: PptxDocument, command: CommandKind, args: object, profiled: boolean) {
  const request = { ...asJson(args), command };
  const refusal = CLOSED[command] ? unknownField(commands(), CLOSED[command], request)
    : command === 'setSlideLayout' ? wrongPair(request) : undefined;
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
