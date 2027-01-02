import type { PptxDocument } from '../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import * as byMessage from '../../packages/pptx/src/wasm/editMessages';
import * as byText from '../pptx-native/js/edits';

/** A command in the form the engine of `doc` takes; the receipt as text shows the order of its fields too. */
export const runCommand = <K extends byMessage.CommandKind>(doc: object, command: K, args: byMessage.Commands[K][0]): string =>
  JSON.stringify(('commandMessage' in doc ? byMessage : byText).runCommand(doc as PptxDocument, command, args)) ?? 'nothing';

/** The deck after a colleague's update, as text. */
export const applyUpdate = (doc: object, update: Uint8Array): string =>
  JSON.stringify(('applyUpdateMessage' in doc ? byMessage : byText).applyUpdate(doc as PptxDocument, update));
