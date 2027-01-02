import type { CommandKind, Commands, ProfiledKind, ProfileOf } from '../../../packages/pptx/src/wasm/editMessages';
import type { PptxDocument } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { DeckSnapshot, Profiled } from '../../../packages/pptx/src/types';
import type { PptxNativeExtras } from '../../native-extras-types';

type Doors = PptxNativeExtras['members']['PptxDocument'];
const call = (doc: PptxDocument, door: `${CommandKind | `${ProfiledKind}Profiled`}Json`, args: object) =>
  JSON.parse(((doc as unknown as Doors)[door](JSON.stringify(args)) as string | undefined) ?? 'null');

export const runCommand = <K extends CommandKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Commands[K][1] =>
  call(doc, `${command}Json`, args) ?? undefined;

export const runProfiledCommand = <K extends ProfiledKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Profiled<Commands[K][1], ProfileOf<K>> =>
  call(doc, `${command}ProfiledJson`, args);

export const applyUpdate = (doc: PptxDocument, update: Uint8Array): DeckSnapshot =>
  JSON.parse((doc as unknown as Doors).applyUpdateJson(update));
