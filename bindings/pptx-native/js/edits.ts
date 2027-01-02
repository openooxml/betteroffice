import type { CommandKind, Commands, ProfiledKind } from '../../../packages/pptx/src/wasm/editMessages';
import type { PptxDocument } from '../../../packages/pptx/src/wasm/generated/pptx_wasm.js';
import type { Profiled } from '../../../packages/pptx/src/types';
import type { PptxNativeExtras } from '../../native-extras-types';

type Doors = PptxNativeExtras['members']['PptxDocument'];
const call = (doc: PptxDocument, door: keyof Doors, args: object) =>
  JSON.parse((doc as unknown as Doors)[door](JSON.stringify(args)));

export const runCommand = <K extends CommandKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Commands[K][1] =>
  call(doc, `${command}Json`, args) ?? undefined;

export const runProfiledCommand = <K extends ProfiledKind>(doc: PptxDocument, command: K, args: Commands[K][0]): Profiled<Commands[K][1]> =>
  call(doc, `${command}ProfiledJson`, args);
