import { partOf, readModelSaveDirectory } from '../docx/modelSave';
import { partText } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { mainDocumentPart } from './headerFooterSave';

const TAG = /<(\/?)w:(commentRangeStart|commentRangeEnd|commentReference|tc|txbxContent|sdtContent|footnote|endnote)(?=[\s>/])((?:[^>"']|"[^"]*"|'[^']*')*?)(\/?)>/g;
const found = new WeakMap<ArrayBuffer, ReadonlySet<string>>();

/**
 * The parts of `file`, in lower case, that hold the marks of a comment which has more or fewer than one start, one end and one
 * reference, or has them in several parts, cells or boxes. Only a text written anew has them in order.
 */
export function partsWithStrayCommentMarks(file: ArrayBuffer): ReadonlySet<string> {
  let parts = found.get(file) as Set<string> | undefined;
  if (parts) return parts;
  const marks = new Map<string, { kind: string; place: string; part: string }[]>(), folder = mainDocumentPart(file).replace(/[^/]*$/, '').toLowerCase();
  for (const path of readModelSaveDirectory(file)?.keys() ?? Object.keys(unzipContainer(new Uint8Array(file)))) {
    if (!path.toLowerCase().startsWith(folder) || !/^(?!comments)[^/]*\.xml$/i.test(path.slice(folder.length))) continue;
    const xml = partText(partOf(file, path)) ?? '', places = [0];
    if (!xml.includes('<w:comment')) continue;
    let last = 0;
    for (const [, close, name, attributes, empty] of xml.matchAll(TAG)) {
      if (name!.startsWith('comment')) {
        const id = /\bw:id\s*=\s*["']([^"']*)["']/.exec(attributes!)?.[1];
        if (!close && id !== undefined) marks.set(id, [...(marks.get(id) ?? []), { kind: name!, place: `${path} ${places.at(-1)}`, part: path.toLowerCase() }]);
      } else if (close) places.pop();
      else if (!empty) places.push(last += 1);
    }
  }
  parts = new Set<string>();
  for (const all of marks.values()) {
    const whole = new Set(all.map(({ kind }) => kind)).size === all.length && new Set(all.map(({ place }) => place)).size === 1;
    if (!whole || (all.length !== 3 && !(all.length === 1 && all[0]!.kind === 'commentReference'))) for (const { part } of all) parts.add(part);
  }
  found.set(file, parts);
  return parts;
}
