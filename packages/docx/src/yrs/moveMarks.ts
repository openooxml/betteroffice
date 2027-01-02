import type { mainDocument } from './headerFooterSave';
import { replaceModelSaveMember } from '../docx/modelSave';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';

const MARK = /<w:(moveFrom|moveTo)Range(Start|End)\b[^>]*?\bw:id="([^"]*)"[^>]*>/g;

/** The starts of tracked moves in `xml` that have no end: their kind, ID and place. */
function startsAlone(xml: string): { kind: string; id: string; at: number }[] {
  const marks = [...xml.matchAll(MARK)].map(({ 1: kind, 2: side, 3: id, index }) => ({ kind: kind!, side, id: id!, at: index }));
  return marks.filter(({ kind, side, id }) => side === 'Start' && !marks.some(other => other.side === 'End' && other.kind === kind && other.id === id));
}

/** Where the paragraphs of `xml` start and end, those of text boxes among them, in the order of their ends. */
function paragraphsOf(xml: string): { from: number; to: number }[] {
  const open: number[] = [], paragraphs: { from: number; to: number }[] = [];
  for (const { 0: tag, 1: close, 2: empty, index } of xml.matchAll(/<(\/?)w:p(?=[\s>/])(?:[^>"']|"[^"]*"|'[^']*')*?(\/?)>/g)) {
    if (close || empty) paragraphs.push({ from: empty ? index : open.pop() ?? index, to: index + tag.length });
    else open.push(index);
  }
  return paragraphs;
}

/**
 * `saved` with the end of every tracked move whose start the main document holds alone. Word writes the end of a moved
 * paragraph behind it, where the document model has no place for it. A start that stands alone in `opened` too is left as it is.
 */
export function withMoveEnds(
  saved: ArrayBuffer, { xml, document }: Pick<ReturnType<typeof mainDocument>, 'xml' | 'document'>, opened: () => string
): ArrayBuffer {
  if (!xml.includes('RangeStart')) return saved;
  const alone = startsAlone(xml);
  if (!alone.length) return saved;
  const before = startsAlone(opened()), paragraphs = paragraphsOf(xml), ends = new Map(paragraphs.map(({ from, to }) => [from, to]));
  const behind = (at: number) => at + /^\s*/.exec(xml.slice(at, at + 200))![0].length;
  const marks = alone.filter(({ kind, id }) => !before.some(other => other.kind === kind && other.id === id)).flatMap(({ kind, id, at }) => {
    // The innermost paragraph around the start is the first one to end, and a start between two stands in front of its own.
    const around = paragraphs.find(({ from, to }) => from < at && to > at);
    const inBox = around && xml.lastIndexOf('<w:txbxContent', at) > around.from && xml.lastIndexOf('</w:txbxContent', at) < xml.lastIndexOf('<w:txbxContent', at);
    let end = around && !inBox ? around.to : ends.get(paragraphs.reduce((next, { from }) => from > at && from < next ? from : next, Infinity));
    if (end === undefined) return [];
    // A move of several paragraphs goes on as long as the next one is moved too and starts no other move.
    for (let from = behind(end), to = ends.get(from); to !== undefined; from = behind(end), to = ends.get(from)) {
      const line = xml.slice(from, to);
      if (!line.includes(`<w:${kind} `) || /<w:move(?:From|To)RangeStart /.test(line)) break;
      end = to;
    }
    // A cell and a text box end with a paragraph.
    const last = /^<\/w:(?:tc|txbxContent)>/.test(xml.slice(behind(end), behind(end) + 20)) && xml.endsWith('</w:p>', end);
    return [{ end: last ? end - '</w:p>'.length : end, mark: `<w:${kind}RangeEnd w:id="${id}"/>` }];
  });
  if (!marks.length) return saved;
  let text = xml;
  for (const { end, mark } of marks.sort((a, b) => b.end - a.end)) text = text.slice(0, end) + mark + text.slice(end);
  return replaceModelSaveMember(saved, document, toBytes(text)) ??
    rezipPartsToArrayBuffer(new Map(Object.entries(unzipContainer(new Uint8Array(saved)))).set(document, toBytes(text)));
}
