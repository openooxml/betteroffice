import { afterEach, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { rezipPartsToArrayBuffer, toBytes } from '../docx/rezip/parts';
import { preloadOpcWasm } from '../wasm/opc';
import type { YrsAuthor, YrsLoc, YrsParagraphLength, YrsSelectionContext, YrsStoryRange, YrsStorySegment } from './index';
import { preflightDocxCommand } from './residentCommandActions';
import { projectDocxEditState } from './residentCommandEditState';
import type {
  DocxCommandApplyContext, DocxCommandEnvelope, DocxCommandIntent, DocxCommandPosition, DocxCommandPreflightResult, DocxCommandSelection,
  DocxWorkerCommandEngine, DocxWorkerCommandState, PreparedDocxCommand, ResolvedDocxCommandSelection,
} from './residentCommandProtocol';
import {
  TIMEOUT, closeCommandEngines, command, context, openCommandEngine, selection, type CommandArm,
} from './residentCommandTestSupport';
import { tableAnchors, type TablePayload } from './storyPlainText';
import { tableBoundaryDeleteTarget as publicTableBoundaryDeleteTarget } from './tableBoundaryDelete';
import { isUnavailableTablePayload } from './yrsPositionProjection';

afterEach(closeCommandEngines);

interface TableDeleteReader {
  paragraphSpans(story: string): readonly YrsParagraphLength[];
  paragraphSegments(story: string, indices: readonly number[]): YrsStorySegment[][];
}

function tableBoundaryDeleteTarget(
  reader: TableDeleteReader,
  at: YrsLoc,
  direction: 'backward' | 'forward'
): YrsLoc | null {
  const spans = reader.paragraphSpans(at.story);
  let index = spans.findIndex(span => span.paraId === at.paraId);
  if (index < 0) return null;
  let offset = at.offset;
  if (direction === 'forward' && offset === spans[index]!.length) {
    index += 1;
    offset = 0;
    if (index === spans.length) return null;
  }
  let start = 0;
  for (const segment of reader.paragraphSegments(at.story, [index])[0] ?? []) {
    const width = segment.kind === 'text' ? segment.text.length : 1;
    if (segment.kind === 'embed' && segment.embedKind === 'table' &&
      (direction === 'backward' ? offset === start + width || offset === start : offset === start)) {
      if (direction === 'forward' || isUnavailableTablePayload(segment.payload) || !Array.isArray(segment.payload.rows)) return at;
      const cell = tableAnchors(segment.payload as unknown as TablePayload).anchors.at(-1);
      const paragraph = cell && reader.paragraphSpans(cell.story).at(-1);
      return cell && paragraph
        ? { story: cell.story, paraId: paragraph.paraId, offset: paragraph.length }
        : at;
    }
    start += width;
    if (start > offset) break;
  }
  return null;
}

const LONE_SURROGATE = /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u;

function stickyPositionKey(story: string, bytes: Uint8Array): string {
  return `${story}\0${Array.from(bytes).join(',')}`;
}

function position(value: unknown): value is DocxCommandPosition {
  if (!value || typeof value !== 'object' || Array.isArray(value) ||
    Object.keys(value).some((key) => !['story', 'paraId', 'offset', 'sticky'].includes(key))) return false;
  const at = value as DocxCommandPosition;
  return typeof at.story === 'string' && at.story.length > 0 &&
    typeof at.paraId === 'string' && at.paraId.length > 0 &&
    !LONE_SURROGATE.test(at.story) && !LONE_SURROGATE.test(at.paraId) &&
    Number.isSafeInteger(at.offset) && at.offset >= 0 && at.offset <= 0xffffffff &&
    (at.sticky === undefined || (at.sticky instanceof Uint8Array && at.sticky.length > 0));
}

function commandSelectionRange(
  engine: Pick<DocxWorkerCommandEngine, 'geometryReader'>,
  selected: DocxCommandSelection
): YrsStoryRange | null {
  if (!selected || typeof selected !== 'object' || Array.isArray(selected) ||
    Object.keys(selected).some((key) => !['anchor', 'focus'].includes(key)) ||
    !position(selected.anchor) || !position(selected.focus) ||
    selected.anchor.story !== selected.focus.story) return null;
  const { anchor, focus } = selected;
  if (!engine.geometryReader.hasStory(anchor.story)) return null;
  if ([anchor, focus].some((at) => engine.geometryReader.paragraphIdCount(at.story, at.paraId) !== 1)) return null;
  if (anchor.paraId !== focus.paraId) {
    const paragraphs = engine.geometryReader.paragraphSpans(anchor.story);
    const indices = [anchor, focus].map((at) => paragraphs.findIndex(({ paraId }) => paraId === at.paraId));
    if (indices.some((index) => index < 0)) return null;
    for (const paragraph of paragraphs.slice(Math.min(...indices), Math.max(...indices) + 1)) {
      if (engine.geometryReader.paragraphIdCount(anchor.story, paragraph.paraId) !== 1) return null;
    }
  }
  const offsets = [anchor, focus].map((at) => {
    const span = engine.geometryReader.locateParagraph(at.story, at.paraId);
    return at.offset <= span.end - span.start ? span.start + at.offset : -1;
  });
  if (offsets.some((offset) => offset < 0)) return null;
  const [start, end] = offsets[0]! <= offsets[1]! ? [anchor, focus] : [focus, anchor];
  return {
    story: start.story,
    start: { paraId: start.paraId, offset: start.offset },
    end: { paraId: end.paraId, offset: end.offset },
  };
}

function readCommandSelection(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  selected = state.selection,
  requireSticky = false
): ResolvedDocxCommandSelection {
  if (!selected || typeof selected !== 'object' || Array.isArray(selected) ||
    Object.keys(selected).some((key) => !['anchor', 'focus'].includes(key)) ||
    !position(selected.anchor) || !position(selected.focus) ||
    selected.anchor.story !== selected.focus.story) return { ok: false, reason: 'invalid-selection' };
  const resolve = (at: DocxCommandPosition): DocxCommandPosition | null => {
    if (!at.sticky) return requireSticky ? null : { ...at };
    const issued = state.stickyPositions.get(stickyPositionKey(at.story, at.sticky));
    if (!issued || issued.story !== at.story || !engine.geometryReader.hasStory(issued.story)) return null;
    const resolved = engine.resolveStickyPosition(issued);
    return resolved && resolved.story === at.story ? { ...resolved, sticky: at.sticky.slice() } : null;
  };
  const anchor = resolve(selected.anchor);
  const focus = resolve(selected.focus);
  if (!anchor || !focus) return { ok: false, reason: 'stale-anchor' };
  const selection = { anchor, focus };
  const range = commandSelectionRange(engine, selection);
  return range ? { ok: true, selection, range } : { ok: false, reason: 'invalid-selection' };
}

function resolveCommandSelection(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  command: DocxCommandEnvelope,
  context: DocxCommandApplyContext
): ResolvedDocxCommandSelection {
  if (!command.basis || !Number.isSafeInteger(command.basis.epoch) || command.basis.epoch < 0 ||
    !Number.isSafeInteger(command.basis.version) || command.basis.version < 0 ||
    command.basis.epoch !== context.basis.epoch || command.basis.version !== context.basis.version ||
    command.basis.version > context.currentVersion) return { ok: false, reason: 'stale-anchor' };
  const stale = command.basis.version !== context.currentVersion;
  if (stale && command.expectVersion) return { ok: false, reason: 'stale-version' };
  if (!command.payload || typeof command.payload !== 'object' || Array.isArray(command.payload)) {
    return { ok: false, reason: 'invalid-payload' };
  }
  const payload = command.payload as { selection?: DocxCommandSelection };
  const dependent = payload.selection === undefined && command.afterSeq !== undefined;
  const merges = state.remoteMerges;
  const behindMerges = merges?.to === context.currentVersion && merges.from <= command.basis.version;
  if (stale && payload.selection === undefined && !dependent && !behindMerges) return { ok: false, reason: 'stale-anchor' };
  if (dependent && (!Number.isSafeInteger(command.afterSeq) || command.afterSeq! <= 0 ||
    command.afterSeq! >= command.seq || !context.predecessorSelection)) {
    return { ok: false, reason: 'stale-anchor' };
  }
  const selected = payload.selection !== undefined ? payload.selection : dependent ? context.predecessorSelection : state.selection;
  return readCommandSelection(engine, state, selected, stale && !dependent);
}

const cancelledPreeditRedo = new WeakSet<DocxWorkerCommandState>();

function collapsed(range: YrsStoryRange): boolean {
  return range.start.paraId === range.end.paraId && range.start.offset === range.end.offset;
}

function deleteRange(
  engine: DocxWorkerCommandEngine, range: YrsStoryRange, backward: boolean, count: number, skipDeleted: boolean,
  paragraphSegments: DocxWorkerCommandEngine['paragraphSegments']
): YrsStoryRange | null {
  if (!collapsed(range)) return range;
  const spans = engine.geometryReader.paragraphSpans(range.story);
  let index = spans.findIndex(({ paraId }) => paraId === range.start.paraId);
  if (index < 0) return null;
  let offset = range.start.offset;
  const paragraphs = new Map<number, { text: string; deleted: Array<[number, number]> }>();
  const paragraphAt = (index: number) => {
    let paragraph = paragraphs.get(index);
    if (paragraph === undefined) {
      paragraph = { text: '', deleted: [] };
      for (const segment of paragraphSegments(range.story, [index])[0] ?? []) {
        const text = segment.kind === 'text' ? segment.text : segment.kind === 'pilcrow' ? '\n' : '\uFFFC';
        if (skipDeleted && !(segment.kind === 'embed' && segment.embedKind === 'table') && (segment.attributes.del != null ||
          (segment.kind === 'pilcrow' && segment.properties.pPrDel != null))) {
          paragraph.deleted.push([paragraph.text.length, paragraph.text.length + text.length]);
        }
        paragraph.text += text;
      }
      paragraphs.set(index, paragraph);
    }
    return paragraph;
  };
  const tableBoundary = () => tableBoundaryDeleteTarget({
    paragraphSpans: story => story === range.story ? spans : engine.geometryReader.paragraphSpans(story),
    paragraphSegments,
  }, { story: range.story, paraId: spans[index]!.paraId, offset }, backward ? 'backward' : 'forward');
  for (let left = count; left > 0; left -= 1) {
    const text = paragraphAt(index).text;
    const boundary = backward ? offset === 0 || text[offset - 1] === '\uFFFC' :
      offset === spans[index]!.length || text[offset] === '\uFFFC';
    if (boundary && tableBoundary()) break;
    if (backward) {
      if (offset === 0) {
        if (index === 0) break;
        offset = spans[--index]!.length;
      } else {
        const { text } = paragraphAt(index);
        offset -= 1;
        if (offset > 0 && /[\uDC00-\uDFFF]/u.test(text[offset]!) && /[\uD800-\uDBFF]/u.test(text[offset - 1]!)) offset -= 1;
      }
    } else {
      if (skipDeleted) {
        for (;;) {
          const deleted = paragraphAt(index).deleted.find(([start, end]) => start <= offset && offset < end);
          if (!deleted) break;
          offset = deleted[1];
          if (offset > spans[index]!.length) {
            if (index === spans.length - 1) {
              offset = spans[index]!.length;
              break;
            }
            index += 1;
            offset = 0;
          }
        }
        if (tableBoundary()) break;
      }
      if (offset === spans[index]!.length) {
        if (index === spans.length - 1) break;
        index += 1;
        offset = 0;
      } else {
        offset += paragraphAt(index).text.codePointAt(offset)! > 0xffff ? 2 : 1;
      }
    }
  }
  const target = { paraId: spans[index]!.paraId, offset };
  const expanded = {
    story: range.story, start: backward ? target : range.start, end: backward ? range.end : target,
  };
  return commandSelectionRange(engine, {
    anchor: { story: range.story, ...expanded.start }, focus: { story: range.story, ...expanded.end },
  }) ? expanded : null;
}

function projectCommandEditState(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  resolved: ReturnType<typeof readCommandSelection> | null,
  toolbar?: YrsSelectionContext
): ReturnType<typeof projectDocxEditState> {
  const editState = projectDocxEditState(engine, state, resolved, toolbar);
  if (cancelledPreeditRedo.has(state)) editState.canRedo = false;
  return editState;
}

function mainPreflight(
  engine: DocxWorkerCommandEngine,
  state: DocxWorkerCommandState,
  envelope: DocxCommandEnvelope,
  context: DocxCommandApplyContext,
): DocxCommandPreflightResult {
  const refuse = (reason: string): DocxCommandPreflightResult => {
    const corrected = state.selection ? readCommandSelection(engine, state) : null;
    return { status: 'refused', reason, selection: corrected?.ok ? corrected.selection : null,
      editState: projectCommandEditState(engine, state, corrected) };
  };
  const readOnly = state.readOnly && !context.replayPreviouslyApplied;
  if (envelope.kind !== 'deleteBackward' && envelope.kind !== 'deleteForward') throw new Error('Expected a delete command');
  const command = envelope as Extract<DocxCommandIntent, { kind: 'deleteBackward' | 'deleteForward' }>;
  const resolved = resolveCommandSelection(engine, state, command, context);
  if (!resolved.ok) return refuse(resolved.reason);
  if (readOnly) return refuse('read-only');
  let range = resolved.range;
  if (command.kind === 'deleteBackward' || command.kind === 'deleteForward') {
    const story = range.story;
    const segments = new Map<number, YrsStorySegment[]>();
    const paragraphSegments: DocxWorkerCommandEngine['paragraphSegments'] = (readStory, indices) => {
      if (readStory !== story) return engine.paragraphSegments(readStory, indices);
      return indices.map(index => {
        let paragraph = segments.get(index);
        if (paragraph === undefined) {
          paragraph = engine.paragraphSegments(story, [index])[0] ?? [];
          segments.set(index, paragraph);
        }
        return paragraph;
      });
    };
    if (collapsed(range)) {
      const target = tableBoundaryDeleteTarget({
        paragraphSpans: story => engine.geometryReader.paragraphSpans(story),
        paragraphSegments,
      }, { story: range.story, ...range.start }, command.kind === 'deleteBackward' ? 'backward' : 'forward');
      if (target) return { status: 'ready', prepared: {
        command: structuredClone(command), selection: { anchor: target, focus: target },
        range: {
          story: target.story, start: { paraId: target.paraId, offset: target.offset },
          end: { paraId: target.paraId, offset: target.offset },
        },
      } };
    }
    const expanded = deleteRange(engine, range, command.kind === 'deleteBackward', command.payload.count ?? 1,
      command.kind === 'deleteForward' && command.payload.suggesting !== undefined, paragraphSegments);
    if (!expanded) return refuse('unsupported-delete-target');
    range = expanded;
  }
  const prepared: PreparedDocxCommand = {
    command: structuredClone(command), selection: resolved.selection, range,
  };
  return { status: 'ready', prepared };
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const OPC = 'http://schemas.openxmlformats.org/package/2006';
const OFFICE = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"`;
const SUGGESTING: YrsAuthor = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
const DELETE_KINDS = ['deleteBackward', 'deleteForward'] as const;
const id = (value: number) => value.toString(16).padStart(8, '0');
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (value: number, inner: string) => `<w:p w14:paraId="${id(value)}">${inner}</w:p>`;
const table = (value: number) => '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>' +
  `<w:tr><w:tc>${paragraph(value, run('Table cell'))}</w:tc></w:tr></w:tbl>`;

async function fixture(): Promise<Uint8Array> {
  await preloadOpcWasm(new Uint8Array(readFileSync(new URL('../wasm/generated/opc/ooxml_opc_bg.wasm', import.meta.url))));
  const story = (start: number, name: string) => [0, 1, 2].map(index => paragraph(start + index, run(`${name} ${index}`))).join('');
  const parts: Array<[string, string, string, string]> = [
    ['header', 'header1', 'rIdHeader', `<w:hdr ${NS}>${story(0x20, 'Header')}</w:hdr>`],
    ['footer', 'footer1', 'rIdFooter', `<w:ftr ${NS}>${story(0x30, 'Footer')}</w:ftr>`],
    ['footnotes', 'footnotes', 'rIdNotes',
      `<w:footnotes ${NS}><w:footnote w:id="1">${story(0x40, 'Footnote')}</w:footnote></w:footnotes>`],
  ];
  const body = table(0x101) + paragraph(1, run('A😀B before table')) + table(0x102) +
    paragraph(2, run('After table')) + paragraph(3, '') +
    paragraph(4, run('Kept ') + '<w:del w:id="1" w:author="Writer" w:date="2026-01-01T00:00:00Z">' +
      '<w:r><w:delText>gone</w:delText></w:r></w:del>' + run(' tail')) +
    paragraph(5, run('Before the final table') + '<w:r><w:footnoteReference w:id="1"/></w:r>') + table(0x103);
  const section = '<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>' +
    '<w:footerReference w:type="default" r:id="rIdFooter"/></w:sectPr>';
  const entries = new Map<string, Uint8Array>([
    ['[Content_Types].xml', toBytes(
      `<Types xmlns="${OPC}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${OFFICE}.document.main+xml"/>` +
      parts.map(([kind, name]) => `<Override PartName="/word/${name}.xml" ContentType="${OFFICE}.${kind}+xml"/>`).join('') + '</Types>'
    )],
    ['_rels/.rels', toBytes(`<Relationships xmlns="${OPC}/relationships">` +
      `<Relationship Id="rIdDoc" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`)],
    ['word/_rels/document.xml.rels', toBytes(`<Relationships xmlns="${OPC}/relationships">` +
      parts.map(([kind, name, rel]) => `<Relationship Id="${rel}" Type="${R}/${kind}" Target="${name}.xml"/>`).join('') + '</Relationships>')],
    ['word/document.xml', toBytes(`<w:document ${NS}><w:body>${body}${section}</w:body></w:document>`)],
  ]);
  for (const [, name, , xml] of parts) entries.set(`word/${name}.xml`, toBytes(xml));
  return new Uint8Array(rezipPartsToArrayBuffer(entries));
}

function countingReader(arm: CommandArm, missingUnit = false) {
  const spans = spyOn(arm.native, 'paragraph_spans');
  const spanRequests = spyOn(arm.engine.geometryReader, 'paragraphSpans');
  const segments = spyOn(arm.native, 'story_segment_units');
  const unit = spyOn(arm.native, 'paragraph_unit');
  if (missingUnit) unit.mockReturnValue(-1);
  const locations = spyOn(arm.native, 'locate_paragraph');
  const ids = spyOn(arm.native, 'paragraph_id_count');
  const reads = [spans, segments, unit, locations, ids];
  return {
    run(preflight: typeof mainPreflight, intent: DocxCommandEnvelope) {
      for (const read of [...reads, spanRequests]) read.mockClear();
      const result = preflight(arm.engine, arm.state, intent, context(arm, intent));
      return {
        result,
        total: reads.reduce((total, read) => total + read.mock.calls.length, 0),
        spans: spanRequests.mock.calls.length,
        nativeSpans: spans.mock.calls.length,
        paragraphs: segments.mock.calls.flatMap(([story, indices]) =>
          Array.from(indices, index => ({ story, index }))),
        units: unit.mock.calls.length,
      };
    },
    restore() {
      for (const read of [...reads, spanRequests]) read.mockRestore();
    },
  };
}

function withoutSessionVersion<T>(result: T): T {
  const { editState } = result as { editState?: object };
  return editState ? { ...result, editState: { ...editState, documentVersion: undefined } } : result;
}

function comparePreflights(base: CommandArm, current: CommandArm, missingUnit = false) {
  const main = countingReader(base);
  const resident = countingReader(current, missingUnit);
  return {
    check(intent: DocxCommandEnvelope, label: string) {
      const expected = main.run(mainPreflight, intent);
      const actual = resident.run(preflightDocxCommand, intent);
      expect(withoutSessionVersion(actual.result), label).toEqual(withoutSessionVersion(expected.result));
      expect(actual.total, label).toBeLessThanOrEqual(expected.total);
      return { expected, actual };
    },
    restore() {
      main.restore();
      resident.restore();
    },
  };
}

test('delete preflight matches main for carets and reversed selections in every story within main’s read budget', async () => {
  const bytes = await fixture();
  const base = await openCommandEngine([], { bytes });
  const current = await openCommandEngine([], { bytes });
  const stories = current.engine.geometryReader.storyIds();
  expect(stories).toEqual(expect.arrayContaining(['body', 'hf:rIdHeader', 'hf:rIdFooter', 'fn:1']));
  const spans = new Map(stories.map(story => [story, current.engine.geometryReader.paragraphSpans(story)]));
  for (const story of stories) base.engine.geometryReader.paragraphSpans(story);
  const comparison = comparePreflights(base, current);
  try {
    for (const [story, paragraphs] of spans) {
      for (const { paraId, length } of paragraphs) {
        for (const offset of new Set([0, Math.min(1, length), Math.floor(length / 2), Math.max(0, length - 1), length])) {
          for (const kind of DELETE_KINDS) {
            for (const [count, suggesting] of [[1, undefined], [1, SUGGESTING], [5, SUGGESTING]] as const) {
              const intent = command(current, kind, {
                selection: selection(paraId, offset, offset, story), count, ...(suggesting ? { suggesting } : {}),
              });
              comparison.check(intent, `${kind} ${story}/${paraId}@${offset} x${count}${suggesting ? ' suggesting' : ''}`);
            }
          }
        }
      }
      for (const width of [2, 3]) {
        for (let index = 0; index + width <= paragraphs.length; index += 1) {
          const first = paragraphs[index]!;
          const last = paragraphs[index + width - 1]!;
          const start = { story, paraId: first.paraId, offset: Math.min(1, first.length) };
          const end = { story, paraId: last.paraId, offset: last.length };
          for (const [anchor, focus] of [[start, end], [end, start]] as const) {
            for (const kind of DELETE_KINDS) {
              const intent = command(current, kind, { selection: { anchor, focus } });
              comparison.check(intent, `${kind} ${story}/${anchor.paraId} to ${focus.paraId}`);
            }
          }
        }
      }
    }

    const body = spans.get('body')!;
    const before = body.find(span => span.paraId === id(1))!;
    const after = body.find(span => span.paraId === id(2))!;
    const end = body.find(span => span.paraId === id(5))!;
    for (const [span, offset, kind] of [
      [before, before.length, 'deleteForward'],
      [after, 0, 'deleteBackward'],
      [after, 1, 'deleteBackward'],
      [body[0]!, 0, 'deleteForward'],
      [end, end.length, 'deleteForward'],
    ] as const) {
      const intent = command(current, kind, { selection: selection(span.paraId, offset) });
      const { actual, expected } = comparison.check(intent, `${kind} body/${span.paraId}@${offset} at table`);
      expect(actual.result.status).toBe('ready');
      expect(actual.paragraphs).toEqual(expected.paragraphs);
      expect(actual.spans).toBe(expected.spans);
      expect(actual.total).toBe(expected.total);
      if (kind === 'deleteForward') {
        expect(actual.result).toMatchObject({ status: 'ready', prepared: { selection: selection(span.paraId, offset) } });
        expect(actual.paragraphs).toHaveLength(1);
      } else {
        expect(actual.result).toMatchObject({ status: 'ready', prepared: { selection: {
          anchor: { story: 'body:t1:r0c0' }, focus: { story: 'body:t1:r0c0' },
        } } });
      }
    }
  } finally {
    comparison.restore();
  }
}, TIMEOUT);

test('interior deletes read only the caret unit and paragraph boundaries use main’s reads', async () => {
  const bodyXml = paragraph(1, run('First 😀 paragraph')) + paragraph(2, run('Before table')) + table(0x101) +
    paragraph(3, run('Last paragraph'));
  const base = await openCommandEngine([], { bodyXml });
  const current = await openCommandEngine([], { bodyXml });
  const comparison = comparePreflights(base, current);
  try {
    const first = id(1);
    for (const [kind, offset] of [['deleteBackward', 8], ['deleteForward', 6]] as const) {
      const intent = command(current, kind, { selection: selection(first, offset) });
      const { actual } = comparison.check(intent, kind);
      expect(actual.result.status).toBe('ready');
      expect(actual.spans).toBe(0);
      expect(actual.nativeSpans).toBe(0);
      expect(actual.paragraphs).toEqual([{ story: 'body', index: 0 }]);
      expect(actual.units).toBe(1);
    }
    const beforeTable = id(2);
    const end = 'Before table'.length;
    for (const [kind, paraId, offset] of [
      ['deleteForward', beforeTable, end],
      ['deleteForward', first, 'First 😀 paragraph'.length],
      ['deleteBackward', beforeTable, 0],
      ['deleteForward', first, 0],
      ['deleteBackward', first, 'First 😀 paragraph'.length],
    ] as const) {
      for (const arm of [base, current]) arm.engine.geometryReader.paragraphSpans('body');
      const intent = command(current, kind, { selection: selection(paraId, offset) });
      const { actual, expected } = comparison.check(intent, `${kind} ${paraId}@${offset}`);
      expect(actual.units).toBe(0);
      expect(actual.spans).toBe(expected.spans);
      expect(actual.paragraphs).toEqual(expected.paragraphs);
      expect(actual.total).toBe(expected.total);
      if (kind === 'deleteForward' && paraId === beforeTable) {
        expect(actual.paragraphs).toEqual([{ story: 'body', index: 2 }]);
        expect(actual.result).toMatchObject({ status: 'ready', prepared: { selection: selection(paraId, offset) } });
      }
    }
  } finally {
    comparison.restore();
  }
}, TIMEOUT);

test('duplicate and missing paragraph IDs and a failed ordinal lookup match main’s results and read budget', async () => {
  const texts = ['First', 'Second', 'Third', 'Fourth', 'Fifth'];
  const base = await openCommandEngine(texts);
  const current = await openCommandEngine(texts);
  for (const { engine, native } of [base, current]) {
    const { end } = engine.geometryReader.locateParagraph('body', id(4));
    native.apply_seed_raw_ops('body', JSON.stringify([{ op: 'setEmbedAttr', index: end, key: 'paraId', value: id(2) }]));
    expect(engine.geometryReader.paragraphIdCount('body', id(2))).toBe(2);
    expect(engine.geometryReader.paragraphIdCount('body', id(4))).toBe(0);
    engine.geometryReader.paragraphSpans('body');
  }
  const comparison = comparePreflights(base, current, true);
  try {
    const aroundDuplicate = { anchor: selection(id(1), 1).anchor, focus: selection(id(3), 1).focus };
    for (const kind of DELETE_KINDS) {
      for (const selected of [selection(id(2), 1), selection(id(4), 1), aroundDuplicate,
        { anchor: aroundDuplicate.focus, focus: aroundDuplicate.anchor }]) {
        const { actual, expected } = comparison.check(command(current, kind, { selection: selected }), `${kind} ${JSON.stringify(selected)}`);
        expect(actual.result).toMatchObject({ status: 'refused', reason: 'invalid-selection' });
        expect(actual.units).toBe(expected.units);
      }
      const { actual, expected } = comparison.check(command(current, kind, { selection: selection(id(1), 2) }), `${kind} lookup -1`);
      expect(actual.result.status).toBe('ready');
      expect(actual.units).toBe(1);
      expect(actual.spans).toBe(expected.spans);
      expect(actual.paragraphs).toEqual(expected.paragraphs);
    }
  } finally {
    comparison.restore();
  }
}, TIMEOUT);

test('the public table-boundary reader uses spans even with a failed optional lookup or missing pilcrow', () => {
  const at = { story: 'body', paraId: id(1), offset: 1 };
  const noPilcrow: YrsStorySegment[] = [{ kind: 'text', text: 'abc', attributes: {} }];
  const reader = {
    paragraphSpans: () => [{ paraId: at.paraId, length: 3 }],
    paragraphSegments: () => [noPilcrow],
    paragraphUnit: () => -1,
  };
  expect(publicTableBoundaryDeleteTarget(reader, at, 'forward')).toBe(tableBoundaryDeleteTarget(reader, at, 'forward'));
  expect(publicTableBoundaryDeleteTarget(reader, at, 'backward')).toBeNull();
  const tableAt = { ...at, offset: 0 };
  const tableReader = {
    ...reader,
    paragraphSegments: (): YrsStorySegment[][] => [[{ kind: 'embed', embedKind: 'table', payload: {}, attributes: {} }]],
  };
  expect(publicTableBoundaryDeleteTarget(tableReader, tableAt, 'forward')).toEqual(tableAt);
});
