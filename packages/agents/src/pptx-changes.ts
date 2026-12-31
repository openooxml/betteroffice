import type { Proposal, ShapeFill, ShapeSnapshot, SlideSnapshot, StorySnapshot } from '@betteroffice/pptx';
import type { SlideTextChange } from './pptx';

type Fields = Record<string, unknown>;
type Paragraph = StorySnapshot['paragraphs'][number];
type Style = Paragraph['runs'][number]['style'];
type ProposalChange = Proposal['changes'][number];
type Edit = Proposal['edits'][number];
type ChangeState = NonNullable<SlideTextChange['before']>;
type SlideState = Pick<ChangeState, 'title' | 'layoutId' | 'layoutName'>;

/** The slides of a proposal, read when a change asks for them, and what the read tools call them. */
export interface SlideStates {
  /** Undefined for a slide the proposal makes and removes again. */
  number(slideId: string): number | undefined;
  before(slideId: string): SlideSnapshot | undefined;
  after(slideId: string): SlideSnapshot | undefined;
  state(slide: SlideSnapshot): SlideState;
  layout(layoutId: string | null): Pick<ChangeState, 'layoutId' | 'layoutName'>;
}

const SHOWN_PARAGRAPHS = 4;
const SHOWN_RUNS = 8;
/** Above this many comparisons paragraphs are paired from both ends alone. */
const PAIRED_PARAGRAPHS = 40_000;
/** Compared field by field; every other value is shown whole. */
const NESTED = new Set(['position', 'points', 'outline', 'adjustments', 'table']);

const equal = (a: unknown, b: unknown) => JSON.stringify(a) === JSON.stringify(b);
const isFields = (value: unknown): value is Fields => typeof value === 'object' && value !== null && !Array.isArray(value);
const cut = (text: string, length: number) => text.length > length ? `${text.slice(0, /[\uD800-\uDBFF]/u.test(text.charAt(length - 1)) ? length - 1 : length)}…` : text;

/** The fields that differ, each side with its own values. */
function differences(before: Fields, after: Fields): [Fields, Fields] {
  const old: Fields = {}, now: Fields = {};
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
    const was = before[key] ?? null, is = after[key] ?? null;
    if (equal(was, is)) continue;
    [old[key], now[key]] = NESTED.has(key) && isFields(was) && isFields(is) ? differences(was, is) : [was, is];
  }
  return [old, now];
}

const paint = (fill: ShapeFill | null, color: string | null) => fill && !['none', 'solid'].includes(fill.type) ? fill : color;

/** A shape in the words of `pptx_read_slide`. Pictures are named, never shown. */
function shapeState(shape: ShapeSnapshot): Fields {
  const { x, y, width, height, rotationDeg, flipH, flipV } = shape.inherited ?? shape;
  const graphic = shape.graphic as { type?: string; grid?: unknown[]; rows?: unknown[] } | null;
  return {
    name: cut(shape.name, 200), type: shape.kind,
    geometry: shape.kind === 'shape' ? cut(shape.geometry, 100) : null,
    position: { points: { x: x / 12700, y: y / 12700, width: width / 12700, height: height / 12700 } },
    rotationDeg, flipH, flipV,
    fill: paint(shape.fill, shape.resolvedFillColor),
    outline: shape.outline && { color: shape.resolvedOutlineColor, widthPt: shape.outline.width === undefined ? null : shape.outline.width / 12700 },
    adjustments: Object.keys(shape.adjustValues).length ? shape.adjustValues : null,
    table: graphic?.type === 'table' ? { rows: graphic.rows?.length ?? 0, columns: graphic.grid?.length ?? 0 } : null,
    childCount: shape.children.length,
  };
}

/** A new or removed shape: what it has, without zeros. */
const present = (state: Fields) => Object.fromEntries(Object.entries(state).filter(([, value]) => value)) as ChangeState;

const textOf = (paragraph: Paragraph) => paragraph.runs.map(run => run.text).join('');

/** One style of a paragraph, character by character. */
const valuesOf = (paragraph: Paragraph, key: keyof Style): unknown[] => paragraph.runs.flatMap(run => new Array(run.text.length).fill(run.style[key] ?? null));

/** Whether a style differs where the text stays, or in the text that takes the place of other text. */
function styleDiffers(was: Paragraph, is: Paragraph, key: keyof Style, start: number, end: number): boolean {
  const old = valuesOf(was, key), now = valuesOf(is, key);
  for (let index = 0; index < start; index++) if (old[index] !== now[index]) return true;
  for (let index = 1; index <= end; index++) if (old[old.length - index] !== now[now.length - index]) return true;
  const spans = (values: unknown[]) => values.filter((value, index) => index === 0 || value !== values[index - 1]);
  const replaced = spans(old.slice(start, old.length - end)), inserted = spans(now.slice(start, now.length - end));
  if (!inserted.length) return false;
  if (replaced.length) return !equal(replaced, inserted);
  const beside = old.length ? old.slice(Math.max(0, start - 1), start + 1) : [null];
  return inserted.some(value => !beside.includes(value));
}

function runsWith(paragraph: Paragraph, keys: (keyof Style)[]) {
  const result: { text: string; formatting: Fields }[] = [];
  for (const run of paragraph.runs) {
    const formatting = Object.fromEntries(keys.map(key => [key, run.style[key] ?? null])), last = result.at(-1);
    if (last && equal(last.formatting, formatting)) last.text += run.text;
    else result.push({ text: run.text, formatting });
  }
  return {
    runs: result.slice(0, SHOWN_RUNS).map(run => ({ ...run, text: cut(run.text.replaceAll('\n', '\v'), 160) })),
    ...result.length > SHOWN_RUNS && { runCount: result.length },
  };
}

function paragraphDifferences(was: Paragraph, is: Paragraph): [Fields, Fields] | undefined {
  const old = textOf(was), now = textOf(is), shorter = Math.min(old.length, now.length);
  let start = 0, end = 0;
  while (start < shorter && old[start] === now[start]) start++;
  while (end < shorter - start && old[old.length - 1 - end] === now[now.length - 1 - end]) end++;
  const keys = [...new Set([...was.runs, ...is.runs].flatMap(run => Object.keys(run.style) as (keyof Style)[]))]
    .filter(key => styleDiffers(was, is, key, start, end));
  const state = (paragraph: Paragraph) => ({ alignment: paragraph.alignment, level: paragraph.level, bullet: paragraph.bulletJson && cut(paragraph.bulletJson, 256) });
  const [before, after] = differences(state(was), state(is));
  if (!keys.length && !Object.keys(after).length) return undefined;
  return [{ id: was.id, ...before, ...keys.length && runsWith(was, keys) }, { id: is.id, ...after, ...keys.length && runsWith(is, keys) }];
}

/** The longest run of equal keys in both lists, in order. */
function commonKeys(before: string[], after: string[]): [number, number][] {
  const result: [number, number][] = [], shorter = Math.min(before.length, after.length);
  let start = 0, end = 0;
  while (start < shorter && before[start] === after[start]) result.push([start, start++]);
  while (end < shorter - start && before[before.length - 1 - end] === after[after.length - 1 - end]) end++;
  const rows = before.length - end - start, columns = after.length - end - start;
  if (rows * columns && rows * columns <= PAIRED_PARAGRAPHS) {
    const lengths = Array.from({ length: rows + 1 }, () => new Array<number>(columns + 1).fill(0));
    for (let row = rows - 1; row >= 0; row--) for (let column = columns - 1; column >= 0; column--) {
      lengths[row]![column] = before[start + row] === after[start + column] ? lengths[row + 1]![column + 1]! + 1 : Math.max(lengths[row + 1]![column]!, lengths[row]![column + 1]!);
    }
    for (let row = 0, column = 0; row < rows && column < columns;) {
      if (before[start + row] === after[start + column]) result.push([start + row++, start + column++]);
      else if (lengths[row + 1]![column]! >= lengths[row]![column + 1]!) row++;
      else column++;
    }
  }
  for (let index = end; index > 0; index--) result.push([before.length - index, after.length - index]);
  return result;
}

/** What a review tells of a paragraph; a snapshot also keeps its source. */
const whole = ({ alignment, level, bulletJson, runs }: Paragraph) => JSON.stringify([alignment, level, bulletJson, runs]);

/** Each paragraph beside the one it was. Where every text stands as before, by place; else untouched ones first, then those with the same text, then those that keep place and id. An id alone does not tell: a paragraph can take over the id of one that is removed. */
function paragraphPairs(before: Paragraph[], after: Paragraph[], [key, ...others]: ((paragraph: Paragraph) => string)[] = [whole, textOf]): [Paragraph, Paragraph][] {
  if (!before.length || !after.length) return [];
  const inPlace = before.length === after.length ? after.map((paragraph, index): [Paragraph, Paragraph] => [before[index]!, paragraph]) : [];
  if (inPlace.every(([was, is]) => textOf(was) === textOf(is)) && inPlace.length) return inPlace;
  if (!key) return inPlace.filter(([was, is]) => was.id === is.id);
  const result: [Paragraph, Paragraph][] = [];
  let row = 0, column = 0;
  for (const [was, is] of [...commonKeys(before.map(key), after.map(key)), [before.length, after.length] as const]) {
    result.push(...paragraphPairs(before.slice(row, was), after.slice(column, is), others));
    if (was < before.length) result.push([before[was]!, after[is]!]);
    row = was + 1;
    column = is + 1;
  }
  return result;
}

/** The paragraphs whose formatting differs. New and removed ones show in the text. */
function formattingDifferences(before: ShapeSnapshot, after: ShapeSnapshot): [Fields, Fields] {
  const pairs = after.textStories.flatMap(story =>
    paragraphPairs(before.textStories.find(candidate => candidate.id === story.id)?.paragraphs ?? [], story.paragraphs)
      .map(([was, is]) => paragraphDifferences(was, is)).filter(pair => pair !== undefined));
  const side = (index: 0 | 1) => pairs.length ? {
    paragraphs: pairs.slice(0, SHOWN_PARAGRAPHS).map(pair => pair[index]),
    ...pairs.length > SHOWN_PARAGRAPHS && { paragraphCount: pairs.length },
  } : {};
  return [side(0), side(1)];
}

function changeOf(change: ProposalChange, slide: number): SlideTextChange {
  const same = change.oldText === change.newText;
  return {
    ref: change.shapeId ?? change.slideId, slide, story: '', start: 0,
    oldText: same ? '' : change.oldText, newText: same ? '' : change.newText,
    kind: change.kind, slideId: change.slideId, beforeIndex: change.beforeIndex, afterIndex: change.afterIndex,
  };
}

/** `wasIn` and `isIn` are the groups that hold the shape, where the proposal makes one or takes one apart. */
function shapeChange(change: ProposalChange, slide: number, wasIn: string | null, isIn: string | null): SlideTextChange {
  const entry = changeOf(change, slide);
  if (!change.before || !change.after) {
    return {
      ...entry, ...change.before && { before: present({ ...shapeState(change.before), parentId: wasIn }) },
      ...change.after && { after: present({ ...shapeState(change.after), parentId: isIn }) },
    };
  }
  const [old, now] = differences({ ...shapeState(change.before), parentId: wasIn }, { ...shapeState(change.after), parentId: isIn });
  // the read tools give a color without its transparency
  if (!('fill' in now) && !equal(change.before.fill, change.after.fill)) [old.fill, now.fill] = [change.before.fill, change.after.fill];
  // the cells of a table with other rows or columns are other cells
  const [oldText, newText] = now.table ? [{}, {}] : formattingDifferences(change.before, change.after);
  const before = { ...old, ...oldText } as ChangeState, after = { ...now, ...newText } as ChangeState;
  const fields = Object.keys(after), points = after.position?.points;
  const kind = entry.oldText !== entry.newText || after.table ? 'content'
    : change.beforeIndex != null && change.afterIndex != null && change.beforeIndex !== change.afterIndex ? 'reordered'
    : fields.length !== 1 || !points ? 'changed'
    : points.width === undefined && points.height === undefined ? 'moved' : 'resized';
  return { ...entry, kind, ...fields.length && { before, after } };
}

/** Whether the proposal makes a shape: by itself, or with its slide. */
const created = (proposal: Proposal, id: string, slideId: string) => Object.values(proposal.refs ?? {}).includes(id)
  || proposal.changes.some(change => !change.shapeId && change.kind === 'inserted' && change.slideId === slideId);

/** A member of a new group that the proposal does nothing else to: the engine reports the outermost group alone. */
function newMember(child: ShapeSnapshot, group: ProposalChange, wasIn: string | null, isIn: string | null, proposal: Proposal, slide: number): SlideTextChange {
  const entry: SlideTextChange = { ref: child.id, slide, story: '', start: 0, oldText: '', newText: '', kind: 'changed', slideId: group.slideId };
  if (!created(proposal, child.id, group.slideId)) return { ...entry, before: { parentId: wasIn }, after: { parentId: isIn } };
  const newText = child.textStories.flatMap(story => story.paragraphs.map(textOf)).join('\n');
  return { ...entry, kind: 'inserted', newText, after: present({ ...shapeState(child), parentId: isIn }) };
}

function slideChange(change: ProposalChange, slide: number, proposal: Proposal, slides: SlideStates): SlideTextChange[] {
  const entry = changeOf(change, (change.afterIndex ?? change.beforeIndex ?? slide - 1) + 1);
  const bare: SlideTextChange = { ...entry, oldText: '', newText: '' };
  const edits: Edit[] = proposal.edits.filter(edit => 'slideId' in edit
    && (edit.slideId.startsWith('@') ? proposal.refs?.[edit.slideId.slice(1)] : edit.slideId) === change.slideId);
  const all = <Type extends Edit['type']>(type: Type) => edits.filter((edit): edit is Extract<Edit, { type: Type }> => edit.type === type);
  if (change.kind === 'deleted') {
    const was = slides.before(change.slideId);
    return [{ ...entry, ...was && { before: slides.state(was) } }];
  }
  const result: SlideTextChange[] = [];
  const layouts = all('setSlideLayout'), backgrounds = all('setSlideBackground'), transitions = all('setSlideTransition'), visibility = all('setSlideHidden').at(-1);
  if (change.kind === 'inserted') {
    const is = slides.after(change.slideId);
    result.push({ ...entry, ...is && { after: { ...slides.state(is), ...is.background && { background: is.background }, ...is.transition && { transition: is.transition } } } });
  } else {
    if (change.kind === 'moved' || entry.oldText !== entry.newText) result.push(entry);
    const was = layouts.length || backgrounds.length || transitions.length ? slides.before(change.slideId) : undefined;
    const tell = (kind: 'layout' | 'background' | 'changed', state: Fields, now: Fields, more: ChangeState = {}) => {
      const [before, after] = differences(state, now);
      if (Object.keys({ ...after, ...more }).length) result.push({ ...bare, kind, ...Object.keys(before).length && { before }, after: { ...after, ...more } });
    };
    if (was && layouts.length) {
      // a mapped shape keeps its placeholder when a later edit sets another layout
      const placeholders = [...new Map(layouts.flatMap(layout => layout.mapping ?? []))].map(([shape, placeholder]) => ({ shape, layoutPlaceholder: String(placeholder) }));
      tell('layout', slides.layout(was.layoutPartPath), slides.layout(layouts.at(-1)!.layoutPartPath), placeholders.length ? { placeholders } : {});
    }
    if (was && backgrounds.length) {
      const is = slides.after(change.slideId);
      tell('background', { background: was.background ?? null }, { background: is?.background ?? null });
      // a background of the theme or a picture stands in no snapshot
      if (!result.some(told => told.kind === 'background') && is?.backgroundEdited !== was.backgroundEdited) result.push({ ...bare, kind: 'background' });
    }
    if (was && transitions.length) tell('changed', { transition: was.transition ?? null }, { transition: slides.after(change.slideId)?.transition ?? null });
    if (!result.length && !visibility || (layouts.length || backgrounds.length) && !result.some(told => told.kind === 'layout' || told.kind === 'background')) result.push({ ...bare, kind: 'changed' });
  }
  if (visibility) result.push({ ...bare, kind: visibility.hidden ? 'hidden' : 'shown' });
  return result;
}

/** What a reviewer sees of a proposal: texts where text changes, and before and after of everything else. Groups stand before their members. What the engine reports without a difference to name stays as `changed`; only a slide that the proposal makes and removes again is left out. */
export function slideChanges(proposal: Proposal, slides: SlideStates): SlideTextChange[] {
  const own = new Map(proposal.changes.flatMap(change => change.shapeId ? [[change.shapeId, change] as const] : []));
  // the group each shape was in or comes into, of those the proposal removes, takes apart or makes
  const wasIn = new Map<string, string>(), isIn = new Map<string, string>();
  const enter = (group: ShapeSnapshot, slideId: string) => {
    for (const child of group.children) {
      isIn.set(child.id, group.id);
      if (created(proposal, child.id, slideId)) enter(child, slideId);
    }
  };
  for (const { before, after, slideId } of proposal.changes) {
    if (before && !after) for (const child of before.children) wasIn.set(child.id, before.id);
    if (after && !before) enter(after, slideId);
  }
  const tell = (change: ProposalChange, id: string, slide: number): SlideTextChange[] => {
    const told = shapeChange(change, slide, wasIn.get(id) ?? null, isIn.get(id) ?? null);
    const members = (group: ShapeSnapshot): SlideTextChange[] => group.children.flatMap(child => {
      const known = own.get(child.id);
      return known ? tell(known, child.id, slide)
        : [newMember(child, change, wasIn.get(child.id) ?? null, group.id, proposal, slide), ...created(proposal, child.id, change.slideId) ? members(child) : []];
    });
    // a shape that goes from one group into another stands with the new one
    const left = change.before && !change.after ? change.before.children.filter(child => own.has(child.id) && !isIn.has(child.id)) : [];
    return [
      told, ...change.after && !change.before ? members(change.after) : [],
      ...left.flatMap(child => tell(own.get(child.id)!, child.id, slide)),
    ];
  };
  return proposal.changes.flatMap(change => {
    const slide = slides.number(change.slideId);
    if (slide === undefined) return [];
    if (!change.shapeId) return slideChange(change, slide, proposal, slides);
    return wasIn.has(change.shapeId) || isIn.has(change.shapeId) ? [] : tell(change, change.shapeId, slide);
  });
}
