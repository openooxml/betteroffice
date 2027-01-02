import { presentationContexts } from '../wasm/presentationContext';
import { isDirectMutation, prepareDirectMutation, type DirectMutationMethod } from '@betteroffice/shared/pptxCommandArguments';
import type { PptxEditStep } from '../edits';
import type { ProposalEdit } from '../proposals';
import type { ShapeSnapshot } from '../types';
import { presentationMetadata, type PresentationHandle } from '../wasm/loader';
import type { PresentationCommandMutation } from './commandProtocol';
import { findTopLevelShape } from './commandShapes';

type DirectMutation = Extract<PresentationCommandMutation, { method: DirectMutationMethod }>;

function isDirectCommandMutation(mutation: PresentationCommandMutation): mutation is DirectMutation {
  return isDirectMutation(mutation.method);
}

/** @internal */
export function prepareCommandOperation(handle: PresentationHandle, mutation: PresentationCommandMutation): (() => unknown) | null {
  if (!mutation || !Array.isArray(mutation.args)) return null;
  if (isDirectCommandMutation(mutation)) return () => {
    const direct = prepareDirectMutation(mutation)!;
    return Reflect.apply(handle[direct.method], handle, direct.args);
  };
  return prepareOperation(handle, mutation);
}

/** Whether one of the shapes is a table that no file holds yet: a shared deck takes no copy of it. */
function holdsNewTable(shapes: readonly ShapeSnapshot[]): boolean {
  return shapes.some(({ sourceId, graphic, children }) =>
    sourceId === 0 && (graphic as { type?: string } | null)?.type === 'table' || holdsNewTable(children));
}

function normalizeShapeColor(color: unknown): string | undefined {
  if (typeof color !== 'string') return;
  const hex = color.startsWith('#') ? color.slice(1) : color;
  if (hex.length === 6 && /^[0-9a-f]{6}$/i.test(hex)) return `#${hex.toUpperCase()}`;
}

function prepareOperation(handle: PresentationHandle, mutation: Exclude<PresentationCommandMutation, DirectMutation>): (() => unknown) | null {
  if (mutation.args.length > (mutation.method === 'insertTableColumn' ? 6 : 5)) return null;
  const { method, args } = mutation;
  const snapshot = handle.snapshot();
  const text = (value: unknown, limit = 1e6): value is string => typeof value === 'string' && value.length <= limit &&
    !/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ud800-\udfff\ufffe\uffff]/u.test(value);
  const position = (value: unknown): value is { xEmu: number; yEmu: number } => Boolean(value && typeof value === 'object' &&
    ['xEmu', 'yEmu'].every((key) => Number.isSafeInteger((value as Record<string, unknown>)[key])));
  const commentDraft = (value: unknown) => Boolean(value && typeof value === 'object' &&
    text((value as Record<string, unknown>).author, 1024) && text((value as Record<string, unknown>).text) &&
    (value as { text: string }).text.length > 0 &&
    text((value as Record<string, unknown>).created, 128) && Number.isFinite(Date.parse((value as { created: string }).created)) &&
    ((value as { initials?: string }).initials === undefined || text((value as { initials: string }).initials, 128)));
  if (method === 'insertTableRow' || method === 'deleteTableRow' || method === 'insertTableColumn' || method === 'deleteTableColumn') {
    const insert = method === 'insertTableRow' || method === 'insertTableColumn';
    if (args.length < (insert ? 4 : 3) || args.length > (method === 'insertTableColumn' ? 6 : insert ? 5 : 3)) return null;
    const [slide, shape, index] = args;
    if (!text(slide, 1024) || !text(shape, 1024) || !Number.isSafeInteger(index) || index < 0) return null;
    const admitted = (position?: 'before' | 'after', cells?: readonly string[], width?: 'split' | 'copy') => {
      try { handle.checkTableEdit(method, slide, shape, index, position, cells, width); return true; }
      catch { return false; }
    };
    if (method === 'insertTableRow' || method === 'insertTableColumn') {
      const position = args[3];
      const cells = args[4];
      if (position !== 'before' && position !== 'after' || cells !== undefined && (!Array.isArray(cells) || cells.length > 1000 || cells.some(cell => !text(cell, 16000)))) return null;
      const width = args[5];
      if (width !== undefined && width !== 'split' && width !== 'copy') return null;
      if (method === 'insertTableColumn') {
        return admitted(position, cells, width) ? () => handle.insertTableColumn(slide, shape, index, position, cells, width) : null;
      }
      return admitted(position, cells) ? () => handle.insertTableRow(slide, shape, index, position, cells) : null;
    }
    return admitted() ? () => handle[method](slide, shape, index) : null;
  }
  if (method === 'setSlideSize') {
    const [width, height] = args;
    return args.length === 2 && !handle.isCollaborative() &&
      [width, height].every((side) => Number.isSafeInteger(side) && side >= 914_400 && side <= 51_206_400)
      ? () => handle.setSlideSize(width, height) : null;
  }
  if (method === 'setCommentFlavor') return ['legacy', 'modern'].includes(args[0]) && !snapshot.comments?.length ? () => handle.setCommentFlavor(args[0]) : null;
  if (method === 'replyToComment' || method === 'setCommentStatus' || method === 'setCommentPosition' || method === 'removeComment') {
    const comment = snapshot.comments?.find((comment) => comment.id === args[0]);
    if (!comment) return null;
    switch (method) {
      case 'replyToComment': return !comment.parentId && commentDraft(args[1]) ? () => handle.replyToComment(comment.id, args[1]) : null;
      case 'setCommentStatus': return snapshot.commentFlavor === 'modern' && typeof args[1] === 'boolean' ? () => handle.setCommentStatus(comment.id, args[1]) : null;
      case 'setCommentPosition': return !comment.parentId && position(args[1]) ? () => handle.setCommentPosition(comment.id, args[1]) : null;
      case 'removeComment': return () => handle.removeComment(comment.id);
    }
  }
  if (method === 'propose') {
    const [agent, note, edits] = args;
    if (!text(agent, 1024) || !agent.trim() || note !== null && !text(note) ||
      !Array.isArray(edits) || !edits.length || edits.length > 256) return null;
    try { if (JSON.stringify(edits).length > 1e6 + 4 * Math.ceil(8 * 1024 * 1024 / 3)) return null; }
    catch { return null; }
    if (handle.listProposals().length >= 64) return null;
    const fields = new Map<ProposalEdit['type'], readonly string[]>([
      ['addTextBox', ['ref', 'slideId', 'draft']],
      ['addShape', ['ref', 'slideId', 'draft']],
      ['addLine', ['ref', 'slideId', 'draft']],
      ['addPicture', ['ref', 'slideId', 'draft']],
      ['addTable', ['ref', 'slideId', 'draft']],
      ['removeShape', ['slideId', 'shapeId']],
      ['groupShapes', ['ref', 'slideId', 'shapeIds']],
      ['ungroupShapes', ['slideId', 'shapeId']],
      ['reorderShape', ['slideId', 'shapeId', 'to']],
      ['insertTableRow', ['slideId', 'shapeId', 'index', 'position', 'cells']],
      ['deleteTableRow', ['slideId', 'shapeId', 'index']],
      ['insertTableColumn', ['slideId', 'shapeId', 'index', 'position', 'cells', 'width']],
      ['deleteTableColumn', ['slideId', 'shapeId', 'index']],
      ['insertSlide', ['ref', 'afterSlideId', 'layoutPartPath']],
      ['duplicateSlide', ['ref', 'slideId', 'afterSlideId']],
      ['deleteSlide', ['slideId']],
      ['moveSlide', ['slideId', 'afterSlideId']],
      ['replaceText', ['storyId', 'start', 'end', 'text', 'style']],
      ['formatText', ['storyId', 'start', 'end', 'patch']],
      ['setParagraphAlignment', ['storyId', 'start', 'end', 'alignment']],
      ['setParagraphBullet', ['storyId', 'start', 'end', 'bullet']],
      ['setStoryParagraphs', ['storyId', 'paragraphs']],
      ['setShapeRect', ['slideId', 'shapeId', 'rect']],
      ['setShapeFill', ['slideId', 'shapeId', 'color']],
      ['setShapeStroke', ['slideId', 'shapeId', 'stroke']],
      ['setShapeAdjust', ['slideId', 'shapeId', 'adjustments']],
      ['setShapeRotation', ['slideId', 'shapeId', 'degrees']],
      ['setSlideLayout', ['slideId', 'layoutPartPath', 'mapping']],
      ['setSlideBackground', ['slideId', 'background']],
      ['setSlideNotes', ['slideId', 'text']],
      ['setSlideHidden', ['slideId', 'hidden']],
      ['setSlideTransition', ['slideId', 'transition']],
    ]);
    const onlyKeys = (value: unknown, keys: readonly string[]) => Boolean(value && typeof value === 'object' &&
      !Array.isArray(value) && Object.keys(value).every((key) => keys.includes(key)));
    const validValues = (value: unknown, depth = 0): boolean => {
      if (typeof value === 'string') return text(value);
      if (typeof value === 'number') return Number.isFinite(value);
      return !value || typeof value !== 'object' || depth < 16 &&
        Object.entries(value).every(([key, entry]) => text(key) && validValues(entry, depth + 1));
    };
    const style = (value: unknown, extended = false) => {
      const keys = ['bold', 'italic', 'fontFamily', 'underline', 'strike', 'color', 'fontSizePt', 'spacingPt', 'baselinePct'];
      if (extended) keys.push('kernPt', 'caps');
      if (!onlyKeys(value, keys)) return false;
      return Object.entries(value as Record<string, unknown>).every(([key, entry]) => {
        if (entry === undefined || entry === null) return true;
        switch (key) {
          case 'bold':
          case 'italic': return typeof entry === 'boolean';
          case 'fontFamily': return text(entry);
          case 'strike': return typeof entry === 'string' && ['noStrike', 'sngStrike', 'dblStrike'].includes(entry);
          case 'underline': return typeof entry === 'string' && ['none', 'words', 'sng', 'dbl', 'heavy', 'dotted',
            'dottedHeavy', 'dash', 'dashHeavy', 'dashLong', 'dashLongHeavy', 'dotDash', 'dotDashHeavy',
            'dotDotDash', 'dotDotDashHeavy', 'wavy', 'wavyHeavy', 'wavyDbl'].includes(entry);
          case 'color': return typeof entry === 'string' && /^#?[0-9a-f]{6}$/i.test(entry);
          case 'fontSizePt': return typeof entry === 'number' && Number.isFinite(entry) && entry >= 1 && entry <= 4000;
          case 'spacingPt': return typeof entry === 'number' && Number.isFinite(entry) && Math.abs(entry) <= 4000;
          case 'baselinePct': return typeof entry === 'number' && Number.isFinite(entry) &&
            entry * 1000 >= -2147483648 && entry * 1000 <= 2147483647;
          case 'kernPt': return typeof entry === 'number' && Number.isFinite(entry) && entry >= 0 && entry <= 4000;
          case 'caps': return typeof entry === 'string' && ['none', 'small', 'all'].includes(entry);
          default: return false;
        }
      });
    };
    const content = handle.readContent();
    if (!content.ok) return null;
    const steps: PptxEditStep[] = [];
    const canonicalEdits: ProposalEdit[] = [];
    const validLineEndProp = (value: unknown) => value === undefined || value === null ||
      onlyKeys(value, ['type', 'width', 'length']);
    const validStrokeProp = (value: unknown) => onlyKeys(value, ['color', 'widthPt', 'dash', 'headEnd', 'tailEnd']) &&
      validLineEndProp((value as Record<string, unknown>).headEnd) &&
      validLineEndProp((value as Record<string, unknown>).tailEnd);
    const staged = edits.some(edit => ['insertSlide', 'duplicateSlide', 'deleteSlide', 'moveSlide', 'addTextBox', 'addShape', 'addLine', 'addPicture', 'addTable', 'removeShape', 'groupShapes', 'ungroupShapes', 'reorderShape', 'setStoryParagraphs', 'setSlideLayout', 'setSlideBackground', 'setSlideHidden', 'setSlideTransition', 'insertTableRow', 'deleteTableRow', 'insertTableColumn', 'deleteTableColumn'].includes(edit?.type));
    for (const candidate of edits) {
      if (!candidate || typeof candidate !== 'object') return null;
      const keys = fields.get(candidate.type);
      if (!keys || !onlyKeys(candidate, ['type', ...keys])) return null;
      const source = candidate as unknown as Record<string, unknown>;
      const edit = Object.fromEntries(['type', ...keys].map((key) => [key, source[key]])) as ProposalEdit;
      const values = edit.type === 'addPicture' ? { ...edit, draft: { ...edit.draft, mediaBase64: undefined } } : edit;
      if (edit.type === 'addPicture' && !text(edit.draft?.mediaBase64, 4 * Math.ceil(8 * 1024 * 1024 / 3))) return null;
      if (!validValues(values) || edit.type === 'replaceText' && edit.style != null && !style(edit.style, true) ||
        edit.type === 'formatText' && !style(edit.patch) ||
        edit.type === 'setShapeRect' && !onlyKeys(edit.rect, ['x', 'y', 'width', 'height']) ||
        edit.type === 'setShapeStroke' && !validStrokeProp(edit.stroke)) return null;
      canonicalEdits.push(edit);
      if (staged) continue;
      if ('storyId' in edit) {
        const story = content.stories.find((story) => story.storyId === edit.storyId);
        if (!story) return null;
        if (edit.type === 'setStoryParagraphs') return null;
        const target = { kind: 'range' as const, slideId: story.slideId, shapeId: story.shapeId, storyId: story.storyId, start: edit.start, end: edit.end };
        if (edit.type === 'replaceText') steps.push({ op: 'replaceText', target, text: edit.text });
        else if (edit.type === 'formatText') {
          const patch = Object.fromEntries(Object.entries(edit.patch).filter(([, value]) => value != null));
          edit.patch = patch;
          steps.push({ op: 'formatText', target, patch });
        } else if (edit.type === 'setParagraphAlignment') steps.push({ op: 'setParagraphAlignment', target, alignment: edit.alignment as 'l' | 'ctr' | 'r' | 'just' | null });
        else if (edit.type === 'setParagraphBullet') steps.push({ op: 'setParagraphBullet', target, bullet: edit.bullet });
        else return null;
      } else {
        if (!['setShapeRect', 'setShapeFill', 'setShapeStroke', 'setShapeAdjust', 'setShapeRotation', 'setSlideNotes'].includes(edit.type)) return null;
        if (edit.type === 'addTextBox' || edit.type === 'addShape' || edit.type === 'addLine' || edit.type === 'addPicture' || edit.type === 'addTable' || edit.type === 'removeShape' || edit.type === 'groupShapes' || edit.type === 'ungroupShapes' || edit.type === 'reorderShape') return null;
        if (edit.type === 'setSlideLayout' || edit.type === 'setSlideBackground' || edit.type === 'setSlideHidden' || edit.type === 'setSlideTransition') return null;
        if (edit.type === 'insertTableRow' || edit.type === 'deleteTableRow' || edit.type === 'insertTableColumn' || edit.type === 'deleteTableColumn') return null;
        if (edit.type === 'insertSlide' || edit.type === 'duplicateSlide' || edit.type === 'deleteSlide' || edit.type === 'moveSlide') return null;
        const { type, ...fields } = edit;
        const { slideId, ...rest } = fields;
        const shapeId = 'shapeId' in rest ? rest.shapeId : undefined;
        if ('shapeId' in rest) delete (rest as { shapeId?: string }).shapeId;
        steps.push({ op: type, target: shapeId === undefined ? { slideId } : { slideId, shapeId }, ...rest } as PptxEditStep);
      }
    }
    if (JSON.stringify(canonicalEdits.map(edit => edit.type === 'addPicture'
      ? { ...edit, draft: { ...edit.draft, mediaBase64: undefined } } : edit)).length > 1e6) return null;
    if (staged) {
      const context = presentationContexts.get(handle);
      if (!context || typeof context.doc.validateProposalJson !== 'function') return null;
      try { context.jsonWasmCall(() => context.doc.validateProposalJson(JSON.stringify({ agentId: agent, note, edits: canonicalEdits }))); }
      catch { return null; }
      return () => handle.propose(agent, note, canonicalEdits);
    }
    const expectVersion = handle.version();
    try { if (!handle.validateEdits({ expectVersion, steps }).ok) return null; }
    catch (error) {
      if (error && typeof error === 'object' && 'name' in error && error.name === 'PptxEditDecodeError') return null;
      throw error;
    }
    return () => handle.propose(agent, note, canonicalEdits);
  }
  if (method === 'acceptProposal' || method === 'rejectProposal') {
    const proposal = handle.listProposals().find((proposal) => proposal.id === args[0]);
    if (method === 'rejectProposal') return typeof args[0] === 'string' ? () => (proposal ? handle.rejectProposal(proposal.id) : false) : null;
    if (!proposal) return null;
    if (args[1]?.force !== undefined && typeof args[1].force !== 'boolean') return null;
    if (!proposal.staleTargets.length || args[1]?.force) {
      try { handle.previewProposal(proposal.id); }
      catch { return null; }
    }
    return () => handle.acceptProposal(proposal.id, args[1]);
  }
  if (method === 'insertSlide') {
    if (args.length < 1 || args.length > 3) return null;
    const [index, layout, options] = args;
    if (!Number.isSafeInteger(index) || index < 0 || index > snapshot.slides.length) return null;
    if (layout !== undefined) {
      if (typeof layout !== 'string') return null;
      let metadataLayouts: readonly { partPath: string }[] | undefined;
      try { metadataLayouts = presentationMetadata(handle).layouts; } catch {}
      const known = metadataLayouts?.length
        ? metadataLayouts.some((entry) => entry.partPath === layout)
        : snapshot.slides.some((slide) => slide.layoutPartPath === layout);
      if (!known) return null;
    }
    if (options !== undefined) {
      if (!options || typeof options !== 'object' || Array.isArray(options)) return null;
      const entries = Object.entries(options as Record<string, unknown>);
      if (entries.some(([key, value]) =>
        key !== 'instantiatePlaceholders' || value !== undefined && typeof value !== 'boolean')) {
        return null;
      }
    }
    return () => handle.insertSlide(index, layout, options);
  }
  const slide = snapshot.slides.find((slide) => slide.id === args[0]);
  if (!slide) return null;
  if (method === 'setSlideNotes') return text(args[1]) ? () => handle.setSlideNotes(slide.id, args[1]) : null;
  if (method === 'setSlideHidden') return typeof args[1] === 'boolean' ? () => handle.setSlideHidden(slide.id, args[1]) : null;
  if (method === 'addComment') {
    const draft = args[1];
    return commentDraft(draft) && (draft.xEmu === undefined || Number.isSafeInteger(draft.xEmu)) &&
      (draft.yEmu === undefined || Number.isSafeInteger(draft.yEmu))
      ? () => handle.addComment(slide.id, draft) : null;
  }
  if (method === 'deleteSlide') return () => handle.deleteSlide(slide.id);
  if (method === 'moveSlide') {
    const index = args[1];
    return Number.isSafeInteger(index) && index >= 0 && index < snapshot.slides.length ? () => handle.moveSlide(slide.id, index) : null;
  }
  if (method === 'duplicateSlide') {
    const index = args[1];
    if (handle.isCollaborative() && holdsNewTable(slide.shapes)) return null;
    return args.length === 2 && Number.isSafeInteger(index) && index >= 0 && index <= snapshot.slides.length
      ? () => handle.duplicateSlide(slide.id, index) : null;
  }
  const shape = findTopLevelShape(slide, args[1]);
  if (!shape || shape.id !== args[1]) return null;
  switch (method) {
    case 'setShapeFill': {
      const color = args[2] === null ? null : normalizeShapeColor(args[2]);
      return shape.kind === 'shape' && color !== undefined ? () => handle.setShapeFill(slide.id, shape.id, color) : null;
    }
    case 'setShapeStroke': {
      const stroke = args[2];
      const color = normalizeShapeColor(stroke?.color);
      const dashes = ['solid', 'dot', 'dash', 'lgDash', 'dashDot', 'lgDashDot', 'lgDashDotDot', 'sysDash', 'sysDot', 'sysDashDot', 'sysDashDotDot'];
      const lineEnds = ['none', 'triangle', 'stealth', 'diamond', 'oval', 'arrow'];
      const lineEndSizes = ['sm', 'med', 'lg'];
      const validLineEnd = (end: unknown) => end === undefined || end === null || Boolean(
        end && typeof end === 'object' && !Array.isArray(end) &&
        Object.keys(end).every((key) => ['type', 'width', 'length'].includes(key)) &&
        lineEnds.includes((end as { type?: string }).type as string) &&
        ((end as { width?: unknown }).width === undefined || (end as { width?: unknown }).width === null || lineEndSizes.includes((end as { width?: string }).width as string)) &&
        ((end as { length?: unknown }).length === undefined || (end as { length?: unknown }).length === null || lineEndSizes.includes((end as { length?: string }).length as string))
      );
      return shape.kind === 'shape' && stroke && typeof stroke === 'object' && !Array.isArray(stroke) &&
        Object.keys(stroke).every((key) => ['color', 'widthPt', 'dash', 'headEnd', 'tailEnd'].includes(key)) &&
        (stroke.color === undefined || color !== undefined) &&
        (stroke.widthPt === undefined || Number.isFinite(stroke.widthPt) && stroke.widthPt >= 0 && stroke.widthPt <= 1584) &&
        (stroke.dash === undefined || typeof stroke.dash === 'string' && dashes.includes(stroke.dash)) &&
        validLineEnd(stroke.headEnd) && validLineEnd(stroke.tailEnd)
        ? () => handle.setShapeStroke(slide.id, shape.id, color === undefined ? stroke : { ...stroke, color }) : null;
    }
    case 'setShapeAdjust': {
      const adjustments = args[2];
      return shape.kind === 'shape' && adjustments && typeof adjustments === 'object' && !Array.isArray(adjustments) &&
        Object.keys(adjustments).length <= 64 && Object.entries(adjustments).every(([key, value]) =>
          /^[a-zA-Z][a-zA-Z0-9]*$/.test(key) && Number.isFinite(value) && Math.abs(value) <= 1e6)
        ? () => handle.setShapeAdjust(slide.id, shape.id, adjustments) : null;
    }
    case 'setShapeRotation': {
      const degrees = args[2];
      return shape.kind !== 'graphicFrame' && typeof degrees === 'number' && Number.isFinite(degrees)
        ? () => handle.setShapeRotation(slide.id, shape.id, degrees) : null;
    }
    case 'removeShape': return () => handle.removeShape(slide.id, shape.id);
    case 'bringShapeToFront': return () => handle.bringShapeToFront(slide.id, shape.id);
    case 'sendShapeToBack': return () => handle.sendShapeToBack(slide.id, shape.id);
    case 'bringShapeForward': return () => handle.bringShapeForward(slide.id, shape.id);
    case 'sendShapeBackward': return () => handle.sendShapeBackward(slide.id, shape.id);
    default: return null;
  }
}
