import { afterEach, expect, spyOn, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { createCommandHost } from '@betteroffice/shared/office-session/commands/host';
import { isCommandOutcomeUnknownError } from '@betteroffice/shared/office-session/commands/types';
import { isTransferResult } from '@betteroffice/shared/office-session/protocol';
import { resolveImageLayoutAttrs, type ImageLayoutCurrentAttrs, type ImageLayoutTarget } from '../docx/imageLayout';
import { parseDocx } from '../docx/parser';
import { repackDocx } from '../docx/rezip';
import { unzipContainer } from '../docx/wasm';
import { applyFrameDelta, decodeFrameDelta } from '../layout/render/frameDelta';
import { preloadParseWasm } from '../wasm/parse';
import { applyDocxCommand, createResidentDocxCommandHooks, preflightDocxCommand } from './residentCommandActions';
import { createResidentCommandHost } from './residentCommandHost';
import { resolveCommandSelection } from './residentCommandAnchors';
import { readResidentProperties } from './residentProperties';
import { propertyCommandTarget } from './residentPropertyCommands';
import { wrapSession } from './yrsSessionFacade';
import { yrsToDocument } from './yrsToDocument';
import { readFieldsInChanges } from './fieldsInChanges.support';
import { SuggestedFormattingOverContainerError } from './index';
import type {
  DocxCommandEnvelope, DocxCommandIntent, DocxCommandPayload, DocxCommandPayloads, DocxCommandSelection, DocxEditState,
} from './residentCommandProtocol';
import {
  TIMEOUT, closeCommandEngines, command, context, execute, expectCaret,
  openCommandEngine, selection, snapshot, storyRange, texts,
} from './residentCommandTestSupport';

afterEach(closeCommandEngines);
afterEach(() => readFieldsInChanges?.(false));

test('d1a_types_replaces_deletes_and_breaks_without_peer', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const secondId = arm.engine.paragraphs('body')[1]!.paraId;
  const inserted = execute(arm, command(arm, 'insertText', { text: '!', selection: selection(id, 10) }));
  expect(inserted.status).toBe('applied');
  expect(texts(arm)).toEqual(['Alpha beta!', 'Second']);
  expectCaret(inserted, { story: 'body', paraId: id, offset: 11 });
  expect(arm.version).toBe(1);

  const replaced = execute(arm, command(arm, 'replaceSelection', { text: 'WORLD', selection: selection(id, 11, 6) }));
  expect(replaced.status).toBe('applied');
  expect(texts(arm)).toEqual(['Alpha WORLD', 'Second']);
  expectCaret(replaced, { story: 'body', paraId: id, offset: 11 });
  const backward = execute(arm, command(arm, 'deleteBackward', {}));
  expect(backward.status).toBe('applied');
  expect(texts(arm)).toEqual(['Alpha WORL', 'Second']);
  expectCaret(backward, { story: 'body', paraId: id, offset: 10 });
  const forward = execute(arm, command(arm, 'deleteForward', { selection: selection(id, 6) }));
  expect(forward.status).toBe('applied');
  expect(texts(arm)).toEqual(['Alpha ORL', 'Second']);
  expectCaret(forward, { story: 'body', paraId: id, offset: 6 });

  const broken = execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, 6, 9) }));
  expect(broken.status).toBe('applied');
  const paragraphs = arm.engine.paragraphs('body');
  expect(paragraphs.map(({ text }) => text)).toEqual(['Alpha ', '', 'Second']);
  expect(paragraphs[0]!.paraId).toBe(id);
  expect(paragraphs[2]!.paraId).toBe(secondId);
  expect(new Set(paragraphs.map(({ paraId }) => paraId)).size).toBe(3);
  expectCaret(broken, { story: 'body', paraId: paragraphs[1]!.paraId, offset: 0 });
  expect(arm.version).toBe(5);
  const beforeSelect = arm.engine.encodeStateVector();
  expect(execute(arm, command(arm, 'select', { selection: selection(id, 2) })).status).toBe('noop');
  expect(arm.engine.encodeStateVector()).toEqual(beforeSelect);
  expect(arm.version).toBe(5);
}, TIMEOUT);

test('line break keeps typed text in one paragraph and saves a wrapping break', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine(['']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'insertText', { text: 'a', selection: selection(id, 0) })).status).toBe('applied');
  const broken = execute(arm, command(arm, 'lineBreak', {}));
  expect(broken.status).toBe('applied');
  expectCaret(broken, { story: 'body', paraId: id, offset: 2 });
  expect(execute(arm, command(arm, 'insertText', { text: 'b' })).status).toBe('applied');
  expect(arm.engine.paragraphs('body').map(paragraph => paragraph.paraId)).toEqual([id]);
  const projected = yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument());
  const saved = await repackDocx(projected);
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  expect(xml.match(/<w:p[\s>]/g)).toHaveLength(1);
  expect(xml).toMatch(/<w:t[^>]*>a<\/w:t>[\s\S]*<w:br(?: w:type="textWrapping")?\s*\/>[\s\S]*<w:t[^>]*>b<\/w:t>/);
}, TIMEOUT);

const paragraphStyleXml = '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:style>' +
  '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="56"/></w:rPr></w:style></w:styles>';
const headingXml = '<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Title</w:t></w:r></w:p>';

test('paragraph style rebases an empty heading after breaks or deleting the following paragraphs', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  for (const deleted of [false, true]) {
    const arm = await openCommandEngine([], {
      stylesXml: paragraphStyleXml,
      bodyXml: headingXml + (deleted
        ? '<w:p w14:paraId="00000002"><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>Body one</w:t></w:r></w:p>' +
          '<w:p w14:paraId="00000003"><w:pPr><w:pStyle w:val="Normal"/></w:pPr><w:r><w:t>Body two</w:t></w:r></w:p>'
        : ''),
    });
    const paragraphs = arm.engine.paragraphs('body');
    const id = paragraphs[0]!.paraId;
    if (deleted) {
      expect(execute(arm, command(arm, 'replaceSelection', { text: '', selection: {
        anchor: { story: 'body', paraId: id, offset: 5 },
        focus: { story: 'body', paraId: paragraphs[2]!.paraId, offset: 8 },
      } })).status).toBe('applied');
      expect(texts(arm)).toEqual(['Title']);
    }
    expect(execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, 5) })).status).toBe('applied');
    if (!deleted) expect(execute(arm, command(arm, 'paragraphBreak', {})).status).toBe('applied');
    const restyled = execute(arm, command(arm, 'applyParagraphStyle', { styleId: 'Normal' }));
    expect(restyled.status).toBe('applied');
    expect(restyled.editState?.effectiveFormatting).toMatchObject({ styleId: 'Normal', fontSizePt: 11 });
    const text = deleted ? 'x' : 'body';
    const inserted = execute(arm, command(arm, 'insertText', { text }));
    expect(inserted.status).toBe('applied');
    const bodyId = arm.state.selection!.focus.paraId;
    expect(arm.engine.selectionContext(storyRange(selection(bodyId, 0, text.length)))).toMatchObject({
      styleId: 'Normal', fontSize: 22, bold: false, color: null,
    });
    expect(inserted.editState?.effectiveFormatting).toMatchObject({ fontSizePt: 11, bold: false, color: null });
    const projected = yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument());
    const saved = await repackDocx(projected);
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
    const paragraph = xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)!.find(part => part.includes(`>${text}</w:t>`));
    expect(paragraph).toBeDefined();
    for (const run of paragraph!.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) ?? []) {
      expect(run).not.toMatch(/<w:(?:sz|b|color)(?:\s|\/|>)/);
    }
  }
}, TIMEOUT);

test('paragraph style replaces inherited run formatting and preserves direct italic in one undo step', async () => {
  const arm = await openCommandEngine([], {
    stylesXml: paragraphStyleXml,
    bodyXml: headingXml.replace('<w:r>', '<w:r><w:rPr><w:i/></w:rPr>'),
  });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const all = selection(id, 0, 5);
  expect(execute(arm, command(arm, 'applyParagraphStyle', { selection: all, styleId: 'Normal' })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all))).toMatchObject({
    styleId: 'Normal', fontSize: 22, bold: false, italic: true, color: null,
  });
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all))).toMatchObject({
    styleId: 'Heading1', fontSize: 56, bold: true, italic: true, color: '2F5496',
  });
  expect(arm.native.can_undo()).toBe(false);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all))).toMatchObject({
    styleId: 'Normal', fontSize: 22, bold: false, italic: true, color: null,
  });
}, TIMEOUT);

test('Enter at the end of a heading starts its next style and typed text stays in it, also on a peer', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], { stylesXml: paragraphStyleXml, bodyXml: headingXml, clientId: 8301 });
  const peer = await openCommandEngine([], {
    stylesXml: paragraphStyleXml, bodyXml: headingXml, clientId: 8302, checkpoint: arm.engine.encodeState(),
  });
  const vector = peer.engine.encodeStateVector();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const broken = execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, 5) }));
  expect(broken.status).toBe('applied');
  expect(broken.editState?.effectiveFormatting).toMatchObject({ styleId: 'Normal', fontSizePt: 11, bold: false, color: null });
  const typed = execute(arm, command(arm, 'insertText', { text: 'abc' }));
  expect(typed.status).toBe('applied');
  expect(typed.editState?.effectiveFormatting).toMatchObject({ styleId: 'Normal', fontSizePt: 11, bold: false, color: null });
  const nextId = arm.state.selection!.focus.paraId;
  expect(texts(arm)).toEqual(['Title', 'abc']);
  const expected = { styleId: 'Normal', fontSize: 22, bold: false, color: null };
  expect(arm.engine.selectionContext(storyRange(selection(nextId, 0, 3)))).toMatchObject(expected);
  expect(arm.engine.selectionContext(storyRange(selection(id, 0, 5)))).toMatchObject({
    styleId: 'Heading1', fontSize: 56, bold: true, color: '2F5496',
  });
  peer.engine.applyUpdate(arm.engine.encodeStateAsUpdate(vector));
  expect(texts(peer)).toEqual(['Title', 'abc']);
  expect(peer.engine.selectionContext(storyRange(selection(nextId, 0, 3)))).toMatchObject(expected);
  const projected = yrsToDocument(wrapSession(arm.native, 8301), arm.engine.propertyDocument());
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(await repackDocx(projected)))['word/document.xml']);
  const paragraph = xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g)!.find(part => part.includes('>abc</w:t>'));
  expect(paragraph).toBeDefined();
  expect(paragraph).not.toContain('Heading1');
  for (const run of paragraph!.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) ?? []) {
    expect(run).not.toMatch(/<w:(?:sz|b|color)(?:\s|\/|>)/);
  }
}, TIMEOUT);

test('Enter inside a heading, or after a style without a next style, keeps the style', async () => {
  const stylesXml = paragraphStyleXml.replace('</w:styles>',
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="Heading 2"/><w:basedOn w:val="Normal"/><w:rPr><w:b/><w:sz w:val="40"/></w:rPr></w:style></w:styles>');
  for (const [style, offset, size] of [['Heading1', 2, 56], ['Heading2', 5, 40]] as const) {
    const arm = await openCommandEngine([], { stylesXml, bodyXml: headingXml.replace('Heading1', style) });
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    const broken = execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, offset) }));
    expect(broken.status).toBe('applied');
    expect(broken.editState?.effectiveFormatting?.styleId).toBe(style);
    expect(execute(arm, command(arm, 'insertText', { text: 'abc' })).status).toBe('applied');
    const nextId = arm.state.selection!.focus.paraId;
    const atEnd = offset === 5;
    expect(texts(arm)).toEqual(atEnd ? ['Title', 'abc'] : ['Ti', 'abctle']);
    const heading = { styleId: style, fontSize: size, bold: true };
    expect(arm.engine.selectionContext(storyRange(selection(nextId, atEnd ? 0 : 3, atEnd ? 3 : 6)))).toMatchObject(heading);
    expect(arm.engine.selectionContext(storyRange(selection(id, 0, offset)))).toMatchObject(heading);
  }
}, TIMEOUT);

test('undo after Enter at the end of a heading restores the single heading', async () => {
  const arm = await openCommandEngine([], { stylesXml: paragraphStyleXml, bodyXml: headingXml });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, 5) })).status).toBe('applied');
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(texts(arm)).toEqual(['Title']);
  expect(arm.engine.selectionContext(storyRange(selection(id, 0, 5)))).toMatchObject({ styleId: 'Heading1', fontSize: 56 });
}, TIMEOUT);

test('line break replaces a selection and undo restores it in one step', async () => {
  const arm = await openCommandEngine(['abcd']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const broken = execute(arm, command(arm, 'lineBreak', { selection: selection(id, 3, 1) }));
  expect(broken.status).toBe('applied');
  expectCaret(broken, { story: 'body', paraId: id, offset: 2 });
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'text')
    .map(segment => segment.text)).toEqual(['a', 'd']);
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed')
    .map(segment => segment.embedKind)).toEqual(['break']);
  expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
  expect(texts(arm)).toEqual(['abcd']);
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed')).toHaveLength(0);
  expect(execute(arm, command(arm, 'redo', {})).status).toBe('applied');
  expect(arm.engine.paragraphs('body').map(paragraph => paragraph.paraId)).toEqual([id]);
  expect(arm.engine.storySegments('body').filter(segment => segment.kind === 'embed')
    .map(segment => segment.embedKind)).toEqual(['break']);
}, TIMEOUT);

test('d1a_rebases_sticky_anchors_and_predecessor_selection', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const selected = execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  expect(selected.status).toBe('noop');
  const sticky = expectCaret(selected, { story: 'body', paraId: id, offset: 3 });
  expect(sticky.anchor.sticky).toBeInstanceOf(Uint8Array);
  expect(sticky.focus.sticky).toBeInstanceOf(Uint8Array);
  expect(sticky.anchor.sticky!.byteLength).toBeGreaterThan(0);
  const oldSelection = structuredClone(sticky);
  expect(execute(arm, command(arm, 'insertText', { text: '--', selection: selection(id, 0) })).status).toBe('applied');
  const rebased = command(arm, 'insertText', { text: '!', selection: oldSelection }, { basis: { epoch: 1, version: 0 } });
  const resolved = resolveCommandSelection(arm.engine, arm.state, rebased, context(arm, rebased));
  expect(resolved).toMatchObject({ ok: true, selection: {
    anchor: { story: 'body', paraId: id, offset: 5 }, focus: { story: 'body', paraId: id, offset: 5 },
  } });
  const first = execute(arm, rebased);
  expect(first.status).toBe('applied');
  const predecessor = expectCaret(first, { story: 'body', paraId: id, offset: 6 });
  expect(texts(arm)).toEqual(['--Alp!ha beta', 'Second']);
  expect(execute(arm, command(arm, 'select', { selection: selection(id, 0) })).status).toBe('noop');

  const dependent = command(arm, 'insertText', { text: '?' }, {
    basis: { epoch: 1, version: 0 }, afterSeq: rebased.seq,
  });
  const predecessorResolved = resolveCommandSelection(arm.engine, arm.state, dependent, context(arm, dependent, predecessor));
  expect(predecessorResolved).toMatchObject({ ok: true, selection: {
    anchor: { story: 'body', paraId: id, offset: 6 }, focus: { story: 'body', paraId: id, offset: 6 },
  } });
  const second = execute(arm, dependent, predecessor);
  expect(second.status).toBe('applied');
  expect(texts(arm)).toEqual(['--Alp!?ha beta', 'Second']);
  expectCaret(second, { story: 'body', paraId: id, offset: 7 });
  expect(arm.version).toBe(3);
}, TIMEOUT);

test('d1a_refuses_invalid_basis_anchors_and_readonly_before_mutation', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'insertText', { text: 'X' })).status).toBe('applied');
  const forged = selection(id, 4);
  forged.anchor.sticky = arm.engine.encodeStickyPosition(forged.anchor).encoded;
  forged.focus.sticky = forged.anchor.sticky.slice();
  const invalid: DocxCommandEnvelope[] = [
    command(arm, 'insertText', { text: '!', selection: selection(id, 1) }, { basis: { epoch: 1, version: 0 } }),
    command(arm, 'insertText', { text: '!', selection: selection(id, 1) }, { basis: { epoch: 1, version: 2 } }),
    command(arm, 'insertText', { text: '!', selection: forged }, { basis: { epoch: 1, version: 0 } }),
    command(arm, 'insertText', { text: '!', selection: selection(id, -1) }),
    command(arm, 'paragraphBreak', { selection: selection(id, 0, 1000) }),
    command(arm, 'lineBreak', { selection: selection(id, 0, 1000) }),
    command(arm, 'deleteBackward', { selection: selection('missing', 0) }),
    command(arm, 'insertText', { text: '!', selection: selection(id, 0, 0, 'missing-story') }),
    command(arm, 'replaceSelection', { text: '!', selection: {
      anchor: { story: 'body', paraId: id, offset: 0 },
      focus: { story: 'missing-story', paraId: id, offset: 1 },
    } }),
    command(arm, 'formatRange', { selection: selection(id, 0, 1), delta: { fontSize: -1 } }),
    { ...command(arm, 'insertText', { text: '!' }), payload: { text: 42 } } as unknown as DocxCommandEnvelope,
  ];
  for (const [index, intent] of invalid.entries()) {
    const before = snapshot(arm);
    const checked = preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent));
    expect(checked.status).toBe('refused');
    if (index === 0) expect(checked).toMatchObject({ reason: 'stale-anchor' });
    expect(checked).toHaveProperty('selection');
    expect(checked).toHaveProperty('editState');
    expect(snapshot(arm)).toEqual(before);
  }
  arm.state.storedMarks = { story: 'body', paraId: id, clear: false, delta: { fontSize: -1 } };
  const beforeCompound = snapshot(arm);
  expect(execute(arm, command(arm, 'insertText', { text: 'unsafe' })).status).toBe('refused');
  expect(execute(arm, command(arm, 'lineBreak', {})).status).toBe('refused');
  expect(snapshot(arm)).toEqual(beforeCompound);
  arm.state.storedMarks = null;

  arm.state.readOnly = true;
  for (const intent of [
    command(arm, 'insertText', { text: 'blocked' }),
    command(arm, 'paragraphBreak', { selection: selection(id, 0, 2) }),
    command(arm, 'lineBreak', { selection: selection(id, 0, 2) }),
    command(arm, 'formatRange', { selection: selection(id, 0, 1), delta: { bold: true } }),
  ]) {
    const before = snapshot(arm);
    expect(execute(arm, intent)).toMatchObject({ status: 'refused', editState: { readOnly: true } });
    expect(snapshot(arm)).toEqual(before);
  }
  expect(execute(arm, command(arm, 'setReadOnly', { readOnly: false })).status).toBe('noop');
  expect(arm.state.readOnly).toBe(false);
  expect(execute(arm, command(arm, 'setReadOnly', { readOnly: true })).status).toBe('noop');
  const beforeOrdered = snapshot(arm);
  expect(execute(arm, command(arm, 'deleteForward', {})).status).toBe('refused');
  expect(snapshot(arm)).toEqual(beforeOrdered);
}, TIMEOUT);

test('d1a_refuses_anchorless_stale_commands_before_mutation', async () => {
  const arm = await openCommandEngine(['abc']);
  expect(execute(arm, command(arm, 'insertText', { text: 'X' })).status).toBe('applied');
  expect(arm.state.selection?.focus.sticky).toBeInstanceOf(Uint8Array);
  const extra = { basis: { epoch: 1, version: 0 } };
  for (const intent of [
    command(arm, 'insertText', { text: '!' }, extra),
    command(arm, 'deleteBackward', {}, extra),
    command(arm, 'paragraphBreak', {}, extra),
    command(arm, 'lineBreak', {}, extra),
    command(arm, 'toggleMark', { mark: { type: 'bold' } }, extra),
  ]) {
    const before = snapshot(arm);
    expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'stale-anchor' });
    expect(snapshot(arm)).toEqual(before);
  }
}, TIMEOUT);

test('d1a_unicode_delete_and_paragraph_merge_return_selection', async () => {
  for (const [text, kind, offset, expected, caret] of [
    ['A😀B', 'deleteBackward', 3, 'AB', 1],
    ['A😀B', 'deleteForward', 1, 'AB', 1],
    ['Ae\u0301B', 'deleteBackward', 3, 'AeB', 2],
    ['Ae\u0301B', 'deleteForward', 2, 'AeB', 2],
    ['Ae\u0301B', 'deleteForward', 1, 'A\u0301B', 1],
  ] as const) {
    const arm = await openCommandEngine([text]);
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    const result = execute(arm, command(arm, kind, { selection: selection(id, offset) }));
    expect(result.status).toBe('applied');
    expect(texts(arm)).toEqual([expected]);
    expectCaret(result, { story: 'body', paraId: id, offset: caret });
    expect(arm.version).toBe(1);
  }
  const selectedArm = await openCommandEngine(['A😀B']);
  const selectedId = selectedArm.engine.paragraphs('body')[0]!.paraId;
  const selectedDelete = execute(selectedArm, command(selectedArm, 'deleteBackward', {
    selection: selection(selectedId, 1, 3),
  }));
  expect(selectedDelete.status).toBe('applied');
  expect(texts(selectedArm)).toEqual(['AB']);
  expectCaret(selectedDelete, { story: 'body', paraId: selectedId, offset: 1 });
  expect(selectedArm.version).toBe(1);

  const countedArm = await openCommandEngine(['A😀e\u0301B']);
  const countedId = countedArm.engine.paragraphs('body')[0]!.paraId;
  const countedDelete = execute(countedArm, command(countedArm, 'deleteBackward', {
    selection: selection(countedId, 5), count: 2,
  }));
  expect(countedDelete.status).toBe('applied');
  expect(texts(countedArm)).toEqual(['A😀B']);
  expectCaret(countedDelete, { story: 'body', paraId: countedId, offset: 3 });
  expect(countedArm.version).toBe(1);

  const arm = await openCommandEngine(['A😀', 'e\u0301B']);
  const [first, second] = arm.engine.paragraphs('body');
  const merged = execute(arm, command(arm, 'deleteBackward', { selection: selection(second!.paraId, 0) }));
  expect(merged.status).toBe('applied');
  expect(texts(arm)).toEqual(['A😀e\u0301B']);
  expect(arm.engine.paragraphs('body').map(({ paraId }) => paraId)).toEqual([first!.paraId]);
  expectCaret(merged, { story: 'body', paraId: first!.paraId, offset: 3 });
  expect(arm.version).toBe(1);

  const crossed = await openCommandEngine(['A😀', '', 'B']);
  const crossedParagraphs = crossed.engine.paragraphs('body');
  const crossedDelete = execute(crossed, command(crossed, 'deleteBackward', {
    selection: selection(crossedParagraphs[2]!.paraId, 1), count: 4,
  }));
  expect(crossedDelete.status).toBe('applied');
  expect(texts(crossed)).toEqual(['A']);
  expectCaret(crossedDelete, { story: 'body', paraId: crossedParagraphs[0]!.paraId, offset: 1 });
}, TIMEOUT);

test('suggesting forward deletes advance past each retained character', async () => {
  const arm = await openCommandEngine(['hat']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const suggesting = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  for (const offset of [1, 2]) {
    const result = execute(arm, command(arm, 'deleteForward', { suggesting }));
    expect(result.status).toBe('applied');
    expectCaret(result, { story: 'body', paraId: id, offset });
    expect(texts(arm)).toEqual(['hat']);
    expect(arm.engine.storySegments('body').flatMap(segment =>
      segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []
    ).join('')).toBe('hat'.slice(0, offset));
  }
}, TIMEOUT);

test('suggesting selection deletes keep the caret at the start', async () => {
  for (const kind of ['deleteForward', 'deleteBackward'] as const) {
    for (const [anchor, focus] of [[0, 3], [3, 0]] as const) {
      const arm = await openCommandEngine(['hat']);
      const id = arm.engine.paragraphs('body')[0]!.paraId;
      const result = execute(arm, command(arm, kind, {
        selection: selection(id, anchor, focus),
        suggesting: { name: 'Writer', date: '2026-01-01T00:00:00Z' },
      }));
      expect(result.status).toBe('applied');
      expectCaret(result, { story: 'body', paraId: id, offset: 0 });
      expect(texts(arm)).toEqual(['hat']);
      expect(arm.engine.storySegments('body').flatMap(segment =>
        segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []
      ).join('')).toBe('hat');
    }
  }
}, TIMEOUT);

test('suggesting forward delete skips existing deletions without counting or replacing them', async () => {
  for (const [prefix, retained, suffix, offset, count, caret, deleted] of [
    ['', 'ha', 'ts', 0, 1, 3, 'hat'],
    ['', 'ha', 'ts', 1, 1, 3, 'hat'],
    ['', 'ha', 'ts', 0, 2, 4, 'hats'],
    ['h', 'a', 'ts', 0, 2, 3, 'hat'],
    ['', 'ha', '😀t', 0, 1, 4, 'ha😀'],
  ] as const) {
    const arm = await openCommandEngine([], {
      bodyXml: `<w:p><w:r><w:t>${prefix}</w:t></w:r><w:del w:id="7" w:author="Reader" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>${retained}</w:delText></w:r></w:del><w:r><w:t>${suffix}</w:t></w:r></w:p>`,
    });
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    const before = arm.engine.storySegments('body').find(segment => segment.kind === 'text' && segment.attributes.del != null);
    const result = execute(arm, command(arm, 'deleteForward', {
      selection: selection(id, offset), count,
      suggesting: { name: 'Writer', date: '2026-01-02T00:00:00Z' },
    }));
    expect(result.status).toBe('applied');
    expectCaret(result, { story: 'body', paraId: id, offset: caret });
    expect(texts(arm)).toEqual([prefix + retained + suffix]);
    expect(arm.engine.storySegments('body').flatMap(segment =>
      segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []
    ).join('')).toBe(deleted);
    expect(arm.engine.storySegments('body').find(segment => segment.kind === 'text' && segment.text === retained)).toEqual(before);
  }
}, TIMEOUT);

test('suggesting forward delete skips an imported deleted paragraph mark without replacing its revision', async () => {
  const arm = await openCommandEngine([], {
    bodyXml: '<w:p><w:pPr><w:rPr><w:del w:id="7" w:author="Reader" w:date="2026-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>Alpha</w:t></w:r></w:p><w:p><w:r><w:t>Second</w:t></w:r></w:p>',
  });
  const [first, second] = arm.engine.paragraphs('body');
  const before = arm.engine.storySegments('body').find(segment => segment.kind === 'pilcrow' && segment.paraId === first!.paraId);
  expect(before).toMatchObject({ kind: 'pilcrow', properties: {
    pPrDel: { revisionId: 7, author: 'Reader', date: '2026-01-01T00:00:00Z' },
  } });
  expect(before!.attributes.del).toBeUndefined();
  const result = execute(arm, command(arm, 'deleteForward', {
    selection: selection(first!.paraId, first!.text.length),
    suggesting: { name: 'Writer', date: '2026-01-02T00:00:00Z' },
  }));
  expect(result.status).toBe('applied');
  expectCaret(result, { story: 'body', paraId: second!.paraId, offset: 1 });
  expect(texts(arm)).toEqual(['Alpha', 'Second']);
  const segments = arm.engine.storySegments('body');
  expect(segments.find(segment => segment.kind === 'pilcrow' && segment.paraId === first!.paraId)).toEqual(before);
  expect(segments.flatMap(segment =>
    segment.kind === 'text' && segment.attributes.del != null ? [segment] : []
  )).toMatchObject([{ text: 'S', attributes: {
    del: { author: 'Writer', date: '2026-01-02T00:00:00Z' },
  } }]);
}, TIMEOUT);

test('suggesting forward delete uses the receipt end when removing the authors insertion', async () => {
  const arm = await openCommandEngine(['hat']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const suggesting = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  expect(execute(arm, command(arm, 'insertText', { text: 'x', suggesting })).status).toBe('applied');
  const result = execute(arm, command(arm, 'deleteForward', { selection: selection(id, 0), count: 2, suggesting }));
  expect(result.status).toBe('applied');
  expect(texts(arm)).toEqual(['hat']);
  expectCaret(result, { story: 'body', paraId: id, offset: 1 });
  expect(arm.engine.storySegments('body').flatMap(segment =>
    segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []
  ).join('')).toBe('h');
}, TIMEOUT);

test('suggesting backward deletes keep the caret before retained text', async () => {
  const arm = await openCommandEngine(['hat']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const suggesting = { name: 'Writer', date: '2026-01-01T00:00:00Z' };
  execute(arm, command(arm, 'select', { selection: selection(id, 2) }));
  for (const offset of [1, 0]) {
    const result = execute(arm, command(arm, 'deleteBackward', { suggesting }));
    expect(result.status).toBe('applied');
    expectCaret(result, { story: 'body', paraId: id, offset });
    expect(texts(arm)).toEqual(['hat']);
    expect(arm.engine.storySegments('body').flatMap(segment =>
      segment.kind === 'text' && segment.attributes.del != null ? [segment.text] : []
    ).join('')).toBe('hat'.slice(offset, 2));
  }
}, TIMEOUT);

test('plain forward deletes remove retained tracked text at the original caret', async () => {
  const arm = await openCommandEngine([], {
    bodyXml: '<w:p><w:del w:id="7" w:author="Reader" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>ha</w:delText></w:r></w:del><w:r><w:t>t</w:t></w:r></w:p>',
  });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const result = execute(arm, command(arm, 'deleteForward', {}));
  expect(result.status).toBe('applied');
  expect(texts(arm)).toEqual(['at']);
  expectCaret(result, { story: 'body', paraId: id, offset: 0 });
}, TIMEOUT);

test('font commands change the selected Arabic run even when the Latin family already matches', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], {
    bodyXml: '<w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Arial"/><w:rtl/></w:rPr><w:t>سلام</w:t></w:r></w:p>',
  });
  const range = selection(arm.engine.paragraphs('body')[0]!.paraId, 0, 4);
  const family = 'Noto Naskh Arabic';
  const fonts = () => arm.engine.storySegments('body').find(segment => segment.kind === 'text')!.attributes.fontFamily;
  expect(fonts()).toMatchObject({ cs: 'Arial' });
  expect(execute(arm, command(arm, 'formatRange', {
    selection: range, delta: { fontFamily: { ascii: 'Calibri', hAnsi: 'Calibri' } },
  })).status).toBe('applied');
  expect(fonts()).toMatchObject({ ascii: 'Calibri', hAnsi: 'Calibri', cs: 'Calibri' });
  expect(execute(arm, command(arm, 'toggleMark', {
    selection: range, mark: { type: 'fontFamily', value: family },
  })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(range)).fontFamily).toBe(family);
  expect(fonts()).toMatchObject({ ascii: family, hAnsi: family, cs: family });

  const saved = await repackDocx(yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument()));
  const reopened = await openCommandEngine([], { bytes: new Uint8Array(saved), clientId: 8102 });
  expect(reopened.engine.storySegments('body').find(segment => segment.kind === 'text')).toMatchObject({
    text: 'سلام', attributes: { fontFamily: { cs: family } },
  });
}, TIMEOUT);

test('d1a_formatting_and_stored_marks_apply_in_worker', async () => {
  const arm = await openCommandEngine(['abc']);
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const all = selection(id, 0, 3);
  expect(execute(arm, command(arm, 'toggleMark', { selection: all, mark: { type: 'bold' } })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all)).bold).toBe(true);
  expect(execute(arm, command(arm, 'formatRange', {
    selection: all, delta: { italic: true, fontSize: 18, fontFamily: { ascii: 'Arial' }, color: { rgb: '123456' } },
  })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all))).toMatchObject({
    bold: true, italic: true, fontSize: 36, fontFamily: 'Arial', color: '123456',
  });
  expect(execute(arm, command(arm, 'clearFormatting', { selection: all })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all))).toMatchObject({ bold: false, italic: false, fontSize: null });
  expect(execute(arm, command(arm, 'setParagraphAttrs', { selection: all, attrs: { alignment: 'center' } })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all)).alignment).toBe('center');
  expect(execute(arm, command(arm, 'applyParagraphStyle', { selection: all, styleId: 'Heading1' })).status).toBe('applied');
  expect(arm.engine.selectionContext(storyRange(all)).styleId).toBe('Heading1');
  expect(arm.version).toBe(5);

  const stored = await openCommandEngine(['abc']);
  const storedId = stored.engine.paragraphs('body')[0]!.paraId;
  const before = snapshot(stored);
  const toggled = execute(stored, command(stored, 'toggleMark', { mark: { type: 'bold' } }));
  expect(toggled.status).toBe('noop');
  expect(toggled.editState).toMatchObject({ storedMarks: { delta: { bold: true } }, canUndo: false, canRedo: false });
  expect(snapshot(stored)).toMatchObject({ texts: before.texts, ids: before.ids, version: before.version, vector: before.vector, canUndo: false });
  const inserted = execute(stored, command(stored, 'insertText', { text: 'X' }));
  expect(inserted.status).toBe('applied');
  expect(texts(stored)).toEqual(['Xabc']);
  expectCaret(inserted, { story: 'body', paraId: storedId, offset: 1 });
  expect(stored.engine.selectionContext(storyRange(selection(storedId, 0, 1))).bold).toBe(true);
  expect(stored.version).toBe(1);
  expect(execute(stored, command(stored, 'clearFormatting', {})).status).toBe('noop');
  expect(stored.state.storedMarks?.clear).toBe(true);
  expect(execute(stored, command(stored, 'insertText', { text: 'Y' })).status).toBe('applied');
  expect(texts(stored)).toEqual(['XYabc']);
  expect(stored.engine.selectionContext(storyRange(selection(storedId, 1, 2))).bold).toBe(false);
  expect(stored.version).toBe(2);
}, TIMEOUT);

for (const added of [false, true]) test.skipIf(!readFieldsInChanges)(`bold switched on in ${added ? 'a new' : 'the'} line before Delete joins the one that closes a section is kept`, async () => {
  readFieldsInChanges!(true);
  const bodyXml = '<w:p w14:paraId="00000001"><w:r><w:t>One</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:pPr><w:sectPr><w:pgMar w:left="1111"/></w:sectPr></w:pPr><w:r><w:t>Two</w:t></w:r></w:p><w:p w14:paraId="00000003"/>';
  const arm = await openCommandEngine([], { bodyXml });
  const [first, closing] = arm.engine.paragraphs('body').map(paragraph => paragraph.paraId);
  execute(arm, command(arm, 'select', { selection: selection(first!, 3) }));
  if (added) execute(arm, command(arm, 'paragraphBreak', {}));
  execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } }));
  expect(execute(arm, command(arm, 'deleteForward', {})).status).toBe('applied');
  expect(execute(arm, command(arm, 'insertText', { text: 'X' })).status).toBe('applied');
  expect(texts(arm)).toEqual(added ? ['One', 'XTwo', ''] : ['OneXTwo', '']);
  const joined = arm.engine.paragraphs('body')[added ? 1 : 0]!;
  expect(joined.paraId).toBe(closing!);
  expect(arm.engine.sectionProperties().sections).toHaveLength(2);
  const at = joined.text.indexOf('X');
  expect(arm.engine.selectionContext(storyRange(selection(joined.paraId, at, at + 1))).bold).toBe(true);
}, TIMEOUT);

test('d1a_rebased_caret_keeps_stored_marks_after_remote_insertion', async () => {
  const arm = await openCommandEngine(['abcdef'], { clientId: 8211 });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  execute(arm, command(arm, 'select', { selection: selection(id, 3) }));
  const toggled = execute(arm, command(arm, 'toggleMark', { mark: { type: 'bold' } }));
  const sticky = expectCaret(toggled, { story: 'body', paraId: id, offset: 3 });
  const remote = await openCommandEngine(['abcdef'], { clientId: 8212, checkpoint: arm.engine.encodeState() });
  const vector = arm.engine.encodeStateVector();
  remote.engine.insertText({ story: 'body', paraId: id, offset: 0 }, '--');
  arm.engine.applyUpdate(remote.engine.encodeStateAsUpdate(vector));
  expect(arm.state.selection?.focus.offset).toBe(3);
  const inserted = execute(arm, command(arm, 'insertText', { text: 'X', selection: sticky }));
  expect(inserted.status).toBe('applied');
  expectCaret(inserted, { story: 'body', paraId: id, offset: 6 });
  expect(texts(arm)).toEqual(['--abcXdef']);
  expect(arm.engine.selectionContext(storyRange(selection(id, 5, 6))).bold).toBe(true);
  expect(inserted.editState?.storedMarks?.delta.bold).toBe(true);
}, TIMEOUT);

test('d1a_command_host_uses_target_reads_and_one_state_projection', async () => {
  const arm = await openCommandEngine(['abc', ...Array.from({ length: 80 }, () => 'untouched')]);
  const init = {
    session: 'd1-worker', incarnation: 1, epoch: 1, readOnly: false,
    fonts: [], layoutInput: '{}', layoutWithRegions: true, layoutRevision: 1, extras: '{}',
  };
  const hooks = createResidentDocxCommandHooks(arm.engine, init);
  const host = createResidentCommandHost({
    init, registry: { handlers: {}, policies: {} }, hooks: {
      ...hooks,
      frame: ({ coversThroughSeq }) => ({ coversThroughSeq, revision: coversThroughSeq + 1, payload: {
        frame: new ArrayBuffer(0), caret: { frameEpoch: coversThroughSeq + 1, caretRect: null }, layoutRevision: 1,
      } }),
      snapshot: () => arm.engine.encodeState(),
    },
  });
  await host.initial();
  const paragraphs = spyOn(arm.engine, 'paragraphs');
  const story = spyOn(arm.engine, 'storySegments');
  const targets = spyOn(arm.engine, 'paragraphSegments');
  const positions = spyOn(arm.engine as typeof arm.engine & { positionSegments: typeof arm.engine.paragraphSegments }, 'positionSegments');
  const toolbar = spyOn(arm.engine, 'selectionContext');
  const locations = spyOn(arm.engine.geometryReader, 'locateParagraph');
  try {
    const base = { session: init.session, incarnation: 1 };
    const intents: DocxCommandIntent[] = [
      { ...base, seq: 1, basis: { epoch: 1, version: 0 }, kind: 'insertText', payload: { text: 'X' } },
      { ...base, seq: 2, basis: { epoch: 1, version: 1 }, kind: 'deleteBackward', payload: {} },
      { ...base, seq: 3, basis: { epoch: 1, version: 2 }, kind: 'toggleMark', payload: { mark: { type: 'bold' } } },
      { ...base, seq: 4, basis: { epoch: 1, version: 0 }, kind: 'insertText', payload: { text: 'blocked' } },
      { ...base, seq: 5, basis: { epoch: 1, version: 2 }, kind: 'setReadOnly', payload: { readOnly: true } },
    ];
    for (const intent of intents) {
      const { seq } = intent;
      targets.mockClear(); positions.mockClear(); toolbar.mockClear(); locations.mockClear();
      host.policy(intent);
      const reply = await host.handler(undefined, intent);
      const ack = isTransferResult(reply) ? reply.value : reply;
      expect(ack.outcomes[0]?.status).toBe(seq === 4 ? 'refused' : seq >= 3 ? 'noop' : 'applied');
      expect(toolbar).toHaveBeenCalledTimes(1);
      const reads = [...targets.mock.calls, ...positions.mock.calls];
      expect(reads.every(([story, indices]) => story === 'body' && indices.length === 1 && indices[0] === 0)).toBe(true);
      expect(reads.length).toBeLessThanOrEqual(2);
      expect(locations.mock.calls.length).toBeLessThan(20);
      expect(paragraphs).not.toHaveBeenCalled();
      expect(story).not.toHaveBeenCalled();
    }
  } finally {
    locations.mockRestore(); toolbar.mockRestore(); positions.mockRestore(); targets.mockRestore(); story.mockRestore(); paragraphs.mockRestore();
  }
}, TIMEOUT);

test('d1a_postmutation_failure_is_unknown_outcome_without_retry', async () => {
  const arm = await openCommandEngine(['abc']);
  const intent = command(arm, 'insertText', { text: 'X' });
  const ctx = context(arm, intent);
  const checked = preflightDocxCommand(arm.engine, arm.state, intent, ctx);
  expect(checked.status).toBe('ready');
  if (checked.status !== 'ready') throw new Error('Valid insert was refused');
  const afterMutation = <A extends unknown[], R>(mutate: (...args: A) => R) => (...args: A): never => {
    mutate(...args);
    throw new Error('receipt failed after insertion');
  };
  const insert = arm.native.insert_text.bind(arm.native);
  const replace = arm.native.replace_range.bind(arm.native);
  const input = arm.native.apply_input.bind(arm.native);
  const inputProfiled = arm.native.apply_input_profiled.bind(arm.native);
  const resident = arm.native.edit_text_resident.bind(arm.native);
  const inserted = spyOn(arm.native, 'insert_text').mockImplementation(afterMutation(insert));
  const residentEdited = spyOn(arm.native, 'edit_text_resident').mockImplementation(afterMutation(resident));
  const replaced = spyOn(arm.native, 'replace_range').mockImplementation(afterMutation(replace));
  const fast = spyOn(arm.native, 'apply_input').mockImplementation(afterMutation(input));
  const fastProfiled = spyOn(arm.native, 'apply_input_profiled').mockImplementation(afterMutation(inputProfiled));
  const host = createCommandHost<DocxCommandPayload, DocxCommandSelection | null, DocxEditState, null>({
    session: intent.session, incarnation: intent.incarnation, epoch: 1,
    getVersion: () => arm.version,
    apply: (admitted, applyContext) => {
      const preflight = preflightDocxCommand(arm.engine, arm.state, admitted, applyContext);
      if (preflight.status === 'refused') return preflight;
      const result = applyDocxCommand(arm.engine, arm.state, preflight.prepared, applyContext);
      if (result.status === 'applied') arm.version += 1;
      return result;
    },
    frame: ({ coversThroughSeq }) => ({ coversThroughSeq, revision: 1, payload: null }),
    snapshot: () => arm.engine.encodeState(),
  });
  let failure: unknown;
  try {
    host.policy(intent);
    try { await host.handler(undefined, intent); }
    catch (error) { failure = error; }
    expect(isCommandOutcomeUnknownError(failure)).toBe(true);
    expect(failure).toMatchObject({ name: 'CommandOutcomeUnknown', refusal: { seq: intent.seq } });
    expect(inserted.mock.calls.length + residentEdited.mock.calls.length + replaced.mock.calls.length +
      fast.mock.calls.length + fastProfiled.mock.calls.length).toBe(1);
    expect(texts(arm)).toEqual(['Xabc']);
    expect(arm.native.can_undo()).toBe(true);
    expect(arm.version).toBe(0);
    const later = command(arm, 'insertText', { text: 'retry' });
    host.policy(later);
    await expect(host.handler(undefined, later)).rejects.toMatchObject({
      name: 'CommandOutcomeUnknown', refusal: { seq: intent.seq },
    });
    expect(inserted.mock.calls.length + residentEdited.mock.calls.length + replaced.mock.calls.length +
      fast.mock.calls.length + fastProfiled.mock.calls.length).toBe(1);
    expect(texts(arm)).toEqual(['Xabc']);
  } finally {
    fastProfiled.mockRestore(); fast.mockRestore(); replaced.mockRestore(); residentEdited.mockRestore(); inserted.mockRestore();
  }
}, TIMEOUT);

test.todo('d1a_live_continuation_matches_restored_replay: DX14 needs native allocator checkpoint persistence', async () => {
  const left = await openCommandEngine(['abcd'], { clientId: 8191 });
  expect(execute(left, command(left, 'insertText', {
    text: 'Q', suggesting: { name: 'D1 author', date: '2026-01-01T00:00:00Z' },
  })).status).toBe('applied');
  const checkpoint = left.engine.encodeState();
  const right = await openCommandEngine(['abcd'], { clientId: 8191, checkpoint });
  right.version = left.version;
  right.seq = left.seq;
  const id = left.engine.paragraphs('body')[0]!.paraId;
  expect(right.engine.paragraphs('body')[0]!.paraId).toBe(id);
  const intents: DocxCommandEnvelope[] = [
    command(left, 'paragraphBreak', { selection: selection(id, 2) }, { replay: true }),
    command(left, 'insertText', { text: 'X' }, { basis: { epoch: 1, version: 1 }, afterSeq: 2, replay: true }),
    command(left, 'paragraphBreak', {}, { basis: { epoch: 1, version: 1 }, afterSeq: 3, replay: true }),
  ];
  const replay = (arm: typeof left) => {
    let predecessor: DocxCommandSelection | null | undefined;
    const selections: DocxCommandSelection[] = [];
    for (const intent of intents) {
      const result = execute(arm, intent, predecessor);
      expect(result.status).toBe('applied');
      expect(result.selection).toBeDefined();
      if (!result.selection) throw new Error('Replay result lacks selection');
      expect(result.selection.anchor.sticky).toBeInstanceOf(Uint8Array);
      expect(result.selection.focus.sticky).toBeInstanceOf(Uint8Array);
      selections.push(structuredClone(result.selection));
      predecessor = result.selection;
    }
    return selections;
  };
  expect(replay(left)).toEqual(replay(right));
  expect(texts(left)).toEqual(['Qa', 'X', 'bcd']);
  expect(texts(right)).toEqual(texts(left));
  expect(right.engine.paragraphIdentities()).toEqual(left.engine.paragraphIdentities());
  expect(right.version).toBe(4);
  expect(left.version).toBe(4);
}, TIMEOUT);

test('resolveImageLayoutAttrs aligns side presets to margins instead of the initial horizontal offset', () => {
  for (const [target, side, wrapText] of [
    ['squareLeft', 'left', 'right'],
    ['squareRight', 'right', 'left'],
  ] as const) {
    for (const initialPositionEmu of [undefined, { horizontalEmu: 914400, verticalEmu: 457200 }]) {
      const attrs = resolveImageLayoutAttrs(target, { wrapType: 'inline' }, { initialPositionEmu });
      expect(attrs).toMatchObject({ wrapType: 'square', displayMode: 'float', cssFloat: side, wrapText });
      expect(attrs.position).toEqual({
        horizontal: { relativeTo: 'margin', align: side },
        vertical: { relativeTo: 'paragraph', posOffset: initialPositionEmu?.verticalEmu ?? 0 },
      });
    }
  }
});

test('resolveImageLayoutAttrs replaces an anchor horizontal position for side presets and keeps its vertical position and wrap type', () => {
  for (const wrapType of ['square', 'tight', 'through'] as const) {
    for (const [target, side] of [['squareLeft', 'left'], ['squareRight', 'right']] as const) {
      const current = {
        wrapType,
        cssFloat: side === 'left' ? 'right' : 'left',
        position: {
          horizontal: { relativeTo: 'page', align: 'center', posOffset: 0 },
          vertical: { relativeTo: 'page', posOffset: 685800 },
        },
      };
      const before = structuredClone(current);
      const attrs = resolveImageLayoutAttrs(target, current);
      expect(attrs.wrapType).toBe(wrapType);
      expect(attrs.position).toEqual({
        horizontal: { relativeTo: 'margin', align: side },
        vertical: current.position.vertical,
      });
      expect(current).toEqual(before);
      expect(resolveImageLayoutAttrs('behind', current).position).toEqual(current.position);
    }
  }
});

test('setObjectProperties keeps active Word-authored side presets as no-ops without undo boundaries', async () => {
  for (const [target, side, wrapText] of [
    ['squareLeft', 'left', 'right'],
    ['squareRight', 'right', 'left'],
  ] as const) {
    const bodyXml = '<w:p w14:paraId="00000001" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
      `<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>${side}</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>457200</wp:posOffset></wp:positionV><wp:extent cx="952500" cy="476250"/><wp:wrapSquare wrapText="${wrapText}"/><wp:docPr id="7" name="Picture" descr="First"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdLink"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;
    const arm = await openCommandEngine(undefined, { bodyXml });
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    const initial = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
    if (initial?.kind !== 'object') throw new Error('Expected image object properties');
    expect(initial.properties).toMatchObject({
      wrapType: 'square', displayMode: 'float', cssFloat: side, wrapText,
      position: { horizontal: { relativeTo: 'margin', align: side } },
    });
    const { handle } = initial;
    expect(execute(arm, command(arm, 'setObjectProperties', {
      handle, expectVersion: arm.engine.proposalEngine.version(), patch: { alt: 'Changed' },
    })).status).toBe('applied');
    const before = arm.engine.encodeStateVector();
    const version = arm.engine.proposalEngine.version();
    const next = resolveImageLayoutAttrs(target, initial.properties as ImageLayoutCurrentAttrs);
    const capture = spyOn(arm.engine, 'beginUndoCapture');
    const boundary = spyOn(arm.engine, 'addUndoBoundary');
    try {
      for (const position of [next.position, {
        ...next.position,
        horizontal: { align: side, relativeTo: 'margin' },
        vertical: { posOffset: 457200, relativeTo: 'paragraph' },
      }]) {
        expect(execute(arm, command(arm, 'setObjectProperties', {
          handle, expectVersion: version, patch: { ...next, wrap: next.wrapType, position },
        })).status).toBe('noop');
      }
      expect(capture).not.toHaveBeenCalled();
      expect(boundary).not.toHaveBeenCalled();
      expect(arm.engine.encodeStateVector()).toEqual(before);
      expect(arm.engine.proposalEngine.version()).toBe(version);
      expect(arm.version).toBe(1);
    } finally {
      capture.mockRestore(); boundary.mockRestore();
    }
    expect(execute(arm, command(arm, 'undo', {})).status).toBe('applied');
    expect(readResidentProperties(arm.engine, { kind: 'object', handle })).toEqual(initial);
  }
}, TIMEOUT);

type ArmEngine = Awaited<ReturnType<typeof openCommandEngine>>['engine'];

function caretSection(engine: ArmEngine, story: string, paraId: string): string | null {
  const first = engine.sectionProperties([]);
  const closings = first.sections.filter(({ section }) => section !== 'final').map(({ section }) => section);
  const answer = engine.sectionProperties([{ story, paraId }, ...closings.map(section => ({ story: 'body', paraId: section }))]);
  const at = answer.paragraphs.findIndex(paragraph => paragraph.story === story && paragraph.paraId === paraId);
  if (at < 0) return null;
  const closing = new Set(closings);
  for (let index = at; index < answer.paragraphs.length; index += 1) {
    const paragraph = answer.paragraphs[index]!;
    if (paragraph.story === 'body' && closing.has(paragraph.paraId)) return paragraph.paraId;
  }
  return 'final';
}

function storyWithText(engine: ArmEngine, text: string): { story: string; paraId: string } {
  for (const story of engine.geometryReader.storyIds()) {
    const paragraph = engine.paragraphs(story).find(entry => entry.text === text);
    if (paragraph) return { story, paraId: paragraph.paraId };
  }
  throw new Error(`No paragraph with text ${text}`);
}

const closingXml = (id: string, left: number, text: string) =>
  `<w:p w14:paraId="${id}"><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="${left}"/></w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tableXml = (cell: string) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${cell}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
const nestedTableXml = (outer: string, inner: string) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${outer}</w:t></w:r></w:p>${tableXml(inner)}<w:p/></w:tc></w:tr></w:tbl>`;
const controlXml = (id: number, text: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="${id}"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:sdtContent></w:sdt>`;

test('ordered section properties read body carets across continuous breaks and three sections', async () => {
  const sectPr = (left: number) => `<w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="${left}"/></w:sectPr></w:pPr>`;
  const arm = await openCommandEngine(undefined, { bodyXml:
    `<w:p w14:paraId="00000001">${sectPr(1111)}<w:r><w:t>First</w:t></w:r></w:p>` +
    `<w:p w14:paraId="00000002">${sectPr(2222)}<w:r><w:t>Second</w:t></w:r></w:p>` +
    '<w:p w14:paraId="00000003"><w:r><w:t>Third</w:t></w:r></w:p>' });
  const [first, second, third] = arm.engine.paragraphs('body').map(paragraph => paragraph.paraId);
  expect(caretSection(arm.engine, 'body', first!)).toBe(first);
  expect(readResidentProperties(arm.engine, { kind: 'section', section: first! }))
    .toMatchObject({ kind: 'section', section: first, properties: { marginLeft: 1111 } });
  expect(caretSection(arm.engine, 'body', second!)).toBe(second);
  expect(caretSection(arm.engine, 'body', third!)).toBe('final');
  const spanning = [caretSection(arm.engine, 'body', first!), caretSection(arm.engine, 'body', third!)];
  expect(spanning[0]).not.toBe(spanning[1]);
  expect(caretSection(arm.engine, 'hf:rIdHeader', 'missing')).toBeNull();
  const ordered = arm.engine.sectionProperties([
    { story: 'body', paraId: third! }, { story: 'body', paraId: first! },
    { story: 'body', paraId: third! }, { story: 'body', paraId: second! },
  ]);
  expect(ordered.paragraphs.map(paragraph => paragraph.paraId)).toEqual([first, second, third, third]);
  const ruler = arm.engine.sectionProperties([{ story: 'body', paraId: second! }]);
  expect(ruler.paragraphs).toHaveLength(1);
  expect(ruler.paragraphs[0]).toMatchObject({ story: 'body', paraId: second });
  expect(ruler.sections).toHaveLength(3);
}, TIMEOUT);

test('the caret section returns exactly what the section target returns, before and after a margin change', async () => {
  const arm = await openCommandEngine(undefined, { bodyXml:
    '<w:p w14:paraId="00000001"><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="1111"/></w:sectPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const first = arm.engine.paragraphs('body')[0]!.paraId;
  const tail = arm.engine.paragraphs('body')[1]!.paraId;
  const readAt = () => readResidentProperties(arm.engine, { kind: 'section', section: caretSection(arm.engine, 'body', first)! });
  expect(readAt()).toMatchObject({ kind: 'section', section: first, properties: { marginLeft: 1111 } });
  expect(caretSection(arm.engine, 'body', tail)).toBe('final');
  expect(execute(arm, command(arm, 'setSectionProperties', {
    section: first, patch: { marginLeft: 2880 }, expectVersion: arm.engine.proposalEngine.version(),
  })).status).toBe('applied');
  expect(readAt()).toMatchObject({ kind: 'section', section: first, properties: { marginLeft: 2880 } });
  expect(caretSection(arm.engine, 'body', tail)).toBe('final');
}, TIMEOUT);

test('ordered section properties place nested content whose cell was merged into another', async () => {
  const cell = (text: string, inner = '') => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p>${inner}<w:p/></w:tc>`;
  const arm = await openCommandEngine(undefined, { bodyXml:
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('First')}${cell('Second', tableXml('Inner'))}</w:tr></w:tbl>` +
    closingXml('00000007', 1111, 'Close') + '<w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const closing = arm.engine.paragraphs('body').find(paragraph => paragraph.text === 'Close')!.paraId;
  const before = storyWithText(arm.engine, 'Inner');
  expect(caretSection(arm.engine, before.story, before.paraId)).toBe(closing);
  const at = storyWithText(arm.engine, 'First');
  arm.state.selection = selection(at.paraId, 0, 0, at.story);
  execute(arm, command(arm, 'selectTableCells', { target: 'row' }));
  expect(execute(arm, command(arm, 'mergeTableCells', {})).status).toBe('applied');
  const after = storyWithText(arm.engine, 'Inner');
  expect(after.story).toBe(before.story);
  expect(caretSection(arm.engine, after.story, after.paraId)).toBe(closing);
}, TIMEOUT);

test('ordered section properties place a table directly before and directly after a break', async () => {
  const arm = await openCommandEngine(undefined, { bodyXml:
    tableXml('BeforeCell') + closingXml('00000007', 1111, 'Close') + tableXml('AfterCell') +
    '<w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const closing = arm.engine.paragraphs('body').find(paragraph => paragraph.text === 'Close')!.paraId;
  const before = storyWithText(arm.engine, 'BeforeCell');
  const after = storyWithText(arm.engine, 'AfterCell');
  expect(caretSection(arm.engine, before.story, before.paraId)).toBe(closing);
  expect(caretSection(arm.engine, after.story, after.paraId)).toBe('final');
}, TIMEOUT);

test('ordered section properties place a nested table on each side of a break', async () => {
  const arm = await openCommandEngine(undefined, { bodyXml:
    nestedTableXml('OuterBefore', 'InnerBefore') + closingXml('00000007', 1111, 'Close') + nestedTableXml('OuterAfter', 'InnerAfter') +
    '<w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const closing = arm.engine.paragraphs('body').find(paragraph => paragraph.text === 'Close')!.paraId;
  for (const [text, section] of [['OuterBefore', closing], ['InnerBefore', closing], ['OuterAfter', 'final'], ['InnerAfter', 'final']] as const) {
    const at = storyWithText(arm.engine, text);
    expect(caretSection(arm.engine, at.story, at.paraId)).toBe(section);
  }
}, TIMEOUT);

test('ordered section properties place a block control before and after a break', async () => {
  const arm = await openCommandEngine(undefined, { bodyXml:
    controlXml(3, 'ControlBefore') + closingXml('00000007', 1111, 'Close') + controlXml(4, 'ControlAfter') +
    '<w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  const closing = arm.engine.paragraphs('body').find(paragraph => paragraph.text === 'Close')!.paraId;
  const before = storyWithText(arm.engine, 'ControlBefore');
  const after = storyWithText(arm.engine, 'ControlAfter');
  expect(caretSection(arm.engine, before.story, before.paraId)).toBe(closing);
  expect(readResidentProperties(arm.engine, { kind: 'section', section: closing }))
    .toMatchObject({ kind: 'section', section: closing, properties: { marginLeft: 1111 } });
  expect(caretSection(arm.engine, after.story, after.paraId)).toBe('final');
}, TIMEOUT);

test('a break inside a block control lists only the final section and reads as final', async () => {
  const arm = await openCommandEngine(undefined, { bodyXml:
    '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent>' +
    '<w:p><w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgMar w:left="1111"/></w:sectPr></w:pPr><w:r><w:t>Inside</w:t></w:r></w:p>' +
    '</w:sdtContent></w:sdt><w:p><w:r><w:t>Tail</w:t></w:r></w:p>' });
  expect(arm.engine.sectionProperties().sections.map(({ section }) => section)).toEqual(['final']);
  const inside = storyWithText(arm.engine, 'Inside');
  expect(caretSection(arm.engine, inside.story, inside.paraId)).toBe('final');
  const tail = arm.engine.paragraphs('body').find(paragraph => paragraph.text === 'Tail')!.paraId;
  expect(caretSection(arm.engine, 'body', tail)).toBe('final');
}, TIMEOUT);

test('ordered section properties follow a break inserted and undone in the session', async () => {
  const arm = await openCommandEngine(['Alpha beta', 'Second']);
  const first = arm.engine.paragraphs('body')[0]!.paraId;
  expect(caretSection(arm.engine, 'body', first)).toBe('final');
  arm.engine.insertSectionBreak({ story: 'body', paraId: first, offset: 5 }, 'continuous');
  const paragraphs = arm.engine.paragraphs('body');
  expect(arm.engine.sectionProperties().sections).toHaveLength(2);
  expect(caretSection(arm.engine, 'body', paragraphs[0]!.paraId)).toBe(paragraphs[0]!.paraId);
  expect(caretSection(arm.engine, 'body', paragraphs[1]!.paraId)).toBe('final');
  expect(arm.engine.undo()).toBe(true);
  expect(arm.engine.sectionProperties().sections).toHaveLength(1);
  expect(caretSection(arm.engine, 'body', arm.engine.paragraphs('body')[0]!.paraId)).toBe('final');
}, TIMEOUT);

test('setObjectProperties updates image wrapType, float/position attrs, and transform and round-trips to OOXML', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const bodyXml = '<w:p w14:paraId="00000001" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="476250"/><wp:docPr id="7" name="Picture" descr="First"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdLink"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' +
    '<w:r><w:t>Seed</w:t></w:r></w:p>';
  const arm = await openCommandEngine(undefined, { bodyXml });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const initial = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
  expect(initial).toMatchObject({ kind: 'object', properties: { wrapType: 'inline', displayMode: 'inline' } });
  if (initial?.kind !== 'object') throw new Error('Expected image object properties');
  const { handle } = initial;

  const anchorPosition = {
    horizontal: { relativeTo: 'column', posOffset: 0 },
    vertical: { relativeTo: 'paragraph', posOffset: 0 },
  };
  const savedDocumentXml = async () => {
    const projected = yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument());
    const saved = await repackDocx(projected);
    return new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  };

  for (const wrap of ['square', 'tight', 'through', 'topAndBottom', 'inFront', 'behind'] as const) {
    const displayMode = wrap === 'topAndBottom' ? 'block' : 'float';
    const cssFloat = wrap === 'square' || wrap === 'tight' || wrap === 'through' ? 'left' : 'none';
    const wrapText = cssFloat === 'left' ? 'right' : 'bothSides';
    const applied = execute(arm, command(arm, 'setObjectProperties', {
      handle,
      expectVersion: arm.engine.proposalEngine.version(),
      patch: {
        wrap,
        wrapType: wrap,
        displayMode,
        cssFloat,
        wrapText,
        position: anchorPosition,
        transform: 'rotate(90deg) scaleX(-1) scaleY(-1)',
      },
    }));
    expect(applied.status).toBe('applied');
    const current = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
    expect(current).toMatchObject({
      kind: 'object',
      handle,
      properties: {
        wrapType: wrap,
        displayMode,
        cssFloat,
        wrapText,
        transform: 'rotate(90deg) scaleX(-1) scaleY(-1)',
      },
    });
    if (wrap === 'square') {
      const xml = await savedDocumentXml();
      expect(xml).toContain('<wp:anchor');
      expect(xml).toContain('<wp:wrapSquare');
      expect(xml).toContain('rot="5400000"');
      expect(xml).toContain('flipH="1"');
      expect(xml).toContain('flipV="1"');
    }
    if (wrap === 'behind') {
      const xml = await savedDocumentXml();
      expect(xml).toContain('<wp:anchor');
      expect(xml).toContain('behindDoc="1"');
      expect(xml).toContain('<wp:wrapNone/>');
      expect(xml).toContain('rot="5400000"');
      expect(xml).toContain('flipH="1"');
      expect(xml).toContain('flipV="1"');
    }
  }

  const reverted = execute(arm, command(arm, 'setObjectProperties', {
    handle,
    expectVersion: arm.engine.proposalEngine.version(),
    patch: {
      wrap: 'inline',
      wrapType: 'inline',
      displayMode: 'inline',
      cssFloat: 'none',
      wrapText: null,
      position: null,
      distTop: null,
      distBottom: null,
      distLeft: null,
      distRight: null,
      transform: null,
    },
  }));
  expect(reverted.status).toBe('applied');
  const finalProps = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
  expect(finalProps).toMatchObject({
    kind: 'object',
    handle,
    properties: { wrapType: 'inline', displayMode: 'inline', cssFloat: 'none' },
  });
  if (finalProps?.kind === 'object') {
    expect(finalProps.properties.transform).toBeUndefined();
    expect(finalProps.properties.position).toBeUndefined();
  }
  const inlineXml = await savedDocumentXml();
  expect(inlineXml).toContain('<wp:inline');
}, TIMEOUT);

test('setObjectProperties aligns side presets at the text margins and round-trips image size and wrap distances', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const bodyXml = '<w:p w14:paraId="00000001" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">' +
    '<w:r><w:drawing><wp:inline distT="114300" distB="228600" distL="342900" distR="457200"><wp:extent cx="952500" cy="476250"/><wp:docPr id="7" name="Picture" descr="First"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="7" name="Picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rIdLink"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>' +
    '<w:r><w:t>Seed</w:t></w:r></w:p>';
  const arm = await openCommandEngine(undefined, { bodyXml });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const initial = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
  if (initial?.kind !== 'object') throw new Error('Expected image object properties');
  const { handle } = initial;
  const buildWorkerWrapPatch = (currentAttrs: Readonly<Record<string, unknown>>, target: ImageLayoutTarget): Record<string, unknown> => {
    const next = resolveImageLayoutAttrs(target, currentAttrs as ImageLayoutCurrentAttrs);
    return {
      wrap: next.wrapType,
      wrapType: next.wrapType,
      displayMode: next.displayMode ?? null,
      cssFloat: next.cssFloat ?? null,
      wrapText: next.wrapText ?? null,
      position: next.position ?? null,
      ...('distTop' in next ? { distTop: next.distTop ?? null } : {}),
      ...('distBottom' in next ? { distBottom: next.distBottom ?? null } : {}),
      ...('distLeft' in next ? { distLeft: next.distLeft ?? null } : {}),
      ...('distRight' in next ? { distRight: next.distRight ?? null } : {}),
    };
  };
  const savedDocument = async () => {
    const projected = yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument());
    return repackDocx(projected);
  };
  for (const target of ['squareRight', 'squareLeft', 'behind'] as const) {
    const snapshot = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
    if (snapshot?.kind !== 'object') throw new Error('Expected image object properties');
    const applied = execute(arm, command(arm, 'setObjectProperties', {
      handle,
      expectVersion: arm.engine.proposalEngine.version(),
      patch: buildWorkerWrapPatch(snapshot.properties, target),
    }));
    expect(applied.status).toBe('applied');
    const current = readResidentProperties(arm.engine, { kind: 'objectSelection', selection: selection(id, 0, 1) });
    expect(current).toMatchObject({ kind: 'object', properties: { width: 100, height: 50 } });
    const saved = await savedDocument();
    const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
    expect(xml).toContain('<wp:anchor');
    expect(xml).toContain('distT="114300"');
    expect(xml).toContain('distB="228600"');
    expect(xml).toContain('distL="342900"');
    expect(xml).toContain('distR="457200"');
    expect(xml).toContain('<wp:extent cx="952500" cy="476250"/>');
    expect(xml).toContain('<a:ext cx="952500" cy="476250"/>');
    if (target !== 'behind') {
      const side = target === 'squareRight' ? 'right' : 'left';
      const horizontalXml = `<wp:positionH relativeFrom="margin"><wp:align>${side}</wp:align></wp:positionH>`;
      expect(xml).toContain(horizontalXml);
      expect(xml).toContain(`<wp:wrapSquare wrapText="${side === 'right' ? 'left' : 'right'}"/>`);
      expect(xml).toContain('behindDoc="0"');
      arm.engine.layoutDocumentWithRegionsRetained(JSON.stringify({
        bodyStory: 'body', regions: { sections: [{ sectionId: 'main', properties: {} }] },
        measurement: { defaults: { fontSize: 11, fontFamily: 'Liberation Sans' } }, renderEnv: {},
      }));
      const frame = applyFrameDelta(null, decodeFrameDelta(arm.engine.buildDisplayListFrame('{}', 0)));
      const page = frame.pages[0]!.page;
      const image = page.primitives.find(primitive => primitive.kind === 'image');
      if (!image || image.kind !== 'image' || !page.contentBounds) throw new Error('Expected image and page content bounds');
      expect([image.w, image.h]).toEqual([100, 50]);
      expect(side === 'right' ? image.x + image.w : image.x).toBeCloseTo(
        page.contentBounds.x + (side === 'right' ? page.contentBounds.width : 0)
      );
      const reopened = await parseDocx(saved, { preloadFonts: false });
      const images = reopened.package.document.content
        .flatMap(block => block.type === 'paragraph' ? block.content : [])
        .flatMap(inline => inline.type === 'run' ? inline.content : [])
        .flatMap(inline => inline.type === 'drawing' ? [inline.image] : []);
      expect(images).toHaveLength(1);
      expect(images[0]).toMatchObject({
        size: { width: 952500, height: 476250 },
        wrap: { type: 'square', wrapText: side === 'right' ? 'left' : 'right' },
        position: { horizontal: { relativeTo: 'margin', alignment: side } },
      });
      expect(images[0]!.position?.horizontal.posOffset).toBeUndefined();
      const resaved = await repackDocx(reopened);
      expect(new TextDecoder().decode(unzipContainer(new Uint8Array(resaved))['word/document.xml'])).toContain(horizontalXml);
    }
  }
}, TIMEOUT);

test('a font environment naming sliced faces is admitted, and malformed slices are refused', async () => {
  const arm = await openCommandEngine();
  const environment = { supportsFontEnvironment: true } as Parameters<typeof preflightDocxCommand>[4];
  const source = {
    ref: { format: 1, index: 'face/slices.json', indexSha256: 'a'.repeat(64) },
    urls: { 'face/slices.json': 'https://fonts.example/face/slices.json' },
  };
  const payload = {
    faces: [{ family: 'Sliced', data: new Uint8Array(12) }], chains: { 'sliced|0|0': [0] }, families: ['Sliced'],
    progressive: [{ slot: 0, source }],
  };
  const admitted = command(arm, 'setFontEnvironment', payload);
  expect(preflightDocxCommand(arm.engine, arm.state, admitted, context(arm, admitted), environment).status).toBe('ready');
  const malformed = command(arm, 'setFontEnvironment', { ...payload, progressive: [{ slot: 9, source }] });
  expect(preflightDocxCommand(arm.engine, arm.state, malformed, context(arm, malformed), environment))
    .toMatchObject({ status: 'refused', reason: 'invalid-font-environment' });
}, TIMEOUT);

const simpleFormatField = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>field</w:t></w:r></w:fldSimple>';
const inlineFormatControl = '<w:sdt><w:sdtPr><w:id w:val="42"/></w:sdtPr><w:sdtContent><w:r><w:t>control</w:t></w:r></w:sdtContent></w:sdt>';
const complexFormatField = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGE </w:instrText></w:r>' +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>field</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>';

test('suggested formatting over containers refuses before calling the engine', async () => {
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  for (const containers of [simpleFormatField, inlineFormatControl, simpleFormatField + inlineFormatControl, complexFormatField]) {
    const arm = await openCommandEngine([], { bodyXml:
      '<w:p w14:paraId="00000001"><w:r><w:t>text</w:t></w:r>' + containers + '</w:p>',
    });
    const paragraph = arm.engine.paragraphs('body')[0]!;
    const span = arm.engine.geometryReader.paragraphSpans('body')[0]!;
    const cases = [
      ['toggleMark', { mark: { type: 'bold' } }, 'toggleMark'],
      ['toggleStrike', {}, 'formatRange'],
      ['formatRange', { delta: { bold: true } }, 'formatRange'],
      ['formatRange', { delta: {} }, 'formatRange'],
      ['formatSelection', { delta: { bold: true } }, 'formatRange'],
      ['clearFormatting', {}, 'clearFormatting'],
    ] as const;
    for (const [kind, payload, method] of cases) {
      const intent = command(arm, kind, { ...payload, selection: selection(paragraph.paraId, 0, span.length), suggesting } as DocxCommandPayloads[typeof kind]);
      const before = snapshot(arm);
      const segments = arm.engine.storySegments('body');
      const call = spyOn(arm.engine, method);
      const capture = spyOn(arm.engine, 'beginUndoCapture');
      try {
        expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent)))
          .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
        expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
        expect(call).not.toHaveBeenCalled();
        expect(capture).not.toHaveBeenCalled();
        expect(snapshot(arm)).toEqual(before);
        expect(arm.engine.storySegments('body')).toEqual(segments);
        expect(arm.engine.geometryReader.listRevisions()).toEqual([]);
      } finally {
        call.mockRestore();
        capture.mockRestore();
      }
    }
  }
}, TIMEOUT);

test('suggested bold across a comment reference tracks text and preserves the anchor on save', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:commentRangeStart w:id="0"/><w:r><w:t>hello</w:t></w:r>' +
    '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>' +
    '<w:r><w:t xml:space="preserve"> world</w:t></w:r></w:p>',
  });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const before = arm.engine.storySegments('body');
  const anchor = before.find(segment => segment.kind === 'embed' && segment.payload.modelKind === 'commentReference');
  expect(anchor).toBeDefined();
  const intent = command(arm, 'toggleMark', {
    selection: selection(id, 0, 12), mark: { type: 'bold' },
    suggesting: { name: 'Writer', date: '2026-10-01T12:00:00Z' },
  });
  expect(execute(arm, intent).status).toBe('applied');
  const after = arm.engine.storySegments('body');
  expect(after.find(segment => segment.kind === 'embed' && segment.payload.modelKind === 'commentReference')).toEqual(anchor);
  const runs = after.filter(segment => segment.kind === 'text');
  expect(runs.map(segment => segment.text)).toEqual(['hello', ' world']);
  for (const run of runs) expect(run.attributes).toMatchObject({
    bold: true, rPrChange: [expect.objectContaining({ info: expect.objectContaining({ author: 'Writer' }) })],
  });
  const revisions = arm.engine.geometryReader.listRevisions();
  expect(revisions.length).toBeGreaterThan(0);
  expect(revisions.every(revision => revision.kind === 'rPrChange')).toBe(true);
  const saved = await repackDocx(yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument()));
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  expect(xml.match(/<w:rPrChange\s/g)).toHaveLength(2);
  expect(xml.match(/<w:commentReference\s/g)).toHaveLength(1);
  const reopened = await openCommandEngine([], { bytes: new Uint8Array(saved), clientId: 8102 });
  expect(reopened.engine.geometryReader.listRevisions().length).toBeGreaterThan(0);
  const reopenedRuns = reopened.engine.storySegments('body').filter(segment => segment.kind === 'text');
  expect(reopenedRuns.map(segment => segment.text)).toEqual(['hello', ' world']);
  expect(reopenedRuns.every(segment => segment.attributes.bold === true && segment.attributes.rPrChange !== undefined)).toBe(true);
}, TIMEOUT);

test('suggested formatting refuses projected complex field hyperlinks in code and result without mutation', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>text</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:hyperlink r:id="rIdLink"><w:r><w:t>HYPERLINK</w:t></w:r></w:hyperlink>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:hyperlink r:id="rIdLink"><w:r><w:t>link</w:t></w:r></w:hyperlink>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>',
  });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const session = wrapSession(arm.native, 8101);
  const saveXml = async () => {
    const saved = await repackDocx(yrsToDocument(session, arm.engine.propertyDocument()));
    return new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  };
  const beforeXml = await saveXml();
  const before = session.encodeState();
  const segments = arm.engine.storySegments('body');
  const runs = segments.filter(segment => segment.kind === 'text');
  expect(runs).toMatchObject([
    { text: 'text' },
    { text: 'HYPERLINK', attributes: { fieldResult: { index: -1 } } },
    { text: 'link', attributes: { fieldResult: { index: 0 } } },
  ]);
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  const cases = [
    ['toggleMark', { mark: { type: 'bold' } }, 'toggleMark'],
    ['toggleStrike', {}, 'formatRange'],
    ['formatRange', { delta: { bold: true } }, 'formatRange'],
    ['formatSelection', { delta: { bold: true } }, 'formatRange'],
    ['clearFormatting', {}, 'clearFormatting'],
  ] as const;
  for (const [start, end] of [[4, 13], [13, 17], [0, 13], [0, 17]] as const) {
    const selected = selection(id, start, end);
    for (const [kind, payload, method] of cases) {
      const intent = command(arm, kind, { ...payload, selection: selected, suggesting } as DocxCommandPayloads[typeof kind]);
      const state = snapshot(arm);
      const call = spyOn(arm.engine, method);
      const capture = spyOn(arm.engine, 'beginUndoCapture');
      try {
        expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent)))
          .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
        expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
        expect(call).not.toHaveBeenCalled();
        expect(capture).not.toHaveBeenCalled();
        expect(snapshot(arm)).toEqual(state);
      } finally {
        call.mockRestore();
        capture.mockRestore();
      }
    }
    const range = storyRange(selected);
    for (const apply of [
      () => session.toggleMark(range, { type: 'bold' }, suggesting),
      () => session.formatRange(range, { bold: true }, suggesting),
      () => session.clearFormatting(range, suggesting),
    ]) {
      expect(apply).toThrow(SuggestedFormattingOverContainerError);
      expect(session.encodeState()).toEqual(before);
      expect(arm.engine.storySegments('body')).toEqual(segments);
      expect(session.listRevisions()).toEqual([]);
    }
  }
  expect(await saveXml()).toBe(beforeXml);
}, TIMEOUT);

test('suggested formatting checks containers across paragraphs and preserves plain text selections', async () => {
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>first</w:t></w:r></w:p>' +
    '<w:p w14:paraId="00000002"><w:r><w:t>text</w:t></w:r>' + simpleFormatField + inlineFormatControl + '</w:p>',
  });
  const [first, second] = arm.engine.paragraphs('body');
  const secondSpan = arm.engine.geometryReader.paragraphSpans('body')[1]!;
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  const before = snapshot(arm);
  const mixed = { anchor: { story: 'body', paraId: second!.paraId, offset: secondSpan.length },
    focus: { story: 'body', paraId: first!.paraId, offset: 0 } };
  expect(execute(arm, command(arm, 'toggleMark', { selection: mixed, mark: { type: 'bold' }, suggesting })))
    .toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(snapshot(arm)).toEqual(before);
  expect(execute(arm, command(arm, 'toggleMark', {
    selection: selection(second!.paraId, 0, 4), mark: { type: 'bold' }, suggesting,
  })).status).toBe('applied');
  expect(arm.engine.geometryReader.listRevisions()).toEqual([
    expect.objectContaining({ kind: 'rPrChange', author: suggesting.name }),
  ]);
  expect(execute(arm, command(arm, 'toggleMark', {
    selection: selection(second!.paraId, 4, 6), mark: { type: 'bold' },
  })).status).toBe('applied');
  const embeds = arm.engine.paragraphSegments('body', [1])[0]!.filter(segment => segment.kind === 'embed');
  expect(embeds).toHaveLength(2);
  expect(embeds.every(segment => segment.attributes.bold === true && segment.attributes.rPrChange === undefined)).toBe(true);
}, TIMEOUT);

test('direct formatting callers receive a typed container refusal without mutation', async () => {
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>text</w:t></w:r>' + simpleFormatField + inlineFormatControl + '</w:p>',
  });
  const session = wrapSession(arm.native, 8101);
  const paragraph = arm.engine.paragraphs('body')[0]!;
  const span = arm.engine.geometryReader.paragraphSpans('body')[0]!;
  const range = storyRange(selection(paragraph.paraId, 0, span.length));
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  const before = session.encodeState();
  for (const apply of [
    () => session.toggleMark(range, { type: 'bold' }, suggesting),
    () => session.formatRange(range, { bold: true }, suggesting),
    () => session.clearFormatting(range, suggesting),
  ]) {
    expect(apply).toThrow(SuggestedFormattingOverContainerError);
    expect(session.encodeState()).toEqual(before);
    expect(session.listRevisions()).toEqual([]);
  }
}, TIMEOUT);

test('refused formatting preserves imported container run property changes on save', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const importedRun = '<w:r><w:rPr><w:i/><w:rPrChange w:id="41" w:author="Prior"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>field</w:t></w:r>';
  const containers = (simpleFormatField + complexFormatField + inlineFormatControl)
    .replaceAll('<w:r><w:t>field</w:t></w:r>', importedRun)
    .replace('<w:r><w:t>control</w:t></w:r>', importedRun);
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>text</w:t></w:r>' + containers + '</w:p>',
  });
  const session = wrapSession(arm.native, 8101);
  const saveXml = async () => {
    const saved = await repackDocx(yrsToDocument(session, arm.engine.propertyDocument()));
    return new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  };
  const before = await saveXml();
  expect(before.match(/<w:rPrChange\s/g)).toHaveLength(3);
  const paragraph = arm.engine.paragraphs('body')[0]!;
  const span = arm.engine.geometryReader.paragraphSpans('body')[0]!;
  expect(execute(arm, command(arm, 'toggleMark', {
    selection: selection(paragraph.paraId, 0, span.length), mark: { type: 'bold' },
    suggesting: { name: 'Writer', date: '2026-10-01T12:00:00Z' },
  }))).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
  expect(await saveXml()).toBe(before);
}, TIMEOUT);

test('formatting commands forward the suggesting author and create reviewable run changes', async () => {
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  const cases = [
    ['toggleMark', { mark: { type: 'bold' } }, 'toggleMark'],
    ['toggleStrike', {}, 'formatRange'],
    ['formatRange', { delta: { italic: true } }, 'formatRange'],
    ['formatSelection', { delta: { highlight: 'yellow' } }, 'formatRange'],
    ['clearFormatting', {}, 'clearFormatting'],
  ] as const;
  for (const [kind, payload, method] of cases) {
    const arm = await openCommandEngine();
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    if (kind === 'clearFormatting') arm.engine.formatRange(storyRange(selection(id, 0, 5)), { bold: true });
    const call = spyOn(arm.engine, method);
    try {
      const result = execute(arm, command(arm, kind, { ...payload, selection: selection(id, 0, 5), suggesting } as DocxCommandPayloads[typeof kind]));
      expect(result.status).toBe('applied');
      expect(call.mock.calls[0]?.at(-1)).toEqual(suggesting);
      expect(arm.engine.geometryReader.listRevisions()).toEqual(expect.arrayContaining([
        expect.objectContaining({ kind: 'rPrChange', author: suggesting.name, date: suggesting.date }),
      ]));
    } finally {
      call.mockRestore();
    }
  }
}, TIMEOUT);

test('suggested formatting survives save and reopen and rejection restores the original runs', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], { bodyXml: '<w:p w14:paraId="00000001"><w:r><w:rPr><w:i/></w:rPr><w:t>abcdef</w:t></w:r></w:p>' });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  expect(execute(arm, command(arm, 'toggleMark', { selection: selection(id, 1, 5), mark: { type: 'bold' }, suggesting })).status).toBe('applied');
  expect(execute(arm, command(arm, 'clearFormatting', { selection: selection(id, 2, 4), suggesting })).status).toBe('applied');
  const projected = yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument());
  const saved = await repackDocx(projected);
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  expect(xml.match(/<w:rPrChange\s/g)).toHaveLength(3);
  expect(xml).toContain('w:author="Writer"');
  expect(xml).toMatch(/<w:rPrChange[^>]*><w:rPr><w:i\s*\/><\/w:rPr><\/w:rPrChange>/);
  const reopened = await openCommandEngine([], { bytes: new Uint8Array(saved), clientId: 8102 });
  const revisions = reopened.engine.geometryReader.listRevisions();
  expect(revisions.length).toBeGreaterThan(0);
  expect(revisions.every(revision => revision.kind === 'rPrChange')).toBe(true);
  for (const revisionId of new Set(revisions.map(revision => revision.revisionId))) reopened.engine.rejectChange({ revisionId });
  const para = reopened.engine.paragraphs('body')[0]!;
  expect(reopened.engine.selectionContext(storyRange(selection(para.paraId, 0, 6)))).toMatchObject({ italic: true, bold: false });
  const rejected = await repackDocx(yrsToDocument(wrapSession(reopened.native, 8102), reopened.engine.propertyDocument()));
  expect(new TextDecoder().decode(unzipContainer(new Uint8Array(rejected))['word/document.xml'])).not.toContain('w:rPrChange');
}, TIMEOUT);

test('formatting preflight refuses every reserved run attribute before mutation', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  for (const key of ['ins', 'del', 'hyperlink', 'rPrChange']) {
    for (const value of [null, [{ info: { author: 'Forged' } }]]) {
      for (const kind of ['formatSelection', 'formatRange'] as const) {
        for (const end of [0, 5]) {
          const intent = command(arm, kind, { selection: selection(id, 0, end), delta: { other: { [key]: value } } });
          const before = snapshot(arm);
          expect(preflightDocxCommand(arm.engine, arm.state, intent, context(arm, intent)))
            .toMatchObject({ status: 'refused', reason: 'invalid-formatting' });
          expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'invalid-formatting' });
          expect(snapshot(arm)).toEqual(before);
        }
      }
    }
  }
  expect(execute(arm, command(arm, 'insertText', { text: 'safe' })).status).toBe('applied');
  expect(texts(arm)[0]).toBe('safeAlpha beta');
}, TIMEOUT);

test('stored run property changes refuse typing and breaks before insertion', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  arm.state.storedMarks = { story: 'body', paraId: id, clear: false, delta: { other: { rPrChange: null } } };
  for (const [kind, payload] of [
    ['insertText', { text: 'unsafe' }],
    ['replaceSelection', { text: 'unsafe', selection: selection(id, 0, 5) }],
    ['lineBreak', {}],
  ] as const) {
    const before = snapshot(arm);
    expect(execute(arm, command(arm, kind, payload))).toMatchObject({ status: 'refused', reason: 'invalid-stored-marks' });
    expect(snapshot(arm)).toEqual(before);
  }
}, TIMEOUT);

test('suggested hyperlinks refuse existing revisions before changing links or display text', async () => {
  const changes = [
    '<w:del w:id="7" w:author="Bob"><w:r><w:delText>old </w:delText></w:r></w:del>',
    '<w:ins w:id="7" w:author="Ada"><w:r><w:rPr><w:i/><w:rPrChange w:id="8" w:author="Prior"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>old </w:t></w:r></w:ins>',
    '<w:r><w:rPr><w:i/><w:rPrChange w:id="8" w:author="Prior"><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr><w:t>old </w:t></w:r>',
  ];
  for (const change of changes) {
    const arm = await openCommandEngine([], { bodyXml:
      '<w:p w14:paraId="00000001"><w:r><w:t>Click </w:t></w:r>' + change + '<w:r><w:t>here</w:t></w:r></w:p>',
    });
    const id = arm.engine.paragraphs('body')[0]!.paraId;
    for (const displayText of [undefined, 'label']) {
      const intent = command(arm, 'setHyperlink', {
        selection: selection(id, 0, 14), hyperlink: { href: '#target' }, displayText,
        expectVersion: arm.engine.proposalEngine.version(), suggesting: { name: 'Ada', date: '2026-10-01T12:00:00Z' },
      });
      const before = snapshot(arm);
      const segments = arm.engine.storySegments('body');
      expect(propertyCommandTarget(arm.engine, intent as DocxCommandIntent)).toBe('unsupported-suggesting');
      expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
      expect(snapshot(arm)).toEqual(before);
      expect(arm.engine.storySegments('body')).toEqual(segments);
    }
  }
}, TIMEOUT);

test('suggested hyperlinks refuse field results in ranges and beside display text carets', async () => {
  const arm = await openCommandEngine([], { bodyXml:
    '<w:p w14:paraId="00000001"><w:r><w:t>left</w:t></w:r>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
    '<w:r><w:instrText xml:space="preserve"> REF entry \\h </w:instrText></w:r>' +
    '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:hyperlink w:anchor="entry"><w:r><w:t>Entry</w:t></w:r></w:hyperlink>' +
    '<w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t>right</w:t></w:r></w:p>',
  });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const before = snapshot(arm);
  const segments = arm.engine.storySegments('body');
  for (const [start, end] of [[4, 9], [4, 4], [6, 6], [9, 9]] as const) {
    for (const displayText of start === end ? ['label'] : [undefined, 'label']) {
      const intent = command(arm, 'setHyperlink', {
        selection: selection(id, start, end), hyperlink: { href: '#target' }, displayText,
        expectVersion: arm.engine.proposalEngine.version(), suggesting: { name: 'Ada', date: '2026-10-01T12:00:00Z' },
      });
      expect(propertyCommandTarget(arm.engine, intent as DocxCommandIntent)).toBe('unsupported-suggesting');
      expect(execute(arm, intent)).toMatchObject({ status: 'refused', reason: 'unsupported-suggesting' });
      expect(snapshot(arm)).toEqual(before);
      expect(arm.engine.storySegments('body')).toEqual(segments);
    }
  }
  const paragraphs = arm.engine.paragraphSegments('body', [0]);
  const read = spyOn(arm.engine, 'paragraphSegments').mockReturnValue(paragraphs.map(segments =>
    segments.map(segment => ({ ...segment, attributes: { ...segment.attributes, fieldResult: null } }))
  ));
  try {
    for (const [start, end] of [[4, 9], [4, 4], [6, 6], [9, 9]] as const) {
      const intent = command(arm, 'setHyperlink', {
        selection: selection(id, start, end), hyperlink: { href: '#target' }, displayText: 'label',
        expectVersion: arm.engine.proposalEngine.version(), suggesting: { name: 'Ada', date: '2026-10-01T12:00:00Z' },
      });
      expect(propertyCommandTarget(arm.engine, intent as DocxCommandIntent)).toBeNull();
    }
  } finally {
    read.mockRestore();
  }
}, TIMEOUT);

test('suggested hyperlink display text keeps its insertion revision and rejection restores the original', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  const suggesting = { name: 'Writer', date: '2026-10-01T12:00:00Z' };
  const link = spyOn(arm.engine, 'setHyperlink');
  const replace = spyOn(arm.engine, 'replaceRange');
  try {
    expect(execute(arm, command(arm, 'setHyperlink', {
      selection: selection(id, 0, 5), hyperlink: { href: '#target' }, displayText: 'label',
      expectVersion: arm.engine.proposalEngine.version(), suggesting,
    })).status).toBe('applied');
    expect(link.mock.calls[0]?.[2]).toBeUndefined();
    expect(replace.mock.calls[0]?.[2]).toEqual(suggesting);
    const runs = arm.engine.storySegments('body').filter(segment => segment.kind === 'text');
    expect(runs.filter(run => run.attributes.ins != null).map(run => run.text).join('')).toBe('label');
    expect(runs.filter(run => run.attributes.del != null).map(run => run.text).join('')).toBe('Alpha');
    expect(runs.find(run => run.attributes.ins != null)?.attributes.hyperlink).toMatchObject({ href: '#target' });
    for (const revisionId of new Set(arm.engine.geometryReader.listRevisions().map(revision => revision.revisionId))) {
      arm.engine.rejectChange({ revisionId });
    }
    expect(texts(arm)).toEqual(['Alpha beta', 'Second']);
    expect(arm.engine.storySegments('body').every(segment => segment.attributes.hyperlink == null)).toBe(true);
  } finally {
    link.mockRestore();
    replace.mockRestore();
  }
}, TIMEOUT);

test('suggested hyperlink display text at a caret remains a reviewable insertion', async () => {
  const arm = await openCommandEngine();
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'setHyperlink', {
    selection: selection(id, 0), hyperlink: { href: '#target' }, displayText: 'label',
    expectVersion: arm.engine.proposalEngine.version(), suggesting: { name: 'Ada', date: '2026-10-01T12:00:00Z' },
  })).status).toBe('applied');
  const inserted = arm.engine.storySegments('body').find(segment => segment.attributes.ins != null);
  expect(inserted).toMatchObject({ kind: 'text', text: 'label', attributes: { hyperlink: { href: '#target' } } });
  expect(arm.engine.storySegments('body').every(segment => segment.attributes.del == null)).toBe(true);
  for (const revisionId of new Set(arm.engine.geometryReader.listRevisions().map(revision => revision.revisionId))) {
    arm.engine.rejectChange({ revisionId });
  }
  expect(texts(arm)).toEqual(['Alpha beta', 'Second']);
}, TIMEOUT);

test('suggested hyperlink replacement saves both targets and rejection restores the old target', async () => {
  await preloadParseWasm(new Uint8Array(readFileSync(resolve(
    process.cwd(), 'packages/docx/src/wasm/generated/parse/docx_parse_bg.wasm'
  ))));
  const arm = await openCommandEngine([], { bodyXml: '<w:p w14:paraId="00000001"><w:hyperlink w:anchor="old"><w:r><w:t>label</w:t></w:r></w:hyperlink></w:p>' });
  const id = arm.engine.paragraphs('body')[0]!.paraId;
  expect(execute(arm, command(arm, 'setHyperlink', {
    selection: selection(id, 0, 5), hyperlink: { href: '#new' },
    expectVersion: arm.engine.proposalEngine.version(), suggesting: { name: 'Writer', date: '2026-10-01T12:00:00Z' },
  })).status).toBe('applied');
  const saved = await repackDocx(yrsToDocument(wrapSession(arm.native, 8101), arm.engine.propertyDocument()));
  const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
  expect(xml).toContain('w:anchor="old"');
  expect(xml).toContain('w:anchor="new"');
  expect(xml).toContain('<w:ins ');
  expect(xml).toContain('<w:del ');
  const reopened = await openCommandEngine([], { bytes: new Uint8Array(saved), clientId: 8102 });
  for (const revisionId of new Set(reopened.engine.geometryReader.listRevisions().map(revision => revision.revisionId))) {
    reopened.engine.rejectChange({ revisionId });
  }
  const rejected = await repackDocx(yrsToDocument(wrapSession(reopened.native, 8102), reopened.engine.propertyDocument()));
  const rejectedXml = new TextDecoder().decode(unzipContainer(new Uint8Array(rejected))['word/document.xml']);
  expect(rejectedXml).toContain('w:anchor="old"');
  expect(rejectedXml).not.toContain('w:anchor="new"');
}, TIMEOUT);

test('enter_suggested_at_a_line_end_leaves_what_somebody_else_suggested_there', async () => {
  const suggesting = { name: 'Ada', date: '2026-01-01T00:00:00Z' };
  const marks = (xml: string) => [...xml.matchAll(/<w:p [\s\S]*?<\/w:p>|<w:p [^>]*\/>/g)].map(([line]) =>
    [...(/<w:pPr>[\s\S]*?<\/w:pPr>/.exec(line)?.[0] ?? '').matchAll(/<w:(ins|del) [^>]*w:author="(\w+)"/g)].map(([, kind, author]) => `${kind} ${author}`));
  for (const kind of ['ins', 'del']) {
    const grace = `${kind} Grace`;
    const bodyXml = `<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:${kind} w:id="41" w:author="Grace" w:date="2025-03-04T05:06:07Z"/></w:rPr></w:pPr><w:r><w:t>Four</w:t></w:r></w:p><w:p w14:paraId="00000002"><w:r><w:t>End</w:t></w:r></w:p>`;
    const cases = [['left open', ['ins Ada'], [grace], []], ['Backspace', ['ins Ada', 'del Ada'], [grace], []], ['accepted', [], [grace], []], ['rejected', [grace], []]] as const;
    for (const [then, ...expected] of cases) {
      const arm = await openCommandEngine([], { bodyXml });
      const id = arm.engine.paragraphs('body')[0]!.paraId;
      expect(execute(arm, command(arm, 'paragraphBreak', { selection: selection(id, 4), suggesting })).status).toBe('applied');
      if (then === 'Backspace') expect(execute(arm, command(arm, 'deleteBackward', { suggesting })).status).toBe('applied');
      if (then === 'accepted' || then === 'rejected') {
        const revisions = JSON.parse(arm.native.list_revisions()) as Array<{ revisionId: string; author: string }>;
        const { revisionId } = revisions.find(({ author }) => author === 'Ada')!;
        const target = JSON.stringify({ revisionId });
        if (then === 'accepted') arm.native.accept_change(target); else arm.native.reject_change(target);
      }
      const saved = await arm.engine.save(arm.bytes.slice(), arm.hostJson ?? '', undefined, [], { full: false });
      const xml = new TextDecoder().decode(unzipContainer(new Uint8Array(saved))['word/document.xml']);
      expect(marks(xml), `${kind}, ${then}`).toEqual(expected.map((line) => [...line]));
    }
  }
}, TIMEOUT);
