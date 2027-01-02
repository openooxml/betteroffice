import { expect, mock, test } from 'bun:test';
import { toolbarFixture } from './toolbarCommands.testing';
import type { DocxCommandResult } from '../../../commands/types';

const breaks = ['insertPageBreak', 'insertSectionBreakNextPage', 'insertSectionBreakContinuous'] as const;

test('worker page and section breaks submit their worker intents', async () => {
  const { controller, submit, parity } = toolbarFixture();
  for (const id of breaks) {
    parity(id);
    expect(controller.commands.store.getState(id).enabled).toBe(true);
    expect(await controller.commands.store.execute(id, null)).toMatchObject({ ok: true });
    expect(submit).toHaveBeenLastCalledWith(id === 'insertPageBreak' ? { kind: 'insertPageBreak', payload: {} } :
      { kind: 'insertSectionBreak', payload: { type: id === 'insertSectionBreakNextPage' ? 'nextPage' : 'continuous' } }, { fence: true });
  }
});

test('a page break the worker refuses at the end of a section says so, every other refusal stays silent', async () => {
  const { controller, submit, read } = toolbarFixture();
  const onSectionEndRefused = mock(() => {});
  controller.update({ read: read as never, focus() {}, zoom: 1, onSectionEndRefused });
  for (const [reason, notices] of [['invalid-selection', 0], ['unsupported-section-end', 1]] as const) {
    submit.mockImplementation((() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ status: 'refused', reason }) } })) as never);
    expect(await controller.commands.store.execute('insertPageBreak', null)).toMatchObject({ ok: false });
    expect(onSectionEndRefused).toHaveBeenCalledTimes(notices);
  }
});

test('worker breaks refuse suggesting and read-only with existing reasons', () => {
  const { controller, read, parity } = toolbarFixture();
  for (const mode of ['suggesting', 'viewing', 'editing'] as const) {
    controller.update({ read: read as never, focus() {}, zoom: 1, mode, readOnly: mode === 'editing' });
    for (const id of breaks) {
      parity(id);
      expect(controller.commands.store.getState(id)).toMatchObject({ enabled: false,
        disabledReason: { code: mode === 'suggesting' ? 'suggesting-unsupported' : mode === 'viewing' ? 'viewing-mode' : 'read-only' } });
    }
    expect(controller.commands.store.getState('highlightColor').enabled).toBe(mode === 'suggesting');
  }
});

test('worker table insertion submits dimensions through the shared tail', async () => {
  const { controller, submit, flush, parity } = toolbarFixture();
  parity('insertTable', { rows: 2, columns: 3 });
  expect(controller.commands.store.getState('insertTable').enabled).toBe(true);
  flush.mockImplementation(() => new Promise<void>(() => {}));
  expect(await controller.commands.store.execute('insertTable', { rows: 2, columns: 3 })).toMatchObject({ ok: true });
  expect(submit).toHaveBeenCalledWith({ kind: 'insertTable', payload: { rows: 2, columns: 3 } }, { fence: true });
  expect(flush).not.toHaveBeenCalled();
});

test('text to table opens its dialog without arguments and submits the separator with them', async () => {
  const { controller, submit, read } = toolbarFixture();
  const { store } = controller.commands;
  const perform = mock(async () => ({ ok: true, status: 'opened' }) as const);
  controller.update({ read: read as never, focus() {}, zoom: 1, perform } as never);
  expect(await store.execute('convertTextToTable', null)).toMatchObject({ ok: true, status: 'opened' });
  expect(perform).toHaveBeenCalledTimes(1);
  expect(submit).not.toHaveBeenCalled();
  for (const conversion of [{ separator: 'tab' }, { separator: ';', columns: 3 }]) {
    expect(await store.execute('convertTextToTable', conversion)).toMatchObject({ ok: true });
    expect((submit.mock.calls.at(-1) as unknown[])[0]).toEqual({ kind: 'convertTextToTable', payload: conversion });
  }
  for (const conversion of [{ separator: '' }, { separator: ';;' }, { separator: ';', columns: 0 }, { separator: ';', columns: 64 }]) {
    expect(store.getState('convertTextToTable', conversion)).toMatchObject({ disabledReason: { code: 'invalid-arguments' } });
  }
});

test('worker insertion gates include nested body stories and reject note stories', () => {
  const { controller, viewStore, selection } = toolbarFixture();
  for (const story of ['body:t0:r0c0', 'fn:1']) {
    const view = viewStore.getSnapshot();
    viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: {
      anchor: { ...selection.anchor, story }, focus: { ...selection.focus, story },
    } });
    for (const id of ['insertTable', 'insertImage'] as const) {
      expect(controller.commands.store.getState(id).enabled).toBe(story.startsWith('body:'));
    }
  }
});

test('worker picked images preserve the hybrid payload and refuse a moved selection', async () => {
  const { controller, submit, read, viewStore, selection, parity } = toolbarFixture();
  let insert!: (image: Readonly<Record<string, unknown>>) => Promise<DocxCommandResult>;
  const pickImage = mock((callback: typeof insert) => { insert = callback; });
  controller.update({ read: read as never, focus() {}, zoom: 1, pickImage });
  parity('insertImage');
  expect(await controller.commands.store.execute('insertImage', null)).toEqual({ ok: true, status: 'opened' });
  const image = { src: 'data:image/png;base64,AA==', alt: 'pixel.png', width: 300, height: 200,
    wrapType: 'inline', displayMode: 'inline', distTop: 0, distBottom: 0, distLeft: 0, distRight: 0 };
  expect(await insert(image)).toMatchObject({ ok: true });
  expect(submit).toHaveBeenCalledWith({ kind: 'insertImage', payload: { image } }, { fence: true });
  await controller.commands.store.execute('insertImage', null);
  const view = viewStore.getSnapshot();
  viewStore.acceptWorkerState(view.identity, { ...view, epoch: 1, selection: { ...selection, focus: { ...selection.focus, offset: 2 } } });
  expect(await insert(image)).toMatchObject({ ok: false, failure: { code: 'target-changed' } });
  expect(submit).toHaveBeenCalledTimes(1);
  await controller.commands.store.execute('insertImage', null);
  controller.empty();
  expect(await insert(image)).toMatchObject({ ok: false, failure: { code: 'document-replaced' } });
});

test('a worker shape submits its description and reports what the engine refuses', async () => {
  const { controller, submit, parity } = toolbarFixture();
  const shape = { preset: 'rect', width: 914400, height: 457200 } as const;
  parity('insertShape', shape);
  expect(await controller.commands.store.execute('insertShape', shape)).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'insertShape', payload: { shape } }, { fence: true });
  parity('setShape', { width: 9525 });
  expect(await controller.commands.store.execute('setShape', { width: 9525 })).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'setShape', payload: { change: { width: 9525 } } }, { fence: true });
  expect(await controller.commands.store.execute('setShape', { id: '4', fill: null })).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'setShape', payload: { id: '4', change: { fill: null } } }, { fence: true });
  const message = 'invalid shape: wrap needs a position';
  submit.mockImplementationOnce((() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ seq: 2, status: 'refused', reason: message }) } })) as never);
  expect(await controller.commands.store.execute('insertShape', shape)).toEqual({ ok: false, failure: { code: 'invalid-arguments', message } });
  // What a lock refuses changes nothing for the next command, and the app that asked is told no.
  submit.mockImplementationOnce((() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ seq: 3, status: 'noop', reason: 'locked-target', declined: true }) } })) as never);
  expect(await controller.commands.store.execute('insertShape', shape)).toEqual({ ok: false, failure: { code: 'command-failed', message: 'locked-target' } });
});

test('a worker equation submits its OMML and reports what the engine refuses', async () => {
  const { controller, submit, parity } = toolbarFixture();
  const args = { omml: '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>' };
  parity('insertEquation', args);
  expect(await controller.commands.store.execute('insertEquation', args)).toMatchObject({ ok: true });
  expect(submit).toHaveBeenLastCalledWith({ kind: 'insertEquation', payload: args }, { fence: true });
  const message = 'invalid equation: m:oMath is empty';
  submit.mockImplementationOnce((() => ({ status: 'submitted', ticket: { ack: Promise.resolve({ seq: 2, status: 'refused', reason: message }) } })) as never);
  expect(await controller.commands.store.execute('insertEquation', args)).toEqual({ ok: false, failure: { code: 'invalid-arguments', message } });
});
