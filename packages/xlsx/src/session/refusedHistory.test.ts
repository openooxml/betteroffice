import { describe, expect, spyOn, test } from 'bun:test';
import JSZip from 'jszip';
import { engineKind, XlsxDocument } from '../wasm/engine';
import { openWorkbookSession, type WorkbookSession } from './client';
import type { WorkbookCommand } from './commandProtocol';
import { createTestWorkbookSession } from './testHelpers';
import { SessionFailure } from '@betteroffice/shared/office-session';

const NAMESPACE = 'http://schemas.openxmlformats.org';

/** An array formula in A3 that reads across the row below it, marked as Excel does, and 99 under it. */
async function growingArray(): Promise<Uint8Array> {
  const zip = new JSZip();
  const part = `${NAMESPACE}/officeDocument/2006/relationships`;
  zip.file('[Content_Types].xml', `<Types xmlns="${NAMESPACE}/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`);
  zip.file('_rels/.rels', `<Relationships xmlns="${NAMESPACE}/package/2006/relationships"><Relationship Id="rId1" Type="${part}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  zip.file('xl/workbook.xml', `<workbook xmlns="${NAMESPACE}/spreadsheetml/2006/main" xmlns:r="${part}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`);
  zip.file('xl/_rels/workbook.xml.rels', `<Relationships xmlns="${NAMESPACE}/package/2006/relationships"><Relationship Id="rId1" Type="${part}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`);
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${NAMESPACE}/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>7</v></c></row><row r="3"><c r="A3"><f t="array" ref="A3:A4">SEQUENCE(ROWS(C4:C5))</f><v>1</v></c></row><row r="4"><c r="A4"><f ca="1"/><v>2</v></c></row><row r="5"><c r="A5"><v>99</v></c></row></sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array' });
}

const inWorker = (bytes: Uint8Array) => openWorkbookSession(bytes, {
  worker: () => new Worker(new URL('./worker.ts', import.meta.url), { type: 'module' }),
});

const rows = (type: 'insertRows' | 'deleteRows', at: number) => ({ args: [[{ type, sheet: 0, at, count: 1 }]] });

function declined(message: string, cause = 'other') {
  return { status: 'refused', reason: 'unsupported', committed: false,
    result: { failure: { code: 'unsupported', cause, message } } };
}

/** What the engine says when it refuses to undo or redo a row or column edit, and what it may say one day. */
const REASONS = [
  ['formula at sheet 0, A3 cannot be safely rewritten', 'other'],
  ['defined name Dynamic cannot be safely rewritten', 'other'],
  ['chart reference in xl/charts/chart1.xml cannot be safely rewritten', 'chart'],
  ['row insertion would discard content at the sheet boundary', 'other'],
  ['column insertion would discard content at the sheet boundary', 'other'],
  ['row insertion would push a chart anchor past the sheet boundary', 'other'],
  ['column insertion would push a chart anchor past the sheet boundary', 'other'],
  ['Table Sales keeps a formula that names cells. Edit it in another application.', 'table'],
  ['The workbook was changed outside the undo history since this step, so the step cannot be undone or redone.', 'other'],
  ['the anchor of xl/charts/chart1.xml would leave the sheet grid', 'other'],
  ['The step would change cells that an array formula fills, so it cannot be undone or redone.', 'other'],
  ['something the engine says for the first time', 'other'],
] as const;

test.skipIf(engineKind === 'native')('a session goes on after every refused undo and redo', async () => {
  const session = await createTestWorkbookSession(await growingArray());
  let seq = 0;
  const submit = (kind: WorkbookCommand['kind'], payload: unknown = { args: [] }) => session.submit({
    ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis, kind, payload,
  } as WorkbookCommand);
  const applied = { status: 'applied', committed: true };
  const type = () => submit('editCell', { args: [0, 0, 1, String(seq)] });
  try {
    for (const [message, cause] of REASONS) {
      for (const kind of ['undo', 'redo'] as const) {
        expect(await type()).toMatchObject(applied);
        if (kind === 'redo') expect(await submit('undo')).toMatchObject(applied);
        const engine = spyOn(XlsxDocument.prototype, kind === 'undo' ? 'undoJson' : 'redoJson')
          .mockImplementation(() => { throw new Error(message); });
        try {
          expect(await submit(kind)).toMatchObject(declined(message, cause));
        } finally { engine.mockRestore(); }
        expect(session.failure).toBeUndefined();
        expect(await submit(kind)).toMatchObject(applied);
        expect(await type()).toMatchObject(applied);
      }
    }
  } finally { await session.dispose(); }
});

/** A trap leaves the engine unusable, also when it says what a refusal says. */
test.skipIf(engineKind === 'native').each(['undo', 'redo'] as const)('a trap in an %s ends the session', async (kind) => {
  const session = await createTestWorkbookSession(await growingArray());
  let seq = 0;
  const submit = (method: WorkbookCommand['kind'], payload: unknown = { args: [] }) => session.submit({
    ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis, kind: method, payload,
  } as WorkbookCommand);
  expect(await submit('editCell', { args: [0, 0, 1, '5'] })).toMatchObject({ status: 'applied' });
  if (kind === 'redo') expect(await submit('undo')).toMatchObject({ status: 'applied' });
  const engine = spyOn(XlsxDocument.prototype, kind === 'undo' ? 'undoJson' : 'redoJson').mockImplementation(() => {
    throw new WebAssembly.RuntimeError(REASONS[0][0]);
  });
  try {
    await expect(submit(kind)).rejects.toBeInstanceOf(SessionFailure);
    expect(session.failure?.code).toBe('trap');
  } finally {
    engine.mockRestore();
    await session.dispose();
  }
});

for (const [where, open] of [['in the page', createTestWorkbookSession], ['in a worker', inWorker]] as const) {
  describe.skipIf(where === 'in a worker' && engineKind === 'native')(`a refused undo or redo ${where}`, () => {
    /** Runs `steps` in one session, which has to go on after each. */
    async function run(steps: (submit: (kind: WorkbookCommand['kind'], payload?: unknown) => Promise<unknown>,
      session: WorkbookSession) => Promise<void>): Promise<void> {
      const session = await open(await growingArray());
      let seq = 0;
      try {
        await steps(async (kind, payload = { args: [] }) => {
          const status = await session.submit({
            ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis, kind, payload,
          } as WorkbookCommand);
          expect(session.failure).toBeUndefined();
          return status;
        }, session);
        expect(await session.submit({
          ...session.commandIdentity, seq: ++seq, basis: session.confirmedBasis, kind: 'editCell', payload: { args: [0, 0, 1, '8'] },
        } as WorkbookCommand)).toMatchObject({ status: 'applied', committed: true });
      } finally { await session.dispose(); }
    }

    test('leaves the number under a row an array has grown into, by typing alone', () => run(async (submit, session) => {
      const refused = declined('The step would change cells that an array formula fills, so it cannot be undone or redone.');
      const column = async () => (await session.call.cellInputs(0, 'A5:A6')).cells.map((row) => row[0]?.input ?? '');
      expect(await submit('applyOps', rows('insertRows', 4))).toMatchObject({ status: 'applied' });
      expect((await column())[1]).toBe('99');
      expect(await submit('undo')).toMatchObject(refused);
      expect(await submit('undo')).toMatchObject(refused);
      expect((await column())[1]).toBe('99');
    }));

    test('declines an older row edit after a write outside the history', () => run(async (submit, session) => {
      const refused = declined('The workbook was changed outside the undo history since this step, so the step cannot be undone or redone.');
      const write = (input: string) => submit('applyEdits', { args: [{
        expectVersion: session.confirmedBasis.version, history: 'none', steps: [{ op: 'setCellInputs',
          target: { sheetId: session.state.sheets[0].id, range: { kind: 'a1', a1: 'E1' } }, inputs: [[input]] }],
      }] });
      expect(await submit('applyOps', rows('deleteRows', 0))).toMatchObject({ status: 'applied' });
      expect(await write('590')).toMatchObject({ status: 'applied' });
      expect(await submit('undo')).toMatchObject(refused);
      expect(await submit('undo')).toMatchObject(refused);

      expect(await submit('applyOps', rows('insertRows', 0))).toMatchObject({ status: 'applied' });
      expect(await submit('undo')).toMatchObject({ status: 'applied' });
      expect(await write('591')).toMatchObject({ status: 'applied' });
      expect(await submit('redo')).toMatchObject(refused);
    }));

    test('declines a row edit that does not stand alone', () => run(async (submit) => {
      const [insert] = rows('insertRows', 0).args[0];
      expect(await submit('applyOps', { args: [[insert, insert]] }))
        .toMatchObject(declined('In this workbook, insert or delete rows and columns in a step of their own.'));
    }));
  });
}
