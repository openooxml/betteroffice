import { beforeAll, describe, expect, it } from 'bun:test';
import JSZip from 'jszip';
import { xlsxClearEdits, xlsxVisibleRowRuns } from '@betteroffice/shared/office-session/xlsxVisibleRowRuns';
import { numbersWorkbook } from '../session/testHelpers';
import { testPicture } from '../testPicture';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import type { CollaborationReplica } from '../collaboration/types';
import initGlue, { XlsxDocument } from './generated/xlsx_wasm.js';
import { initWasm, openWorkbook } from './loader';
import type { WorkbookHandle, WorkbookUpdateOrigin } from './loader';

const FIXTURE = resolve(import.meta.dir, '../../test-fixtures/sample.xlsx');
const CHART_FIXTURE = resolve(import.meta.dir, '../../test-fixtures/charts.xlsx');
const WASM = resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm');

function sampleBytes(): Uint8Array {
  return new Uint8Array(readFileSync(FIXTURE));
}

function chartBytes(): Uint8Array {
  return new Uint8Array(readFileSync(CHART_FIXTURE));
}

function collaborative(clientId: number): WorkbookHandle {
  return openWorkbook(sampleBytes(), { collaborative: true, clientId });
}

function collaborativeCharts(clientId: number): WorkbookHandle {
  return openWorkbook(chartBytes(), { collaborative: true, clientId });
}

function requireReplica(replica: CollaborationReplica): CollaborationReplica {
  return replica;
}

describe('wasm collaboration', () => {
  beforeAll(async () => {
    const bytes = new Uint8Array(readFileSync(WASM));
    await initGlue({ module_or_path: bytes });
    await initWasm(bytes);
  });

  it('opens explicit and generated replicas and validates client IDs', () => {
    expect(() => openWorkbook(sampleBytes(), { clientId: 1 })).toThrow(
      'clientId requires collaborative mode'
    );
    for (const clientId of [0, -1, 1.5, Number.MAX_SAFE_INTEGER - 1, Number.MAX_SAFE_INTEGER, Number.MAX_SAFE_INTEGER + 1, Infinity, NaN]) {
      expect(() => openWorkbook(sampleBytes(), { collaborative: true, clientId })).toThrow(
        'clientId must be a nonzero safe integer'
      );
    }
    expect(() =>
      openWorkbook(Uint8Array.of(1, 2, 3), { collaborative: true, clientId: 77 })
    ).toThrow();

    const explicit = collaborative(Number.MAX_SAFE_INTEGER - 2);
    const generated = openWorkbook(sampleBytes(), { collaborative: true });
    const standalone = openWorkbook(sampleBytes());
    try {
      expect(explicit.clientId).toBe(Number.MAX_SAFE_INTEGER - 2);
      expect(explicit.sheetInfo().sheetIds).toEqual(['sheet:0', 'sheet:1', 'sheet:2']);
      expect(generated.clientId).toBeGreaterThan(0);
      expect(generated.clientId).toBeLessThan(Number.MAX_SAFE_INTEGER - 1);
      expect(requireReplica(explicit)).toBe(explicit);
      expect(standalone.encodeStateVector()).toBeInstanceOf(Uint8Array);
      expect(standalone.encodeStateAsUpdate()).toBeInstanceOf(Uint8Array);
      expect(() => standalone.applyUpdate(Uint8Array.of(0, 0))).toThrow(
        'remote updates require a collaborative workbook'
      );
    } finally {
      explicit.dispose();
      generated.dispose();
      standalone.dispose();
    }
  });

  it('asks for the saved file where rows have moved a table a formula names', () => {
    const made = openWorkbook(sampleBytes());
    made.applyOps([{
      type: 'addTable', sheet: 0, name: 'Made', header_row: true, totals_row: false,
      range: { start: { row: 0, col: 23 }, end: { row: 2, col: 23 } },
    }]);
    made.editCell(0, 0, 25, '=SUM(Made[Column1])');
    const bytes = made.save();
    made.dispose();
    const standalone = openWorkbook(bytes);
    const join = () => {
      const peer = openWorkbook(bytes, { collaborative: true, clientId: 6100 });
      try {
        expect(peer.applyUpdate(standalone.encodeStateAsUpdate()).applied).toBe(true);
      } finally {
        peer.dispose();
      }
    };
    try {
      join();
      standalone.applyOps([{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]);
      const refused = 'save the file and share the saved file instead';
      expect(() => standalone.encodeStateAsUpdate()).toThrow(refused);
      expect(() => standalone.encodeStateAsUpdate(Uint8Array.of(0))).toThrow(refused);
      expect(standalone.cell(0, 1, 25).input).toBe('=SUM(Made[Column1])');
      standalone.undo();
      join();
    } finally {
      standalone.dispose();
    }
  });

  it('validates client IDs at the generated wasm boundary before casting', () => {
    for (const clientId of [0, -1, 1.5, Number.MAX_SAFE_INTEGER + 1, Infinity, NaN]) {
      expect(() => XlsxDocument.openCollaborative(sampleBytes(), clientId)).toThrow(
        'client ID must be a nonzero integer no greater than Number.MAX_SAFE_INTEGER'
      );
    }
  });

  it('uses all 53 random client ID bits', () => {
    const crypto = globalThis.crypto;
    const original = crypto.getRandomValues;
    crypto.getRandomValues = ((array: Uint32Array) => {
      array[0] = 0x10_0000;
      array[1] = 7;
      return array;
    }) as typeof crypto.getRandomValues;
    let handle: WorkbookHandle | undefined;
    try {
      handle = openWorkbook(sampleBytes(), { collaborative: true });
      expect(handle.clientId).toBe(0x10_0000 * 0x1_0000_0000 + 7);
      expect(handle.clientId).toBeGreaterThan(0xffff_ffff);
    } finally {
      handle?.dispose();
      crypto.getRandomValues = original;
    }
  });

  it('encodes vectors and diffs and converges concurrent edits', () => {
    const left = collaborative(1001);
    const right = collaborative(1002);
    try {
      const baseline = left.encodeStateVector();
      expect([...right.encodeStateVector()]).toEqual([...baseline]);
      expect([...left.encodeStateAsUpdate()]).toEqual([...right.encodeStateAsUpdate()]);
      expect(right.applyUpdate(left.encodeStateAsUpdate(right.encodeStateVector())).applied).toBe(false);

      left.editCell(0, 19, 0, 'left');
      right.editCell(0, 19, 1, 'right');
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      left.applyUpdate(rightUpdate);
      right.applyUpdate(leftUpdate);
      expect(left.cell(0, 19, 0).input).toBe('left');
      expect(right.cell(0, 19, 0).input).toBe('left');
      expect(left.cell(0, 19, 1).input).toBe('right');
      expect(right.cell(0, 19, 1).input).toBe('right');
      expect([...left.encodeStateVector()]).toEqual([...right.encodeStateVector()]);

      const leftBefore = left.encodeStateVector();
      const rightBefore = right.encodeStateVector();
      left.editCell(0, 19, 2, 'left-wins-or-loses');
      right.editCell(0, 19, 2, 'right-wins-or-loses');
      const concurrentLeft = left.encodeStateAsUpdate(rightBefore);
      const concurrentRight = right.encodeStateAsUpdate(leftBefore);
      left.applyUpdate(concurrentRight);
      right.applyUpdate(concurrentLeft);
      expect(left.cell(0, 19, 2).input).toBe(right.cell(0, 19, 2).input);
      expect([...left.encodeStateVector()]).toEqual([...right.encodeStateVector()]);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('applies exactly the cleared cells on a peer without the autofilter and preserves its hidden row 3', async () => {
    const zip = await JSZip.loadAsync(await numbersWorkbook(5));
    const data = [['Item', 'Team', 'Units'], ['pen', 'X', '5'], ['ink', 'Y', '2'], ['pad', 'X', '8'], ['box', 'X', '9']]
      .map((row, i) => {
        const cells = row.map((input, col) => {
          const ref = 'ABC'[col] + String(i + 1);
          return col === 2 && i > 0 ? `<c r="${ref}"><v>${input}</v></c>` : `<c r="${ref}" t="inlineStr"><is><t>${input}</t></is></c>`;
        });
        return `<row r="${i + 1}"${i === 2 ? ' hidden="1"' : ''}>${cells.join('')}</row>`;
      }).join('');
    zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <sheetPr filterMode="1"/><sheetData>${data}</sheetData>
      <autoFilter ref="A1:C5"><filterColumn colId="1"><filters><filter val="X"/></filters></filterColumn></autoFilter></worksheet>`);
    const file = await zip.generateAsync({ type: 'uint8array' });
    const left = openWorkbook(file, { collaborative: true, clientId: 1003 });
    const right = openWorkbook(file, { collaborative: true, clientId: 1004 });
    try {
      right.applyOps([{ type: 'setAutoFilter', sheet: 0, range: null }]);
      const range = { top: 1, bottom: 3, left: 0, right: 2 };
      const spans = left.displayList({ x: 0, y: 0, width: 500, height: 200 }).grid!.hiddenRowSpans!;
      const runs = xlsxVisibleRowRuns(range, (row) => spans.some(([a, b]) => a <= row && row <= b),
        [{ a1: left.sheetInfoFor(0).autoFilter!, headerRows: 1 }], spans);
      const before = left.encodeStateVector();
      left.editCells(0, xlsxClearEdits(range, runs)!);
      expect(right.applyUpdate(left.encodeStateAsUpdate(before)).applied).toBe(true);
      expect(right.sheetInfoFor(0).autoFilter).toBeFalsy();
      expect(right.rangeCells(0, 'A2:C4').map((row) => row.map((cell) => cell.input)))
        .toEqual([['', '', ''], ['ink', 'Y', '2'], ['', '', '']]);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('round-trips formatting and collaborative undo between handles', () => {
    const left = collaborative(1101);
    const right = collaborative(1102);
    try {
      const beforeDisplay = right.displayList({ x: 0, y: 0, width: 500, height: 120 });
      left.patchRangeStyle(0, 'A1:B2', {
        bold: true,
        fillColor: '#ffcc00',
        textColor: '#123456',
      });
      left.setNumberFormat(0, 'A1:B2', { type: 'custom', pattern: '0.0000' });
      const captured = left.captureFormat(0, 'A1');
      left.applyFormat(0, 'C1', captured);

      const update = left.encodeStateAsUpdate(right.encodeStateVector());
      expect(right.applyUpdate(update).applied).toBe(true);
      expect(right.selectionFormatting(0, 'A1:B2')).toMatchObject({
        bold: true,
        fillColor: '#ffcc00',
        textColor: '#123456',
        numberFormat: 'custom',
        numberFormatPattern: '0.0000',
      });
      expect(right.selectionFormatting(0, 'C1')).toEqual(left.selectionFormatting(0, 'A1'));
      const afterDisplay = right.displayList({ x: 0, y: 0, width: 500, height: 120 });
      expect(afterDisplay).not.toEqual(beforeDisplay);
      expect(
        afterDisplay.commands.find((command) => command.op === 'text' && command.text === 'Q1')
      ).toMatchObject({ op: 'text', fontSize: 11, bold: true });
      expect(left.historyState()).toMatchObject({ canUndo: true, undoDepth: 3 });

      const rightBeforeUndo = right.encodeStateVector();
      expect(left.undo().applied).toBe(true);
      expect(right.applyUpdate(left.encodeStateAsUpdate(rightBeforeUndo)).applied).toBe(true);
      expect(right.selectionFormatting(0, 'C1').bold).toBe(false);
      expect([...left.encodeStateVector()]).toEqual([...right.encodeStateVector()]);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('delivers owned local and remote bytes and isolates listener exceptions', () => {
    const left = collaborative(2001);
    const right = collaborative(2002);
    const mutated: Uint8Array[] = [];
    const received: Array<{ update: Uint8Array; origin: WorkbookUpdateOrigin }> = [];
    const remote: Array<{ update: Uint8Array; origin: WorkbookUpdateOrigin }> = [];
    try {
      left.onUpdate((update) => {
        mutated.push(update);
        update.fill(0);
        throw new Error('listener failure');
      });
      left.onUpdate((update, origin) => received.push({ update, origin }));
      right.onUpdate((update, origin) => remote.push({ update, origin }));

      expect(() => left.editCell(0, 20, 0, 'observed')).not.toThrow();
      expect(received).toHaveLength(1);
      expect(received[0].origin).toBe('local');
      expect(mutated[0]).not.toBe(received[0].update);
      expect([...mutated[0]].every((byte) => byte === 0)).toBe(true);
      expect([...received[0].update].some((byte) => byte !== 0)).toBe(true);

      right.applyUpdate(received[0].update);
      expect(remote).toHaveLength(1);
      expect(remote[0].origin).toBe('remote');
      expect(remote[0].update).not.toBe(received[0].update);
      expect([...remote[0].update]).toEqual([...received[0].update]);
      expect(right.cell(0, 20, 0).input).toBe('observed');
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('marks events caused by applyUpdate as fromPeer, including an adopted whole-document state', () => {
    for (const full of [false, true]) {
      const source = collaborative(2101);
      const target = collaborative(2102);
      const events: Array<{ origin: WorkbookUpdateOrigin; fromPeer: boolean }> = [];
      try {
        const vector = target.encodeStateVector();
        source.editCell(0, 20, 0, 'from peer');
        target.onUpdate((_update, origin, { fromPeer }) => events.push({ origin, fromPeer }));
        const before = target.version();
        expect(target.applyUpdate(full ? source.encodeStateAsUpdate() : source.encodeStateAsUpdate(vector)).applied).toBe(true);
        expect(target.version()).not.toBe(before);
        expect(target.cell(0, 20, 0).input).toBe('from peer');
        expect(events.length).toBeGreaterThan(0);
        expect(events.every((event) => event.fromPeer)).toBe(true);
        events.length = 0;
        target.editCell(0, 21, 0, 'local');
        expect(events).toEqual([{ origin: 'local', fromPeer: false }]);
      } finally {
        source.dispose();
        target.dispose();
      }
    }
  });

  // the wasm event arrives as `[origin, ...update]`, so a listener that reaches
  // for `.buffer` must not find the origin tag riding along — and the shape must
  // not depend on how many other listeners happen to be subscribed.
  it('delivers exact update buffers regardless of subscriber count', () => {
    for (const extraSubscriber of [false, true]) {
      const source = collaborative(extraSubscriber ? 2102 : 2101);
      const peer = collaborative(extraSubscriber ? 2104 : 2103);
      const received: Uint8Array[] = [];
      try {
        source.onUpdate((update, origin) => {
          if (origin === 'local') received.push(update);
        });
        if (extraSubscriber) source.onUpdate(() => {});

        source.editCell(0, 22, 0, 'exact buffer');
        expect(received).toHaveLength(1);
        const update = received[0];
        expect(update.byteOffset).toBe(0);
        expect(update.buffer.byteLength).toBe(update.byteLength);

        peer.applyUpdate(new Uint8Array(update.buffer));
        expect(peer.cell(0, 22, 0).input).toBe('exact buffer');
      } finally {
        source.dispose();
        peer.dispose();
      }
    }
  });

  it('unsubscribes idempotently', () => {
    const handle = collaborative(3001);
    let calls = 0;
    try {
      const unsubscribe = handle.onUpdate(() => {
        calls += 1;
      });
      unsubscribe();
      unsubscribe();
      handle.editCell(0, 21, 0, 'not observed');
      expect(calls).toBe(0);
    } finally {
      handle.dispose();
    }
  });

  it('syncs idle standalone edits before late subscription and after resubscription', () => {
    for (const fullState of [false, true]) {
      const source = openWorkbook(sampleBytes());
      const peer = collaborative(fullState ? 3101 : 3102);
      const events: Uint8Array[] = [];
      let unsubscribe = () => {};
      try {
        const baseline = peer.encodeStateVector();
        source.editCell(0, 20, 0, 'idle');
        source.editCell(0, 20, 0, '');
        source.editCell(0, 21, 0, 'retained');
        unsubscribe = source.onUpdate((update) => events.push(update));
        expect(events).toHaveLength(0);
        peer.applyUpdate(source.encodeStateAsUpdate(fullState ? undefined : baseline));
        expect(peer.cell(0, 20, 0).input).toBe('');
        expect(peer.cell(0, 21, 0).input).toBe('retained');
        source.editCell(0, 21, 0, 'observed');
        source.undo();
        source.redo();
        expect(events).toHaveLength(3);
        for (const update of events.splice(0)) peer.applyUpdate(update);
        expect(peer.encodeStateVector()).toEqual(source.encodeStateVector());
        unsubscribe();
        source.editCell(0, 21, 0, '');
        expect(events).toHaveLength(0);
        unsubscribe = source.onUpdate((update) => events.push(update));
        peer.applyUpdate(source.encodeStateAsUpdate(peer.encodeStateVector()));
        source.editCell(0, 22, 0, 'resubscribed');
        expect(events).toHaveLength(1);
        peer.applyUpdate(events[0]);
        expect(peer.cell(0, 21, 0).input).toBe('');
        expect(peer.cell(0, 22, 0).input).toBe('resubscribed');
        expect(peer.encodeStateAsUpdate()).toEqual(source.encodeStateAsUpdate());
      } finally {
        unsubscribe();
        source.dispose();
        peer.dispose();
      }
    }
  });

  it('keeps duplicate listener registrations independent', () => {
    const handle = collaborative(3002);
    let calls = 0;
    const listener = () => {
      calls += 1;
    };
    try {
      const unsubscribeFirst = handle.onUpdate(listener);
      const unsubscribeSecond = handle.onUpdate(listener);
      unsubscribeFirst();
      handle.editCell(0, 21, 1, 'observed once');
      expect(calls).toBe(1);
      unsubscribeSecond();
    } finally {
      handle.dispose();
    }
  });

  it('exposes safe polling on the generated API', () => {
    const doc = XlsxDocument.openCollaborative(sampleBytes(), 3003);
    try {
      doc.startUpdateObservation();
      doc.editCellJson(JSON.stringify({ sheet: 0, row: 21, col: 2, input: 'polled' }));

      const event = doc.drainUpdateEvent();
      expect(event[0]).toBe(0);
      expect(event.byteLength).toBeGreaterThan(1);
      expect(doc.cellJson(JSON.stringify({ sheet: 0, row: 21, col: 2 }))).toContain('polled');
      expect(doc.drainUpdateEvent()).toEqual(new Uint8Array());
      doc.clearUpdateObservation();
    } finally {
      doc.free();
    }
  });

  it('allows reentrant reads and edits after the raw wasm call returns', () => {
    const handle = collaborative(4001);
    const reads: string[] = [];
    let events = 0;
    try {
      handle.onUpdate(() => {
        events += 1;
        reads.push(handle.cell(0, 22, 0).input);
        if (events === 1) handle.editCell(0, 22, 1, 'nested');
      });
      handle.editCell(0, 22, 0, 'outer');

      expect(events).toBe(2);
      expect(reads).toEqual(['outer', 'outer']);
      expect(handle.cell(0, 22, 1).input).toBe('nested');
    } finally {
      handle.dispose();
    }
  });

  it('ignores duplicate updates and rolls back invalid updates', () => {
    const source = collaborative(5001);
    const target = collaborative(5002);
    let remoteEvents = 0;
    try {
      target.onUpdate((_update, origin) => {
        if (origin === 'remote') remoteEvents += 1;
      });
      source.editCell(0, 23, 0, 'once');
      const update = source.encodeStateAsUpdate(target.encodeStateVector());
      const applied = target.applyUpdate(update);
      expect(applied.applied).toBe(true);
      expect(applied.sheetInfo.sheetNames).toEqual(['Budget', 'Summary', 'Styled']);
      expect(target.applyUpdate(update).applied).toBe(false);
      expect(remoteEvents).toBe(1);

      const state = target.encodeStateAsUpdate();
      const cell = target.cell(0, 23, 0);
      expect(() => target.applyUpdate(Uint8Array.of(0xff))).toThrow('invalid Yrs v1 update');
      expect([...target.encodeStateAsUpdate()]).toEqual([...state]);
      expect(target.cell(0, 23, 0)).toEqual(cell);
      expect(remoteEvents).toBe(1);
    } finally {
      source.dispose();
      target.dispose();
    }
  });

  it('rejects local and remote structural changes without mutation', () => {
    const target = collaborative(6001);
    const structuralSource = openWorkbook(sampleBytes());
    try {
      const state = target.encodeStateAsUpdate();
      const insertRows = [{ type: 'insertRows', sheet: 0, at: 0, count: 1 }];
      expect(() => target.applyOps(insertRows)).toThrow(
        'structural operations are unavailable in collaborative mode'
      );
      expect([...target.encodeStateAsUpdate()]).toEqual([...state]);

      expect(structuralSource.applyOps(insertRows).applied).toBe(true);
      const update = structuralSource.encodeStateAsUpdate(target.encodeStateVector());
      expect(() => target.applyUpdate(update)).toThrow(
        'remote update changes the frozen workbook structure'
      );
      expect([...target.encodeStateAsUpdate()]).toEqual([...state]);
    } finally {
      target.dispose();
      structuralSource.dispose();
    }
  });

  it('replicates defined names and their undo', () => {
    const left = collaborative(6021);
    const right = collaborative(6022);
    const names = (replica: WorkbookHandle) => replica.listDefinedNames({ scope: null }).items;
    const sync = (from: WorkbookHandle, to: WorkbookHandle) =>
      to.applyUpdate(from.encodeStateAsUpdate(to.encodeStateVector()));
    try {
      const baseline = left.encodeStateVector();
      expect(left.applyOps([{ type: 'setDefinedName', name: 'Margin', refers_to: '1' }]).applied).toBe(true);
      expect(right.applyOps([{ type: 'setDefinedName', name: 'MARGIN', refers_to: '2' }]).applied).toBe(true);
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      expect(left.applyUpdate(rightUpdate).applied).toBe(true);
      expect(right.applyUpdate(leftUpdate).applied).toBe(true);
      expect(names(left)).toEqual(names(right));
      expect(names(left).filter((name) => name.name.toLowerCase() === 'margin')).toHaveLength(1);
      expect(left.listDefinedNames().overLimit).toBeUndefined();

      expect(right.applyOps([{ type: 'deleteDefinedName', name: 'Margin' }]).applied).toBe(true);
      expect(sync(right, left).applied).toBe(true);
      expect(names(left).some((name) => name.name.toLowerCase() === 'margin')).toBe(false);
      expect(right.undo().applied).toBe(true);
      expect(sync(right, left).applied).toBe(true);
      expect(names(left)).toEqual(names(right));
      expect(names(left).filter((name) => name.name.toLowerCase() === 'margin')).toHaveLength(1);

      expect(() => left.applyOps([{ type: 'setDefinedNames', defined_names: [] }])).toThrow(
        'structural operations are unavailable in collaborative mode'
      );
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('replicates rules, filters and their undo', () => {
    const left = collaborative(6031);
    const right = collaborative(6032);
    const sync = (from: WorkbookHandle, to: WorkbookHandle) =>
      to.applyUpdate(from.encodeStateAsUpdate(to.encodeStateVector()));
    const rule = (formula: string) => ({
      type: 'addConditionalFormat',
      sheet: 0,
      range: { start: { row: 0, col: 0 }, end: { row: 2, col: 0 } },
      kind: 'expression',
      formulas: [formula],
      format: { bold: true }
    });
    const filter = (replica: WorkbookHandle) => replica.sheetInfo().autoFilter;
    const filterName = (replica: WorkbookHandle) =>
      replica.listDefinedNames({ scope: 0 }).items.find((name) => name.name === '_xlnm._FilterDatabase');
    try {
      expect(left.applyOps([rule('A1>1')]).applied).toBe(true);
      expect(right.applyOps([rule('A1>2')]).applied).toBe(true);
      sync(left, right);
      sync(right, left);
      expect(left.conditionalFormats(0)).toEqual(right.conditionalFormats(0));
      const added = left.conditionalFormats(0).filter((item) => item.id.startsWith('cf:'));
      expect(added.map((item) => item.formulas[0])).toEqual(['A1>1', 'A1>2']);

      expect(right.applyOps([{ type: 'removeConditionalFormat', sheet: 0, id: added[0].id }]).applied).toBe(true);
      sync(right, left);
      expect(left.conditionalFormats(0)).toEqual(right.conditionalFormats(0));
      expect(left.conditionalFormats(0).some((item) => item.id === added[0].id)).toBe(false);
      expect(right.undo().applied).toBe(true);
      sync(right, left);
      expect(left.conditionalFormats(0).some((item) => item.id === added[0].id)).toBe(true);

      expect(left.applyOps([{ type: 'setAutoFilter', sheet: 0, range: 'A1:C5' }]).applied).toBe(true);
      sync(left, right);
      expect(filter(right)).toBe('A1:C5');
      expect(filterName(right)?.refersTo).toContain('!$A$1:$C$5');
      expect(filterName(right)).toEqual(filterName(left));
      expect(left.undo().applied).toBe(true);
      sync(left, right);
      expect(filter(right)).toBe(filter(left));
      expect(filterName(right)).toEqual(filterName(left));

      expect(() => left.applyOps([{ type: 'setConditionalFormats', sheet: 0, formats: [] }])).toThrow(
        'structural operations are unavailable in collaborative mode'
      );
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('converges sheets appended under one name and refuses one added earlier', () => {
    const left = collaborative(6011);
    const right = collaborative(6012);
    try {
      const end = left.sheetInfo().sheetNames.length;
      const before = left.encodeStateAsUpdate();
      expect(() => left.applyOps([{ type: 'addSheet', index: 0, name: 'Early' }])).toThrow(
        'collaborative sheets can only be added at the end of the workbook'
      );
      expect([...left.encodeStateAsUpdate()]).toEqual([...before]);

      const baseline = left.encodeStateVector();
      expect(left.applyOps([{ type: 'addSheet', index: end, name: 'Notes' }]).applied).toBe(true);
      expect(right.applyOps([{ type: 'addSheet', index: end, name: 'Notes' }]).applied).toBe(true);
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      expect(left.applyUpdate(rightUpdate).applied).toBe(true);
      expect(right.applyUpdate(leftUpdate).applied).toBe(true);
      expect(left.sheetInfo().sheetNames.slice(end)).toEqual(['Notes', 'Notes (2)']);
      expect(right.sheetInfo().sheetNames).toEqual(left.sheetInfo().sheetNames);
      expect(right.sheetInfo().sheetIds).toEqual(left.sheetInfo().sheetIds);

      expect(left.undo().applied).toBe(true);
      expect(right.applyUpdate(left.encodeStateAsUpdate(right.encodeStateVector())).applied).toBe(true);
      expect(right.sheetInfo().sheetNames.slice(end)).toEqual(['Notes']);
      expect(right.sheetInfo().sheetNames).toEqual(left.sheetInfo().sheetNames);

      expect(left.redo().applied).toBe(true);
      expect(right.applyUpdate(left.encodeStateAsUpdate(right.encodeStateVector())).applied).toBe(true);
      expect(right.sheetInfo().sheetNames.slice(end)).toEqual(['Notes', 'Notes (2)']);
      expect(right.sheetInfo().sheetIds).toEqual(left.sheetInfo().sheetIds);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('converges disjoint collaborative merges through the public handle and reopens the saved XLSX', () => {
    const left = collaborative(6003);
    const right = collaborative(6004);
    const first = { start: { row: 29, col: 0 }, end: { row: 30, col: 1 } };
    const second = { start: { row: 31, col: 3 }, end: { row: 32, col: 4 } };
    try {
      const baseline = left.encodeStateVector();
      expect(left.applyOps([{ type: 'mergeCells', sheet: 0, range: first }]).applied).toBe(true);
      expect(right.applyOps([{ type: 'mergeCells', sheet: 0, range: second }]).applied).toBe(true);
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      expect(left.applyUpdate(rightUpdate).applied).toBe(true);
      expect(right.applyUpdate(leftUpdate).applied).toBe(true);
      expect(left.mergedRanges(0, 'A30:E33')).toEqual([first, second]);
      expect(right.mergedRanges(0, 'A30:E33')).toEqual([first, second]);

      expect(left.undo().applied).toBe(true);
      expect(right.applyUpdate(left.encodeStateAsUpdate(right.encodeStateVector())).applied).toBe(true);
      expect(left.mergedRanges(0, 'A30:E33')).toEqual([second]);
      expect(right.mergedRanges(0, 'A30:E33')).toEqual([second]);

      const reopened = openWorkbook(right.save());
      try {
        expect(reopened.mergedRanges(0, 'A30:E33')).toEqual([second]);
      } finally {
        reopened.dispose();
      }
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('projects overlapping concurrent merges the same way at both public handles', () => {
    const left = collaborative(6005);
    const right = collaborative(6006);
    const first = { start: { row: 39, col: 0 }, end: { row: 41, col: 2 } };
    const second = { start: { row: 40, col: 1 }, end: { row: 42, col: 3 } };
    try {
      const baseline = left.encodeStateVector();
      left.applyOps([{ type: 'mergeCells', sheet: 0, range: first }]);
      right.applyOps([{ type: 'mergeCells', sheet: 0, range: second }]);
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      right.applyUpdate(leftUpdate);
      left.applyUpdate(rightUpdate);
      const projected = left.mergedRanges(0, 'A40:D43');
      expect(right.mergedRanges(0, 'A40:D43')).toEqual(projected);
      expect(projected).toHaveLength(1);
      expect([first, second]).toContainEqual(projected[0]);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('accepts collaborative merges and unmerges and refuses invalid ranges atomically', () => {
    const handle = collaborative(6007);
    const range = { start: { row: 49, col: 0 }, end: { row: 50, col: 1 } };
    try {
      for (const type of ['mergeCells', 'unmergeCells'] as const) {
        expect(handle.applyOps([{ type, sheet: 0, range }]).applied).toBe(true);
        const expected = type === 'mergeCells' ? [range] : [];
        expect(handle.mergedRanges(0, 'A50:B51')).toEqual(expected);
        const state = handle.encodeStateAsUpdate();
        expect(() => handle.applyOps([{ type, sheet: 0,
          range: { start: { row: 1_048_576, col: 0 }, end: { row: 1_048_576, col: 1 } },
        }])).toThrow();
        expect(handle.encodeStateAsUpdate()).toEqual(state);
        expect(handle.mergedRanges(0, 'A50:B51')).toEqual(expected);
      }
    } finally {
      handle.dispose();
    }
  });

  it('authors disjoint hyperlinks through the public handle, converges, undoes, and reopens XLSX', () => {
    const left = collaborative(6011);
    const right = collaborative(6012);
    const first = { range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, location: 'Empty!A1' };
    const second = { range: { start: { row: 1, col: 1 }, end: { row: 1, col: 1 } }, location: 'Data!B1' };
    const viewport = { x: 0, y: 0, width: 300, height: 100 };
    try {
      const baseline = left.encodeStateVector();
      expect(left.setHyperlink(0, first).applied).toBe(true);
      expect(right.setHyperlink(0, second).applied).toBe(true);
      const leftUpdate = left.encodeStateAsUpdate(baseline);
      const rightUpdate = right.encodeStateAsUpdate(baseline);
      expect(left.applyUpdate(rightUpdate).applied).toBe(true);
      expect(right.applyUpdate(leftUpdate).applied).toBe(true);
      expect(left.displayList(viewport).hyperlinks?.map(link => link.location)).toEqual(['Empty!A1', 'Data!B1']);
      expect(right.displayList(viewport).hyperlinks).toEqual(left.displayList(viewport).hyperlinks);

      expect(left.undo().applied).toBe(true);
      expect(right.applyUpdate(left.encodeStateAsUpdate(right.encodeStateVector())).applied).toBe(true);
      expect(right.displayList(viewport).hyperlinks?.map(link => link.location)).toEqual(['Data!B1']);
      const reopened = openWorkbook(right.save());
      try {
        expect(reopened.displayList(viewport).hyperlinks?.map(link => link.location)).toEqual(['Data!B1']);
      } finally {
        reopened.dispose();
      }
      expect(right.removeHyperlink(0, second.range).applied).toBe(true);
      expect(left.applyUpdate(right.encodeStateAsUpdate(left.encodeStateVector())).applied).toBe(true);
      expect(left.displayList(viewport).hyperlinks ?? []).toEqual([]);
    } finally {
      left.dispose();
      right.dispose();
    }
  });

  it('refuses pictures in a shared workbook and leaves it as it was', () => {
    const handle = collaborativeCharts(6103);
    try {
      const before = handle.encodeStateVector();
      expect(() => handle.addPicture(0, 'B2', testPicture())).toThrow('collaborative');
      expect(handle.pictures(0)).toEqual([]);
      expect(handle.encodeStateVector()).toEqual(before);
    } finally { handle.dispose(); }
  });

  it('drags a chart in a collaborative session and converges the peer', () => {
    const source = collaborativeCharts(6101);
    const target = collaborativeCharts(6102);
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const before = (source.displayList(viewport).charts ?? [])[0];
      expect(source.moveChart(0, before.id, 24, 12).applied).toBe(true);

      const moved = (source.displayList(viewport).charts ?? [])[0];
      expect(moved.rect.x).toBeCloseTo(before.rect.x + 24, 1);
      expect(moved.rect.y).toBeCloseTo(before.rect.y + 12, 1);

      const update = source.encodeStateAsUpdate(target.encodeStateVector());
      expect(target.applyUpdate(update).applied).toBe(true);
      expect((target.displayList(viewport).charts ?? [])[0].rect).toEqual(moved.rect);
    } finally {
      source.dispose();
      target.dispose();
    }
  });

  it('supports reentrant disposal and rejects all later operations consistently', () => {
    const handle = collaborative(7001);
    let calls = 0;
    const unsubscribe = handle.onUpdate(() => {
      calls += 1;
      handle.dispose();
    });

    expect(() => handle.editCell(0, 24, 0, 'dispose')).not.toThrow();
    expect(calls).toBe(1);
    expect(() => handle.dispose()).not.toThrow();
    expect(() => handle.dispose()).not.toThrow();
    expect(() => unsubscribe()).not.toThrow();
    expect(() => handle.clientId).toThrow('workbook handle is disposed');
    expect(() => handle.sheetInfo()).toThrow('workbook handle is disposed');
    expect(() => handle.encodeStateVector()).toThrow('workbook handle is disposed');
    expect(() => handle.editCell(0, 0, 0, 'later')).toThrow('workbook handle is disposed');
    expect(() => handle.onUpdate(() => {})).toThrow('workbook handle is disposed');
  });
});
