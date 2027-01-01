/**
 * End-to-end proof of the wasm boundary without a browser.
 */

import { beforeAll, describe, expect, it } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import JSZip from 'jszip';
import type { XlsxTextMatch, XlsxTextSearchOptions } from '../index';
import { engineKind } from './engine';
import { testPicture } from '../testPicture';
import { numbersWorkbook } from '../session/testHelpers';

import {
  StaleProposalError,
  initWasm,
  isPngExportAvailable,
  isProposalsAvailable,
  isWasmAvailable,
  openWorkbook,
  wasmVersion,
} from './loader';

// png files start with this 8-byte signature.
const PNG_MAGIC = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];

// the committed, hand-built fixture (regenerate via e2e/fixtures/generate-sample.mjs).
const FIXTURE = resolve(import.meta.dir, '../../test-fixtures/sample.xlsx');
const CHART_FIXTURE = resolve(import.meta.dir, '../../test-fixtures/charts.xlsx');
const WASM = resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm');

function sampleBytes(): Uint8Array {
  return new Uint8Array(readFileSync(FIXTURE));
}

function chartBytes(): Uint8Array {
  return new Uint8Array(readFileSync(CHART_FIXTURE));
}

describe('wasm loader', () => {
  beforeAll(() => initWasm(new Uint8Array(readFileSync(WASM))));

  it('reports available and a version', () => {
    expect(isWasmAvailable()).toBe(true);
    expect(wasmVersion().length).toBeGreaterThan(0);
  });

  it('saves the source container verbatim after opening and painting formulas', () => {
    const source = new Uint8Array(readFileSync(resolve(
      import.meta.dir,
      '../../test-fixtures/no-edit-save.xlsx'
    )));
    for (const options of [{}, { collaborative: true, clientId: 707 }]) {
      const handle = openWorkbook(source, options);
      try {
        const frame = handle.displayList({ x: 0, y: 0, width: 600, height: 200 });
        for (const text of ['3', '5']) {
          expect(frame.commands.some((c) => c.op === 'text' && c.text === text)).toBe(true);
        }
        expect(handle.save()).toEqual(source);
      } finally {
        handle.dispose();
      }
    }
  });

  it('restores persisted state from the published 0.2.1 package', () => {
    const update = new Uint8Array(readFileSync(resolve(
      import.meta.dir,
      '../../../../crates/betteroffice-xlsx/tests/fixtures/workbook-npm-0.2.1.update.bin'
    )));
    const handle = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5020 });
    const peer = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5021 });
    try {
      handle.applyUpdate(update);
      expect(handle.cell(0, 42, 0).input).toBe('PublishedReleaseState');
      handle.editCell(0, 42, 1, 'after restore');
      peer.applyUpdate(handle.encodeStateAsUpdate());
      expect(peer.cell(0, 42, 0).input).toBe('PublishedReleaseState');
      expect(peer.cell(0, 42, 1).input).toBe('after restore');
      const reopened = openWorkbook(handle.save());
      try {
        expect(reopened.cell(0, 42, 0).input).toBe('PublishedReleaseState');
        expect(reopened.cell(0, 42, 1).input).toBe('after restore');
      } finally {
        reopened.dispose();
      }
    } finally {
      handle.dispose();
      peer.dispose();
    }
  });

  it('refuses an old snapshot after a local edit', () => {
    const update = new Uint8Array(readFileSync(resolve(
      import.meta.dir,
      '../../../../crates/betteroffice-xlsx/tests/fixtures/workbook-npm-0.2.1.update.bin'
    )));
    const handle = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5022 });
    try {
      handle.editCell(0, 42, 0, 'local edit');
      expect(() => handle.applyUpdate(update)).toThrow();
      expect(handle.cell(0, 42, 0).input).toBe('local edit');
    } finally {
      handle.dispose();
    }
  });

  it('preserves a cleared cell and its undo history when applying a snapshot', () => {
    for (const legacy of [false, true]) {
      const handle = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5023 });
      try {
        const original = handle.cell(0, 0, 0).input;
        expect(original).not.toBe('');
        const update = legacy
          ? new Uint8Array(readFileSync(resolve(
            import.meta.dir,
            '../../../../crates/betteroffice-xlsx/tests/fixtures/workbook-npm-0.2.1.update.bin'
          )))
          : handle.encodeStateAsUpdate();
        handle.editCell(0, 0, 0, '');
        expect(handle.cell(0, 0, 0).input).toBe('');
        if (legacy) {
          expect(() => handle.applyUpdate(update)).toThrow();
        } else {
          handle.applyUpdate(update);
        }
        expect(handle.cell(0, 0, 0).input).toBe('');
        handle.undo();
        expect(handle.cell(0, 0, 0).input).toBe(original);
      } finally {
        handle.dispose();
      }
    }
  });

  it('opens the hand-built fixture and reads sheet info', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      const info = handle.sheetInfo();
      expect(info.sheetIds).toEqual(['sheet:0', 'sheet:1', 'sheet:2']);
      expect(info.sheetNames).toEqual(['Budget', 'Summary', 'Styled']);
      expect(info.activeSheet).toBe(0);
      expect(info.contentWidth).toBeGreaterThan(0);
      expect(info.contentHeight).toBeGreaterThan(0);
      expect(info.frozenRows).toBe(0);
      expect(info.frozenCols).toBe(0);
      expect(info.initialScrollX).toBe(0);
      expect(info.initialScrollY).toBe(0);
      expect(handle.calculationStatus()).toEqual({ limitedCells: [], unevaluatedCells: [] });
      const position = handle.cellPosition(0, 7, 2);
      expect(position.x).toBeGreaterThan(0);
      expect(position.y).toBeGreaterThan(0);
    } finally {
      handle.dispose();
    }
  });

  it('keeps and reports calls to unknown functions by name', async () => {
    const zip = await JSZip.loadAsync(sampleBytes());
    zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'
      + '<c r="A1"><f>IFERROR(REPRO_UNKNOWN_FUNCTION(1),0)</f><v>42</v></c>'
      + '<c r="B1"><f>A1*2</f><v>9</v></c>'
      + '<c r="C1"><f>IFERROR(TYPO(1),0)</f></c></row></sheetData></worksheet>');
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const handle = openWorkbook(bytes, { calculation: { nowSerial: 45000, randSeed: 1 } });
    try {
      const reported = [
        { address: 'A1', functions: ['REPRO_UNKNOWN_FUNCTION'] },
        { address: 'B1', functions: ['REPRO_UNKNOWN_FUNCTION'] },
        { address: 'C1', functions: ['TYPO'] },
      ];
      expect(handle.calculationStatus().unevaluatedCells).toEqual(reported);
      expect(handle.recalculate().unevaluatedCells).toEqual(reported);
      const read = handle.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1:C1' } }] });
      if (!read.ok) throw new Error('read refused');
      expect(read.ranges[0].cells[0].map((cell) => cell.displayText)).toEqual(['42', '9', '0']);
      expect(read.calculation.unevaluatedCells?.map(({ a1, functions }) => ({ address: a1, functions })))
        .toEqual(reported);
      handle.editCell(0, 2, 0, '=SUMM(1,2)');
      const typed = handle.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A3' } }] });
      if (!typed.ok) throw new Error('read refused');
      expect(typed.ranges[0].cells[0][0].displayText).toBe('#NAME?');
      expect(handle.calculationStatus().unevaluatedCells).toEqual([
        ...reported,
        { address: 'A3', functions: ['SUMM'] },
      ]);
    } finally {
      handle.dispose();
    }
  });

  it('keeps and reports formulas no offline engine can compute', async () => {
    const zip = await JSZip.loadAsync(sampleBytes());
    zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">'
      + '<c r="A1" t="str"><f>IFERROR(_xlfn.WEBSERVICE("http://x"),"fallback")</f><v>live</v></c>'
      + '<c r="B1"><f>LEN(A1)*2</f><v>9</v></c></row></sheetData></worksheet>');
    const bytes = await zip.generateAsync({ type: 'uint8array' });
    const handle = openWorkbook(bytes, { calculation: { nowSerial: 45000, randSeed: 1 } });
    try {
      const reported = [
        { address: 'A1', functions: ['WEBSERVICE'] },
        { address: 'B1', functions: ['WEBSERVICE'] },
      ];
      expect(handle.calculationStatus().unevaluatedCells).toEqual(reported);
      const read = handle.readCells({ ranges: [{ sheetId: 'sheet:0', range: { kind: 'a1', a1: 'A1:B1' } }] });
      if (!read.ok) throw new Error('read refused');
      expect(read.ranges[0].cells[0].map((cell) => cell.displayText)).toEqual(['live', '9']);
      expect(read.calculation.unevaluatedCells?.map(({ a1, functions }) => ({ address: a1, functions })))
        .toEqual(reported);
      handle.editCell(0, 2, 0, '=WEBSERVICE("http://x")');
      expect(handle.calculationStatus().unevaluatedCells).toEqual([
        ...reported,
        { address: 'A3', functions: ['WEBSERVICE'] },
      ]);
      handle.editCell(0, 0, 0, 'plain');
      expect(handle.calculationStatus().unevaluatedCells).toEqual([{ address: 'A3', functions: ['WEBSERVICE'] }]);
    } finally {
      handle.dispose();
    }
  });

  it('reports a recalculation that ran out of its budget', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      for (let row = 0; row < 11; row++) handle.editCell(0, row, 21, '=ROWS(SEQUENCE(1000000+U1))');
      expect(handle.calculationStatus().budgetExhausted).toBeUndefined();
      handle.editCell(0, 0, 20, '1');
      const status = handle.calculationStatus();
      expect(status.budgetExhausted).toBe(true);
      expect(status.limitedCells.length).toBeGreaterThan(0);
      handle.editCell(0, 0, 22, '1');
      expect(handle.calculationStatus()).toEqual({ limitedCells: [], unevaluatedCells: [] });
    } finally {
      handle.dispose();
    }
  }, 60_000);

  it('restores inherited column formatting when undoing a deletion', () => {
    const bytes = new Uint8Array(readFileSync(resolve(
      import.meta.dir,
      '../../../../crates/betteroffice-xlsx/tests/fixtures/column-style-undo.xlsx'
    )));
    const handle = openWorkbook(bytes);
    const viewport = { x: 0, y: 0, width: 500, height: 250 };
    const redFills = () => JSON.stringify(handle.displayList(viewport)).match(/#ff0000/gi)?.length ?? 0;
    try {
      expect(redFills()).toBeGreaterThan(0);
      const before = handle.displayList(viewport);
      handle.applyOps([{ type: 'deleteCols', sheet: 0, at: 1, count: 1 }]);
      expect(redFills()).toBe(0);
      for (let i = 0; i < 2; i += 1) {
        handle.undo();
        expect(handle.displayList(viewport)).toEqual(before);
        const reopened = openWorkbook(handle.save());
        try {
          expect(reopened.displayList(viewport)).toEqual(before);
        } finally {
          reopened.dispose();
        }
        handle.redo();
        expect(redFills()).toBe(0);
      }
    } finally {
      handle.dispose();
    }
  });

  it('searches formatted cell text without changing workbook state', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      handle.editCell(0, 20, 1, 'QueryNeedle');
      handle.editCell(1, 0, 0, 'queryneedle');
      handle.editCell(2, 4, 2, '0.25');
      handle.setNumberFormat(2, 'C5', 'percent');
      const before = handle.encodeStateVector();

      const options: XlsxTextSearchOptions = { caseSensitive: false };
      const matches: XlsxTextMatch[] = handle.searchText('queryneedle', options);
      expect(matches).toEqual([
        {
          sheet: 0,
          sheetId: 'sheet:0',
          sheetName: 'Budget',
          row: 20,
          col: 1,
          a1: 'B21',
          text: 'QueryNeedle',
        },
        {
          sheet: 1,
          sheetId: 'sheet:1',
          sheetName: 'Summary',
          row: 0,
          col: 0,
          a1: 'A1',
          text: 'queryneedle',
        },
      ]);
      expect(handle.searchText('QueryNeedle', { caseSensitive: true })).toHaveLength(1);
      expect(handle.searchText('queryneedle', { limit: 1 })).toHaveLength(1);
      expect(handle.searchText('25.00%')[0]).toMatchObject({
        sheet: 2,
        a1: 'C5',
        text: '25.00%',
      });
      expect(handle.searchText('')).toEqual([]);
      expect(() => handle.searchText('queryneedle', { limit: -1 })).toThrow(RangeError);
      expect(handle.encodeStateVector()).toEqual(before);
    } finally {
      handle.dispose();
    }
  });

  it('renders a display list with real commands', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      const dl = handle.displayList({ x: 0, y: 0, width: 400, height: 300 });
      expect(dl.width).toBe(400);
      expect(dl.commands.length).toBeGreaterThan(0);
      const texts = dl.commands.filter((c) => c.op === 'text');
      // the merged title is a shared string, so it must reach the display list.
      expect(texts.some((c) => c.op === 'text' && c.text.includes('Quarterly'))).toBe(true);
      // the formula cell's cached total value renders as a number command.
      expect(texts.some((c) => c.op === 'text' && c.text === '157')).toBe(true);
    } finally {
      handle.dispose();
    }
  });

  it('renders every chart anchor variant through the wasm display list', () => {
    const handle = openWorkbook(chartBytes());
    try {
      const dl = handle.displayList({ x: 0, y: 0, width: 800, height: 800 });
      expect(dl.charts?.length).toBe(4);
      expect(dl.commands.some((command) => command.op === 'path')).toBe(true);
      expect(
        dl.commands.some(
          (command) => command.op === 'text' && command.chart && command.text === 'Revenue trend'
        )
      ).toBe(true);
    } finally {
      handle.dispose();
    }
  });

  it('resolves a point to the chart under it and nothing outside one', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const chart = (handle.displayList(viewport).charts ?? [])[0];
      expect(chart.id.length).toBeGreaterThan(0);
      const hit = handle.chartAtPoint(
        viewport,
        chart.clip.x + chart.clip.w / 2,
        chart.clip.y + chart.clip.h / 2
      );
      expect(hit?.id).toBe(chart.id);
      expect(hit?.rect).toEqual(chart.rect);
      expect(handle.chartAtPoint(viewport, chart.rect.x - 8, chart.rect.y - 8)).toBeNull();
    } finally {
      handle.dispose();
    }
  });

  // a chart part backs a frame, not the other way round: two anchors may name
  // one part, so only the anchor addresses a frame across the boundary.
  it('addresses a chart by its drawing anchor and moves that one alone', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const before = handle.displayList(viewport).charts ?? [];
      expect(before.map((chart) => chart.id)).toEqual([
        'xl/drawings/drawing1.xml#0',
        'xl/drawings/drawing1.xml#1',
        'xl/drawings/drawing1.xml#2',
        'xl/drawings/drawing1.xml#3',
      ]);

      const target = before.findIndex((chart) => chart.movable);
      expect(handle.moveChart(0, before[target].id, 24, 12).applied).toBe(true);
      const after = handle.displayList(viewport).charts ?? [];
      expect(after.map((chart) => chart.id)).toEqual(before.map((chart) => chart.id));
      for (const [index, chart] of after.entries()) {
        if (index === target) expect(chart.rect).not.toEqual(before[index].rect);
        else expect(chart.rect).toEqual(before[index].rect);
      }
    } finally {
      handle.dispose();
    }
  });

  it('moves a chart by a pixel delta that survives save and undoes in one step', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const before = (handle.displayList(viewport).charts ?? [])[0];
      expect(handle.moveChart(0, before.id, 24, 12).applied).toBe(true);

      const moved = (handle.displayList(viewport).charts ?? [])[0];
      expect(moved.rect.x).toBeCloseTo(before.rect.x + 24, 1);
      expect(moved.rect.y).toBeCloseTo(before.rect.y + 12, 1);
      expect(moved.rect.w).toBeCloseTo(before.rect.w, 1);
      expect(moved.rect.h).toBeCloseTo(before.rect.h, 1);

      const reopened = openWorkbook(handle.save());
      try {
        expect((reopened.displayList(viewport).charts ?? [])[0].rect).toEqual(moved.rect);
      } finally {
        reopened.dispose();
      }

      handle.undo();
      expect((handle.displayList(viewport).charts ?? [])[0].rect).toEqual(before.rect);
    } finally {
      handle.dispose();
    }
  });

  it('reports which chart anchors a resize can write back', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const charts = handle.displayList(viewport).charts ?? [];
      expect(charts.map((chart) => [chart.movable, chart.resizable])).toEqual([
        [true, true],
        [true, false],
        [false, false],
        [true, true],
      ]);
    } finally {
      handle.dispose();
    }
  });

  it('resizes a two-cell chart by edge deltas that survive save and undo', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const before = (handle.displayList(viewport).charts ?? [])[0];
      const depth = handle.historyState().undoDepth;
      expect(handle.resizeChart(0, before.id, { left: 0, top: 0, right: 96, bottom: 48 }).applied)
        .toBe(true);
      expect(handle.historyState().undoDepth).toBe(depth + 1);

      const resized = (handle.displayList(viewport).charts ?? [])[0];
      expect(resized.rect.x).toBeCloseTo(before.rect.x, 1);
      expect(resized.rect.y).toBeCloseTo(before.rect.y, 1);
      expect(resized.rect.w).toBeCloseTo(before.rect.w + 96, 1);
      expect(resized.rect.h).toBeCloseTo(before.rect.h + 48, 1);

      const reopened = openWorkbook(handle.save());
      try {
        expect((reopened.displayList(viewport).charts ?? [])[0].rect).toEqual(resized.rect);
      } finally {
        reopened.dispose();
      }

      handle.undo();
      expect((handle.displayList(viewport).charts ?? [])[0].rect).toEqual(before.rect);
    } finally {
      handle.dispose();
    }
  });

  it('refuses to resize a one-cell or an absolute chart without changing the workbook', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const charts = handle.displayList(viewport).charts ?? [];
      const oneCell = charts.find((chart) => chart.movable && !chart.resizable)!;
      const absolute = charts.find((chart) => !chart.movable)!;
      const version = handle.version();
      const saved = handle.save();
      const history = handle.historyState();
      expect(() =>
        handle.resizeChart(0, oneCell.id, { left: 0, top: 0, right: 24, bottom: 24 })
      ).toThrow(/one-cell extent/);
      expect(() =>
        handle.resizeChart(0, absolute.id, { left: 0, top: 0, right: 24, bottom: 24 })
      ).toThrow(/pinned/);
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(handle.save()).toEqual(saved);
    } finally {
      handle.dispose();
    }
  });

  async function protectedChartBytes(): Promise<Uint8Array> {
    const zip = await JSZip.loadAsync(chartBytes());
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    zip.file('xl/worksheets/sheet1.xml', sheet.replace('</sheetData>', '</sheetData><sheetProtection sheet="1"/>'));
    return zip.generateAsync({ type: 'uint8array' });
  }

  const RESIZE = { left: 0, top: 0, right: 40, bottom: 30 };

  for (const empty of [false, true]) {
    it(`edits pictures on an ${empty ? 'empty' : 'existing'} worksheet across history and save`, async () => {
      const handle = openWorkbook(empty ? await numbersWorkbook(0) : chartBytes());
      const image = () => handle.displayList({ x: 0, y: 0, width: 800, height: 800 })
        .commands.find((cmd) => cmd.op === 'image');
      try {
        const draft = testPicture();
        const { applied, pictureId } = handle.addPicture(0, 'B2', draft);
        expect(applied).toBe(true);
        expect(draft.bytes).toEqual(testPicture().bytes);
        expect(handle.pictures(0)).toEqual([{ id: pictureId, altText: 'Pixel', anchorRange: 'B2', editable: true }]);
        const before = image()!;
        expect(before).toMatchObject({ w: 48, h: 48 });
        expect(handle.movePicture(0, pictureId, 120, 60).applied).toBe(true);
        const moved = image()!;
        expect(moved.x).toBeCloseTo(before.x + 120);
        expect(moved.y).toBeCloseTo(before.y + 60);
        expect(handle.resizePicture(0, pictureId, RESIZE).applied).toBe(true);
        expect(image()).toMatchObject({ w: 88, h: 78 });
        expect(handle.removePicture(0, pictureId).applied).toBe(true);
        expect(handle.pictures(0)).toEqual([]);
        for (let i = 0; i < 4; i++) expect(handle.undo().applied).toBe(true);
        expect(handle.pictures(0)).toEqual([]);
        for (let i = 0; i < 3; i++) expect(handle.redo().applied).toBe(true);
        expect(handle.pictures(0)[0].id).toBe(pictureId);
        const reopened = openWorkbook(handle.save());
        try {
          const [picture] = reopened.pictures(0);
          expect(picture).toMatchObject({ altText: 'Pixel', editable: true });
          const saved = reopened.displayList({ x: 0, y: 0, width: 800, height: 800 }).commands
            .find((cmd) => cmd.op === 'image')!;
          expect(reopened.mediaBytes(saved.assetId)).toEqual(draft.bytes);
          expect(saved.x).toBeCloseTo(moved.x);
          expect(saved.y).toBeCloseTo(moved.y);
          expect(saved).toMatchObject({ w: 88, h: 78 });
          expect(reopened.removePicture(0, picture.id).applied).toBe(true);
          const removed = openWorkbook(reopened.save());
          try { expect(removed.pictures(0)).toEqual([]); } finally { removed.dispose(); }
        } finally { reopened.dispose(); }
      } finally { handle.dispose(); }
    });
  }

  it('refuses sizes and bytes of the wrong kind and leaves the sheet alone', () => {
    const handle = openWorkbook(chartBytes());
    try {
      for (const size of [{ width: NaN }, { height: NaN }, { width: Infinity }, { height: -Infinity }]) {
        expect(() => handle.addPicture(0, 'B2', { ...testPicture(), ...size })).toThrow(/finite/);
      }
      const bytes = Uint16Array.from(testPicture().bytes) as unknown as Uint8Array;
      expect(() => handle.addPicture(0, 'B2', { ...testPicture(), bytes })).toThrow(/Uint8Array/);
      expect(handle.pictures(0)).toEqual([]);
      expect(handle.undo().applied).toBe(false);
    } finally { handle.dispose(); }
  });

  it('removes a picture the file pins to the sheet, and brings it back', async () => {
    const source = openWorkbook(await numbersWorkbook(0));
    source.addPicture(0, 'B2', testPicture());
    const zip = await JSZip.loadAsync(source.save());
    source.dispose();
    const path = Object.keys(zip.files).find((name) => /^xl\/drawings\/drawing\d+\.xml$/.test(name))!;
    const pinned = (await zip.file(path)!.async('string'))
      .replace('<xdr:twoCellAnchor editAs="oneCell"', '<xdr:absoluteAnchor')
      .replace(/<xdr:from>.*<\/xdr:to>/s, '<xdr:pos x="609600" y="190500"/><xdr:ext cx="457200" cy="457200"/>')
      .replace('</xdr:twoCellAnchor>', '</xdr:absoluteAnchor>');
    expect(pinned).toMatch(/<xdr:absoluteAnchor .*<xdr:pos .*<\/xdr:absoluteAnchor>/s);
    zip.file(path, pinned);
    const handle = openWorkbook(await zip.generateAsync({ type: 'uint8array' }));
    try {
      const [picture] = handle.pictures(0);
      expect(picture).toMatchObject({ altText: 'Pixel', anchorRange: null, editable: false });
      expect(() => handle.movePicture(0, picture.id, 20, 10)).toThrow(/pinned/);
      expect(handle.pictures(0)).toEqual([picture]);
      expect(handle.removePicture(0, picture.id).applied).toBe(true);
      expect(handle.pictures(0)).toEqual([]);
      const removed = openWorkbook(handle.save());
      try { expect(removed.pictures(0)).toEqual([]); } finally { removed.dispose(); }
      expect(handle.undo().applied).toBe(true);
      expect(handle.pictures(0)).toEqual([picture]);
    } finally { handle.dispose(); }
  });

  it('uses the intrinsic size or scales from the height', () => {
    const handle = openWorkbook(chartBytes());
    try {
      const { contentType, bytes } = testPicture();
      handle.addPicture(0, 'A1', { contentType, bytes });
      handle.addPicture(0, 'C3', { contentType, bytes, height: 36 });
      expect(handle.displayList({ x: 0, y: 0, width: 800, height: 800 }).commands
        .filter((cmd) => cmd.op === 'image').map(({ w, h }) => [w, h])).toEqual([[1, 1], [36, 36]]);
      expect(handle.pictures(0)[0].altText).toBeNull();
    } finally { handle.dispose(); }
  });

  it('requires explicit permission for each picture edit on a protected sheet', async () => {
    const handle = openWorkbook(await protectedChartBytes());
    const allow = { protectedSheets: 'allow' as const };
    try {
      expect(() => handle.addPicture(0, 'B2', testPicture())).toThrow(/protected/);
      const { pictureId } = handle.addPicture(0, 'B2', testPicture(), allow);
      expect(handle.pictures(0)[0].editable).toBe(false);
      for (const write of [
        (options?: typeof allow) => handle.movePicture(0, pictureId, 20, 10, options),
        (options?: typeof allow) => handle.resizePicture(0, pictureId, RESIZE, options),
        (options?: typeof allow) => handle.removePicture(0, pictureId, options),
      ]) {
        expect(() => write()).toThrow(/protected/);
        expect(write(allow).applied).toBe(true);
      }
    } finally { handle.dispose(); }
  });

  it('refuses a chart resize on a protected sheet unless protectedSheets allows it', async () => {
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    const handle = openWorkbook(await protectedChartBytes());
    try {
      const before = (handle.displayList(viewport).charts ?? [])[0];
      const version = handle.version();
      const saved = handle.save();
      expect(() => handle.resizeChart(0, before.id, RESIZE)).toThrow('sheet "Charts" is protected');
      expect(() => handle.resizeChart(0, before.id, RESIZE, { protectedSheets: 'refuse' }))
        .toThrow('sheet "Charts" is protected');
      expect(handle.version()).toBe(version);
      expect(handle.save()).toEqual(saved);

      expect(handle.resizeChart(0, before.id, RESIZE, { protectedSheets: 'allow' }).applied).toBe(true);
      const resized = (handle.displayList(viewport).charts ?? [])[0];
      expect(resized.rect.w).toBeCloseTo(before.rect.w + 40, 1);
      const sheet = await (await JSZip.loadAsync(handle.save())).file('xl/worksheets/sheet1.xml')!.async('string');
      expect(sheet).toContain('<sheetProtection');
    } finally {
      handle.dispose();
    }

    const open = openWorkbook(chartBytes());
    try {
      const chart = (open.displayList(viewport).charts ?? [])[0];
      expect(open.resizeChart(0, chart.id, RESIZE).applied).toBe(true);
    } finally {
      open.dispose();
    }
  });

  it('refuses a protectedSheets allow chart resize on a collaborative workbook', async () => {
    const handle = openWorkbook(await protectedChartBytes(), { collaborative: true, clientId: 7 });
    try {
      const chart = (handle.displayList({ x: 0, y: 0, width: 800, height: 800 }).charts ?? [])[0];
      const version = handle.version();
      expect(() => handle.resizeChart(0, chart.id, RESIZE, { protectedSheets: 'allow' }))
        .toThrow('protectedSheets allow requires a standalone agent workbook');
      expect(handle.version()).toBe(version);
    } finally {
      handle.dispose();
    }
  });

  it('refuses a row insert inside a multi-level chart range before it applies', async () => {
    const zip = await JSZip.loadAsync(chartBytes());
    const chart = await zip.file('xl/charts/chart1.xml')!.async('string');
    const multiLevel = chart.replace(
      /<c:cat><c:strRef><c:f>Charts!\$A\$2:\$A\$5<\/c:f>.*?<\/c:strRef><\/c:cat>/,
      '<c:cat><c:multiLvlStrRef><c:f>Charts!$A$2:$B$5</c:f><c:multiLvlStrCache><c:ptCount val="4"/>'
        + '<c:lvl><c:pt idx="0"><c:v>12</c:v></c:pt><c:pt idx="1"><c:v>18</c:v></c:pt><c:pt idx="2"><c:v>15</c:v></c:pt><c:pt idx="3"><c:v>24</c:v></c:pt></c:lvl>'
        + '<c:lvl><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt><c:pt idx="2"><c:v>Q3</c:v></c:pt><c:pt idx="3"><c:v>Q4</c:v></c:pt></c:lvl>'
        + '</c:multiLvlStrCache></c:multiLvlStrRef></c:cat>'
    );
    expect(multiLevel).not.toBe(chart);
    zip.file('xl/charts/chart1.xml', multiLevel);
    const handle = openWorkbook(await zip.generateAsync({ type: 'uint8array' }));
    try {
      const saved = handle.save();
      const history = handle.historyState();
      expect(() => handle.applyOps([{ type: 'insertRows', sheet: 0, at: 3, count: 1 }])).toThrow(
        'xl/charts/chart1.xml references cells this edit would move, and it cannot be rewritten'
      );
      expect(handle.historyState()).toEqual(history);
      expect(handle.save()).toEqual(saved);
      expect(handle.applyOps([{ type: 'insertRows', sheet: 0, at: 10, count: 1 }]).applied).toBe(true);
      openWorkbook(handle.save()).dispose();
    } finally {
      handle.dispose();
    }
  });

  it('refuses to move a chart pinned to the sheet by an absolute anchor', () => {
    const handle = openWorkbook(chartBytes());
    const viewport = { x: 0, y: 0, width: 800, height: 800 };
    try {
      const charts = handle.displayList(viewport).charts ?? [];
      const pinned = charts.filter((chart) => !chart.movable);
      expect(pinned.length).toBe(1);
      expect(() => handle.moveChart(0, pinned[0].id, 1, 0)).toThrow(/pinned/);
      expect(() => handle.moveChart(0, 'xl/drawings/drawing1.xml#9', 1, 0)).toThrow(
        /drawing1\.xml#9/
      );
    } finally {
      handle.dispose();
    }
  });

  it('updates display-list font fields after style patch and format paint', () => {
    const handle = openWorkbook(sampleBytes());
    const viewport = { x: 0, y: 0, width: 500, height: 220 };
    try {
      const beforePatch = handle.displayList(viewport);
      const beforeSource = beforePatch.commands.find(
        (command) => command.op === 'text' && command.text === 'Line item 6'
      );
      expect(beforeSource).toMatchObject({ op: 'text', fontSize: 11 });

      handle.patchRangeStyle(0, 'A8', { bold: true, italic: true, fontFamily: 'Arial' });
      const afterPatch = handle.displayList(viewport);
      const afterSource = afterPatch.commands.find(
        (command) => command.op === 'text' && command.text === 'Line item 6'
      );
      expect(afterPatch).not.toEqual(beforePatch);
      expect(afterSource).toMatchObject({
        op: 'text',
        fontSize: 11,
        fontFamily: 'Arial',
        bold: true,
        italic: true,
      });

      const beforeApply = handle.displayList(viewport);
      handle.applyFormat(0, 'C8', handle.captureFormat(0, 'A8'));
      const afterApply = handle.displayList(viewport);
      const target = afterApply.commands.find(
        (command) => command.op === 'text' && command.text === '307' && command.clip?.y === 140
      );
      expect(afterApply).not.toEqual(beforeApply);
      expect(target).toMatchObject({
        op: 'text',
        fontSize: 11,
        fontFamily: 'Arial',
        bold: true,
        italic: true,
      });
    } finally {
      handle.dispose();
    }
  });

  it('switches the active sheet', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      handle.setActiveSheet(1);
      expect(handle.sheetInfo().activeSheet).toBe(1);
      expect(() => handle.setActiveSheet(9)).toThrow();
    } finally {
      handle.dispose();
    }
  });

  it('rejects non-workbook bytes with an Error', () => {
    expect(() => openWorkbook(new Uint8Array([1, 2, 3]))).toThrow();
  });

  it('exports PNG natively or rejects without a canvas', async () => {
    expect(isPngExportAvailable()).toBe(engineKind === 'native');
    const handle = openWorkbook(sampleBytes());
    try {
      const viewport = { x: 0, y: 0, width: 400, height: 300 };
      if (engineKind === 'native') {
        const png = await handle.renderPng({ sheet: 0, viewport });
        expect(png.length).toBeGreaterThan(100);
        expect(Array.from(png.subarray(0, 8))).toEqual(PNG_MAGIC);
      } else {
        for (const target of [{ sheet: 0, viewport }, { sheet: 0, range: 'A1:B2' }]) {
          await expect(handle.renderPng(target)).rejects.toMatchObject({
            name: 'PngExportError', code: 'canvas-unavailable', message: expect.stringContaining('@betteroffice/xlsx-native'),
          });
        }
      }
    } finally {
      handle.dispose();
    }
  });

  // the wasm is inconsistent: editCell/editCells return a bare SheetInfo while
  // undo/redo return the {applied, sheetInfo} envelope. the loader normalizes
  // both, so callers always get an EditResult with a populated sheetInfo.
  it('normalizes edit/undo results to a populated EditResult', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      const edit = handle.editCell(0, 7, 0, '123');
      expect(edit.applied).toBe(true);
      expect(edit.sheetInfo.sheetNames).toEqual(['Budget', 'Summary', 'Styled']);
      expect(edit.sheetInfo.contentHeight).toBeGreaterThan(0);
      expect(handle.cell(0, 7, 0).input).toBe('123');

      const undone = handle.undo();
      expect(undone.applied).toBe(true);
      expect(undone.sheetInfo.sheetNames).toEqual(['Budget', 'Summary', 'Styled']);
    } finally {
      handle.dispose();
    }
  });

  it('round-trips formatting, format capture, merge metadata, and history state', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      expect(handle.historyState()).toEqual({
        canUndo: false,
        canRedo: false,
        undoDepth: 0,
        redoDepth: 0,
      });
      expect(handle.selectionFormatting(0, 'A8:B8').bold).toBe(false);
      expect(
        handle.patchRangeStyle(0, 'A8:B8', {
          bold: true,
          fontFamily: 'Arial',
          textColor: '#123456',
        }).applied
      ).toBe(true);
      expect(handle.selectionFormatting(0, 'A8:B8')).toMatchObject({
        bold: true,
        fontFamily: 'Arial',
        textColor: '#123456',
      });
      handle.setNumberFormat(0, 'A8:B8', 'percent');
      expect(handle.selectionFormatting(0, 'A8:B8').numberFormat).toBe('percent');
      handle.setNumberFormat(0, 'A8:B8', 'increaseDecimal');
      expect(handle.selectionFormatting(0, 'A8:B8').numberFormatPattern).toBe('0.000%');
      const captured = handle.captureFormat(0, 'A8');
      expect(captured).toMatchObject({ rows: 1, columns: 1 });
      handle.applyFormat(0, 'C8', captured);
      expect(handle.selectionFormatting(0, 'C8')).toMatchObject({
        bold: true,
        numberFormat: 'percent',
      });
      expect(handle.historyState()).toMatchObject({
        canUndo: true,
        canRedo: false,
        undoDepth: 4,
        redoDepth: 0,
      });
      handle.undo();
      expect(handle.historyState()).toMatchObject({ undoDepth: 3, redoDepth: 1 });
      expect(handle.mergedRanges(0, 'A1:Z20').length).toBeGreaterThan(0);
    } finally {
      handle.dispose();
    }
  });

  it('syncs a freeze pane through the public collaborative workbook handle', () => {
    const bytes = sampleBytes();
    const author = openWorkbook(bytes, { collaborative: true, clientId: 5040 });
    const peer = openWorkbook(bytes, { collaborative: true, clientId: 5041 });
    try {
      expect(author.sheetInfo().frozenRows).toBe(0);
      expect(author.applyOps([{ type: 'setFreezePane', sheet: 0,
        pane: { rows: 1, cols: 0, top_left: { row: 1, col: 0 } } }]).applied).toBe(true);
      expect(author.sheetInfo().frozenRows).toBe(1);
      peer.applyUpdate(author.encodeStateAsUpdate());
      expect(peer.sheetInfo().frozenRows).toBe(1);
      const reopened = openWorkbook(peer.save());
      try { expect(reopened.sheetInfo().frozenRows).toBe(1); }
      finally { reopened.dispose(); }

      expect(() => author.applyOps([{ type: 'insertRows', sheet: 0, at: 0, count: 1 }])).toThrow();
      expect(author.sheetInfo().frozenRows).toBe(1);
      author.undo();
      expect(author.sheetInfo().frozenRows).toBe(0);
      peer.applyUpdate(author.encodeStateAsUpdate());
      expect(peer.sheetInfo().frozenRows).toBe(0);
      author.redo();
      peer.applyUpdate(author.encodeStateAsUpdate());
      expect(peer.sheetInfo().frozenRows).toBe(1);
    } finally {
      author.dispose();
      peer.dispose();
    }
  });

  it('fills a copied range with translated formulas and one undo', () => {
    const handle = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5034 });
    try {
      handle.editCells(0, [
        { row: 9, col: 0, input: '10' },
        { row: 9, col: 1, input: '=A10+$A$10' },
      ]);
      const before = handle.historyState().undoDepth;
      const originalA11 = handle.cell(0, 10, 0).input;
      const originalB12 = handle.cell(0, 11, 1).input;
      expect(handle.fillRange(0, 'A10:B10', 'A10:B12').applied).toBe(true);
      expect(handle.historyState().undoDepth).toBe(before + 1);
      expect(handle.cell(0, 10, 0).input).toBe('10');
      expect(handle.cell(0, 10, 1).input).toBe('=A11+$A$10');
      expect(handle.cell(0, 11, 1).input).toBe('=A12+$A$10');
      const reopened = openWorkbook(handle.save());
      try {
        expect(reopened.cell(0, 11, 1).input).toBe('=A12+$A$10');
      } finally {
        reopened.dispose();
      }
      handle.undo();
      expect(handle.cell(0, 10, 0).input).toBe(originalA11);
      expect(handle.cell(0, 11, 1).input).toBe(originalB12);
      expect(handle.cell(0, 9, 1).input).toBe('=A10+$A$10');
    } finally {
      handle.dispose();
    }
  });

  it('moves a formula range with one collaborative undo and an XLSX round trip', () => {
    const handle = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5032 });
    const peer = openWorkbook(sampleBytes(), { collaborative: true, clientId: 5033 });
    try {
      handle.editCells(0, [
        { row: 40, col: 0, input: '19' },
        { row: 40, col: 1, input: '=A41*2' },
        { row: 40, col: 2, input: '=SUM(A41:B41)' },
      ]);
      peer.applyUpdate(handle.encodeStateAsUpdate());
      const before = handle.historyState().undoDepth;
      expect(handle.moveRange(0, 'A41:B41', 'D43').applied).toBe(true);
      expect(handle.historyState().undoDepth).toBe(before + 1);
      expect(handle.cell(0, 40, 0).input).toBe('');
      expect(handle.cell(0, 42, 3).input).toBe('19');
      expect(handle.cell(0, 42, 4).input).toBe('=D43*2');
      expect(handle.cell(0, 40, 2).input).toBe('=SUM(D43:E43)');
      peer.applyUpdate(handle.encodeStateAsUpdate());
      expect(peer.cell(0, 42, 4).input).toBe('=D43*2');
      const reopened = openWorkbook(handle.save());
      try {
        expect(reopened.cell(0, 42, 4).input).toBe('=D43*2');
        expect(reopened.cell(0, 40, 2).input).toBe('=SUM(D43:E43)');
      } finally {
        reopened.dispose();
      }
      handle.undo();
      expect(handle.cell(0, 40, 0).input).toBe('19');
      expect(handle.cell(0, 40, 2).input).toBe('=SUM(A41:B41)');
    } finally {
      handle.dispose();
      peer.dispose();
    }
  });
});

// the two paths are gated on `isProposalsAvailable()` so this file passes
// whether or not the embedded module carries the proposals api: the full loop
// runs when it's present, the graceful-degrade path when it isn't. both are
// kept so a future core rebuild (either direction) needs no test rewrite.
describe('wasm loader — proposals', () => {
  const available = isProposalsAvailable();

  // runs against a core WITHOUT the api: it must be detectable-absent and the
  // handle must degrade without throwing on the read paths.
  it.skipIf(available)('reports unavailable and degrades gracefully on an old core', () => {
    expect(isProposalsAvailable()).toBe(false);
    const handle = openWorkbook(sampleBytes());
    try {
      expect(handle.isProposalsAvailable()).toBe(false);
      expect(handle.listProposals()).toEqual([]);
      expect(handle.rejectProposal('p1')).toBe(false);
      expect(() => handle.propose('demo-agent', 'note', [])).toThrow();
      expect(() => handle.acceptProposal('p1')).toThrow();
    } finally {
      handle.dispose();
    }
  });

  it.skipIf(!available)('stages, lists, and applies a proposal as one undo step', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      expect(handle.isProposalsAvailable()).toBe(true);

      // E7 is empty in the fixture body; propose a value there.
      const proposal = handle.propose('demo-agent', 'column totals', [
        { sheet: 0, row: 6, col: 4, input: '0.5', numberFormat: 'percent' },
      ]);
      expect(proposal.agentId).toBe('demo-agent');
      expect(proposal.note).toBe('column totals');
      expect(proposal.cells).toHaveLength(1);
      expect(proposal.cells[0].a1).toBe('E7');
      // old/new are formatted display texts, not the raw input.
      expect(proposal.cells[0].newText).toBe('50.00%');

      // staging does not mutate the grid.
      expect(handle.cell(0, 6, 4).input).toBe('');
      expect(handle.listProposals().map((p) => p.id)).toContain(proposal.id);

      const accepted = handle.acceptProposal(proposal.id);
      expect(accepted.applied).toBe(true);
      expect(accepted.proposalId).toBe(proposal.id);
      expect(handle.cell(0, 6, 4).input).toBe('0.5');
      expect(handle.selectionFormatting(0, 'E7').numberFormat).toBe('percent');
      // accepting clears it from the pending list.
      expect(handle.listProposals().map((p) => p.id)).not.toContain(proposal.id);

      // one undo reverts the whole proposal.
      handle.undo();
      expect(handle.cell(0, 6, 4).input).toBe('');
    } finally {
      handle.dispose();
    }
  });

  it.skipIf(!available)('throws StaleProposalError when the base changed, force applies', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      const proposal = handle.propose('demo-agent', null, [
        { sheet: 0, row: 6, col: 4, input: '10' },
      ]);
      expect(proposal.staleTargets).toEqual([]);
      expect(handle.listProposals()).toEqual([proposal]);
      expect(handle.isProposalStale(proposal.id)).toBe(false);
      // mutate the proposal's target cell out from under it.
      handle.editCell(0, 6, 4, '999');
      expect(handle.listProposals()[0]?.staleTargets).toEqual(['E7']);
      expect(handle.isProposalStale(proposal.id)).toBe(true);

      let stale: StaleProposalError | null = null;
      try {
        handle.acceptProposal(proposal.id);
      } catch (e) {
        stale = e instanceof StaleProposalError ? e : null;
      }
      expect(stale).toBeInstanceOf(StaleProposalError);
      expect(stale?.cells).toContain('E7');
      expect(stale?.message).toBe('stale: E7');
      expect(stale?.targets).toEqual([
        { sheet: 0, sheetId: 'sheet:0', row: 6, col: 4, a1: 'E7' },
      ]);

      // force applies despite the drift.
      const forced = handle.acceptProposal(proposal.id, { force: true });
      expect(forced.applied).toBe(true);
      expect(handle.cell(0, 6, 4).input).toBe('10');
    } finally {
      handle.dispose();
    }
  });

  for (const mutation of ['dependent', 'style'] as const) {
    it.skipIf(!available)(`checks ${mutation} proposal staleness without changing the workbook or proposal`, () => {
      const handle = openWorkbook(sampleBytes());
      const events: unknown[] = [];
      const off = handle.onProposalChange(proposals => { events.push(proposals); });
      try {
        handle.editCells(0, [
          { row: 1, col: 1, input: '120' },
          { row: 1, col: 2, input: '135' },
          { row: 1, col: 3, input: '150' },
          { row: 1, col: 4, input: '=SUM(B2:D2)' },
        ]);
        const proposal = handle.propose('Agent', null, [{ sheet: 0, row: 1, col: 1, input: '200' }]);
        const before = { version: handle.version(), history: handle.historyState(), proposals: handle.listProposals(), vector: handle.encodeStateVector() };
        expect(handle.isProposalStale(proposal.id)).toBe(false);
        expect({ version: handle.version(), history: handle.historyState(), proposals: handle.listProposals(), vector: handle.encodeStateVector() }).toEqual(before);
        if (mutation === 'dependent') handle.editCell(0, 1, 2, '140');
        else handle.patchRangeStyle(0, 'B2', { bold: true });
        const stale = { version: handle.version(), history: handle.historyState(), proposals: handle.listProposals(), vector: handle.encodeStateVector() };
        for (let attempt = 0; attempt < 2; attempt++) {
          expect(handle.isProposalStale(proposal.id)).toBe(true);
          expect({ version: handle.version(), history: handle.historyState(), proposals: handle.listProposals(), vector: handle.encodeStateVector() }).toEqual(stale);
        }
        expect(events).toHaveLength(1);
        expect(handle.cell(0, 1, 1).input).toBe('120');
        expect(() => handle.acceptProposal(proposal.id)).toThrow(StaleProposalError);
        expect(handle.getProposalStatus(proposal.id)).toBe('pending');
      } finally { off(); handle.dispose(); }
    });
  }

  it.skipIf(!available)('lists rebased proposals after insertRows and stale proposals after deletion', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      handle.setNumberFormat(0, 'F7', 'plainText');
      const proposal = handle.propose('agent', null, [
        { sheet: 0, row: 6, col: 4, input: '42' },
        { sheet: 0, row: 6, col: 5, input: '=A1' },
        { sheet: 0, row: 6, col: 6, input: '=SUM(' },
      ]);
      const before = handle.listProposals()[0]!;
      expect(before.cells.map((cell) => cell.newText)).toEqual(['42', '=A1', '=SUM(']);
      for (const cell of before.cells) expect(cell).not.toHaveProperty('input');
      handle.applyOps([{ type: 'insertRows', sheet: 0, at: 5, count: 2 }]);
      expect(handle.listProposals()[0]).toMatchObject({
        id: proposal.id, cells: [
          { sheet: 0, row: 8, col: 4, a1: 'E9' },
          { sheet: 0, row: 8, col: 5, a1: 'F9' },
          { sheet: 0, row: 8, col: 6, a1: 'G9' },
        ],
      });
      const after = handle.listProposals()[0]!;
      expect(after.cells.map((cell) => cell.newText)).toEqual(before.cells.map((cell) => cell.newText));
      for (const cell of after.cells) expect(cell).not.toHaveProperty('input');
      handle.applyOps([{ type: 'deleteRows', sheet: 0, at: 8, count: 1 }]);
      expect(handle.listProposals()[0]?.cells[0]).toMatchObject({ a1: 'E9', stale: true });
      expect(() => handle.acceptProposal(proposal.id)).toThrow(StaleProposalError);
      expect(() => handle.acceptProposal(proposal.id, { force: true })).toThrow(StaleProposalError);
      handle.undo();
      handle.acceptProposal(proposal.id);
      expect(handle.cell(0, 8, 4).input).toBe('42');
      expect(handle.cell(0, 8, 5)).toMatchObject({ input: "'=A1", isFormula: false });
      expect(handle.cell(0, 8, 6)).toMatchObject({ input: "'=SUM(", isFormula: false });
    } finally {
      handle.dispose();
    }
  });

  it.skipIf(!available)('rejects a proposal without applying it', () => {
    const handle = openWorkbook(sampleBytes());
    try {
      const proposal = handle.propose('demo-agent', null, [
        { sheet: 0, row: 6, col: 4, input: '42' },
      ]);
      expect(handle.rejectProposal(proposal.id)).toBe(true);
      expect(handle.listProposals().map((p) => p.id)).not.toContain(proposal.id);
      // the cell is untouched and a second reject is a no-op.
      expect(handle.cell(0, 6, 4).input).toBe('');
      expect(handle.rejectProposal(proposal.id)).toBe(false);
    } finally {
      handle.dispose();
    }
  });
});
