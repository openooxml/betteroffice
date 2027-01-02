import { beforeAll, describe, expect, spyOn, test } from 'bun:test';
import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { runInNewContext } from 'node:vm';
import { testPicture } from '../testPicture';
import { SessionFailure } from '@betteroffice/shared/office-session';
import { isTransferResult } from '@betteroffice/shared/office-session/protocol';
import * as wasm from '../wasm/loader';
import type { XlsxEditRefusal, XlsxEditRequest, XlsxEditResult, XlsxEditStep, XlsxRangeTarget } from '../edits';
import { XlsxDocument } from '../wasm/engine';
import type {
  WorkbookAck, WorkbookCommand, WorkbookCommandPayload, WorkbookFormatTokenResult, WorkbookToolbarPayload,
} from './commandProtocol';
import type { WorkbookSession } from './client';
import { applyWorkbookCommand, classifyRefusal, createWorkbookCommandState, structuralRefusalCause, workbookAdmissionBudget } from './commandHandlers';
import { createWorkbookCommandHost } from './commandHost';
import * as toolbarCommands from './commandToolbar';
import { workbookSessionInternals, WORKBOOK_REPLAY_MUTATORS, type WorkbookReplayMethod } from './replay';
import { batchRequests, capturedWorkbookCommand, createTestWorkbookSession } from './testHelpers';

let bytes: Uint8Array;
let plainBytes: Uint8Array;
let protectedBytes: Uint8Array;

beforeAll(async () => {
  await wasm.initWasm(await readFile(new URL('../wasm/generated/xlsx_wasm_bg.wasm', import.meta.url)));
  const zip = new JSZip();
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>');
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  zip.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>');
  zip.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  zip.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row></sheetData><mergeCells count="1"><mergeCell ref="D1:E1"/></mergeCells><drawing r:id="rId1"/></worksheet>');
  zip.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
  zip.file('xl/worksheets/_rels/sheet1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>');
  zip.file('xl/drawings/drawing1.xml', '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>3</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>5</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>15</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="1" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>');
  zip.file('xl/drawings/_rels/drawing1.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/></Relationships>');
  zip.file('xl/charts/chart1.xml', '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$A$1:$B$1</c:f><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>');
  bytes = await zip.generateAsync({ type: 'uint8array' });
  const plain = new JSZip();
  plain.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>');
  plain.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  plain.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets></workbook>');
  plain.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet2.xml"/></Relationships>');
  plain.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row></sheetData></worksheet>');
  plain.file('xl/worksheets/sheet2.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/></worksheet>');
  plainBytes = await plain.generateAsync({ type: 'uint8array' });
  const guarded = new JSZip();
  guarded.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>');
  guarded.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>');
  guarded.file('xl/workbook.xml', '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Protected" sheetId="1" r:id="rId1"/></sheets></workbook>');
  guarded.file('xl/_rels/workbook.xml.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
  guarded.file('xl/styles.xml', '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>');
  guarded.file('xl/worksheets/sheet1.xml', '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"><v>2</v></c></row><row r="2"><c r="B2" s="1"><v>4</v></c></row></sheetData><sheetProtection sheet="1"/></worksheet>');
  protectedBytes = await guarded.generateAsync({ type: 'uint8array' });
});

function command<K extends WorkbookCommand['kind']>(
  session: WorkbookSession, seq: number, kind: K, payload: unknown, afterSeq?: number
): WorkbookCommand {
  return { ...session.commandIdentity, seq, basis: session.confirmedBasis, kind, payload, afterSeq } as WorkbookCommand;
}

const selected = { sheetId: 'sheet:0', range: { kind: 'a1' as const, a1: 'A1' } };

const a1Target = (sheetId: string, a1: string): XlsxRangeTarget => ({ sheetId, range: { kind: 'a1', a1 } });

async function formatPaintBytes(fullPrecision = true, formatProtectedCells = false) {
  const zip = await JSZip.loadAsync(plainBytes);
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace('</Types>',
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'));
  const relationships = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
  zip.file('xl/_rels/workbook.xml.rels', relationships.replace('</Relationships>',
    `<Relationship Id="rId3" Type="${rels}/styles" Target="styles.xml"/></Relationships>`));
  if (!fullPrecision) {
    const workbook = await zip.file('xl/workbook.xml')!.async('string');
    zip.file('xl/workbook.xml', workbook.replace('</workbook>', '<calcPr fullPrecision="0"/></workbook>'));
  }
  zip.file('xl/styles.xml', `<styleSheet xmlns="${main}">
    <numFmts count="1"><numFmt numFmtId="164" formatCode="0.00"/></numFmts>
    <fonts count="3"><font/><font><b/><color rgb="FF123456"/></font><font><i/></font></fonts>
    <fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>
      <fill><patternFill patternType="solid"><fgColor rgb="FFABCDE0"/></patternFill></fill></fills>
    <borders count="2"><border/><border><bottom style="thin"><color rgb="FF654321"/></bottom></border></borders>
    <cellStyleXfs count="2"><xf/><xf fontId="1"/></cellStyleXfs>
    <cellXfs count="5"><xf xfId="0"/>
      <xf xfId="1" fontId="1" fillId="2" borderId="1" numFmtId="164" quotePrefix="1" applyFont="1" applyFill="1"
        applyBorder="1" applyNumberFormat="1" applyAlignment="1" applyProtection="1">
        <alignment horizontal="center" wrapText="1"/><protection locked="0" hidden="1"/>
      </xf>
      <xf xfId="0" fontId="2" applyFont="1"/><xf xfId="0" fillId="2" applyFill="1"/>
      <xf xfId="0" borderId="1" applyBorder="1"/>
    </cellXfs></styleSheet>`);
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}" xmlns:r="${rels}">
    <cols><col min="12" max="12" style="3" width="17" customWidth="1"/></cols>
    <sheetData>
      <row r="1"><c r="A1" s="1"><v>9</v></c><c r="B1" s="2"><v>7</v></c>
        <c r="O1" t="inlineStr"><is><t>Region</t></is></c></row>
      <row r="2"><c r="A2" s="3"/><c r="B2" s="4"/><c r="J2"><v>2</v></c></row>
      <row r="4"><c r="D4"><v>1.2345</v></c><c r="E4"><f>D4*2</f><v>2.469</v></c><c r="F4" s="1"/>
        <c r="J4"><f t="array" ref="J4:K4">{1,2.12345}</f><v>1</v></c><c r="K4"><v>2.12345</v></c>
        <c r="M4"><f>K4*2</f><v>4.2469</v></c></row>
      <row r="8" s="2" customFormat="1"/>
    </sheetData>
    <mergeCells count="1"><mergeCell ref="J2:K2"/></mergeCells>
    <tableParts count="1"><tablePart r:id="rIdTable"/></tableParts></worksheet>`);
  zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="${main}"><sheetData>
    <row r="1"><c r="A1" s="3"/><c r="B1"><v>2</v></c></row></sheetData>
    <sheetProtection sheet="1" formatCells="${formatProtectedCells ? '0' : '1'}"/></worksheet>`);
  zip.file('xl/worksheets/_rels/sheet1.xml.rels',
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdTable" Type="${rels}/table" Target="../tables/table1.xml"/></Relationships>`);
  zip.file('xl/tables/table1.xml',
    `<table xmlns="${main}" id="1" displayName="Sales" ref="O1:O2"><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function fillEditBytes(includeLongFormula = false) {
  const zip = await JSZip.loadAsync(await formatPaintBytes());
  const path = 'xl/worksheets/sheet1.xml';
  let sheet = (await zip.file(path)!.async('string')).replace('<c r="B1" s="2"><v>7</v></c>',
    '<c r="B1" s="2"><f>A1+A$1+$A1+$A$1</f><v>36</v></c><c r="C1"><v>5</v></c>');
  if (includeLongFormula) {
    sheet = sheet.replace('</sheetData>',
      `<row r="9"><c r="B9"><f>A9+N("${'x'.repeat(32_760)}")</f><v>0</v></c></row></sheetData>`);
  }
  zip.file(path, sheet);
  return zip.generateAsync({ type: 'uint8array' });
}

async function moveEditBytes() {
  const zip = await JSZip.loadAsync(await formatPaintBytes());
  const types = await zip.file('[Content_Types].xml')!.async('string');
  zip.file('[Content_Types].xml', types.replace(
    '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>', ''));
  const main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  zip.file('xl/worksheets/sheet1.xml', `<worksheet xmlns="${main}">
    <cols><col min="2" max="2" style="3"/></cols>
    <sheetData>
      <row r="2" s="2" customFormat="1"><c r="B2"><v>4</v></c>
        <c r="C2"><f>$B$2*2</f><v>8</v></c><c r="F2"><f>SUM(B2:C3)</f><v>19</v></c></row>
      <row r="3"><c r="B3"><v>3</v></c><c r="C3"><f>B3+1</f><v>4</v></c></row>
    </sheetData></worksheet>`);
  zip.remove('xl/worksheets/_rels/sheet1.xml.rels');
  zip.remove('xl/tables/table1.xml');
  zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="${main}"><sheetData>
    <row r="1"><c r="A1"><f>Data!$B$2+1</f><v>5</v></c></row>
    </sheetData></worksheet>`);
  return zip.generateAsync({ type: 'uint8array' });
}

async function trackedSession(calculation?: wasm.WorkbookCalculationContext, workbookBytes = bytes) {
  const original = wasm.openWorkbook;
  let handle: wasm.WorkbookHandle | undefined;
  const opening = spyOn(wasm, 'openWorkbook').mockImplementation((...args) => {
    handle = original(...args);
    return handle;
  });
  try {
    const session = await createTestWorkbookSession(workbookBytes, undefined, { calculation });
    if (!handle) throw new Error('Missing worker handle');
    return { session, handle };
  } finally { opening.mockRestore(); }
}

describe('workbook commands', () => {
  test('toolbar payload types require range targets and omit refresh targets', () => {
    type RangeToolbar = Exclude<WorkbookToolbarPayload, { id: 'refreshProposals' }>;
    type TargetedRefresh = { id: 'refreshProposals'; args: null; target: XlsxRangeTarget };
    const requiresTarget: RangeToolbar extends { target: XlsxRangeTarget } ? true : false = true;
    const refreshCannotTarget: TargetedRefresh extends WorkbookToolbarPayload ? false : true = true;
    const range: WorkbookToolbarPayload = { id: 'bold', args: null, target: selected };
    const refresh: WorkbookToolbarPayload = { id: 'refreshProposals', args: null };
    expect(requiresTarget).toBe(true);
    expect(refreshCannotTarget).toBe(true);
    expect(range.target).toEqual(selected);
    expect(refresh.target).toBeUndefined();
  });

  test('format token result type requires a string', () => {
    const requiresString: WorkbookFormatTokenResult['formatToken'] extends string ? true : false = true;
    expect(requiresString).toBe(true);
  });

  test('toolbar clear matches legacy clear and is one undo step', async () => {
    const { session, handle } = await trackedSession();
    const target = { ...selected, range: { kind: 'rowCol' as const,
      start: { row: 0, col: 0 }, end: { row: 1, col: 1 } } };
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', {
        args: [0, 'A1:B2', { bold: true, fillColor: '#abcdef', textWrapping: 'wrap' }],
      }));
      await session.submit(command(session, 2, 'setNumberFormat', { args: [0, 'A1:B2', 'currency'] }));
      await session.submit(command(session, 3, 'editCells', { args: [0, [
        { row: 1, col: 0, input: 'text' }, { row: 1, col: 1, input: '=A1+1' },
        { row: 1, col: 2, input: 'outside' },
      ]] }));
      const before = await session.save();
      const history = handle.historyState();
      const formatting = handle.captureFormat(0, 'A1:B2');
      const legacy = wasm.openWorkbook(bytes);
      const clearing = spyOn(handle, 'editCells');
      try {
        legacy.patchRangeStyle(0, 'A1:B2', { bold: true, fillColor: '#abcdef', textWrapping: 'wrap' });
        legacy.setNumberFormat(0, 'A1:B2', 'currency');
        legacy.editCells(0, [
          { row: 1, col: 0, input: 'text' }, { row: 1, col: 1, input: '=A1+1' },
          { row: 1, col: 2, input: 'outside' },
        ]);
        const edits = [
          { row: 0, col: 0, input: '' }, { row: 0, col: 1, input: '' },
          { row: 1, col: 0, input: '' }, { row: 1, col: 1, input: '' },
        ];
        legacy.editCells(0, edits);
        expect(await session.submit(command(session, 4, 'applyOps', {
          toolbar: { id: 'clear', args: null, target }, selection: target,
        }))).toMatchObject({ status: 'applied', committed: true });
        expect(clearing).toHaveBeenCalledTimes(1);
        expect(clearing).toHaveBeenCalledWith(0, edits);
        expect(await session.save()).toEqual(legacy.save());
        expect(handle.captureFormat(0, 'A1:B2')).toEqual(formatting);
        expect(handle.cell(0, 1, 2).input).toBe('outside');
        expect(handle.historyState().undoDepth).toBe(history.undoDepth + 1);
        expect(session.selection).toEqual(target);
        expect(session.editState.formatting).toEqual(handle.selectionFormatting(0, 'A1:B2'));
        expect(await session.submit(command(session, 5, 'undo', { args: [] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(handle.historyState().undoDepth).toBe(history.undoDepth);
        expect(await session.save()).toEqual(before);
        expect(await session.submit(command(session, 6, 'redo', { args: [] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(await session.save()).toEqual(legacy.save());
      } finally { clearing.mockRestore(); legacy.dispose(); }
    } finally { await session.dispose(); }
  });

  test('toolbar clear preserves legacy admission refusals', async () => {
    const { session, handle } = await trackedSession();
    const clearing = spyOn(handle, 'editCells');
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      let seq = 0;
      for (const [target, reason] of [
        [{ ...selected, range: { kind: 'a1' as const, a1: 'A1:E1' } }, 'locked-target'],
        [{ ...selected, sheetId: 'missing' }, 'target-sheet-missing'],
        [{ ...selected, range: { kind: 'a1' as const, a1: 'A0' } }, 'missing-target'],
      ] as const) {
        expect(await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { id: 'clear', args: null, target },
        }))).toMatchObject({ status: 'refused', reason, committed: false });
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(session.selection).toEqual(selection);
        expect(await session.save()).toEqual(before);
      }
      await session.submit(command(session, ++seq, 'setReadOnly', { readOnly: true }));
      expect(await session.submit(command(session, ++seq, 'applyOps', {
        toolbar: { id: 'clear', args: null, target: selected },
      }))).toMatchObject({ status: 'refused', reason: 'read-only', committed: false });
      expect(clearing).not.toHaveBeenCalled();
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(await session.save()).toEqual(before);
    } finally { clearing.mockRestore(); await session.dispose(); }
  });

  test('toolbar clear to the sheet edge clears only its used cells', async () => {
    const { session, handle } = await trackedSession();
    const target = { ...selected, range: { kind: 'a1' as const, a1: 'A2:XFD1048576' } };
    try {
      await session.submit(command(session, 1, 'editCells', { args: [0, [
        { row: 1, col: 0, input: 'text' }, { row: 3, col: 2, input: '=A2' },
      ]] }));
      const clearing = spyOn(handle, 'editCells');
      try {
        expect(await session.submit(command(session, 2, 'applyOps', {
          toolbar: { id: 'clear', args: null, target }, selection: target,
        }))).toMatchObject({ status: 'applied', committed: true });
        expect(clearing).toHaveBeenCalledTimes(1);
        expect(clearing.mock.calls[0]![1].length).toBeLessThan(100_000);
        expect(handle.cell(0, 1, 0).input).toBe('');
        expect(handle.cell(0, 3, 2).input).toBe('');
      } finally { clearing.mockRestore(); }
    } finally { await session.dispose(); }
  });

  test('toolbar clear refuses oversized ranges before expanding cells', async () => {
    const { session, handle } = await trackedSession();
    await session.submit(command(session, 1, 'editCells', { args: [0, [{ row: 1_048_575, col: 16_383, input: 'far' }]] }));
    const resolving = spyOn(toolbarCommands, 'resolveWorkbookToolbar').mockImplementation(() => {
      throw new Error('Oversized clear reached cell expansion');
    });
    const clearing = spyOn(handle, 'editCells');
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      let seq = 1;
      for (const a1 of ['A2:A100002', 'A1:XFD1048576']) {
        const target = { ...selected, range: { kind: 'a1' as const, a1 } };
        expect(await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { id: 'clear', args: null, target }, selection: target,
        }))).toMatchObject({ status: 'refused', reason: 'limit-exceeded', committed: false });
        expect(resolving).not.toHaveBeenCalled();
        expect(clearing).not.toHaveBeenCalled();
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(session.selection).toEqual(selection);
      }
      expect(await session.save()).toEqual(before);
    } finally { resolving.mockRestore(); clearing.mockRestore(); await session.dispose(); }
  });

  test('refresh proposals returns proposals without mutation', async () => {
    const { session, handle } = await trackedSession();
    try {
      expect(await session.submit(command(session, 1, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null },
      }))).toMatchObject({ status: 'applied', committed: false, result: { proposals: [] } });
      const proposed = await session.submit(command(session, 2, 'propose', {
        args: ['agent', 'Review', [{ sheet: 0, row: 0, col: 0, input: '7' }]],
      }));
      expect(proposed).toMatchObject({ status: 'applied', committed: false });
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      const proposals = handle.listProposals();
      expect(proposals).toHaveLength(1);
      const status = await session.submit(command(session, 3, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null },
      }));
      expect(status).toEqual({ seq: 3, status: 'applied', committed: false, result: { proposals } });
      expect(handle.version()).toBe(version);
      expect(session.confirmedBasis.version).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(handle.listProposals()).toEqual(proposals);
      expect(session.selection).toEqual(selection);
      expect(await session.save()).toEqual(before);
      const destination = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
      expect(await session.submit(command(session, 4, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null, target: destination }, selection: destination,
      }))).toMatchObject({ seq: 4, status: 'refused', reason: 'invalid-command', committed: false });
      expect(session.selection).toEqual(selection);
      expect(handle.version()).toBe(version);
      expect(session.confirmedBasis.version).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(handle.listProposals()).toEqual(proposals);
      expect(await session.save()).toEqual(before);
    } finally { await session.dispose(); }
  });

  test('worker proposal refresh retains targets deleted by structural commands', async () => {
    const { session, handle } = await trackedSession();
    try {
      await session.submit(command(session, 1, 'propose', {
        args: ['agent', null, [{ sheet: 0, row: 20, col: 4, input: '7' }]],
      }));
      await session.submit(command(session, 2, 'applyOps', {
        args: [[{ type: 'insertRows', sheet: 0, at: 20, count: 2 }]],
      }));
      expect(handle.listProposals()[0]?.cells[0]?.a1).toBe('E23');
      await session.submit(command(session, 3, 'applyOps', {
        args: [[{ type: 'deleteRows', sheet: 0, at: 22, count: 1 }]],
      }));
      const refreshed = await session.submit(command(session, 4, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null },
      }));
      expect(refreshed).toMatchObject({ status: 'applied', result: {
        proposals: [{ cells: [{ a1: 'E23', stale: true }] }],
      } });
      const proposal = handle.listProposals()[0]!;
      expect(() => handle.acceptProposal(proposal.id, { force: true })).toThrow(wasm.StaleProposalError);
    } finally { await session.dispose(); }
  });

  test('read-only host proposals permit only proposing and deciding proposals', async () => {
    const { session, handle } = await trackedSession();
    try {
      await session.submit(command(session, 1, 'setReadOnly', { readOnly: true, allowHostProposals: true }));
      const proposed = await session.submit(command(session, 2, 'propose', {
        args: ['host', null, [{ sheet: 0, row: 0, col: 0, input: '7' }]],
      }));
      expect(proposed).toMatchObject({ status: 'applied', committed: false });
      const id = (proposed.result as wasm.Proposal).id;
      expect(await session.submit(command(session, 3, 'editCell', { args: [0, 0, 0, '99'] })))
        .toMatchObject({ status: 'refused', reason: 'read-only' });
      expect(await session.submit(command(session, 4, 'acceptProposal', { args: [id] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(handle.cell(0, 0, 0).input).toBe('7');
      const second = await session.submit(command(session, 5, 'propose', {
        args: ['host', null, [{ sheet: 0, row: 0, col: 0, input: '8' }]],
      }));
      expect(await session.submit(command(session, 6, 'rejectProposal', { args: [(second.result as wasm.Proposal).id] })))
        .toMatchObject({ status: 'applied', committed: false });
      await session.submit(command(session, 7, 'setReadOnly', { readOnly: true }));
      expect(await session.submit(command(session, 8, 'propose', {
        args: ['host', null, [{ sheet: 0, row: 0, col: 0, input: '9' }]],
      }))).toMatchObject({ status: 'refused', reason: 'read-only' });
      expect(session.editState.readOnly).toBe(true);
    } finally { await session.dispose(); }
  });

  test('refresh proposals returns proposals in read-only sessions without mutation', async () => {
    const { session, handle } = await trackedSession();
    try {
      expect(await session.submit(command(session, 1, 'propose', {
        args: ['agent', 'Review', [{ sheet: 0, row: 0, col: 0, input: '7' }]],
      }))).toMatchObject({ status: 'applied', committed: false });
      expect(await session.submit(command(session, 2, 'setReadOnly', { readOnly: true })))
        .toMatchObject({ status: 'applied', committed: false });
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      const editState = structuredClone(session.editState);
      const proposals = handle.listProposals();
      const destination = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
      expect(proposals).toHaveLength(1);
      expect(editState.readOnly).toBe(true);
      expect(await session.submit(command(session, 3, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null }, selection: destination,
      }))).toEqual({ seq: 3, status: 'applied', committed: false, result: { proposals } });
      expect(await session.submit(command(session, 4, 'applyOps', {
        toolbar: { id: 'bold', args: null, target: destination }, selection: destination,
      }))).toMatchObject({ status: 'refused', reason: 'read-only', committed: false });
      expect(handle.version()).toBe(version);
      expect(session.confirmedBasis.version).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(handle.listProposals()).toEqual(proposals);
      expect(session.selection).toEqual(selection);
      expect(session.editState).toEqual(editState);
      expect(await session.save()).toEqual(before);
    } finally { await session.dispose(); }
  });

  test('refresh proposals refuses a target-less form for any other toolbar id', async () => {
    const { session, handle } = await trackedSession();
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      let seq = 0;
      for (const [id, args] of [
        ['clear', null], ['bold', null], ['italic', null], ['strikethrough', null], ['paintFormat', null],
        ['fontFamily', { family: 'Arial' }], ['fontSize', { points: 12 }],
        ['fontSizeStep', { direction: 'increase' }], ['decimalPlaces', { direction: 'decrease' }],
        ['textColor', { color: '#123456' }], ['fillColor', { color: '#abcdef' }],
        ['numberFormat', { value: 'number' }], ['borderPreset', { value: 'all' }],
        ['borderStyle', { value: 'solid' }], ['borderColor', { color: '#000000' }],
        ['merge', null], ['merge', { value: 'all' }], ['horizontalAlignment', { value: 'center' }],
        ['verticalAlignment', { value: 'middle' }], ['textWrapping', null], ['textWrapping', { value: 'wrap' }],
        ['searchMenus', null], ['save', null], ['exportPng', null], ['print', null],
        ['undo', null], ['redo', null], ['zoom', { scale: 1 }], ['proposalsPanel', null],
        ['proposalAccept', { proposalId: 'p1' }], ['proposalReject', { proposalId: 'p1' }],
        ['underline', null], ['indent', null], ['unknown', null],
        ['refreshProposals', {}], ['refreshProposals', undefined],
      ] as const) {
        expect(await session.submit(command(session, ++seq, 'applyOps', { toolbar: { id, args } })))
          .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(session.selection).toEqual(selection);
      }
      expect(await session.save()).toEqual(before);
      expect(await session.submit(command(session, ++seq, 'applyOps', {
        toolbar: { id: 'refreshProposals', args: null },
      }))).toMatchObject({ status: 'applied', committed: false, result: { proposals: [] } });
    } finally { await session.dispose(); }
  });

  test('rapid relative toggles resolve in worker', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', {
        args: [0, 'A1', { bold: false, fontSize: 10, textWrapping: 'overflow' }],
      }));
      const toggle = {
        toolbar: { id: 'bold', args: null, target: selected }, selection: selected,
      };
      const first = command(session, 2, 'applyOps', toggle);
      const second = command(session, 3, 'applyOps', toggle, 2);
      const applyingFirst = session.submit(first);
      const applyingSecond = session.submit(second);
      expect(await applyingFirst).toMatchObject({ status: 'applied', committed: true });
      expect(await applyingSecond).toMatchObject({ status: 'applied', committed: true });
      expect(session.editState.formatting?.bold).toBe(false);
      const step = {
        toolbar: { id: 'fontSizeStep', args: { direction: 'increase' }, target: selected }, selection: selected,
      };
      const increase = command(session, 4, 'applyOps', step);
      const increaseAgain = command(session, 5, 'applyOps', step, 4);
      const increasing = session.submit(increase);
      const increasingAgain = session.submit(increaseAgain);
      expect(await increasing).toMatchObject({ status: 'applied', committed: true });
      expect(await increasingAgain).toMatchObject({ status: 'applied', committed: true });
      const wrap = { toolbar: { id: 'textWrapping', args: null, target: selected }, selection: selected };
      const wrapping = command(session, 6, 'applyOps', wrap);
      const wrappingAgain = command(session, 7, 'applyOps', wrap, 6);
      const applyingWrap = session.submit(wrapping);
      const applyingWrapAgain = session.submit(wrappingAgain);
      expect(await applyingWrap).toMatchObject({ status: 'applied', committed: true });
      expect(await applyingWrapAgain).toMatchObject({ status: 'applied', committed: true });
      const absolute: WorkbookCommandPayload<'patchRangeStyle'> = { args: [0, 'B1', { bold: true }] };
      const set = command(session, 8, 'patchRangeStyle', absolute);
      const setAgain = command(session, 9, 'patchRangeStyle', absolute, 8);
      const setting = session.submit(set);
      const settingAgain = session.submit(setAgain);
      expect((await setting).status).toBe('applied');
      expect(['applied', 'noop']).toContain((await settingAgain).status);
      const saved = wasm.openWorkbook(await session.save());
      try {
        expect(saved.selectionFormatting(0, 'A1')).toMatchObject({ bold: false, fontSize: 12, textWrapping: 'overflow' });
        expect(saved.selectionFormatting(0, 'B1').bold).toBe(true);
      } finally { saved.dispose(); }
    } finally { await session.dispose(); }
  });

  test('toolbar action refuses unknown id without mutation', async () => {
    const { session, handle } = await trackedSession();
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      expect(await session.submit(command(session, 1, 'applyOps', {
        toolbar: { id: 'unknown', args: null, target: selected }, selection: selected,
      }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(await session.save()).toEqual(before);
      expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '9'] })))
        .toMatchObject({ status: 'applied' });
    } finally { await session.dispose(); }
  });

  test('format token round trip applies captured format', async () => {
    const { session, handle } = await trackedSession();
    const source = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', {
        args: [0, 'B1', { bold: true, italic: true, fontSize: 18 }],
      }));
      const version = handle.version();
      const history = handle.historyState();
      const captured = await session.submit(command(session, 2, 'applyOps', {
        toolbar: { id: 'paintFormat', args: null, target: source }, selection: source,
      }));
      expect(captured).toMatchObject({ status: 'applied', committed: false });
      const { formatToken } = captured.result as WorkbookFormatTokenResult;
      expect(typeof formatToken).toBe('string');
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      await session.submit(command(session, 3, 'patchRangeStyle', { args: [0, 'B1', { bold: false }] }));
      expect(await session.submit(command(session, 4, 'applyFormat', {
        target: selected, formatToken, selection: selected,
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.editState.formatting).toMatchObject({ bold: true, italic: true, fontSize: 18 });
      const saved = wasm.openWorkbook(await session.save());
      try { expect(saved.selectionFormatting(0, 'A1')).toMatchObject({ bold: true, italic: true, fontSize: 18 }); }
      finally { saved.dispose(); }
      const recaptured = await session.submit(command(session, 5, 'applyOps', {
        toolbar: { id: 'paintFormat', args: null, target: selected },
      }));
      expect(recaptured).toMatchObject({ status: 'applied', committed: false });
      expect(typeof (recaptured.result as WorkbookFormatTokenResult).formatToken).toBe('string');
      expect((recaptured.result as WorkbookFormatTokenResult).formatToken).not.toBe(formatToken);
    } finally { await session.dispose(); }
  });

  test('peerless format capture works without crypto.randomUUID', async () => {
    const descriptor = Object.getOwnPropertyDescriptor(globalThis.crypto, 'randomUUID');
    Object.defineProperty(globalThis.crypto, 'randomUUID', { configurable: true, value: undefined });
    let session: WorkbookSession | undefined;
    try {
      expect(typeof globalThis.crypto.getRandomValues).toBe('function');
      const tracked = await trackedSession();
      session = tracked.session;
      const { handle } = tracked;
      expect(session.state.stage).toBe('ready');
      await session.submit(command(session, 1, 'patchRangeStyle', {
        args: [0, 'A1', { bold: true, fontSize: 18 }],
      }));
      const version = handle.version();
      const history = handle.historyState();
      const captured = await session.submit(command(session, 2, 'applyOps', {
        toolbar: { id: 'paintFormat', args: null, target: selected }, selection: selected,
      }));
      expect(captured).toMatchObject({ status: 'applied', committed: false });
      const { formatToken } = captured.result as WorkbookFormatTokenResult;
      expect(typeof formatToken).toBe('string');
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      const target = { ...selected, range: { kind: 'a1' as const, a1: 'B2' } };
      expect(await session.submit(command(session, 3, 'applyFormat', {
        target, formatToken, selection: target,
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(handle.selectionFormatting(0, 'B2')).toMatchObject({ bold: true, fontSize: 18 });
      expect(session.failure).toBeUndefined();
    } finally {
      if (descriptor) Object.defineProperty(globalThis.crypto, 'randomUUID', descriptor);
      else Reflect.deleteProperty(globalThis.crypto, 'randomUUID');
      await session?.dispose();
    }
  });

  test('capture apply capture apply formats both destinations', async () => {
    const { session, handle } = await trackedSession();
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', {
        args: [0, 'A2', { bold: true, fontSize: 18 }],
      }));
      await session.submit(command(session, 2, 'patchRangeStyle', {
        args: [0, 'C2', { italic: true, fontSize: 24 }],
      }));
      let seq = 2;
      const tokens: string[] = [];
      for (const [source, destination, format] of [
        ['A2', 'B2', { bold: true, fontSize: 18 }],
        ['C2', 'D2', { italic: true, fontSize: 24 }],
      ] as const) {
        const target = { ...selected, range: { kind: 'a1' as const, a1: source } };
        const captured = await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { id: 'paintFormat', args: null, target }, selection: target,
        }));
        expect(captured).toMatchObject({ status: 'applied', committed: false });
        const { formatToken } = captured.result as WorkbookFormatTokenResult;
        expect(typeof formatToken).toBe('string');
        tokens.push(formatToken);
        const into = { ...selected, range: { kind: 'a1' as const, a1: destination } };
        expect(await session.submit(command(session, ++seq, 'applyFormat', {
          target: into, formatToken, selection: into,
        }))).toMatchObject({ status: 'applied', committed: true });
        expect(handle.selectionFormatting(0, destination)).toMatchObject(format);
      }
      expect(new Set(tokens).size).toBe(2);
      expect(handle.selectionFormatting(0, 'B2')).toMatchObject({ bold: true, fontSize: 18 });
      expect(handle.selectionFormatting(0, 'D2')).toMatchObject({ italic: true, fontSize: 24 });
    } finally { await session.dispose(); }
  });

  test('capture capture without apply returns fresh formats after local cancellation', async () => {
    const { session, handle } = await trackedSession();
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', { args: [0, 'A2', { bold: true }] }));
      await session.submit(command(session, 2, 'patchRangeStyle', { args: [0, 'C2', { italic: true }] }));
      const version = handle.version();
      const history = handle.historyState();
      const tokens: string[] = [];
      let seq = 2;
      for (const a1 of ['A2', 'C2']) {
        const target = { ...selected, range: { kind: 'a1' as const, a1 } };
        const captured = await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { id: 'paintFormat', args: null, target }, selection: target,
        }));
        expect(captured).toMatchObject({ status: 'applied', committed: false });
        expect(typeof (captured.result as WorkbookFormatTokenResult).formatToken).toBe('string');
        tokens.push((captured.result as WorkbookFormatTokenResult).formatToken);
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
      }
      expect(new Set(tokens).size).toBe(2);
      const target = { ...selected, range: { kind: 'a1' as const, a1: 'D2' } };
      expect(await session.submit(command(session, ++seq, 'applyFormat', {
        target, formatToken: tokens[1], selection: target,
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(handle.selectionFormatting(0, 'D2')).toMatchObject({ italic: true });
    } finally { await session.dispose(); }
  });

  test('unknown format token refuses without mutation', async () => {
    const { session, handle } = await trackedSession();
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      expect(await session.submit(command(session, 1, 'applyFormat', {
        target: selected, formatToken: 'unknown', selection: selected,
      }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(await session.save()).toEqual(before);
      expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '9'] })))
        .toMatchObject({ status: 'applied' });
    } finally { await session.dispose(); }
  });

  test('toolbar action refuses bad args before changing selection or history', async () => {
    const { session, handle } = await trackedSession();
    const destination = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      let seq = 0;
      for (const toolbar of [
        { id: 'bold', args: { value: true } },
        { id: 'italic', args: undefined },
        { id: 'paintFormat', args: {} },
        { id: 'fontSizeStep', args: { direction: 'up' } },
        { id: 'fontSize', args: { points: 401 } },
        { id: 'fontFamily', args: { family: ' ' } },
        { id: 'textColor', args: { color: 'red' } },
        { id: 'numberFormat', args: { value: 'unknown' } },
        { id: 'merge', args: { value: 'unknown' } },
        { id: 'textWrapping', args: { value: 'unknown' } },
        { id: 'save', args: null },
      ]) {
        expect(await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { ...toolbar, target: destination }, selection: destination,
        }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(session.selection).toEqual(selection);
      }
      expect(await session.save()).toEqual(before);
    } finally { await session.dispose(); }
  });

  test('rapid merge toggles resolve against current worker merges', async () => {
    const session = await createTestWorkbookSession(bytes);
    const target = { ...selected, range: { kind: 'a1' as const, a1: 'A2:B2' } };
    try {
      const payload = { toolbar: { id: 'merge', args: null, target }, selection: target };
      const first = command(session, 1, 'applyOps', payload);
      const second = command(session, 2, 'applyOps', payload, 1);
      const merging = session.submit(first);
      const unmerging = session.submit(second);
      expect(await merging).toMatchObject({ status: 'applied', committed: true });
      expect(await unmerging).toMatchObject({ status: 'applied', committed: true });
      expect(session.editState.mergedRanges).toEqual([]);
      const saved = wasm.openWorkbook(await session.save());
      try { expect(saved.mergedRanges(0, 'A2:B2')).toEqual([]); }
      finally { saved.dispose(); }
    } finally { await session.dispose(); }
  });

  test('toolbar merge refuses excessive operations before dispatch or selection changes', async () => {
    const { session, handle } = await trackedSession();
    const applying = spyOn(handle, 'applyOps').mockImplementation(() => {
      throw new Error('Oversized merge reached the engine');
    });
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const selection = structuredClone(session.selection);
      let seq = 0;
      for (const [a1, value] of [
        ['A1:B50000', 'horizontal'], ['A1:XFD2', 'vertical'],
        ['A2:B4098', 'horizontal'], ['A2:FAO3', 'vertical'],
      ] as const) {
        const target = { ...selected, range: { kind: 'a1' as const, a1 } };
        expect(await session.submit(command(session, ++seq, 'applyOps', {
          toolbar: { id: 'merge', args: { value }, target }, selection: target,
        }))).toMatchObject({ status: 'refused', reason: 'limit-exceeded', committed: false });
        expect(applying).not.toHaveBeenCalled();
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(session.selection).toEqual(selection);
      }
      expect(await session.save()).toEqual(before);
    } finally { applying.mockRestore(); await session.dispose(); }
  });

  test.each(['horizontal', 'vertical'] as const)('toolbar merge admits 4096 %s operations', (value) => {
    const start = { row: 1, col: 0 };
    const end = value === 'horizontal' ? { row: 4096, col: 1 } : { row: 2, col: 4095 };
    const target = { ...selected, range: { kind: 'rowCol' as const, start, end } };
    const op = toolbarCommands.resolveWorkbookToolbar({ id: 'merge', args: { value }, target },
      { sheet: 0, range: value === 'horizontal' ? 'A2:B4097' : 'A2:FAN3', start, end }, {}, []);
    expect(op?.method).toBe('applyOps');
    if (op?.method !== 'applyOps') throw new Error('Missing merge operations');
    expect(op.args[0]).toHaveLength(4096);
    expect(op.args[0][0]).toMatchObject({ type: 'mergeCells', sheet: 0, range: { start } });
    expect(op.args[0][4095]).toMatchObject({ type: 'mergeCells', sheet: 0, range: { end } });
  });

  test('toolbar targets retain sheet identity across queued sheet insertion', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const insert = command(session, 1, 'applyOps', { args: [[{ type: 'addSheet', index: 0, name: 'New' }]] });
      const toggle = command(session, 2, 'applyOps', {
        toolbar: { id: 'bold', args: null, target: selected }, selection: selected,
      }, 1);
      const inserting = session.submit(insert);
      const toggling = session.submit(toggle);
      expect(await inserting).toMatchObject({ status: 'applied', committed: true });
      expect(await toggling).toMatchObject({ status: 'applied', committed: true });
      const saved = wasm.openWorkbook(await session.save());
      try {
        expect(saved.selectionFormatting(1, 'A1').bold).toBe(true);
        expect(saved.selectionFormatting(0, 'A1').bold).not.toBe(true);
      } finally { saved.dispose(); }
    } finally { await session.dispose(); }
  });

  test('expired format tokens refuse while the latest captured token remains usable', async () => {
    const { session, handle } = await trackedSession();
    const source = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
    try {
      let seq = 1;
      await session.submit(command(session, seq, 'patchRangeStyle', { args: [0, 'B1', { bold: true }] }));
      const payload = { toolbar: { id: 'paintFormat', args: null, target: source } };
      const tokens: string[] = [];
      for (let at = 0; at < 65; at++) {
        const captured = await session.submit(command(session, ++seq, 'applyOps', payload));
        expect(captured).toMatchObject({ status: 'applied', committed: false });
        tokens.push((captured.result as WorkbookFormatTokenResult).formatToken);
        if (at < 64) {
          const recaptured = await session.submit(command(session, ++seq, 'applyOps', payload));
          expect(typeof (recaptured.result as WorkbookFormatTokenResult).formatToken).toBe('string');
        }
      }
      expect(new Set(tokens).size).toBe(65);
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      expect(await session.submit(command(session, ++seq, 'applyFormat', {
        target: selected, formatToken: tokens[0],
      }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(await session.save()).toEqual(before);
      expect(await session.submit(command(session, ++seq, 'applyFormat', {
        target: selected, formatToken: tokens[tokens.length - 1], selection: selected,
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.editState.formatting?.bold).toBe(true);
    } finally { await session.dispose(); }
  });

  test('missing format tokens refuse without mutation', async () => {
    const { session, handle } = await trackedSession();
    try {
      const before = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      let seq = 0;
      for (const payload of [{ target: selected }, { target: selected, formatToken: null },
        { target: selected, formatToken: '' }]) {
        expect(await session.submit(command(session, ++seq, 'applyFormat',
          payload as WorkbookCommandPayload<'applyFormat'>)))
          .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      }
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(await session.save()).toEqual(before);
    } finally { await session.dispose(); }
  });

  test('moveSheet refreshes sheet order and preserves stable edit targets', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const original = structuredClone(session.state.sheets);
      const target = { ...selected, sheetId: original[0].id };
      expect(await session.submit(command(session, 1, 'applyOps', {
        args: [[{ type: 'moveSheet', from: 0, to: 1 }]],
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual([
        { ...original[1], index: 0 }, { ...original[0], index: 1 },
      ]);
      expect(await session.submit(command(session, 2, 'editCell', {
        args: [0, 1, 0, '7'], target: { ...target, range: { kind: 'a1', a1: 'A2' } },
      }))).toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(1, 'A2')).cells[0][0].input).toBe('7');
      expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('');
      expect(await session.submit(command(session, 3, 'applyOps', { args: [[
        { type: 'moveSheet', from: 1, to: 0 },
        { type: 'setCell', sheet: 1, target, at: { row: 2, col: 0 },
          cell: { value: { kind: 'number', value: 9 }, formula: null, style: null } },
      ]] }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual(original);
      expect((await session.call.cellInputs(0, 'A3')).cells[0][0].input).toBe('9');
      expect((await session.call.cellInputs(1, 'A3')).cells[0][0].input).toBe('');
    } finally { await session.dispose(); }
  });

  test('moveSheet resolves the source sheet from its stable target', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const original = structuredClone(session.state.sheets);
      expect(await session.submit(command(session, 1, 'applyOps', {
        args: [[{ type: 'moveSheet', from: 0, to: 0, target: { ...selected, sheetId: original[1].id } }]],
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual([
        { ...original[1], index: 0 }, { ...original[0], index: 1 },
      ]);
      expect((await session.call.cellInputs(1, 'A1')).cells[0][0].input).toBe('1');
    } finally { await session.dispose(); }
  });

  test('mixed sheet batch commits stable targets and replays undo and redo', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const original = structuredClone(session.state.sheets);
      const targetA = { ...selected, sheetId: original[0].id };
      const targetB = { ...selected, sheetId: original[1].id };
      expect(await session.submit(command(session, 1, 'applyOps', { args: [[
        { type: 'addSheet', index: 2, name: 'C' },
        { type: 'moveSheet', from: 0, to: 2, target: targetA },
        { type: 'renameSheet', sheet: 0, name: 'Renamed', target: targetB },
        { type: 'setCell', sheet: 2, target: targetA, at: { row: 1, col: 0 },
          cell: { value: { kind: 'number', value: 42 }, formula: null, style: null } },
      ]] }))).toMatchObject({ status: 'applied', committed: true });
      const after = structuredClone(session.state.sheets);
      expect(after.map((sheet) => sheet.name)).toEqual(['Renamed', 'C', original[0].name]);
      expect(after[0].id).toBe(original[1].id);
      expect(after[2].id).toBe(original[0].id);
      expect((await session.call.cellInputs(2, 'A2')).cells[0][0].input).toBe('42');
      expect(await session.submit(command(session, 2, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual(original);
      expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('');
      expect(await session.submit(command(session, 3, 'redo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual(after);
      expect((await session.call.cellInputs(2, 'A2')).cells[0][0].input).toBe('42');
    } finally { await session.dispose(); }
  });

  for (const structural of ['move', 'insert', 'removeBefore'] as const) {
    test(`active sheet follows ${structural} and rename through undo and redo`, async () => {
      const { session, handle } = await trackedSession();
      try {
        const original = structuredClone(session.state.sheets);
        const before = structural === 'removeBefore' ? 1 : 0;
        const after = structural === 'removeBefore' ? 0 : 1;
        const target = { ...selected, sheetId: original[before].id };
        await session.submit(command(session, 1, 'setActiveSheet', { args: [before] }));
        const operation = structural === 'move' ? { type: 'moveSheet', from: 0, to: 1 }
          : structural === 'insert' ? { type: 'addSheet', index: 0, name: 'C' }
          : { type: 'removeSheet', index: 0 };
        expect(await session.submit(command(session, 2, 'applyOps', { args: [[
          operation, { type: 'renameSheet', sheet: after, name: 'Renamed', target },
        ]] }))).toMatchObject({ status: 'applied', committed: true });
        expect(session.state.activeSheet).toBe(after);
        expect(session.state.sheets[session.state.activeSheet].id).toBe(target.sheetId);
        expect(handle.sheetInfo().activeSheet).toBe(after);
        expect(await session.submit(command(session, 3, 'undo', { args: [] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(session.state.activeSheet).toBe(before);
        expect(session.state.sheets).toEqual(original);
        expect(await session.submit(command(session, 4, 'redo', { args: [] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(session.state.activeSheet).toBe(after);
        expect(session.state.sheets[after]).toMatchObject({ id: target.sheetId, name: 'Renamed' });
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });
  }

  test('save preserves workbook view tabs through move undo and redo', async () => {
    const original = await JSZip.loadAsync(bytes);
    const sourceXml = await original.file('xl/workbook.xml')!.async('string');
    original.file('xl/workbook.xml', sourceXml
      .replace('<sheets>', '<bookViews><workbookView/></bookViews><sheets>')
      .replace('</workbook>', '<calcPr fullCalcOnLoad="1"/></workbook>'));
    const session = await createTestWorkbookSession(await original.generateAsync({ type: 'uint8array' }));
    try {
      expect(await session.submit(command(session, 1, 'applyOps', { args: [[
        { type: 'renameSheet', sheet: 0, name: 'Renamed' },
        { type: 'moveSheet', from: 1, to: 0 },
      ]] }))).toMatchObject({ status: 'applied', committed: true });
      const zip = await JSZip.loadAsync(await session.save());
      const xml = await zip.file('xl/workbook.xml')!.async('string');
      expect(xml).toContain('<workbookView activeTab="1" firstSheet="1"/>');
      expect(session.state.activeSheet).toBe(1);
      await session.submit(command(session, 2, 'undo', { args: [] }));
      const undone = await JSZip.loadAsync(await session.save());
      expect(await undone.file('xl/workbook.xml')!.async('string'))
        .toBe(await original.file('xl/workbook.xml')!.async('string'));
      await session.submit(command(session, 3, 'redo', { args: [] }));
      const redone = await JSZip.loadAsync(await session.save());
      expect(await redone.file('xl/workbook.xml')!.async('string')).toBe(xml);
    } finally { await session.dispose(); }
  });

  test('queued numeric name scope refuses after concurrent sheet deletion', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const remove = command(session, 1, 'applyOps', { args: [[{ type: 'removeSheet', index: 1 }]] });
      const scoped = command(session, 2, 'applyOps', {
        args: [[{ type: 'setDefinedName', name: 'Scoped', refers_to: '1', scope: 0 }]],
      }, 1);
      const deleted = command(session, 3, 'applyOps', {
        args: [[{ type: 'deleteDefinedName', name: 'Scoped', scope: 0 }]],
      }, 1);
      const global = command(session, 4, 'applyOps', {
        args: [[{ type: 'setDefinedName', name: 'Global', refers_to: '1', scope: null }]],
      }, 1);
      const statuses = await Promise.all([remove, scoped, deleted, global].map((item) => session.submit(item)));
      expect(statuses[0]).toMatchObject({ status: 'applied', committed: true });
      expect(statuses[1]).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(statuses[2]).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(statuses[3]).toMatchObject({ status: 'applied', committed: true });
    } finally { await session.dispose(); }
  });

  test('queued numeric moveSheet refuses after concurrent sheet deletion', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const remove = command(session, 1, 'applyOps', { args: [[{ type: 'removeSheet', index: 1 }]] });
      const move = command(session, 2, 'applyOps', { args: [[{ type: 'moveSheet', from: 0, to: 0 }]] }, 1);
      const statuses = await Promise.all([session.submit(remove), session.submit(move)]);
      expect(statuses[0]).toMatchObject({ status: 'applied', committed: true });
      expect(statuses[1]).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(session.state.sheets).toEqual([{ id: 'sheet:0', index: 0, name: 'Data' }]);
      const saved = await session.save();
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect(session.state.sheets.map((sheet) => sheet.name)).toEqual(['Data', 'Other']);
      await session.submit(command(session, 4, 'redo', { args: [] }));
      expect(await session.save()).toEqual(saved);
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('moveSheet undo and redo restore sheet ids and later targeted edits', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const original = structuredClone(session.state.sheets);
      await session.submit(command(session, 1, 'applyOps', { args: [[{ type: 'moveSheet', from: 0, to: 1 }]] }));
      const moved = [{ ...original[1], index: 0 }, { ...original[0], index: 1 }];
      expect(session.state.sheets).toEqual(moved);
      expect(await session.submit(command(session, 2, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual(original);
      expect(await session.submit(command(session, 3, 'redo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.state.sheets).toEqual(moved);
      await session.submit(command(session, 4, 'undo', { args: [] }));
      expect(session.state.sheets).toEqual(original);
      expect(await session.submit(command(session, 5, 'editCell', {
        args: [1, 1, 0, '8'], target: { sheetId: original[0].id, range: { kind: 'a1', a1: 'A2' } },
      }))).toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('8');
      expect((await session.call.cellInputs(1, 'A2')).cells[0][0].input).toBe('');
    } finally { await session.dispose(); }
  });

  for (const kind of ['applyOps', 'propose'] as const) {
    test(`queued ${kind} resolves individual stable sheet targets after insertion`, async () => {
      const session = await createTestWorkbookSession(bytes, batchRequests);
      try {
        const insert = command(session, 1, 'applyOps', { args: [[{ type: 'addSheet', index: 0, name: 'New' }]] });
        const payload = kind === 'applyOps'
          ? { args: [[{ type: 'setCell', sheet: 0, target: selected, at: { row: 1, col: 0 },
            cell: { value: { kind: 'number', value: 7 }, formula: null, style: null } }]] }
          : { args: ['agent', null, [{ sheet: 0, target: selected, row: 1, col: 0, input: '7' }]] };
        const anchored = command(session, 2, kind, payload as WorkbookCommandPayload<typeof kind>, 1);
        const numeric = command(session, 3, 'editCell', { args: [0, 1, 0, 'wrong'] }, 1);
        const pending = [session.submit(insert), session.submit(anchored), session.submit(numeric)];
        const statuses = await Promise.all(pending);
        expect(statuses.map((status) => status.status)).toEqual(['applied', 'applied', 'refused']);
        expect(statuses[2].reason).toBe('stale-target');
        if (kind === 'propose') {
          expect((statuses[1].result as wasm.Proposal).cells[0].sheet).toBe(1);
          await session.submit(command(session, 4, 'acceptProposal', { args: [(statuses[1].result as wasm.Proposal).id] }));
        }
        expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('');
        expect((await session.call.cellInputs(1, 'A2')).cells[0][0].input).toBe('7');
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });

    test(`queued numeric ${kind} refuses after sheet deletion`, async () => {
      const session = await createTestWorkbookSession(bytes, batchRequests);
      try {
        const remove = command(session, 1, 'applyOps', { args: [[{ type: 'removeSheet', index: 1 }]] });
        const payload = kind === 'applyOps'
          ? { args: [[{ type: 'renameSheet', sheet: 0, name: 'Wrong' }]] }
          : { args: ['agent', null, [{ sheet: 0, row: 1, col: 0, input: 'wrong' }]] };
        const edit = command(session, 2, kind, payload as WorkbookCommandPayload<typeof kind>, 1);
        const statuses = await Promise.all([session.submit(remove), session.submit(edit)]);
        expect(statuses[1]).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
        expect(session.state.sheets[0].name).toBe('Data');
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });
  }

  test('queued stable targets survive sheet insertion and refuse deleted sheets', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const original = { ...selected, sheetId: session.state.sheets[0].id };
      const insert = command(session, 1, 'applyOps', { args: [[{ type: 'addSheet', index: 0, name: 'New' }]] });
      const edit = command(session, 2, 'editCell', { args: [0, 0, 0, '7'], target: original }, 1);
      expect((await Promise.all([session.submit(insert), session.submit(edit)])).map((status) => status.status))
        .toEqual(['applied', 'applied']);
      expect(session.state.sheets.map((sheet) => sheet.id)).toEqual([
        expect.any(String), original.sheetId, 'sheet:1',
      ]);
      expect(session.state.sheets[0].id).not.toBe(original.sheetId);
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('');
      expect((await session.call.cellInputs(1, 'A1')).cells[0][0].input).toBe('7');
      expect(session.selection?.sheetId).toBe(original.sheetId);
      await session.submit(command(session, 3, 'undo', { args: [] }));
      await session.submit(command(session, 4, 'undo', { args: [] }));
      expect(session.state.sheets.map((sheet) => sheet.id)).toEqual(['sheet:0', 'sheet:1']);
      await session.submit(command(session, 5, 'redo', { args: [] }));
      const remove = command(session, 6, 'applyOps', { args: [[{ type: 'removeSheet', index: 1 }]] });
      const deleted = command(session, 7, 'editCell', { args: [0, 0, 0, 'wrong'], target: original }, 6);
      await session.submit(remove);
      const saved = await session.save();
      expect(await session.submit(deleted)).toMatchObject({
        status: 'refused', reason: 'target-sheet-missing', committed: false,
      });
      expect(await session.save()).toEqual(saved);
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('');
      await session.submit(command(session, 8, 'undo', { args: [] }));
      expect(await session.submit(command(session, 9, 'editCell', { args: [0, 0, 0, '8'], target: original })))
        .toMatchObject({ status: 'applied' });
      expect((await session.call.cellInputs(1, 'A1')).cells[0][0].input).toBe('8');
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  for (const direct of [true, false]) test(`an indexed ${direct ? 'direct' : 'command'} applyEdits addition updates the catalog for the next command`, async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const request = { expectVersion: session.confirmedBasis.version,
        steps: [{ op: 'addSheet' as const, name: 'Front', index: 0 }] };
      const addition = direct ? await session.call.applyEdits(request)
        : (await session.submit(command(session, 1, 'applyEdits', { args: [request] }))).result;
      expect(session.state.sheets[0]).toMatchObject({ id: 'command-sheet:2', name: 'Front' });
      expect(session.state.sheets[session.state.activeSheet].id).toBe(selected.sheetId);
      const catalog = await session.call.readCells({ ranges: [] });
      if (!catalog.ok) throw new Error(catalog.failure.message);
      const [front, original] = catalog.sheets;
      expect(front.name).toBe('Front');
      expect(front.sheetId).not.toBe(selected.sheetId);
      expect(original.sheetId).toBe(selected.sheetId);
      expect(addition).toMatchObject({ ok: true, applied: true, receipts: [{ sheetId: front.sheetId }] });
      expect(await session.submit(command(session, direct ? 1 : 2, 'applyOps', { args: [[{
        type: 'renameSheet', sheet: 0, name: 'Renamed', target: { ...selected, sheetId: original.sheetId },
      }]] }))).toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.sheets()).slice(0, 2).map(({ name }) => name)).toEqual(['Front', 'Renamed']);
      expect(session.state.sheets.map(({ id }) => id)).toEqual(catalog.sheets.map(({ sheetId }) => sheetId));
    } finally { await session.dispose(); }
  });

  test('data validation commands add, read, remove and refuse rules', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const target = { ...selected, range: { kind: 'a1' as const, a1: 'X1:X4' } };
      const add = { op: 'addDataValidation' as const, target, rule: { type: 'list' as const, values: ['Yes', 'No'] } };
      const request = (steps: unknown[]) => ({ args: [{ expectVersion: session.confirmedBasis.version, steps }] });
      const rules = async (range?: string) =>
        (await session.call.readDataValidations({ sheetId: selected.sheetId, range })).rules;
      const before = await rules();
      expect(await session.submit(command(session, 1, 'applyEdits', request([{ ...add, rule: 'list' }]) as never)))
        .toMatchObject({ status: 'refused' });
      expect(await session.submit(command(session, 2, 'applyEdits', request([add]) as never)))
        .toMatchObject({ status: 'applied', committed: true, result: { ok: true, applied: true } });
      expect(await rules('X2')).toMatchObject([{ ranges: ['X1:X4'], rule: add.rule }]);
      expect(await session.submit(command(session, 3, 'applyEdits', request([{ op: 'removeDataValidation', target }]) as never)))
        .toMatchObject({ status: 'applied', committed: true });
      expect(await rules()).toEqual(before);
      expect(await session.submit(command(session, 4, 'undo', { args: [] }))).toMatchObject({ status: 'applied' });
      expect(await rules('X2')).toHaveLength(1);
      expect(await session.submit(command(session, 5, 'applyOps', {
        args: [[{ type: 'addDataValidation', sheet: 0, range: { start: { row: 0, col: 23 }, end: { row: 0, col: 23 } },
          rule: { type: 'list' } }]],
      } as never))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
      expect(await session.call.readDataValidations({ sheetId: 'missing' })).toMatchObject({ ok: false, rules: [] });
    } finally { await session.dispose(); }
  });

  test('an addTable command makes one undoable table and refuses malformed steps', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const table = { op: 'addTable' as const, target: { ...selected, range: { kind: 'a1' as const, a1: 'X1:Y3' } }, name: 'Made' };
      const request = (steps: unknown[]) => ({ args: [{ expectVersion: session.confirmedBasis.version, steps }] });
      expect(await session.submit(command(session, 1, 'applyEdits', request([{ ...table, headerRow: 'yes' }]) as never)))
        .toMatchObject({ status: 'refused' });
      expect(await session.submit(command(session, 2, 'applyEdits', request([table]) as never)))
        .toMatchObject({ status: 'applied', committed: true, result: { ok: true, applied: true } });
      const header = async () => (await session.call.cellInputs(0, 'X1:Y1')).cells[0].map(({ input }) => input);
      expect(await header()).toEqual(['Column1', 'Column2']);
      expect(await session.submit(command(session, 3, 'undo', { args: [] }))).toMatchObject({ status: 'applied' });
      expect(await header()).toEqual(['', '']);
      expect(await session.submit(command(session, 4, 'redo', { args: [] }))).toMatchObject({ status: 'applied' });
      expect(await session.submit(command(session, 5, 'applyOps', {
        args: [[{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]],
      } as never))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false,
        result: { failure: { code: 'unsupported', cause: 'table' } } });
      expect(await session.submit(command(session, 6, 'applyOps', {
        args: [[{ type: 'addTable', sheet: 0, range: { start: { row: 0, col: 24 }, end: { row: 2, col: 25 } },
          name: 'Other', header_row: true, totals_row: false }]],
      } as never))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
      expect(await header()).toEqual(['Column1', 'Column2']);
    } finally { await session.dispose(); }
  });

  test('mixed structure batches respect request size and worker admission', async () => {
    const session = await createTestWorkbookSession(bytes);
    const handle = wasm.openWorkbook(bytes);
    try {
      const request = { expectVersion: session.confirmedBasis.version,
        steps: [{ op: 'addSheet' as const, name: 'x'.repeat(17 * 1024 * 1024) }, { op: 'addSheet' as const }] };
      for (const route of [handle, session.call]) {
        const preview = await route.validateEdits(request);
        expect(preview).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
        expect(await route.applyEdits(request)).toEqual(preview as XlsxEditRefusal);
      }
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [request] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(session.confirmedBasis.version).toBe(request.expectVersion);
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('oversized structure and name batches report the first sole-step violation', async () => {
    const { handle, session } = await trackedSession();
    const cell = { op: 'setCellInputs', target: selected, inputs: [['edited']] } satisfies XlsxEditStep;
    const add = { op: 'addSheet' } satisfies XlsxEditStep;
    const name = { op: 'deleteDefinedName', name: 'BatchRate' } satisfies XlsxEditStep;
    try {
      for (const [seq, steps, stepIndex, kind] of [
        [1, Array<XlsxEditStep>(129).fill(add), 0, 'structure'],
        [2, [...Array<XlsxEditStep>(128).fill(cell), add], 128, 'structure'],
        [3, [...Array<XlsxEditStep>(128).fill(cell), name], 128, 'defined-name'],
      ] as const) {
        const request = { expectVersion: handle.version(), steps };
        const preview = handle.validateEdits(request);
        expect(preview).toMatchObject({ ok: false, failure: { code: 'invalid-step', stepIndex,
          message: `a ${kind} edit must be the only step in its request` } });
        expect(handle.applyEdits(request)).toEqual(preview as XlsxEditRefusal);
        expect(await session.call.validateEdits(request)).toEqual(preview);
        expect(await session.submit(command(session, seq, 'applyEdits', { args: [request] })))
          .toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false, result: preview });
      }
    } finally { await session.dispose(); }
  });

  test('oversized defined-name batches retain command admission refusal', async () => {
    const { handle, session } = await trackedSession();
    try {
      const request: XlsxEditRequest = { expectVersion: handle.version(), steps: [
        { op: 'deleteDefinedName', name: 'x'.repeat(17 * 1024 * 1024) },
      ] };
      const preview = handle.validateEdits(request);
      expect(preview).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
      expect(handle.applyEdits(request)).toEqual(preview as XlsxEditRefusal);
      expect(await session.call.validateEdits(request)).toEqual(preview);
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [request] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      await session.submit(command(session, 2, 'setReadOnly', { readOnly: true }));
      const readOnly = await session.submit(command(session, 3, 'applyEdits', { args: [{ ...request, steps: [
        { op: 'deleteDefinedName', name: 'BatchRate' },
      ] }] }));
      expect(readOnly).toMatchObject({ status: 'refused', reason: 'read-only', committed: false });
      expect(readOnly.result).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('copied edit steps match legacy formula paste, changed cells, and undo', async () => {
    const zip = await JSZip.loadAsync(plainBytes);
    const part = 'xl/worksheets/sheet1.xml';
    const xml = await zip.file(part)!.async('string');
    zip.file(part, xml.replace('</row>', '<c r="D1" t="str"><f>"a&#1;b"&amp;A1</f><v>x</v></c></row>' +
      '<row r="2"><c r="B2"><v>7</v></c></row>'));
    const source = await zip.generateAsync({ type: 'uint8array' });
    const handle = wasm.openWorkbook(source);
    const legacy = wasm.openWorkbook(source);
    const session = await createTestWorkbookSession(source);
    const read = async (route: Pick<wasm.WorkbookHandle, 'readCells'> | Pick<WorkbookSession['call'], 'readCells'>,
      target: XlsxRangeTarget) => {
      const read = await route.readCells({ ranges: [target] });
      if (!read.ok) throw new Error(read.failure.message);
      return read.ranges[0].cells.map((row) => row.map(({ a1, formula, value }) => ({ a1, formula, value })));
    };
    try {
      const add = { type: 'addSheet', index: 0, name: 'Front' } as const;
      const textFormat = { type: 'custom', pattern: '@' } as const;
      for (const route of [handle, legacy]) {
        route.applyOps([add]);
        route.setNumberFormat(1, 'F2', textFormat);
      }
      let seq = 0;
      expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[add]] })))
        .toMatchObject({ status: 'applied', committed: true });
      const [front, data] = session.state.sheets;
      expect(front.id).toBe('command-sheet:2');
      expect(data.id).toBe('sheet:0');
      const textTarget = { ...selected, range: { kind: 'a1' as const, a1: 'F2' } };
      expect(await session.submit(command(session, ++seq, 'setNumberFormat', {
        args: [1, 'F2', textFormat], target: textTarget,
      }))).toMatchObject({ status: 'applied', committed: true });

      const opened = legacy.cell(1, 0, 3).input;
      expect(opened).toBe('="a\u0001b"&A1');
      const cases: {
        inputs: string[][];
        expected: (string | null)[][];
        from?: { a1: string; row: number; col: number };
        targetA1?: string;
        targetRow?: number;
        targetCol?: number;
        inputOnly?: boolean;
        crossSheet?: boolean;
      }[] = [
        { inputs: [['=A1']], expected: [['B2']] },
        { inputs: [['=$A$1']], expected: [['$A$1']] },
        { inputs: [['=A$1+$A1']], expected: [['B$1+$A2']] },
        { inputs: [['=SUM(A:A,1:1)']], expected: [['SUM(B:B,2:2)']] },
        { inputs: [['=Other!A1']], expected: [['Other!B2']] },
        { inputs: [['=A1']], expected: [['#REF!']], from: { a1: 'G4', row: 3, col: 6 } },
        { inputs: [['=C3', '=$A$1'], ['=C$3+$C3', '=A1'], ['=Other!C3', '=D4']],
          expected: [['B2', '$A$1'], ['B$3+$C2', '#REF!'], ['Other!B2', 'C3']],
          from: { a1: 'G4', row: 3, col: 6 }, targetA1: 'F3:G5' },
        { inputs: [['=A1', 'plain A1'], ["'=A1", '=A2']], expected: [['B2', null], [null, 'B3']],
          targetA1: 'F3:G4', inputOnly: true },
        { inputs: [['=A1'], ['plain']], expected: [['#REF!'], [null]],
          from: { a1: 'A1048576', row: 1_048_575, col: 0 },
          targetA1: 'B1:B2', targetRow: 0, targetCol: 1, inputOnly: true },
        { inputs: [[opened]], expected: [['"a\u0001b"&C3']], from: { a1: 'D1', row: 0, col: 3 } },
        { inputs: [['=A1+1']], expected: [['B2+1']], crossSheet: true },
        { inputs: [['=A1']], expected: [[null]], from: { a1: 'E1', row: 0, col: 4 },
          targetA1: 'F2', targetRow: 1, inputOnly: true },
      ];
      for (const item of cases) {
        const from = item.from ?? { a1: 'E2', row: 1, col: 4 };
        const row = item.targetRow ?? 2;
        const col = item.targetCol ?? 5;
        const workerTarget = { sheetId: data.id, range: { kind: 'a1' as const, a1: item.targetA1 ?? 'F3' } };
        const localTarget = { ...workerTarget, sheetId: 'sheet:1' };
        const before = await read(legacy, localTarget);
        for (const op of item.inputOnly ? ['setCellInputs'] : ['setCellInputs', 'setFormulas']) {
          expect(legacy.editCells(1, item.inputs.flatMap((inputs, r) => inputs.map((input, c) => ({
            row: row + r, col: col + c, input, copyFrom: { row: from.row + r, col: from.col + c },
          })))).applied).toBe(true);
          const pasted = await read(legacy, localTarget);
          expect(pasted.map((cells) => cells.map(({ formula }) => formula))).toEqual(item.expected);
          if (item.targetA1 === 'F2') expect(pasted[0][0].value).toEqual({ kind: 'text', value: '=B2' });
          const changed = pasted.flatMap((cells, r) => cells.flatMap((cell, c) =>
            JSON.stringify(cell) === JSON.stringify(before[r][c]) ? [] : [{ a1: cell.a1, row: row + r, col: col + c }]));
          const operation = op === 'setCellInputs' ? { op, inputs: item.inputs } as const
            : { op: 'setFormulas', formulas: item.inputs.map((cells) => cells.map((input) => input.slice(1))) } as const;
          const local = { expectVersion: handle.version(), steps: [{
            ...operation, target: localTarget, copyFrom: { ...from, sheetId: item.crossSheet ? 'sheet:0' : 'sheet:1' },
          }] };
          const worker = { expectVersion: await session.call.version(), steps: [{
            ...operation, target: workerTarget, copyFrom: { ...from, sheetId: item.crossSheet ? front.id : data.id },
          }] };
          expect(handle.validateEdits(local)).toMatchObject({ ok: true, wouldApply: true });
          expect(await session.call.validateEdits(worker)).toMatchObject({ ok: true, wouldApply: true });
          expect(handle.applyEdits(local)).toMatchObject({ ok: true, applied: true, receipts: [{
            target: localTarget, changedCells: changed.map((cell) => ({ ...cell, sheetId: localTarget.sheetId })),
          }] });
          expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [worker] })))
            .toMatchObject({ status: 'applied', result: { ok: true, applied: true, receipts: [{
              target: workerTarget, changedCells: changed.map((cell) => ({ ...cell, sheetId: workerTarget.sheetId })),
            }] } });
          expect(await read(handle, localTarget)).toEqual(pasted);
          expect(await read(session.call, workerTarget)).toEqual(pasted);

          expect(legacy.undo().applied).toBe(true);
          expect(handle.undo().applied).toBe(true);
          expect(await session.submit(command(session, ++seq, 'undo', { args: [] })))
            .toMatchObject({ status: 'applied', committed: true });
          expect(await read(legacy, localTarget)).toEqual(before);
          expect(await read(handle, localTarget)).toEqual(before);
          expect(await read(session.call, workerTarget)).toEqual(before);
        }
      }
      const copyFrom = { sheetId: 'sheet:2', a1: 'A1', row: 0, col: 0 };
      const missing = { expectVersion: await session.call.version(), steps: [
        { op: 'setFormulas', target: textTarget, formulas: [['A1']], copyFrom },
      ] } satisfies XlsxEditRequest;
      const preview = await session.call.validateEdits(missing);
      expect(preview).toMatchObject({ ok: false, failure: { code: 'missing-target', stepIndex: 0,
        message: 'no sheet has the id "sheet:2"', target: { sheetId: copyFrom.sheetId } } });
      expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [missing] })))
        .toMatchObject({ status: 'refused', result: preview });
    } finally { handle.dispose(); legacy.dispose(); await session.dispose(); }
  });

  test('copied edit steps share per-step refusals between validation and apply', async () => {
    const handle = wasm.openWorkbook(protectedBytes);
    const session = await createTestWorkbookSession(protectedBytes);
    try {
      const target = { ...selected, range: { kind: 'a1' as const, a1: 'B1' } };
      const copyFrom = { sheetId: 'sheet:0', a1: 'A1', row: 0, col: 0 };
      const step = { op: 'setCellInputs', target, inputs: [['=A1']], copyFrom } satisfies XlsxEditStep;
      const requests: { step: XlsxEditStep; code: string; message?: string }[] = [
        { step: { ...step, copyFrom: { ...copyFrom, sheetId: 'missing-sheet' } }, code: 'missing-target' },
        { step: { ...step, copyFrom: { ...copyFrom, row: -1 } }, code: 'invalid-step' },
        { step: { ...step, copyFrom: { ...copyFrom, a1: 'B1' } }, code: 'invalid-step' },
        { step: { ...step, target: { ...target, range: { kind: 'a1', a1: 'B1:B2' } }, inputs: [['plain'], ['=A1']],
          copyFrom: { ...copyFrom, a1: 'A1048576', row: 1_048_575 } }, code: 'invalid-step' },
        { step: { op: 'setFormulas', target, formulas: [['ZZ99999+'.repeat(4095) + '1']], copyFrom },
          code: 'invalid-step', message: 'exceeds the formula length limit' },
        { step: { ...step, target: selected }, code: 'locked-target' },
      ];
      const localVersion = handle.version();
      const workerVersion = await session.call.version();
      for (const { step, code, message } of requests) {
        const local = { expectVersion: localVersion, steps: [step] };
        const worker = { ...local, expectVersion: workerVersion };
        const failure = {
          code, stepIndex: 0, ...(message === undefined ? {} : { message: expect.stringContaining(message) }),
        };
        const preview = handle.validateEdits(local);
        expect(preview).toMatchObject({ ok: false, failure });
        expect(handle.applyEdits(local)).toEqual(preview as XlsxEditRefusal);
        const workerPreview = await session.call.validateEdits(worker);
        expect(workerPreview).toMatchObject({ ok: false, failure });
        expect(await session.call.applyEdits(worker)).toEqual(workerPreview as XlsxEditRefusal);
      }
      const extra = { op: 'setCellValues' as const, target, values: [[{ kind: 'empty' as const }]], copyFrom };
      const malformed = (expectVersion: string): XlsxEditRequest => ({
        expectVersion, steps: [extra],
      });
      const unknown = /unknown field `copyFrom`/;
      expect(() => handle.validateEdits(malformed(localVersion))).toThrow(unknown);
      expect(() => handle.applyEdits(malformed(localVersion))).toThrow(unknown);
      await expect(session.call.validateEdits(malformed(workerVersion))).rejects.toThrow(unknown);
      await expect(session.call.applyEdits(malformed(workerVersion))).rejects.toThrow(unknown);
      let seq = 0;
      for (const { step, code } of requests) {
        const request = { expectVersion: workerVersion, steps: [step] };
        const preview = await session.call.validateEdits(request);
        expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [request] })))
          .toMatchObject({ status: 'refused', reason: code, result: preview });
      }
      expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [malformed('stale')] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-command' });
      const stale = { expectVersion: 'stale', steps: [requests[0].step] };
      const mixed = { ...stale, steps: [...stale.steps, { op: 'addSheet' as const }] };
      for (const [request, failure] of [
        [stale, { code: 'stale-version' }], [mixed, { code: 'invalid-step', stepIndex: 1 }],
      ] as const) {
        const local = handle.validateEdits(request);
        expect(local).toMatchObject({ ok: false, failure });
        expect(handle.applyEdits(request)).toEqual(local as XlsxEditRefusal);
        const preview = await session.call.validateEdits(request);
        expect(preview).toMatchObject({ ok: false, failure });
        expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [request] })))
          .toMatchObject({ status: 'refused', result: preview });
      }
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('direct worker copied edits use the catalog returned by direct structure edits', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      const added = await session.call.applyEdits({
        expectVersion: await session.call.version(), steps: [{ op: 'addSheet', index: 0, name: 'Front' }],
      });
      if (!added.ok) throw new Error(added.failure.message);
      const sheetId = added.receipts[0].sheetId;
      if (!sheetId) throw new Error('Expected the added sheet ID');
      const target = { ...selected, range: { kind: 'a1' as const, a1: 'B2' } };
      const request = { expectVersion: added.version, steps: [
        { op: 'setCellInputs', target, inputs: [['=A2+$A$1']], copyFrom: { sheetId, row: 0, col: 0, a1: 'A1' } },
      ] } satisfies XlsxEditRequest;
      expect(await session.call.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
      expect(await session.call.applyEdits(request)).toMatchObject({ ok: true, applied: true, receipts: [{
        target, changedCells: [{ sheetId: target.sheetId, row: 1, col: 1, a1: 'B2' }],
      }] });
      expect((await session.call.cellInputs(1, 'B2')).cells[0][0].input).toBe('=B3+$A$1');
    } finally { await session.dispose(); }
  });

  const paintCases = [
    { name: 'one cell over a range', source: 'A1', target: 'D4:F4' },
    { name: 'two by two clipped to three by five', source: 'A1:B2', target: 'D4:H6' },
    { name: 'larger source', source: 'A1:B2', target: 'D4' },
    { name: 'overlapping ranges', source: 'A1:B2', target: 'B1:C2' },
    { name: 'merged followers', source: 'A1', target: 'J2:K2' },
    { name: 'array fill cells', source: 'A1', target: 'J4:K4' },
    { name: 'protected source across an inserted sheet', source: 'A1', target: 'D4', crossSheet: true },
    { name: 'empty cells with row and column styles', source: 'L8:M9', target: 'D10:E11', inherited: true },
    { name: 'custom number format and protection flags', source: 'A1', target: 'D4:E4', fullStyle: true },
    { name: 'table header', source: 'A1', target: 'O1' },
    { name: 'locked cell with formatting permission', source: 'A1', target: 'B1', protectedTarget: true },
    { name: 'precision as displayed', source: 'A1', target: 'D4:E4', rounded: true },
    { name: 'precision as displayed on an array follower', source: 'A1', target: 'K4', roundedFollower: true },
    { name: 'no-op', source: 'A1', target: 'A1', noop: true },
  ];
  for (const item of paintCases) {
    test(`applyFormat matches legacy paint for ${item.name}`, async () => {
      const fixture = await formatPaintBytes(!(item.rounded || item.roundedFollower), item.protectedTarget);
      const legacy = wasm.openWorkbook(fixture);
      const local = wasm.openWorkbook(fixture);
      const { session, handle: worker } = await trackedSession(undefined, fixture);
      let seq = 0;
      try {
        if (item.crossSheet) {
          const add = { type: 'addSheet', index: 0, name: 'Front' } as const;
          legacy.applyOps([add]);
          local.applyOps([add]);
          expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[add]] })))
            .toMatchObject({ status: 'applied', committed: true });
        }
        const sheet = item.crossSheet || item.protectedTarget ? 1 : 0;
        const sourceSheet = item.crossSheet ? 2 : 0;
        const target = a1Target(`sheet:${sheet}`, item.target);
        const source = a1Target(`sheet:${sourceSheet}`, item.source);
        const workerTarget = a1Target(session.state.sheets[sheet].id, item.target);
        const workerSource = a1Target(session.state.sheets[sourceSheet].id, item.source);
        const snapshot = async (route: Pick<wasm.WorkbookHandle, 'captureFormat' | 'readCells'> | WorkbookSession['call'],
          range: XlsxRangeTarget) => {
          const ranges = item.roundedFollower ? [range, a1Target(range.sheetId, 'M4')] : [range];
          const read = await route.readCells({ ranges });
          if (!read.ok) throw new Error(read.failure.message);
          return {
            style: await route.captureFormat(sheet, item.target), cells: read.ranges[0].cells,
            dependent: read.ranges[1]?.cells[0][0],
          };
        };
        const request = (expectVersion: string, destination: XlsxRangeTarget, origin: XlsxRangeTarget): XlsxEditRequest =>
          ({ expectVersion, steps: [{ op: 'applyFormat', target: destination, source: origin }] });
        const before = await snapshot(legacy, target);
        expect(await snapshot(local, target)).toEqual(before);
        expect(await snapshot(session.call, workerTarget)).toEqual(before);
        const histories = [legacy, local, worker].map((route) => route.historyState());
        const applied = !item.noop;
        const format = legacy.captureFormat(sourceSheet, item.source);
        if (item.inherited) expect(format.sourceStyles).toEqual([2, 2, 3, null]);
        if (item.fullStyle) expect(format.formats).toMatchObject([{
          font: { bold: true }, border: { bottom: { style: 'Thin' } }, alignment: { h: 'Center' },
          numberFormat: { kind: 'custom', pattern: '0.00' }, protection: { locked: false, hidden: true },
          xfId: 1, quotePrefix: true,
        }]);
        expect(legacy.applyFormat(sheet, item.target, format).applied).toBe(applied);
        const painted = await snapshot(legacy, target);
        const changedCells = painted.cells.flat().flatMap(({ a1 }, index) =>
          before.style.sourceStyles?.[index] === painted.style.sourceStyles?.[index] ? [] : [a1]);
        expect(changedCells.length > 0).toBe(applied);
        const values = (cells: typeof painted.cells) => cells.flat().map(({ value, formula }) => ({ value, formula }));
        if (item.rounded) {
          expect(painted.cells[0][1]).toMatchObject({ formula: 'D4*2', value: { kind: 'number', value: 2.47 } });
        } else if (item.roundedFollower) {
          expect(painted.cells[0][0].value).toEqual({ kind: 'number', value: 2.12 });
          expect(painted.dependent).toMatchObject({ formula: 'K4*2', value: { kind: 'number', value: 4.24 } });
        } else expect(values(painted.cells)).toEqual(values(before.cells));

        const localRequest = request(local.version(), target, source);
        const workerRequest = request(await session.call.version(), workerTarget, workerSource);
        const preview = { ok: true, wouldApply: applied, previews: [{ changedCellCount: changedCells.length }] };
        expect(local.validateEdits(localRequest)).toMatchObject(preview);
        expect(await session.call.validateEdits(workerRequest)).toMatchObject(preview);
        const checkReceipt = (result: XlsxEditResult, destination: XlsxRangeTarget) => {
          if (!result.ok) throw new Error(result.failure.message);
          expect(result.applied).toBe(applied);
          expect(result.receipts).toHaveLength(1);
          expect(result.receipts[0]).toMatchObject({ target: destination, changed: applied });
          expect(result.receipts[0].changedCells.map(({ a1, sheetId }) => ({ a1, sheetId })))
            .toEqual(changedCells.map((a1) => ({ a1, sheetId: destination.sheetId })));
        };
        checkReceipt(local.applyEdits(localRequest), target);
        const ack = await session.submit(command(session, ++seq, 'applyEdits', { args: [workerRequest] }));
        expect(ack).toMatchObject({ status: applied ? 'applied' : 'noop', committed: applied });
        checkReceipt(ack.result as XlsxEditResult, workerTarget);
        expect(await snapshot(local, target)).toEqual(painted);
        expect(await snapshot(session.call, workerTarget)).toEqual(painted);
        for (const [index, route] of [legacy, local, worker].entries()) {
          expect(route.historyState().undoDepth).toBe(histories[index].undoDepth + Number(applied));
        }

        if (applied) {
          for (const action of ['undo', 'redo'] as const) {
            expect(legacy[action]().applied).toBe(true);
            expect(local[action]().applied).toBe(true);
            expect(await session.submit(command(session, ++seq, action, { args: [] })))
              .toMatchObject({ status: 'applied', committed: true });
            const expected = action === 'undo' ? before : painted;
            expect(await snapshot(legacy, target)).toEqual(expected);
            expect(await snapshot(local, target)).toEqual(expected);
            expect(await snapshot(session.call, workerTarget)).toEqual(expected);
          }
        }
      } finally { legacy.dispose(); local.dispose(); await session.dispose(); }
    });
  }

  const fillCases = [
    { name: 'down', from: 'A1:B1', to: 'A1:B3', changed: ['A2', 'B2', 'A3', 'B3'] },
    { name: 'right', from: 'A1:B1', to: 'A1:E1', changed: ['C1', 'D1', 'E1'] },
    { name: 'both directions', from: 'A1:B2', to: 'A1:D4',
      changed: ['C1', 'D1', 'C2', 'D2', 'A3', 'B3', 'C3', 'D3', 'A4', 'B4', 'C4', 'D4'] },
    { name: 'one row over a larger block after inserting a sheet', from: 'A1:C1', to: 'A1:E3',
      changed: ['D1', 'E1', 'A2', 'B2', 'C2', 'D2', 'E2', 'A3', 'B3', 'C3', 'D3', 'E3'], insertSheet: true },
    { name: 'row and column styles on blanks', from: 'L8:M9', to: 'L8:M11', changed: ['L10', 'M10', 'L11'] },
    { name: 'a plain blank over a column style', from: 'K8:K9', to: 'K8:L9', changed: ['L8', 'L9'] },
    { name: 'an already pinned plain blank', from: 'K9', to: 'K9:L9', changed: [], pinPlain: true },
    { name: 'an unchanged extension', from: 'P6', to: 'P6:Q7', changed: [] },
    { name: 'identical ranges', from: 'A1:B1', to: 'A1:B1', changed: [] },
  ];
  for (const { name, from, to, changed, insertSheet, pinPlain } of fillCases) {
    test(`fillRange edit matches legacy fill ${name}`, async () => {
      const fixture = await fillEditBytes();
      const legacy = wasm.openWorkbook(fixture);
      const local = wasm.openWorkbook(fixture);
      const { session, handle: worker } = await trackedSession(undefined, fixture);
      let seq = 0;
      try {
        if (insertSheet) {
          const add = { type: 'addSheet', index: 0, name: 'Front' } as const;
          legacy.applyOps([add]);
          local.applyOps([add]);
          expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[add]] })))
            .toMatchObject({ status: 'applied', committed: true });
        }
        const sheet = Number(!!insertSheet);
        if (pinPlain) {
          expect(legacy.fillRange(sheet, from, to).applied).toBe(true);
          expect(local.fillRange(sheet, from, to).applied).toBe(true);
          expect(await session.submit(command(session, ++seq, 'fillRange', { args: [sheet, from, to] })))
            .toMatchObject({ status: 'applied', committed: true });
        }
        const sheetId = `sheet:${sheet}`;
        const workerSheetId = session.state.sheets[sheet].id;
        const request = (expectVersion: string, id: string): XlsxEditRequest => ({
          expectVersion, steps: [{ op: 'fillRange', source: a1Target(id, from), target: a1Target(id, to) }],
        });
        const snapshot = async (route: Pick<wasm.WorkbookHandle, 'captureFormat' | 'readCells'> | WorkbookSession['call'],
          id: string) => {
          const read = await route.readCells({ ranges: [a1Target(id, to)] });
          if (!read.ok) throw new Error(read.failure.message);
          return { cells: read.ranges[0].cells, style: await route.captureFormat(sheet, to) };
        };
        const before = await snapshot(legacy, sheetId);
        const depths = [legacy, local, worker].map((route) => route.historyState().undoDepth);
        const applied = changed.length > 0;
        expect(legacy.fillRange(sheet, from, to).applied).toBe(applied);
        const filled = await snapshot(legacy, sheetId);
        if (name === 'both directions') {
          expect(filled.cells[2][3]).toMatchObject({
            formula: 'C3+C$1+$A3+$A$1', value: { kind: 'number', value: 36 },
          });
        }

        const localRequest = request(local.version(), sheetId);
        const workerRequest = request(await session.call.version(), workerSheetId);
        const preview = { ok: true, wouldApply: applied, previews: [{ changedCellCount: changed.length }] };
        expect(local.validateEdits(localRequest)).toMatchObject(preview);
        expect(await session.call.validateEdits(workerRequest)).toMatchObject(preview);
        const checkReceipt = (result: XlsxEditResult, id: string) => {
          if (!result.ok) throw new Error(result.failure.message);
          expect(result.applied).toBe(applied);
          expect(result.receipts).toHaveLength(1);
          expect(result.receipts[0]).toMatchObject({ changed: applied, target: a1Target(id, to) });
          expect(result.receipts[0].changedCells.map(({ a1, sheetId }) => ({ a1, sheetId })))
            .toEqual(changed.map((a1) => ({ a1, sheetId: id })));
        };
        checkReceipt(local.applyEdits(localRequest), sheetId);
        const ack = await session.submit(command(session, ++seq, 'applyEdits', { args: [workerRequest] }));
        expect(ack).toMatchObject({ status: applied ? 'applied' : 'noop', committed: applied });
        checkReceipt(ack.result as XlsxEditResult, workerSheetId);
        if (!applied) {
          expect(local.version()).toBe(localRequest.expectVersion);
          expect(await session.call.version()).toBe(workerRequest.expectVersion);
        }
        expect(await snapshot(local, sheetId)).toEqual(filled);
        expect(await snapshot(session.call, workerSheetId)).toEqual(filled);
        expect([legacy, local, worker].map((route) => route.historyState().undoDepth))
          .toEqual(depths.map((depth) => depth + Number(applied)));

        if (applied) {
          for (const action of ['undo', 'redo'] as const) {
            expect(legacy[action]().applied).toBe(true);
            expect(local[action]().applied).toBe(true);
            expect(await session.submit(command(session, ++seq, action, { args: [] })))
              .toMatchObject({ status: 'applied', committed: true });
            const expected = action === 'undo' ? before : filled;
            expect(await snapshot(legacy, sheetId)).toEqual(expected);
            expect(await snapshot(local, sheetId)).toEqual(expected);
            expect(await snapshot(session.call, workerSheetId)).toEqual(expected);
          }
        }
      } finally { legacy.dispose(); local.dispose(); await session.dispose(); }
    });
  }

  const moveCases = [
    { name: 'down by one row', anchor: 'B3', to: 'B3', changed: ['B2', 'C2', 'F2', 'B3', 'C3', 'B4', 'C4'] },
    { name: 'right by one column', anchor: 'C2', to: 'C2:D3', changed: ['B2', 'C2', 'D2', 'F2', 'B3', 'C3', 'D3'] },
    { name: 'up by one row', anchor: 'B1', to: 'B1', changed: ['B1', 'C1', 'B2', 'C2', 'F2', 'B3', 'C3'] },
    { name: 'left by one column', anchor: 'A2', to: 'A2:B3', changed: ['A2', 'B2', 'C2', 'F2', 'A3', 'B3', 'C3'] },
    { name: 'to a disjoint range', anchor: 'D4', to: 'D4:E5', changed: ['B2', 'C2', 'F2', 'B3', 'C3', 'D4', 'E4', 'D5', 'E5'] },
    { name: 'to the same range', anchor: 'B2', to: 'B2:C3', changed: [] },
    { name: 'between empty ranges', source: 'C4:D4', anchor: 'C5', to: 'C5', changed: [] },
  ];
  for (const { name, source = 'B2:C3', anchor, to, changed } of moveCases) {
    test(`moveRange edit matches legacy move ${name}`, async () => {
      const fixture = await moveEditBytes();
      const legacy = wasm.openWorkbook(fixture);
      const local = wasm.openWorkbook(fixture);
      const { session, handle: worker } = await trackedSession(undefined, fixture);
      let seq = 0;
      try {
        const add = { type: 'addSheet', index: 0, name: 'Front' } as const;
        legacy.applyOps([add]);
        local.applyOps([add]);
        expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[add]] })))
          .toMatchObject({ status: 'applied', committed: true });
        const localIds = ['sheet:1', 'sheet:2'];
        const workerIds = session.state.sheets.slice(1).map(({ id }) => id);
        const request = (expectVersion: string, id: string): XlsxEditRequest => ({
          expectVersion, steps: [{ op: 'moveRange', source: a1Target(id, source), target: a1Target(id, to) }],
        });
        const snapshot = async (
          route: Pick<wasm.WorkbookHandle, 'captureFormat' | 'readCells'> | WorkbookSession['call'],
          ids: string[],
        ) => {
          const read = await route.readCells({ ranges: [a1Target(ids[0], 'A1:F5'), a1Target(ids[1], 'A1')] });
          if (!read.ok) throw new Error(read.failure.message);
          return {
            cells: read.ranges.map(({ cells }) => cells),
            styles: (await route.captureFormat(1, 'A1:F5')).sourceStyles,
          };
        };
        const before = await snapshot(legacy, localIds);
        const routes = [legacy, local, worker];
        const depths = routes.map((route) => route.historyState().undoDepth);
        const applied = changed.length > 0;
        expect(legacy.moveRange(1, source, anchor).applied).toBe(applied);
        const moved = await snapshot(legacy, localIds);
        if (name === 'down by one row') {
          expect(moved.cells[0][2][2]).toMatchObject({ formula: '$B$3*2', value: { kind: 'number', value: 8 } });
          expect(moved.cells[0][1][5].formula).toBe('SUM(B3:C4)');
          expect(moved.styles?.slice(7, 9)).toEqual([0, 0]);
        }
        if (name === 'up by one row') expect(moved.styles?.[13]).toBe(0);

        const localRequest = request(local.version(), localIds[0]);
        const workerRequest = request(await session.call.version(), workerIds[0]);
        const preview = { ok: true, wouldApply: applied, previews: [{ changedCellCount: changed.length + Number(applied) }] };
        expect(local.validateEdits(localRequest)).toMatchObject(preview);
        expect(await session.call.validateEdits(workerRequest)).toMatchObject(preview);
        const checkReceipt = (result: XlsxEditResult, ids: string[]) => {
          if (!result.ok) throw new Error(result.failure.message);
          expect(result.applied).toBe(applied);
          expect(result.receipts).toHaveLength(1);
          expect(result.receipts[0]).toMatchObject({ changed: applied, target: a1Target(ids[0], to) });
          const expected = changed.map((a1) => ({ a1, sheetId: ids[0] }));
          if (applied) expected.push({ a1: 'A1', sheetId: ids[1] });
          expect(result.receipts[0].changedCells.map(({ a1, sheetId }) => ({ a1, sheetId }))).toEqual(expected);
          expect(result.changedSheets).toEqual(applied ? ids : []);
        };
        checkReceipt(local.applyEdits(localRequest), localIds);
        const ack = await session.submit(command(session, ++seq, 'applyEdits', { args: [workerRequest] }));
        expect(ack).toMatchObject({ status: applied ? 'applied' : 'noop', committed: applied });
        checkReceipt(ack.result as XlsxEditResult, workerIds);
        expect(await snapshot(local, localIds)).toEqual(moved);
        expect(await snapshot(session.call, workerIds)).toEqual(moved);
        expect(routes.map((route) => route.historyState().undoDepth))
          .toEqual(depths.map((depth) => depth + Number(applied)));

        if (applied) {
          for (const action of ['undo', 'redo'] as const) {
            expect(legacy[action]().applied).toBe(true);
            expect(local[action]().applied).toBe(true);
            expect(await session.submit(command(session, ++seq, action, { args: [] })))
              .toMatchObject({ status: 'applied', committed: true });
            const expected = action === 'undo' ? before : moved;
            expect(await snapshot(legacy, localIds)).toEqual(expected);
            expect(await snapshot(local, localIds)).toEqual(expected);
            expect(await snapshot(session.call, workerIds)).toEqual(expected);
          }
        } else {
          expect(local.version()).toBe(localRequest.expectVersion);
          expect(await session.call.version()).toBe(workerRequest.expectVersion);
        }
      } finally { legacy.dispose(); local.dispose(); await session.dispose(); }
    });
  }

  test('moveRange edit validation and application agree on refusals', async () => {
    const move = (from = 'A1', to = 'A2', sourceId = 'sheet:0', targetId = 'sheet:0'): XlsxEditStep =>
      ({ op: 'moveRange', source: a1Target(sourceId, from), target: a1Target(targetId, to) });
    const namedZip = await JSZip.loadAsync(plainBytes);
    const workbookXml = await namedZip.file('xl/workbook.xml')!.async('string');
    namedZip.file('xl/workbook.xml', workbookXml.replace('</workbook>',
      '<definedNames><definedName name="Origin">Data!$A$1</definedName></definedNames></workbook>'));
    const namedBytes = await namedZip.generateAsync({ type: 'uint8array' });
    const indirectZip = await JSZip.loadAsync(plainBytes);
    const sheetXml = await indirectZip.file('xl/worksheets/sheet1.xml')!.async('string');
    indirectZip.file('xl/worksheets/sheet1.xml', sheetXml.replace('A1*2', 'INDIRECT("A1")*2'));
    const indirectBytes = await indirectZip.generateAsync({ type: 'uint8array' });
    const featureZip = await JSZip.loadAsync(await formatPaintBytes());
    const otherXml = await featureZip.file('xl/worksheets/sheet2.xml')!.async('string');
    featureZip.file('xl/worksheets/sheet2.xml', otherXml.replace(/<sheetProtection [^>]+\/>/, ''));
    const featureBytes = await featureZip.generateAsync({ type: 'uint8array' });
    const cases: {
      fixture: Uint8Array;
      steps: XlsxEditStep[];
      history?: XlsxEditRequest['history'];
      code: string;
      message?: string;
    }[] = [
      { fixture: plainBytes, steps: [move(), { op: 'patchStyle', target: a1Target('sheet:0', 'C1'), patch: { bold: true } }],
        code: 'invalid-step' },
      { fixture: plainBytes, steps: [move()], history: 'none', code: 'invalid-step' },
      { fixture: plainBytes, steps: [move('A1', 'A2', 'sheet:0', 'sheet:1')], code: 'invalid-step' },
      { fixture: plainBytes, steps: [move('A1', 'A2', 'missing')], code: 'missing-target' },
      { fixture: plainBytes, steps: [move('A1:B1', 'A2:A3')], code: 'invalid-step' },
      { fixture: plainBytes, steps: [move('A1:B1', 'XFD1')], code: 'invalid-step' },
      { fixture: plainBytes, steps: [move('A1:A100001', 'B1')], code: 'limit-exceeded' },
      { fixture: featureBytes, steps: [move('J2:K2', 'A6')], code: 'unsupported', message: 'range move cannot safely preserve merged cells' },
      { fixture: featureBytes, steps: [move('O1', 'A6')], code: 'unsupported', message: 'range move cannot safely preserve Excel tables' },
      { fixture: namedBytes, steps: [move()], code: 'unsupported', message: 'range move cannot safely preserve defined names' },
      { fixture: bytes, steps: [move()], code: 'unsupported' },
      { fixture: indirectBytes, steps: [move()], code: 'unsupported', message: 'range move cannot safely preserve dynamic formula references' },
      { fixture: protectedBytes, steps: [move('B1', 'A1')], code: 'locked-target', message: 'A1 is locked on protected sheet "Protected"' },
      { fixture: protectedBytes, steps: [move('A1:A60000', 'B1')], code: 'locked-target', message: 'A1 is locked on protected sheet "Protected"' },
      { fixture: featureBytes, steps: [{ ...move('J2:K2', 'A6'), expect: { cells: [[{ displayText: 'wrong' }]] } }],
        code: 'content-mismatch', message: 'the display text of A6 does not match its guard' },
    ];
    for (const { fixture, steps, history, code, message } of cases) {
      const local = wasm.openWorkbook(fixture);
      const session = await createTestWorkbookSession(fixture);
      try {
        const localRequest = { expectVersion: local.version(), steps, history };
        const workerRequest = { ...localRequest, expectVersion: await session.call.version() };
        const refusal = { ok: false, failure: { code, ...(message === undefined ? {} : { message }) } };
        const preview = local.validateEdits(localRequest);
        const workerPreview = await session.call.validateEdits(workerRequest);
        expect(preview).toMatchObject(refusal);
        expect(workerPreview).toMatchObject(refusal);
        expect(local.applyEdits(localRequest)).toEqual(preview as XlsxEditRefusal);
        expect(await session.call.applyEdits(workerRequest)).toEqual(workerPreview as XlsxEditRefusal);
        expect(await session.submit(command(session, 1, 'applyEdits', { args: [workerRequest] })))
          .toMatchObject({ status: 'refused', reason: code, committed: false, result: workerPreview });
        expect(local.version()).toBe(localRequest.expectVersion);
        expect(await session.call.version()).toBe(workerRequest.expectVersion);
      } finally { local.dispose(); await session.dispose(); }
    }
  });

  test('worker copyRange translates both sheet ids and shifts each tile after inserting a sheet', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      const added = await session.call.applyEdits({
        expectVersion: await session.call.version(), steps: [{ op: 'addSheet', index: 0, name: 'Front' }],
      });
      if (!added.ok) throw new Error(added.failure.message);
      const source = a1Target('sheet:0', 'A1:B1');
      const target = a1Target('sheet:1', 'A3:B4');
      const request: XlsxEditRequest = { expectVersion: added.version, steps: [{
        op: 'copyRange', source, target, expect: { sourceInputs: [['1', '=A1*2']] },
      }] };
      expect(await session.call.validateEdits(request)).toMatchObject({
        ok: true, wouldApply: true, previews: [{ target, changedCellCount: 4 }],
      });
      expect(await session.call.applyEdits(request)).toMatchObject({ ok: true, applied: true, changedSheets: ['sheet:1'] });
      expect((await session.call.cellInputs(2, 'A3:B4')).cells.map((row) => row.map(({ input }) => input)))
        .toEqual([['1', '=A3*2'], ['1', '=A4*2']]);
    } finally { await session.dispose(); }
  });

  const pasteArea = (row: number, col: number, right = col, bottom = row) => ({
    sheetId: 'sheet:0', range: { kind: 'rowCol' as const, start: { row, col }, end: { row: bottom, col: right } },
  });
  const copy = { op: 'copyRange' as const, source: pasteArea(0, 0, 1), target: pasteArea(3, 0, 1, 4) };
  const copied = [['1', '=A1*2']];

  type Book = wasm.WorkbookHandle;
  const merge = (top: number, left: number, bottom: number, right: number) => ({ type: 'mergeCells' as const, sheet: 0,
    range: { start: { row: top, col: left }, end: { row: bottom, col: right } } });
  const block = { op: 'copyRange' as const, source: pasteArea(0, 3, 4, 1), target: pasteArea(4, 3, 4, 5) };
  const mergedBook = (before?: (book: Book) => void, file = plainBytes) => {
    const book = wasm.openWorkbook(file);
    try {
      book.editCell(0, 0, 3, 'Title');
      book.patchRangeStyle(0, 'D1', { bold: true });
      book.applyOps([merge(0, 3, 1, 4)]);
      before?.(book);
      return book.save();
    } finally { book.dispose(); }
  };
  for (const { name, before, between, merges = [], inputs = ['Title', '', '', ''], bold = 'D5' } of [
    { name: 'brings its block', merges: ['4,3:5,4'] },
    { name: 'goes over a merged cell of its size', before: (book) => book.applyOps([merge(4, 3, 5, 4)]), merges: ['4,3:5,4'] },
    { name: 'keeps what its block would cover', before: (book) => book.editCell(0, 5, 4, 'stay'), inputs: ['Title', '', '', 'stay'] },
    { name: 'keeps a merge that its block would cut', before: (book) => book.applyOps([merge(5, 4, 5, 5)]), merges: ['5,4:5,5'] },
    { name: 'is one cell once it was split', between: (book) => {
      book.applyOps([{ type: 'unmergeCells', sheet: 0, range: { start: { row: 0, col: 3 }, end: { row: 1, col: 4 } } }]);
      book.editCell(0, 1, 4, 'other');
    } },
    { name: 'leaves the formats beside it alone once it was split', before: (book) => book.patchRangeStyle(0, 'E6', { bold: true }),
      between: (book) => {
        book.applyOps([{ type: 'unmergeCells', sheet: 0, range: { start: { row: 0, col: 3 }, end: { row: 1, col: 4 } } }]);
      }, bold: 'E6' },
    { name: 'is one cell once its block has grown', between: (book) => {
      book.applyOps([{ type: 'unmergeCells', sheet: 0, range: { start: { row: 0, col: 3 }, end: { row: 1, col: 4 } } },
        merge(0, 3, 2, 5)]);
    } },
  ] as { name: string; before?: (book: Book) => void; between?: (book: Book) => void; merges?: string[]; inputs?: string[]; bold?: string }[]) {
    test(`a copied merged cell ${name}`, async () => {
      const { handle, session } = await trackedSession(undefined, mergedBook(before));
      try {
        const expectVersion = handle.version();
        between?.(handle);
        const depth = handle.historyState().undoDepth;
        const at = handle.mergedRanges(0, 'D5:F8');
        expect(await session.submit(command(session, 1, 'applyEdits', { fallbackInputs: [['Title']],
          args: [{ expectVersion, steps: [block] }] }))).toMatchObject({ status: 'applied', committed: true });
        expect(handle.mergedRanges(0, 'D5:F8').map(({ start, end }) => `${start.row},${start.col}:${end.row},${end.col}`))
          .toEqual(merges);
        expect(handle.rangeCells(0, 'D5:E6').flat().map(({ input }) => input)).toEqual(inputs);
        for (const cell of ['D5', bold]) expect(handle.selectionFormatting(0, cell).bold).toBe(true);
        expect(handle.historyState().undoDepth).toBe(depth + 1);
        await session.submit(command(session, 2, 'undo', { args: [] }));
        expect(handle.cell(0, 4, 3).input).toBe('');
        expect(handle.mergedRanges(0, 'D5:F8')).toEqual(at);
      } finally { await session.dispose(); }
    });
  }

  test('a refused paste of a merged cell writes its text and leaves the other cells alone', async () => {
    const { handle, session } = await trackedSession(undefined, mergedBook((book) => book.editCell(0, 5, 4, 'stay')));
    try {
      const expectVersion = handle.version();
      handle.editCell(0, 0, 3, 'changed');
      expect(await session.submit(command(session, 1, 'applyEdits', { fallbackInputs: [['Title']],
        args: [{ expectVersion, steps: [block] }] }))).toMatchObject({ status: 'applied', committed: true });
      expect(handle.rangeCells(0, 'D5:E6').flat().map(({ input }) => input)).toEqual(['Title', '', '', 'stay']);
      expect(handle.selectionFormatting(0, 'D5').bold).toBe(false);
    } finally { await session.dispose(); }
  });

  for (const [holds, fallbackKept, first] of [['a picture', [{ row: 0, col: 0 }], '7'], ['an error', undefined, '#VALUE!']] as const) {
    test(`a refused paste over the copied cells ${fallbackKept ? 'keeps' : 'writes'} one that held ${holds}`, async () => {
      const { handle, session } = await trackedSession(undefined, plainBytes);
      try {
        const expectVersion = handle.version();
        handle.editCell(0, 0, 0, '7');
        const step = { op: 'copyRange' as const, source: pasteArea(0, 0, 1), target: pasteArea(0, 0, 1, 1) };
        expect(await session.submit(command(session, 1, 'applyEdits', { fallbackInputs: [['#VALUE!', 'x']], fallbackKept,
          args: [{ expectVersion, steps: [step] }] }))).toMatchObject({ status: 'applied', committed: true });
        expect(handle.rangeCells(0, 'A1:B2').map((row) => row.map(({ input }) => input))).toEqual([[first, 'x'], ['#VALUE!', 'x']]);
      } finally { await session.dispose(); }
    });
  }

  test('only consecutive pastes away from the copied cells can reuse the copy version', async () => {
    const { handle, session } = await trackedSession(undefined, plainBytes);
    try {
      const expectVersion = handle.version();
      const apply = spyOn(handle, 'applyEdits');
      const paste = async (seq: number, row: number, col = 0) => {
        const step = { ...copy, target: pasteArea(row, col, col + 1) };
        const before = handle.version();
        apply.mockClear();
        expect(await session.submit(command(session, seq, 'applyEdits', {
          args: [{ expectVersion, steps: [step] }], fallbackInputs: copied,
        }))).toMatchObject({ status: 'applied', committed: true });
        expect(apply).toHaveBeenCalledTimes(1);
        expect(apply.mock.calls[0][0].expectVersion).toBe(before);
        return apply.mock.calls[0][0].steps[0];
      };
      expect(await paste(1, 3)).not.toHaveProperty('expect');
      expect(await paste(2, 5)).not.toHaveProperty('expect');
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect(await paste(4, 7)).toHaveProperty('expect', { sourceInputs: copied });
      await session.submit(command(session, 5, 'editCell', { args: [0, 0, 5, 'other'] }));
      expect(await paste(6, 9)).toHaveProperty('expect', { sourceInputs: copied });
      expect(await paste(7, 0, 1)).not.toHaveProperty('expect');
      expect(handle.cell(0, 0, 1).input).toBe('1');
      expect(await paste(8, 11)).toHaveProperty('expect', { sourceInputs: copied });
      expect(handle.cell(0, 11, 1).input).toBe('=A12*2');
    } finally { await session.dispose(); }
  });

  for (const changeText of [false, true]) {
    test(`a queued paste survives a peer changing ${changeText ? 'text and formatting' : 'only formatting'}`, () => {
      const handle = wasm.openWorkbook(plainBytes, { collaborative: true, clientId: 9305 });
      const peer = wasm.openWorkbook(plainBytes, { collaborative: true, clientId: 9306 });
      try {
        const identity = { session: 'paste', incarnation: 'worker' };
        const basis = { epoch: 1, version: handle.version() };
        const state = createWorkbookCommandState(identity, basis, selected, handle.sheetInfo().sheetIds);
        state.collaborative = true;
        const request = { expectVersion: basis.version, steps: [copy] };
        const paste: WorkbookCommand = { ...identity, basis, seq: 2, kind: 'applyEdits',
          payload: { args: [request], fallbackInputs: copied } };
        peer.patchRangeStyle(0, 'A1', { bold: true });
        if (changeText) peer.editCell(0, 0, 0, 'changed');
        const update = peer.encodeStateAsUpdate(handle.encodeStateVector());
        expect(applyWorkbookCommand(handle, state, { ...identity, basis, seq: 1, kind: 'applyUpdate',
          payload: { update } }).statuses[0].status).toBe('applied');
        expect(applyWorkbookCommand(handle, state, paste).statuses[0]).toMatchObject({ status: 'applied', committed: true });
        expect(handle.selectionFormatting(0, 'A4').bold).toBe(!changeText);
        expect(handle.cell(0, 3, 0).input).toBe('1');
        expect(handle.cell(0, 4, 1).input).toBe('=A5*2');
        expect(applyWorkbookCommand(handle, state, { ...identity, basis, seq: 3, kind: 'applyEdits',
          payload: { args: [request] } }).statuses[0]).toMatchObject({ status: 'refused', reason: 'stale-version' });
      } finally { peer.dispose(); handle.dispose(); }
    });
  }

  for (const change of [
    { op: 'insertRows', target: selected, position: 'above' },
    { op: 'insertColumns', target: selected, position: 'left' },
    { op: 'deleteRows', target: selected },
    { op: 'setCellInputs', target: copy.source, inputs: [['', '']] },
  ] satisfies XlsxEditStep[]) {
    test(`paste uses the captured edits after ${change.op} changes the source`, async () => {
      const { handle, session } = await trackedSession(undefined, plainBytes);
      try {
        const request = { expectVersion: handle.version(), steps: [copy] };
        expect(await session.submit(command(session, 1, 'applyEdits', {
          args: [{ expectVersion: handle.version(), steps: [change] }],
        }))).toMatchObject({ status: 'applied' });
        await session.submit(command(session, 2, 'patchRangeStyle', { args: [0, 'A1', { bold: true }] }));
        const edit = spyOn(handle, 'editCells');
        expect(await session.submit(command(session, 3, 'applyEdits', { args: [request], fallbackInputs: copied })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(edit.mock.calls).toEqual([[0, [3, 4].flatMap((row) => [
          { row, col: 0, input: '1' }, { row, col: 1, input: '=A1*2', copyFrom: { row: 0, col: 1 } },
        ])]]);
        expect(handle.selectionFormatting(0, 'A4').bold).toBe(false);
        expect(handle.cell(0, 4, 1).input).toBe('=A5*2');
      } finally { await session.dispose(); }
    });
  }

  for (const collaborative of [false, true]) {
    test(`editor paste supplies TODAY and conditional formatting with a clock (shared=${collaborative})`, async () => {
      const source = wasm.openWorkbook(plainBytes);
      source.editCell(0, 0, 0, '=TODAY()');
      source.applyOps([{ type: 'addConditionalFormat', sheet: 0, kind: 'expression',
        range: { start: { row: 0, col: 1 }, end: { row: 0, col: 1 } },
        formulas: ['TODAY()>0'], format: { fill: '#26AB4C' } }]);
      const file = source.save();
      source.dispose();
      const handle = wasm.openWorkbook(file, collaborative ? { collaborative, clientId: 9307 } : {});
      try {
        const identity = { session: 'paste-clock', incarnation: 'worker' };
        const basis = { epoch: 1, version: handle.version() };
        const state = createWorkbookCommandState(identity, basis, selected, handle.sheetInfo().sheetIds);
        state.collaborative = collaborative;
        const step = { ...copy, source: pasteArea(0, 0), target: pasteArea(2, 0) };
        const request = { expectVersion: basis.version, steps: [step] };
        const calculation = collaborative ? undefined : { nowSerial: 46210.5, randSeed: 42 };
        const ack = applyWorkbookCommand(handle, state, { ...identity, basis, seq: 1, kind: 'applyEdits',
          payload: { args: [request], fallbackInputs: [['=TODAY()']], calculation } });
        expect(ack.statuses[0].status).toBe('applied');
        const read = handle.readCells({ ranges: [a1Target('sheet:0', 'A3')] });
        if (!read.ok) throw new Error(read.failure.message);
        expect(read.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: collaborative ? expect.any(Number) : 46210 });
        expect(handle.displayList({ x: 0, y: 0, width: 800, height: 600 }).commands.some(
          (cmd) => cmd.op === 'fillRect' && cmd.color.toUpperCase() === '#26AB4C')).toBe(true);
      } finally { handle.dispose(); }
    });
  }

  for (const sheetId of ['sheet:0', 'removed']) {
    test(`a paste from ${sheetId} takes the clock of its command`, async () => {
      const { handle, session } = await trackedSession({ nowSerial: 46_210.5, randSeed: 42 }, plainBytes);
      try {
        handle.editCell(0, 0, 0, '=TODAY()');
        const edit = spyOn(handle, 'editCells');
        const step = { ...copy, source: { ...pasteArea(0, 0), sheetId }, target: pasteArea(2, 0) };
        expect(await session.submit(command(session, 1, 'applyEdits', { fallbackInputs: [['=TODAY()']],
          args: [{ expectVersion: handle.version(), steps: [step] }], calculation: { nowSerial: 45_000, randSeed: 42 } })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(edit).toHaveBeenCalledTimes(sheetId === 'removed' ? 1 : 0);
        const read = handle.readCells({ ranges: [a1Target('sheet:0', 'A3')] });
        if (!read.ok) throw new Error(read.failure.message);
        expect(read.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: 45_000 });
      } finally { await session.dispose(); }
    });
  }

  test('a missing source falls back with the same literal guards as clipboard text', async () => {
    const { handle, session } = await trackedSession(undefined, plainBytes);
    try {
      const step = { ...copy, source: { ...copy.source, sheetId: 'removed' } };
      const edit = spyOn(handle, 'editCells');
      const pasting = session.submit(command(session, 1, 'applyEdits', {
        args: [{ expectVersion: handle.version(), steps: [step] }], fallbackInputs: [['-2', '@name']],
      }));
      const typing = session.submit(command(session, 2, 'editCell', { args: [0, 3, 0, 'later'] }, 1));
      expect(await pasting).toMatchObject({ status: 'applied', committed: true });
      expect(await typing).toMatchObject({ status: 'applied', committed: true });
      expect(handle.cell(0, 3, 0).input).toBe('later');
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect(handle.cell(0, 3, 0).input).toBe('-2');
      expect(edit.mock.calls[0][1].map(({ input }) => input)).toEqual(['-2', "'@name", '-2', "'@name"]);
    } finally { await session.dispose(); }
  });

  test('a paste engine trap never dispatches a fallback', async () => {
    const { handle, session } = await trackedSession(undefined, plainBytes);
    try {
      const edit = spyOn(handle, 'editCells');
      spyOn(handle, 'applyEdits').mockImplementation(() => { throw new WebAssembly.RuntimeError('trap'); });
      await expect(session.submit(command(session, 1, 'applyEdits', {
        args: [{ expectVersion: handle.version(), steps: [copy] }], fallbackInputs: copied,
      }))).rejects.toBeInstanceOf(SessionFailure);
      expect(edit).not.toHaveBeenCalled();
    } finally { await session.dispose(); }
  });

  test('a refused fallback reports the same failure as editCells', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const step = { ...copy, source: pasteArea(0, 0), target: pasteArea(0, 4) };
      const request = { expectVersion: session.confirmedBasis.version, steps: [step] };
      const paste = await session.submit(command(session, 1, 'applyEdits', { args: [request], fallbackInputs: [['1']] }));
      const edit = await session.submit(command(session, 2, 'editCells', {
        target: step.target, args: [0, [{ row: 0, col: 4, input: '1' }]],
      }));
      expect(paste).toMatchObject({ status: 'refused', reason: 'locked-target', committed: false });
      expect(paste.result).toEqual(edit.result);
    } finally { await session.dispose(); }
  });

  test('malformed paste fallbacks are refused before dispatch', async () => {
    const { handle, session } = await trackedSession(undefined, plainBytes);
    try {
      const request = { expectVersion: handle.version(), steps: [copy] };
      const edit = spyOn(handle, 'editCells'), batch = spyOn(handle, 'applyEdits');
      let seq = 0;
      for (const payload of [
        ...[true, [], [['1']], [['1', 2]], [{ row: 50, col: 50, input: 'elsewhere' }]].map((fallbackInputs) =>
          ({ args: [request], fallbackInputs })),
        { args: [{ ...request, calculation: { nowSerial: 45_000 } }], fallbackInputs: copied },
        ...[[{ row: 2, col: 0 }], [{ row: 3 }], 'A4'].map((fallbackKept) =>
          ({ args: [request], fallbackInputs: copied, fallbackKept })),
        { args: [request], fallbackKept: [{ row: 3, col: 0 }] },
        ...[[copy, copy], [{ ...copy, expect: { sourceInputs: copied } }], [{ ...copy, op: 'fillRange' }],
          [{ ...copy, target: pasteArea(0, 0, 1, 50000) }], [{ ...copy, target: pasteArea(1, 0, 2) }],
          [{ ...copy, source: pasteArea(0, 16383, 16384) }]].map((steps) =>
          ({ args: [{ ...request, steps }], fallbackInputs: copied })),
      ]) {
        expect(await session.submit(command(session, ++seq, 'applyEdits', payload)))
          .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      }
      expect(edit).not.toHaveBeenCalled();
      expect(batch).not.toHaveBeenCalled();
    } finally { await session.dispose(); }
  });

  test('direct worker moveRange resolves both sheet ids after inserting a sheet', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      const added = await session.call.applyEdits({
        expectVersion: await session.call.version(), steps: [{ op: 'addSheet', index: 0, name: 'Front' }],
      });
      if (!added.ok) throw new Error(added.failure.message);
      const source = a1Target('sheet:0', 'A1');
      const target = a1Target('sheet:0', 'A2');
      const request: XlsxEditRequest = { expectVersion: added.version, steps: [{ op: 'moveRange', source, target }] };
      expect(await session.call.validateEdits(request)).toMatchObject({
        ok: true, wouldApply: true, previews: [{ target, changedCellCount: 3 }],
      });
      expect(await session.call.applyEdits(request)).toMatchObject({ ok: true, applied: true, changedSheets: ['sheet:0'] });
      expect((await session.call.cellInputs(1, 'A1:B2')).cells.map((row) => row.map(({ input }) => input)))
        .toEqual([['', '=A2*2'], ['1', '']]);
    } finally { await session.dispose(); }
  });

  test('fillRange edit validation and application agree on refusals', async () => {
    const fill = (from: string, to: string, sourceId = 'sheet:0', targetId = 'sheet:0') =>
      ({ op: 'fillRange', source: a1Target(sourceId, from), target: a1Target(targetId, to) }) as const;
    const cases: { steps: XlsxEditStep[]; code: string; message?: string }[] = [
      { steps: [fill('B2', 'B1:B2')], code: 'invalid-step' },
      { steps: [fill('B2', 'A2:B2')], code: 'invalid-step' },
      { steps: [fill('B2', 'B3:B4')], code: 'invalid-step' },
      { steps: [fill('A1', 'A1:A2', 'sheet:1')], code: 'invalid-step' },
      { steps: [fill('A1', 'A1:A2', 'missing')], code: 'missing-target' },
      { steps: [fill('A1', 'A1:A2', 'sheet:0', 'missing')], code: 'missing-target' },
      { steps: [fill('XFE1', 'A1:A2')], code: 'invalid-step' },
      { steps: [fill('A1', 'A1:A1048577')], code: 'invalid-step' },
      { steps: [fill('J2', 'J2:K2')], code: 'unsupported', message: 'fill cannot safely preserve merged cells' },
      { steps: [fill('J2', 'J2:J3')], code: 'unsupported', message: 'fill cannot safely preserve merged cells' },
      { steps: [fill('J2:K2', 'J2:K3')], code: 'unsupported', message: 'fill cannot safely preserve merged cells' },
      { steps: [fill('J4', 'J4:K4')], code: 'unsupported', message: 'fill cannot safely preserve array formulas' },
      { steps: [fill('J4:K4', 'J4:K5')], code: 'unsupported', message: 'fill cannot safely preserve array formulas' },
      { steps: [fill('N1', 'N1:O1')], code: 'unsupported', message: 'fill cannot safely preserve Excel tables' },
      { steps: [fill('A1', 'A1:A100001')], code: 'limit-exceeded' },
      { steps: [fill('A1:A100001', 'A1:B100001')], code: 'limit-exceeded' },
      { steps: [fill('B9', 'B9:B10')], code: 'invalid-step', message: 'fill cannot copy a formula above the length limit' },
      { steps: [fill('A1', 'A1:B2'), fill('B1', 'B1:B3')], code: 'overlapping-steps' },
      { steps: [fill('A1', 'A1:B2'), { op: 'patchStyle', target: a1Target('sheet:0', 'B1'), patch: { bold: true } }],
        code: 'overlapping-steps' },
      { steps: [{ op: 'setNumberFormat', target: a1Target('sheet:0', 'B1'), format: 'percent' }, fill('A1', 'A1:B2')],
        code: 'overlapping-steps' },
    ];
    const protectedCases: typeof cases = [
      { steps: [{ ...fill('B1', 'B1:C1'), expect: { cells: [[{}, { displayText: 'wrong' }]] } }],
        code: 'locked-target', message: 'C1 is locked on protected sheet "Protected"' },
      { steps: [fill('A1', 'A1:B1')], code: 'locked-target', message: 'sheet "Protected" is protected' },
    ];
    for (const { fixture, refusals } of [
      { fixture: await fillEditBytes(true), refusals: cases }, { fixture: protectedBytes, refusals: protectedCases },
    ]) {
      const local = wasm.openWorkbook(fixture);
      const session = await createTestWorkbookSession(fixture);
      try {
        const workerVersion = await session.call.version();
        for (const { steps, code, message } of refusals) {
          const localRequest = { expectVersion: local.version(), steps };
          const workerRequest = { expectVersion: workerVersion, steps };
          const refusal = { ok: false, failure: { code, ...(message === undefined ? {} : { message }) } };
          const preview = local.validateEdits(localRequest);
          const workerPreview = await session.call.validateEdits(workerRequest);
          expect(preview).toMatchObject(refusal);
          expect(workerPreview).toMatchObject(refusal);
          expect(local.applyEdits(localRequest)).toEqual(preview as XlsxEditRefusal);
          expect(await session.call.applyEdits(workerRequest)).toEqual(workerPreview as XlsxEditRefusal);
        }
        for (const [index, { steps, code }] of refusals.entries()) {
          const request = { expectVersion: workerVersion, steps };
          const result = await session.call.validateEdits(request);
          expect(await session.submit(command(session, index + 1, 'applyEdits', { args: [request] })))
            .toMatchObject({ status: 'refused', reason: code, committed: false, result });
        }
        expect(await session.call.version()).toBe(workerVersion);
      } finally { local.dispose(); await session.dispose(); }
    }
  });

  test('direct worker fillRange translates both sheet ids after inserting a sheet', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      const added = await session.call.applyEdits({
        expectVersion: await session.call.version(), steps: [{ op: 'addSheet', index: 0, name: 'Front' }],
      });
      if (!added.ok) throw new Error(added.failure.message);
      const source = a1Target('sheet:0', 'A1');
      const target = a1Target('sheet:0', 'A1:A2');
      const request = (origin: XlsxRangeTarget): XlsxEditRequest => ({
        expectVersion: added.version, steps: [{ op: 'fillRange', source: origin, target }],
      });
      const missing = request({ ...source, sheetId: 'sheet:2' });
      const preview = await session.call.validateEdits(missing);
      expect(preview).toMatchObject({ ok: false, failure: { code: 'missing-target', target: { sheetId: 'sheet:2' } } });
      expect(await session.call.applyEdits(missing)).toEqual(preview as XlsxEditRefusal);
      expect(await session.call.validateEdits(request(source))).toMatchObject({ ok: true, wouldApply: true });
      expect(await session.call.applyEdits(request(source))).toMatchObject({ ok: true, applied: true, receipts: [{
        target, changedCells: [{ sheetId: 'sheet:0', row: 1, col: 0, a1: 'A2' }],
      }] });
      expect((await session.call.cellInputs(1, 'A2')).cells[0][0].input).toBe('1');
    } finally { await session.dispose(); }
  });

  test('applyFormat shares range, protection, budget and overlap refusals across edit routes', async () => {
    const target = a1Target('sheet:0', 'D4');
    const source = a1Target('sheet:0', 'A1');
    const paint = { op: 'applyFormat', target, source } as const;
    const cases: { steps: XlsxEditStep[]; code: string }[] = [
      { steps: [{ ...paint, target: { ...target, sheetId: 'missing' } }], code: 'missing-target' },
      { steps: [{ ...paint, source: { ...source, sheetId: 'missing' } }], code: 'missing-target' },
      { steps: [{ ...paint, target: a1Target('sheet:0', 'A0') }], code: 'invalid-step' },
      { steps: [{ ...paint, source: a1Target('sheet:0', 'A:A') }], code: 'invalid-step' },
      { steps: [{ ...paint, source: a1Target('sheet:0', 'XFE1') }], code: 'invalid-step' },
      { steps: [{ ...paint, target: a1Target('sheet:0', 'A1:A100001') }], code: 'limit-exceeded' },
      { steps: [{ ...paint, source: a1Target('sheet:0', 'A1:A100001') }], code: 'limit-exceeded' },
      { steps: [paint, { op: 'patchStyle', target, patch: { clear: ['bold'] } }], code: 'overlapping-steps' },
      { steps: [{ op: 'setNumberFormat', target, format: 'percent' }, paint], code: 'overlapping-steps' },
    ];
    for (const { fixture, refusals } of [
      { fixture: await formatPaintBytes(), refusals: cases },
      { fixture: protectedBytes, refusals: [{ steps: [{ ...paint, target: a1Target('sheet:0', 'B1') }], code: 'locked-target' }] },
    ]) {
      const local = wasm.openWorkbook(fixture);
      const session = await createTestWorkbookSession(fixture);
      const workerVersion = await session.call.version();
      try {
        for (const { steps, code } of refusals) {
          const localRequest = { expectVersion: local.version(), steps };
          const workerRequest = { expectVersion: workerVersion, steps };
          const preview = local.validateEdits(localRequest);
          const workerPreview = await session.call.validateEdits(workerRequest);
          expect(preview).toMatchObject({ ok: false, failure: { code } });
          expect(workerPreview).toMatchObject({ ok: false, failure: { code } });
          expect(local.applyEdits(localRequest)).toEqual(preview as XlsxEditRefusal);
          expect(await session.call.applyEdits(workerRequest)).toEqual(workerPreview as XlsxEditRefusal);
        }
        let seq = 0;
        for (const { steps, code } of refusals) {
          const request = { expectVersion: workerVersion, steps };
          const result = await session.call.validateEdits(request);
          expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [request] })))
            .toMatchObject({ status: 'refused', reason: code, result });
        }
      } finally { local.dispose(); await session.dispose(); }
    }
  });

  test('direct worker applyFormat uses both pre-edit sheet ids without aliasing missing sources', async () => {
    const session = await createTestWorkbookSession(await formatPaintBytes());
    try {
      const added = await session.call.applyEdits({
        expectVersion: await session.call.version(), steps: [{ op: 'addSheet', index: 0, name: 'Front' }],
      });
      if (!added.ok) throw new Error(added.failure.message);
      const target = a1Target('sheet:0', 'D4');
      const source = a1Target('sheet:1', 'A1');
      const missing = { expectVersion: added.version, steps: [
        { op: 'applyFormat', target, source: { ...source, sheetId: 'sheet:2' } },
      ] } satisfies XlsxEditRequest;
      const preview = await session.call.validateEdits(missing);
      expect(preview).toMatchObject({ ok: false, failure: { code: 'missing-target', stepIndex: 0,
        message: 'no sheet has the id "sheet:2"', target: { sheetId: 'sheet:2' } } });
      expect(await session.call.applyEdits(missing)).toEqual(preview as XlsxEditRefusal);
      const request = { expectVersion: added.version, steps: [{ op: 'applyFormat', target, source }] } satisfies XlsxEditRequest;
      expect(await session.call.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
      const format = await session.call.captureFormat(2, 'A1');
      expect(await session.call.applyEdits(request)).toMatchObject({ ok: true, applied: true, receipts: [{
        target, changedCells: [{ sheetId: target.sheetId, row: 3, col: 3, a1: 'D4' }],
      }] });
      expect(await session.call.captureFormat(1, 'D4')).toEqual(format);
      const commandRequest = { ...missing, expectVersion: await session.call.version() };
      const refusal = await session.call.validateEdits(commandRequest);
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [commandRequest] })))
        .toMatchObject({ status: 'refused', reason: 'missing-target', result: refusal });
    } finally { await session.dispose(); }
  });

  test('applyFormat reads the original source and wins over the number format inferred by input', async () => {
    const fixture = await formatPaintBytes();
    const local = wasm.openWorkbook(fixture);
    const { session, handle: worker } = await trackedSession(undefined, fixture);
    try {
      const target = a1Target('sheet:0', 'D4');
      const source = a1Target('sheet:0', 'A1');
      expect(await session.submit(command(session, 1, 'select', { selection: target })))
        .toMatchObject({ status: 'applied' });
      const format = local.captureFormat(0, 'A1');
      const steps: XlsxEditStep[] = [
        { op: 'patchStyle', target: source, patch: { bold: false } },
        { op: 'applyFormat', target, source },
        { op: 'setCellInputs', target, inputs: [['25%']] },
      ];
      const depth = local.historyState().undoDepth;
      const workerDepth = worker.historyState().undoDepth;
      expect(local.applyEdits({ expectVersion: local.version(), steps })).toMatchObject({ ok: true, applied: true });
      expect(await session.submit(command(session, 2, 'applyEdits', { args: [{
        expectVersion: await session.call.version(), steps,
      }] }))).toMatchObject({ status: 'applied', committed: true, result: { ok: true, receipts: [
        { changed: true }, { changed: true }, { changed: true },
      ] } });
      expect(local.captureFormat(0, 'D4')).toEqual(format);
      expect(await session.call.captureFormat(0, 'D4')).toEqual(format);
      expect(await session.call.readCells({ ranges: [target] })).toMatchObject({ ok: true, ranges: [{
        cells: [[{ value: { kind: 'number', value: 0.25 }, displayText: '0.25' }]],
      }] });
      expect(session.editState.formatting?.bold).toBe(true);
      expect(local.historyState().undoDepth).toBe(depth + 1);
      expect(worker.historyState().undoDepth).toBe(workerDepth + 1);
    } finally { local.dispose(); await session.dispose(); }
  });

  for (const collaborative of [false, true]) {
    test(`noncanonical conditional formulas ${collaborative ? 'are refused in collaborative' : 'commit in standalone'} workbooks`, async () => {
      const session = await createTestWorkbookSession(plainBytes, undefined, collaborative ? { collaborative, clientId: 9303 } : {});
      const handle = wasm.openWorkbook(plainBytes, collaborative ? { collaborative, clientId: 9304 } : {});
      const step: XlsxEditStep = { op: 'addConditionalFormat', target: selected,
        rule: { type: 'expression', formulas: [' =1'], format: {} } };
      try {
        const local = { expectVersion: handle.version(), steps: [step] };
        const worker = { ...local, expectVersion: await session.call.version() };
        const preview = handle.validateEdits(local);
        const workerPreview = await session.call.validateEdits(worker);
        if (collaborative) {
          const refusal = { ok: false, failure: { code: 'invalid-step', stepIndex: 0 } };
          expect(preview).toMatchObject(refusal);
          expect(handle.applyEdits(local)).toEqual(preview as XlsxEditRefusal);
          expect(workerPreview).toMatchObject(refusal);
          expect(await session.submit(command(session, 1, 'applyEdits', { args: [worker] })))
            .toMatchObject({ status: 'refused', reason: 'invalid-step', result: workerPreview });
        } else {
          expect(preview).toMatchObject({ ok: true, wouldApply: true });
          expect(handle.applyEdits(local)).toMatchObject({ ok: true, applied: true });
          expect(handle.conditionalFormats(0)).toMatchObject([{ formulas: ['1'] }]);
          expect(workerPreview).toMatchObject({ ok: true, wouldApply: true });
          expect(await session.submit(command(session, 1, 'applyEdits', { args: [worker] })))
            .toMatchObject({ status: 'applied', result: { ok: true, applied: true } });
        }
      } finally { handle.dispose(); await session.dispose(); }
    });
  }

  test('reads conditional formats by command sheet ID after a sheet is removed and restored', async () => {
    const { handle, session } = await trackedSession(undefined, plainBytes);
    try {
      const [first, second] = session.state.sheets;
      const readRules = (sheetId: string) => session.call.readConditionalFormats({ sheetId });
      const apply = (seq: number, kind: WorkbookCommand['kind'], args: unknown[]) =>
        session.submit(command(session, seq, kind, { args }));
      expect(await readRules(second.id)).toEqual({ ok: true, version: handle.version(), rules: [] });
      expect(await apply(1, 'applyOps', [[{ type: 'removeSheet', index: 0 }]])).toMatchObject({ status: 'applied' });
      expect(await apply(2, 'applyEdits', [{ expectVersion: handle.version(), steps: [{
        op: 'addConditionalFormat', target: a1Target(second.id, 'A1'),
        rule: { type: 'expression', formulas: ['1'], format: { bold: true } },
      }] }])).toMatchObject({ status: 'applied' });
      const rules = handle.conditionalFormats(0);
      expect(rules).toHaveLength(1);
      expect(await readRules(second.id)).toEqual({ ok: true, version: handle.version(), rules });
      expect(await readRules(first.id)).toEqual({ ok: false, version: handle.version(), rules: [] });
      expect(await apply(3, 'undo', [])).toMatchObject({ status: 'applied' });
      expect(await apply(4, 'undo', [])).toMatchObject({ status: 'applied' });
      expect(await readRules(first.id)).toEqual({ ok: true, version: handle.version(), rules: [] });
      expect(await readRules(second.id)).toEqual({ ok: true, version: handle.version(), rules: [] });
    } finally { await session.dispose(); }
  });

  test('conditional format receipts read rules only after a committed addition', async () => {
    const { handle, session } = await trackedSession();
    const reads = spyOn(XlsxDocument.prototype, 'conditionalFormatsJson');
    const add: XlsxEditStep = { op: 'addConditionalFormat', target: selected,
      rule: { type: 'expression', formulas: ['1'], format: {} } };
    try {
      const oversized = { expectVersion: handle.version(), steps: Array<XlsxEditStep>(129).fill(add) };
      expect(handle.validateEdits(oversized)).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
      expect(handle.applyEdits(oversized)).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
      expect(await session.call.validateEdits(oversized)).toMatchObject({ ok: false, failure: { code: 'limit-exceeded' } });
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [oversized] })))
        .toMatchObject({ status: 'refused', reason: 'limit-exceeded' });
      expect(reads).not.toHaveBeenCalled();

      const request = { expectVersion: handle.version(), steps: [add] };
      expect(await session.call.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
      expect(reads).not.toHaveBeenCalled();
      const committed = await session.submit(command(session, 2, 'applyEdits', { args: [request] }));
      expect(committed).toMatchObject({ status: 'applied', result: { receipts: [{ ruleId: expect.any(String) }] } });
      expect(reads.mock.calls).toEqual([[0]]);
    } finally { reads.mockRestore(); await session.dispose(); }
  });

  for (const worker of [false, true]) {
    test(`ignores unknown differential format fields through the ${worker ? 'worker' : 'in-thread'} route`, async () => {
      const tracked = worker ? await trackedSession() : undefined;
      const handle = tracked?.handle ?? wasm.openWorkbook(plainBytes);
      const session = tracked?.session;
      const known = { bold: true, fill: '#112233' };
      const format = { ...known, unknown: true };
      const request: XlsxEditRequest = { expectVersion: handle.version(), steps: [{
        op: 'addConditionalFormat', target: selected,
        rule: { type: 'expression', formulas: ['1'], format },
      }] };
      const applied = { ok: true, applied: true, receipts: [{ ruleId: expect.any(String) }] };
      try {
        if (session) {
          expect(await session.call.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
          expect(await session.call.applyEdits(request)).toMatchObject(applied);
          const currentRequest = { ...request, expectVersion: handle.version() };
          expect(await session.submit(command(session, 1, 'applyEdits', { args: [currentRequest] })))
            .toMatchObject({ status: 'applied', result: applied });
          const replay = await workbookSessionInternals.get(session)!.replay({
            sequence: 1, calculation: { nowSerial: 0, randSeed: 0 },
            op: { method: 'applyEdits', args: [{ ...request, expectVersion: handle.version() }] },
          });
          expect(replay).toMatchObject({ sequence: 1, result: applied });
        } else {
          expect(handle.validateEdits(request)).toMatchObject({ ok: true, wouldApply: true });
          expect(handle.applyEdits(request)).toMatchObject(applied);
        }
        expect(handle.conditionalFormats(0).map((rule) => rule.format)).toEqual(session ? [known, known, known] : [known]);
      } finally {
        if (session) await session.dispose();
        else handle.dispose();
      }
    });
  }

  test('a table header refused after a change of the formula language keeps a shared session', async () => {
    const session = await createTestWorkbookSession(await formatPaintBytes(), undefined, { collaborative: true, clientId: 9307 });
    const edit = (seq: number, row: number, col: number, input: string, formulaLocale?: string) =>
      session.submit(command(session, seq, 'editCell', { args: [0, row, col, input],
        ...formulaLocale && { formatConventions: { decimal: '.', group: ',', formulaLocale } } }));
    const count = async () => {
      const read = await session.call.readCells({ ranges: [a1Target('sheet:0', 'N1')] });
      return read.ok && read.ranges[0].cells[0][0].displayText;
    };
    try {
      expect(await edit(1, 0, 13, '=COUNTIF(B1,">0,5")')).toMatchObject({ status: 'applied' });
      expect(await count()).toBe('0');
      expect(await edit(2, 0, 14, 'Total', 'nl')).toMatchObject({ status: 'refused' });
      expect(await count()).toBe('0');
      expect(await edit(3, 0, 2, '1', 'nl')).toMatchObject({ status: 'applied' });
      expect(await count()).toBe('1');
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('refuses deletion of an empty legacy defined name in a collaborative workbook', async () => {
    const zip = await JSZip.loadAsync(plainBytes);
    const path = 'xl/workbook.xml';
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('</workbook>', '<definedNames><definedName name="">7</definedName></definedNames></workbook>'));
    const source = await zip.generateAsync({ type: 'uint8array' });
    const session = await createTestWorkbookSession(source, undefined, { collaborative: true, clientId: 9305 });
    const handle = wasm.openWorkbook(source, { collaborative: true, clientId: 9306 });
    try {
      const steps: XlsxEditStep[] = [{ op: 'deleteDefinedName', name: '' }];
      const local = { expectVersion: handle.version(), steps };
      const worker = { expectVersion: await session.call.version(), steps };
      const names = { items: [{ name: '' }] };
      expect(handle.listDefinedNames()).toMatchObject(names);
      expect(await session.call.listDefinedNames({})).toMatchObject(names);
      const refusal = { ok: false, failure: { code: 'invalid-step', stepIndex: 0 } };
      const preview = handle.validateEdits(local);
      expect(preview).toMatchObject(refusal);
      expect(handle.applyEdits(local)).toEqual(preview as XlsxEditRefusal);
      const workerPreview = await session.call.validateEdits(worker);
      expect(workerPreview).toMatchObject(refusal);
      expect(await session.call.applyEdits(worker)).toEqual(workerPreview as XlsxEditRefusal);
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [worker] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-step', result: workerPreview });
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('legacy defined names can be kept or deleted through either edit route', async () => {
    const zip = await JSZip.loadAsync(plainBytes);
    const path = 'xl/workbook.xml';
    const xml = await zip.file(path)!.async('string');
    zip.file(path, xml.replace('</workbook>', '<definedNames><definedName name="A1">7</definedName></definedNames></workbook>'));
    const source = await zip.generateAsync({ type: 'uint8array' });
    const handle = wasm.openWorkbook(source);
    const session = await createTestWorkbookSession(source);
    try {
      const cases: [XlsxEditStep, boolean][] = [
        [{ op: 'setDefinedName', name: 'A1', refersTo: '7' }, false],
        [{ op: 'deleteDefinedName', name: 'A1' }, true],
        [{ op: 'deleteDefinedName', name: 'A1' }, false],
        [{ op: 'deleteDefinedName', name: '_xlnm.Print_Area' }, false],
      ];
      for (const [index, [step, changed]] of cases.entries()) {
        const request = { expectVersion: handle.version(), steps: [step] };
        const worker = { ...request, expectVersion: await session.call.version() };
        const preview = { ok: true, wouldApply: changed, previews: [{ wouldChange: changed }] };
        const result = { ok: true, applied: changed, receipts: [{ changed }] };
        expect(handle.validateEdits(request)).toMatchObject(preview);
        expect(handle.applyEdits(request)).toMatchObject(result);
        expect(await session.call.validateEdits(worker)).toMatchObject(preview);
        expect(await session.submit(command(session, index + 1, 'applyEdits', { args: [worker] })))
          .toMatchObject({ status: changed ? 'applied' : 'noop', result });
      }
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('mixed structure batches respect worker calculation validation and read-only state', async () => {
    const { handle, session } = await trackedSession({ nowSerial: 0, randSeed: 0 });
    try {
      const request = { expectVersion: session.confirmedBasis.version,
        steps: [{ op: 'addSheet' as const }, { op: 'addSheet' as const }] };
      const malformed = { ...request, calculation: { nowSerial: NaN } };
      expect(() => handle.validateEdits(malformed)).toThrow(TypeError);
      expect(() => handle.applyEdits(malformed)).toThrow(TypeError);
      expect(await session.submit(command(session, 1, 'applyEdits', { args: [malformed] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(await session.submit(command(session, 2, 'applyEdits', { args: [
        { ...request, steps: [{ op: 'addSheet', index: -1 }, request.steps[1]] },
      ] }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      await session.submit(command(session, 3, 'setReadOnly', { readOnly: true }));
      expect(await session.submit(command(session, 4, 'applyEdits', { args: [request] })))
        .toMatchObject({ status: 'refused', reason: 'read-only', committed: false });
    } finally { await session.dispose(); }
  });

  test('worker command admission refuses protection overrides for all steps', async () => {
    const session = await createTestWorkbookSession(protectedBytes);
    try {
      const cell = { op: 'setCellInputs', target: selected, inputs: [['edited']] };
      const structure = { op: 'renameSheet', sheetId: selected.sheetId, name: 'New' };
      for (const [index, steps] of [[cell], [structure], [cell, structure]].entries()) {
        const request = { expectVersion: session.confirmedBasis.version, source: 'agent', protectedSheets: 'allow', steps };
        expect(await session.submit(command(session, index + 1, 'applyEdits', { args: [request] })))
          .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      }
    } finally { await session.dispose(); }
  });

  for (const direct of [true, false]) test(`${direct ? 'direct' : 'command'} worker reuses added sheet ids across edit batches`, async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const apply = async (seq: number, steps: Parameters<wasm.WorkbookHandle['applyEdits']>[0]['steps']) => {
        const request = { expectVersion: await session.call.version(), steps };
        return direct ? session.call.applyEdits(request)
          : (await session.submit(command(session, seq, 'applyEdits', { args: [request] }))).result;
      };
      const added = await apply(1, [{ op: 'addSheet', index: 0, name: 'Front' }]) as XlsxEditResult;
      if (!added.ok) throw new Error(added.failure.message);
      const { sheetId } = added.receipts[0];
      expect(sheetId).toBe('command-sheet:2');
      if (!sheetId) throw new Error('Expected an added sheet ID');
      const target = { sheetId, range: { kind: 'a1' as const, a1: 'A1:XFD1048576' } };
      expect(await apply(2, [{ op: 'moveSheet', sheetId, index: 0 }]))
        .toMatchObject({ ok: true, applied: false, receipts: [{ target, changed: false }] });
      expect(await apply(3, [{ op: 'renameSheet', sheetId, name: 'Front' }]))
        .toMatchObject({ ok: true, applied: false, receipts: [{ target, changed: false }] });
      const anchor = { sheetId, range: { kind: 'a1' as const, a1: 'A1' } };
      const format = await apply(4, [{ op: 'addConditionalFormat', target: anchor,
        rule: { type: 'expression', formulas: ['1'], format: { bold: true } } }]) as XlsxEditResult;
      if (!format.ok) throw new Error(format.failure.message);
      expect(format.receipts[0].target).toEqual(anchor);
      const { ruleId } = format.receipts[0];
      if (!ruleId) throw new Error('Expected a committed rule ID');
      expect(await apply(5, [{ op: 'removeConditionalFormat', sheetId, ruleId }]))
        .toMatchObject({ ok: true, applied: true, receipts: [{ target: anchor }] });
      expect(await apply(6, [{ op: 'setDefinedName', name: 'BatchRate', refersTo: '7', scope: sheetId }]))
        .toMatchObject({ ok: true, applied: true, receipts: [{ target: anchor }] });
      expect((await session.call.listDefinedNames({ scope: 0 })).items.map(({ name }) => name)).toContain('BatchRate');
    } finally { await session.dispose(); }
  });

  test('direct worker and in-thread agent edits honor the protection override for structure steps', async () => {
    const handle = wasm.openWorkbook(protectedBytes);
    const session = await createTestWorkbookSession(protectedBytes);
    try {
      for (const route of [session.call, handle]) {
        const request = { expectVersion: await route.version(), source: 'agent' as const,
          steps: [{ op: 'insertRows' as const, target: selected, position: 'above' as const }] };
        expect(await route.validateEdits(request)).toMatchObject({ ok: false, failure: { code: 'locked-target' } });
        const allowed = { ...request, protectedSheets: 'allow' };
        expect(await route.validateEdits(allowed)).toMatchObject({ ok: true, wouldApply: true });
        expect(await route.applyEdits(allowed)).toMatchObject({ ok: true, applied: true });
      }
    } finally {
      handle.dispose();
      await session.dispose();
    }
  });

  test('direct worker and in-thread agent edits honor the protection override for conditional formats', async () => {
    const handle = wasm.openWorkbook(protectedBytes);
    const session = await createTestWorkbookSession(protectedBytes);
    try {
      for (const route of [session.call, handle]) {
        const request = (step: XlsxEditStep, expectVersion: string): XlsxEditRequest => ({
          expectVersion, source: 'agent', steps: [step],
        });
        const add = request({ op: 'addConditionalFormat', target: selected,
          rule: { type: 'expression', formulas: ['1'], format: {} } }, await route.version());
        expect(await route.validateEdits(add)).toMatchObject({ ok: false, failure: { code: 'locked-target' } });
        const allowed = { ...add, protectedSheets: 'allow' };
        expect(await route.validateEdits(allowed)).toMatchObject({ ok: true, wouldApply: true });
        const added = await route.applyEdits(allowed);
        const ruleId = added.ok ? added.receipts[0].ruleId : undefined;
        if (!ruleId) throw new Error('Expected a committed rule ID');

        const remove = request({ op: 'removeConditionalFormat', sheetId: selected.sheetId, ruleId }, await route.version());
        expect(await route.validateEdits(remove)).toMatchObject({ ok: false, failure: { code: 'locked-target' } });
        const allowedRemoval = { ...remove, protectedSheets: 'allow' };
        expect(await route.validateEdits(allowedRemoval)).toMatchObject({ ok: true, wouldApply: true });
        expect(await route.applyEdits(allowedRemoval)).toMatchObject({ ok: true, applied: true });
      }
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('ordered catalogs reads and batches use acknowledged sheet ids', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      await session.submit(command(session, 1, 'applyOps', { args: [[{ type: 'addSheet', index: 0, name: 'New' }]] }));
      const added = { ...selected, sheetId: session.state.sheets[0].id };
      expect(await session.call.sheets()).toEqual(session.state.sheets);
      const read = await session.call.readCells({ ranges: [selected, added] });
      if (!read.ok) throw new Error('Expected cell read');
      expect(read.sheets.map((sheet) => sheet.sheetId)).toEqual(session.state.sheets.map((sheet) => sheet.id));
      expect(read.ranges.map((range) => range.target)).toEqual([selected, added]);
      expect(read.ranges.map((range) => range.cells[0][0].displayText)).toEqual(['1', '']);
      const request = { expectVersion: session.confirmedBasis.version, steps: [
        { op: 'setCellInputs' as const, target: selected, inputs: [['7']] },
        { op: 'setCellInputs' as const, target: added, inputs: [['9']] },
      ] };
      const validation = await session.call.validateEdits(request);
      if (!validation.ok) throw new Error('Expected validation');
      expect(validation.previews.map((preview) => preview.target)).toEqual([selected, added]);
      const applied = await session.submit(command(session, 2, 'applyEdits', { args: [request] }));
      const result = applied.result as XlsxEditResult;
      if (!result.ok) throw new Error('Expected batch result');
      expect(result.receipts.map((receipt) => receipt.target)).toEqual([selected, added]);
      expect(result.receipts.map((receipt) => receipt.changedCells[0].sheetId)).toEqual([selected.sheetId, added.sheetId]);
      expect(result.changedSheets).toEqual([added.sheetId, selected.sheetId]);
      expect(result.calculation.changed).toContainEqual({ sheetId: selected.sheetId, row: 0, col: 1, a1: 'B1' });
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('9');
      expect((await session.call.cellInputs(1, 'A1')).cells[0][0].input).toBe('7');
      const found = await session.call.findText({ text: '14', sheetIds: [selected.sheetId] });
      if (!found.ok) throw new Error('Expected text search');
      expect(found.matches[0].cell.sheetId).toBe(selected.sheetId);
      expect(await session.submit(command(session, 3, 'applyEdits', { args: [request] })))
        .toMatchObject({ status: 'refused', reason: 'stale-version', committed: false });
      expect(await session.call.validateEdits(request)).toMatchObject({ ok: false, failure: { code: 'stale-version' } });
      const locked = { ...selected, range: { kind: 'a1' as const, a1: 'E1' } };
      expect(await session.submit(command(session, 4, 'applyEdits', { args: [{
        expectVersion: session.confirmedBasis.version, steps: [{ op: 'setCellInputs', target: locked, inputs: [['bad']] }],
      }] }))).toMatchObject({ status: 'refused', reason: 'locked-target', result: { failure: { target: locked } } });
      await session.submit(command(session, 5, 'undo', { args: [] }));
      expect(await session.call.sheets()).toEqual(session.state.sheets);
      await session.submit(command(session, 6, 'undo', { args: [] }));
      expect(await session.call.readCells({ ranges: [added] })).toMatchObject({ ok: false, failure: { code: 'missing-target' } });
      expect(await session.submit(command(session, 7, 'applyEdits', { args: [{
        expectVersion: session.confirmedBasis.version, steps: [{ op: 'setCellInputs', target: added, inputs: [['bad']] }],
      }] }))).toMatchObject({ status: 'refused', reason: 'target-sheet-missing', committed: false });
      await session.submit(command(session, 8, 'redo', { args: [] }));
      const restored = await session.call.readCells({ ranges: [added] });
      expect(restored).toMatchObject({ ok: true, ranges: [{ target: added }] });
      expect(await session.call.sheets()).toEqual(session.state.sheets);
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  for (const operation of [
    { type: 'setColWidth', sheet: 0, col: 0, width: -1 },
    { type: 'setColWidth', sheet: 0, col: 0, width: 256 },
    { type: 'setRowHeight', sheet: 0, row: 0, height: -1 },
    { type: 'setRowHeight', sheet: 0, row: 0, height: 410 },
  ]) {
    test(`refuses invalid ${operation.type} dimensions before dispatch (${operation.width ?? operation.height})`, async () => {
      const { session, handle } = await trackedSession();
      const applying = spyOn(handle, 'applyOps');
      try {
        const saved = await session.save();
        const version = session.confirmedBasis.version;
        const history = handle.historyState();
        expect(await session.submit(command(session, 1, 'applyOps', { args: [[
          { type: 'renameSheet', sheet: 0, name: 'Uncommitted' }, operation,
        ]] }))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
        expect(applying).not.toHaveBeenCalled();
        expect(await session.save()).toEqual(saved);
        expect(session.confirmedBasis.version).toBe(version);
        expect(handle.historyState()).toEqual(history);
        expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '2'] })))
          .toMatchObject({ status: 'applied' });
        expect(session.failure).toBeUndefined();
      } finally { applying.mockRestore(); await session.dispose(); }
    });
  }

  for (const kind of ['chartsheet', 'dialogsheet']) {
    test(`navigates to a non-editable ${kind} without worksheet formatting`, async () => {
      const zip = await JSZip.loadAsync(bytes);
      const contentTypes = await zip.file('[Content_Types].xml')!.async('string');
      zip.file('[Content_Types].xml', contentTypes.replace(
        '/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml',
        `/xl/${kind}s/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.${kind}+xml`
      ));
      const relationships = await zip.file('xl/_rels/workbook.xml.rels')!.async('string');
      zip.file('xl/_rels/workbook.xml.rels', relationships.replace(
        '/worksheet" Target="worksheets/sheet2.xml', `/${kind}" Target="${kind}s/sheet2.xml`
      ));
      zip.file(`xl/${kind}s/sheet2.xml`, `<${kind} xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`);
      const fixture = await zip.generateAsync({ type: 'uint8array' });
      const session = await createTestWorkbookSession(fixture);
      const local = wasm.openWorkbook(fixture);
      try {
        expect(await session.submit(command(session, 1, 'setActiveSheet', { args: [1] })))
          .toMatchObject({ status: 'applied', committed: false });
        expect(session.editState).toMatchObject({ activeSheet: 1, selectionEditable: false,
          formattingAvailable: false, formatting: {} });
        expect(await session.submit(command(session, 2, 'editCell', { args: [1, 0, 0, 'bad'] })))
          .toMatchObject({ status: 'refused', committed: false });
        const saved = await session.save();
        const version = session.confirmedBasis.version;
        expect(await session.submit(command(session, 3, 'applyFormat', {
          target: selected, capturedFrom: { ...selected, sheetId: 'sheet:1' },
        }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
        expect(await session.save()).toEqual(saved);
        expect(session.confirmedBasis.version).toBe(version);
        await session.submit(command(session, 4, 'setActiveSheet', { args: [0] }));
        const nonWorksheet = a1Target('sheet:1', 'A1');
        for (const [index, [target, source]] of [[selected, nonWorksheet], [nonWorksheet, selected]].entries()) {
          const steps = [{ op: 'applyFormat' as const, target, source }];
          const localRequest = { expectVersion: local.version(), steps };
          const workerRequest = { expectVersion: version, steps };
          const preview = local.validateEdits(localRequest);
          const workerPreview = await session.call.validateEdits(workerRequest);
          expect(preview).toMatchObject({ ok: false, failure: { code: 'unsupported', target: nonWorksheet } });
          expect(local.applyEdits(localRequest)).toEqual(preview as XlsxEditRefusal);
          expect(await session.submit(command(session, 5 + index, 'applyEdits', { args: [workerRequest] })))
            .toMatchObject({ status: 'refused', reason: 'unsupported', result: workerPreview });
        }
        await session.submit(command(session, 7, 'applyOps', { args: [[merge(8, 8, 9, 9)]] }));
        expect(await session.submit(command(session, 8, 'applyEdits', { fallbackInputs: [['']], args: [{
          expectVersion: session.confirmedBasis.version, steps: [{ op: 'copyRange', source: pasteArea(8, 8, 9, 9),
            target: { ...pasteArea(0, 0, 1, 1), sheetId: 'sheet:1' } }],
        }] }))).toMatchObject({ status: 'refused', committed: false });
        expect(session.editState).toMatchObject({ selectionEditable: true, formattingAvailable: true });
        expect(session.failure).toBeUndefined();
      } finally { local.dispose(); await session.dispose(); }
    });
  }

  for (const calculation of [undefined, { nowSerial: 46_000.5, randSeed: 123456789 }]) {
    test(`safe refusals restore the ${calculation ? 'preceding' : 'absent'} calculation context`, async () => {
      const { session, handle } = await trackedSession(calculation);
      const contexts = spyOn(handle, 'setCalculationContext');
      const clock = spyOn(Date, 'now').mockReturnValue((47_000.75 - 25_569) * 86_400_000);
      const main = wasm.openWorkbook(bytes, { calculation });
      try {
        const override = { nowSerial: 50_000.25, randSeed: 987654321 };
        expect(await session.submit(command(session, 1, 'applyOps', {
          args: [[{ type: 'notAnOperation' }]], calculation: override,
        }))).toMatchObject({ status: 'refused', committed: false });
        expect(await session.submit(command(session, 2, 'applyEdits', {
          args: [{ expectVersion: session.confirmedBasis.version,
            steps: [{ op: 'setCellInputs', target: { ...selected, range: { kind: 'a1', a1: 'E1' } }, inputs: [['locked']] }] }],
          calculation: override,
        }))).toMatchObject({ status: 'refused', reason: 'locked-target', committed: false });
        expect(contexts.mock.calls).toEqual([[override], [calculation ?? null], [override], [calculation ?? null]]);
        const input = calculation ? '=NOW()+TODAY()+RANDBETWEEN(1,1000000)' : '=NOW()+TODAY()';
        await session.submit(command(session, 3, 'editCell', { args: [0, 1, 0, input] }));
        main.editCell(0, 1, 0, input);
        const request = { ranges: [{ ...selected, range: { kind: 'a1' as const, a1: 'A2' } }] };
        const expected = main.readCells(request);
        const actual = await session.call.readCells(request);
        if (!expected.ok || !actual.ok) throw new Error('Expected cell read');
        expect(actual.ranges).toEqual(expected.ranges);
        expect(actual.ranges[0].cells[0][0].value.kind).toBe('number');
        if (!calculation) expect(actual.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: 94_000.75 });
        await session.submit(command(session, 4, 'editCell', { args: [0, 4, 0, '=NOW()'], calculation: override }));
        main.setCalculationContext(override);
        main.editCell(0, 4, 0, '=NOW()');
        const overridden = await session.call.readCells({ ranges: [{ ...selected, range: { kind: 'a1', a1: 'A5' } }] });
        if (!overridden.ok) throw new Error('Expected cell read');
        expect(overridden.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: override.nowSerial });
        expect(await session.submit(command(session, 5, 'applyOps', {
          args: [[{ type: 'notAnOperation' }]], calculation: { nowSerial: 1, randSeed: 1 },
        }))).toMatchObject({ status: 'refused' });
        await session.submit(command(session, 6, 'editCell', { args: [0, 2, 0, '=NOW()+RANDBETWEEN(1,1000000)'] }));
        main.editCell(0, 2, 0, '=NOW()+RANDBETWEEN(1,1000000)');
        const latest = { ranges: [{ ...selected, range: { kind: 'a1' as const, a1: 'A3' } }] };
        const latestExpected = main.readCells(latest);
        const latestActual = await session.call.readCells(latest);
        if (!latestExpected.ok || !latestActual.ok) throw new Error('Expected cell read');
        expect(latestActual.ranges).toEqual(latestExpected.ranges);
        await session.submit(command(session, 7, 'editCell', { args: [0, 3, 0, '=TODAY()'] }));
        const today = await session.call.readCells({ ranges: [{ ...selected, range: { kind: 'a1', a1: 'A4' } }] });
        if (!today.ok) throw new Error('Expected cell read');
        expect(today.ranges[0].cells[0][0].value).toEqual({ kind: 'number', value: Math.floor(override.nowSerial) });
        expect(session.failure).toBeUndefined();
      } finally { clock.mockRestore(); contexts.mockRestore(); main.dispose(); await session.dispose(); }
    });
  }

  test('checks Enter locks without staging and validates a rectangular paste once', async () => {
    const { session, handle } = await trackedSession();
    const validating = spyOn(handle, 'validateEdits');
    const batches = spyOn(handle, 'applyEdits');
    const entering = spyOn(handle, 'editCell');
    try {
      await session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '3'] }));
      expect(entering).toHaveBeenCalledWith(0, 0, 0, '3');
      expect(batches).not.toHaveBeenCalled();
      expect(validating.mock.calls[0][0].steps).toEqual([{ op: 'patchStyle',
        target: { ...selected, range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } }, patch: {} }]);
      validating.mockClear();
      const edits = Array.from({ length: 200 }, (_, row) => Array.from({ length: 3 }, (_, col) =>
        ({ row: row + 1, col, input: String(row * 3 + col) }))).flat();
      expect(await session.submit(command(session, 2, 'editCells', { args: [0, edits] })))
        .toMatchObject({ status: 'applied' });
      expect(validating).toHaveBeenCalledTimes(1);
      expect(validating.mock.calls[0][0].steps).toHaveLength(1);
      expect(validating.mock.calls[0][0].steps[0]).toMatchObject({ op: 'patchStyle', patch: {} });
      expect((await session.call.cellInputs(0, 'A2:C201')).cells.map((row) => row.map((cell) => cell.input)))
        .toEqual(Array.from({ length: 200 }, (_, row) => Array.from({ length: 3 }, (_, col) => String(row * 3 + col))));
      expect(handle.historyState().undoDepth).toBe(2);
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect(handle.historyState().undoDepth).toBe(1);
      expect((await session.call.cellInputs(0, 'A2:C201')).cells.flat().every((cell) => cell.input === '')).toBe(true);
      expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('');
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('3');
    } finally { entering.mockRestore(); batches.mockRestore(); validating.mockRestore(); await session.dispose(); }
  });

  for (const kind of ['editCells', 'propose'] as const) {
    test(`validates sparse ${kind} in bounded chunks and commits one undo step`, async () => {
      const { session, handle } = await trackedSession();
      const validating = spyOn(handle, 'validateEdits');
      const batches = spyOn(handle, 'applyEdits');
      const pasting = spyOn(handle, 'editCells');
      const proposing = spyOn(handle, 'propose');
      try {
        const edits = Array.from({ length: 200 }, (_, index) => ({ row: index * 2 + 1, col: index % 3, input: String(index) }));
        const status = kind === 'editCells'
          ? await session.submit(command(session, 1, kind, { args: [0, edits] }))
          : await session.submit(command(session, 1, kind, { args: ['agent', null, edits.map((edit) => ({ ...edit, sheet: 0 }))] }));
        expect(status.status).toBe('applied');
        expect(validating.mock.calls.map(([request]) => request.steps.length)).toEqual([128, 72]);
        expect(validating.mock.calls.every(([request]) => request.steps.every((step) =>
          step.op === 'patchStyle' && Object.keys(step.patch).length === 0))).toBe(true);
        expect(batches).not.toHaveBeenCalled();
        expect(kind === 'editCells' ? pasting : proposing).toHaveBeenCalledTimes(1);
        if (kind === 'propose') {
          expect(handle.historyState().undoDepth).toBe(0);
          expect(await session.submit(command(session, 2, 'acceptProposal', { args: [(status.result as wasm.Proposal).id] })))
            .toMatchObject({ status: 'applied', committed: true });
        }
        expect(handle.historyState().undoDepth).toBe(1);
        expect((await session.call.cellInputs(0, 'B4')).cells[0][0].input).toBe('1');
        await session.submit(command(session, kind === 'propose' ? 3 : 2, 'undo', { args: [] }));
        expect(handle.historyState().undoDepth).toBe(0);
        expect((await session.call.cellInputs(0, 'A2:C400')).cells.flat().every((cell) => cell.input === '')).toBe(true);
      } finally { proposing.mockRestore(); pasting.mockRestore(); batches.mockRestore(); validating.mockRestore(); await session.dispose(); }
    });
  }

  test('large paste refusals leave version content and history unchanged', async () => {
    const { session, handle } = await trackedSession();
    const pasting = spyOn(handle, 'editCells');
    try {
      await session.submit(command(session, 1, 'applyOps', { args: [[
        { type: 'unmergeCells', sheet: 0, range: { start: { row: 0, col: 3 }, end: { row: 0, col: 4 } } },
        { type: 'mergeCells', sheet: 0, range: { start: { row: 401, col: 3 }, end: { row: 401, col: 4 } } },
      ]] }));
      await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '3'] }));
      await session.submit(command(session, 3, 'undo', { args: [] }));
      const saved = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const edits = Array.from({ length: 200 }, (_, index) => ({ row: index * 2 + 1, col: 0, input: String(index) }));
      let seq = 3;
      for (const [sheet, extra, reason] of [
        [0, { row: 401, col: 4, input: 'locked' }, 'locked-target'],
        [0, { row: 401, col: 0, input: 'x'.repeat(32_768) }, 'invalid-step'],
        [99, { row: 401, col: 0, input: 'missing' }, 'missing-target'],
      ] as const) {
        expect(await session.submit(command(session, ++seq, 'editCells', { args: [sheet, [...edits, extra]] })))
          .toMatchObject({ status: 'refused', reason, committed: false });
        expect(await session.save()).toEqual(saved);
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
      }
      expect(pasting).toHaveBeenCalledTimes(1);
      expect(session.failure).toBeUndefined();
    } finally { pasting.mockRestore(); await session.dispose(); }
  });

  for (const budget of ['cells', 'text'] as const) {
    test(`splits paste admission rectangles at the ${budget} budget without staging`, async () => {
      const { session, handle } = await trackedSession();
      const validating = spyOn(handle, 'validateEdits');
      const pasting = spyOn(handle, 'editCells');
      const batches = spyOn(handle, 'applyEdits');
      const cellsBudget = workbookAdmissionBudget.cells;
      if (budget === 'cells') workbookAdmissionBudget.cells = 1_000;
      try {
        const edits = budget === 'cells'
          ? Array.from({ length: 1_005 }, (_, at) => ({ row: Math.floor(at / 5) + 1, col: at % 5, input: '7' }))
          : Array.from({ length: 40 }, (_, col) => ({ row: 1, col, input: 'x'.repeat(32_767) }));
        expect(await session.submit(command(session, 1, 'editCells', { args: [0, edits] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(validating).toHaveBeenCalledTimes(2);
        for (const [request] of validating.mock.calls) {
          expect(request.steps.length).toBeLessThanOrEqual(128);
          let cells = 0;
          for (const step of request.steps) {
            expect(step).toMatchObject({ op: 'patchStyle', patch: {} });
            if (step.op !== 'patchStyle' || step.target.range.kind !== 'rowCol') throw new Error('Expected rectangle');
            const { start, end } = step.target.range;
            cells += (end.row - start.row + 1) * (end.col - start.col + 1);
          }
          expect(cells).toBeLessThanOrEqual(workbookAdmissionBudget.cells);
          if (budget === 'text') expect(cells * 32_767).toBeLessThanOrEqual(1_048_576);
          expect(new TextEncoder().encode(JSON.stringify(request)).length).toBeLessThanOrEqual(16 * 1024 * 1024);
        }
        expect(pasting).toHaveBeenCalledTimes(1);
        expect(batches).not.toHaveBeenCalled();
        expect(handle.historyState().undoDepth).toBe(1);
        const last = edits[edits.length - 1];
        expect(handle.cell(0, last.row, last.col).input).toBe(last.input);
        await session.submit(command(session, 2, 'undo', { args: [] }));
        expect(handle.cell(0, last.row, last.col).input).toBe('');
        expect(handle.cell(0, 1, 0).input).toBe('');
        expect(session.failure).toBeUndefined();
      } finally {
        workbookAdmissionBudget.cells = cellsBudget;
        batches.mockRestore(); pasting.mockRestore(); validating.mockRestore(); await session.dispose();
      }
    });
  }

  test('paste admission splits at the engine batch cell limit', async () => {
    expect(workbookAdmissionBudget.cells).toBe(100_000);
    const { session, handle } = await trackedSession();
    const validating = spyOn(handle, 'validateEdits');
    try {
      expect(await session.submit(command(session, 1, 'editCells', { args: [0, [{ row: 1, col: 0, input: '7' }]] })))
        .toMatchObject({ status: 'applied', committed: true });
      const [request] = validating.mock.calls[0]!;
      const step = request.steps[0]!;
      if (step.op !== 'patchStyle' || step.target.range.kind !== 'rowCol') throw new Error('Expected rectangle');
      const { start } = step.target.range;
      const rectangle = (rows: number) => ({ ...request, expectVersion: handle.version(), steps: [{ ...step,
        target: { ...step.target, range: { kind: 'rowCol' as const, start, end: { row: start.row + rows - 1, col: start.col + 4 } } } }] });
      const admitted = handle.validateEdits(rectangle(20_000));
      expect(admitted.ok ? 'ok' : admitted.failure).toBe('ok');
      const refused = handle.validateEdits(rectangle(20_001));
      expect(refused.ok).toBe(false);
      if (!refused.ok) expect(refused.failure.code).toBe('limit-exceeded');
    } finally { validating.mockRestore(); await session.dispose(); }
  });

  test('single-cell receipts retain recalculated and limited addresses on other sheets', async () => {
    const session = await createTestWorkbookSession(bytes);
    const main = wasm.openWorkbook(bytes);
    try {
      const setup: [number, number, number, string][] = [
        [0, 1_048_575, 16_383, '1'],
        [1, 0, 0, '=Data!A1*3'],
        [1, 0, 1, '=SUM(Data!A1:XFD1048576)'],
      ];
      let seq = 0;
      for (const args of setup) {
        main.editCell(...args);
        await session.submit(command(session, ++seq, 'editCell', { args }));
      }
      const status = await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, '7'] }));
      const expected = main.editCell(0, 0, 0, '7');
      const actual = status.result as wasm.EditResult;
      expect(actual.changed ?? []).toEqual(expected.changed ?? []);
      expect(actual.changed ?? []).toContain('B1');
      expect(actual.changed ?? []).toContain('Other!A1');
      expect(actual.limitedCells ?? []).toEqual(expected.limitedCells ?? []);
      expect(actual.limitedCells ?? []).toContain('Other!B1');
      main.setActiveSheet(1);
      await session.submit(command(session, ++seq, 'setActiveSheet', { args: [1] }));
      const inactive = await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, '8'] }));
      const inactiveExpected = main.editCell(0, 0, 0, '8');
      const inactiveActual = inactive.result as wasm.EditResult;
      expect(inactiveActual.changed ?? []).toEqual(inactiveExpected.changed ?? []);
      expect(inactiveActual.changed ?? []).toContain('Data!B1');
      expect(inactiveActual.changed ?? []).toContain('A1');
      expect(inactiveActual.limitedCells ?? []).toEqual(inactiveExpected.limitedCells ?? []);
      expect(inactiveActual.limitedCells ?? []).toContain('B1');
    } finally { main.dispose(); await session.dispose(); }
  });

  test('large selections report unavailable formatting and retain all intersecting merges', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', { args: [0, 'A1', { bold: true }] }));
      expect(session.editState.formatting?.bold).toBe(true);
      const selection = { ...selected, range: { kind: 'a1' as const, a1: 'A1:E20001' }, activeCell: { row: 0, col: 0 } };
      await session.submit(command(session, 2, 'select', { selection }));
      expect(session.editState).toMatchObject({ formattingAvailable: false, formatting: {},
        mergedRanges: [{ start: { row: 0, col: 3 }, end: { row: 0, col: 4 } }] });
      await session.submit(command(session, 3, 'select', { selection: { ...selected, range: { kind: 'a1', a1: 'A1:B1' } } }));
      expect(session.editState.formattingAvailable).toBe(true);
      expect(session.editState.formatting?.bold).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('sheet navigation preserves explicit selections and same-sheet noops', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const first = { ...selected, range: { kind: 'a1' as const, a1: 'B2:C3' }, activeCell: { row: 2, col: 2 } };
      await session.submit(command(session, 1, 'select', { selection: first }));
      expect(await session.submit(command(session, 2, 'setActiveSheet', { args: [0] })))
        .toMatchObject({ status: 'noop', committed: false });
      expect(session.selection).toEqual(first);
      const destination = { ...first, sheetId: 'sheet:1' };
      expect(await session.submit(command(session, 3, 'setActiveSheet', { args: [1], selection: destination })))
        .toMatchObject({ status: 'applied', committed: false });
      expect(session.selection).toEqual(destination);
      expect(await session.submit(command(session, 4, 'setActiveSheet', { args: [1] })))
        .toMatchObject({ status: 'noop', committed: false });
      expect(session.selection).toEqual(destination);
      const replacement = { ...destination, range: { kind: 'a1' as const, a1: 'D4' }, activeCell: { row: 3, col: 3 } };
      expect(await session.submit(command(session, 5, 'setActiveSheet', { args: [1], selection: replacement })))
        .toMatchObject({ status: 'applied', committed: false });
      expect(session.selection).toEqual(replacement);
    } finally { await session.dispose(); }
  });

  test('pipelines anchored commands on confirmed basis', async () => {
    const sent: WorkbookCommand[] = [];
    const session = await createTestWorkbookSession(bytes, (transport) => {
      const batched = batchRequests(transport);
      return { ...batched, listen(listener) {
        return batched.listen((message) => {
          const input = capturedWorkbookCommand(message);
          if (input) sent.push(input);
          listener(message);
        });
      } };
    });
    try {
      const basis = session.confirmedBasis;
      const first = session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '3'], target: selected }));
      const second = session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '4'], target: selected }, 1));
      expect(session.confirmedBasis).toEqual(basis);
      expect(await first).toMatchObject({ seq: 1, status: 'applied', committed: true });
      expect(await second).toMatchObject({ seq: 2, status: 'applied', committed: true });
      expect(sent.map((item) => item.basis)).toEqual([basis, basis]);
      expect((await session.call.cellInputs(0, 'A1:B1')).cells[0].map((cell) => cell.input)).toEqual(['4', '=A1*2']);
      expect(session.throughSeq).toBe(2);
      expect(session.presentedThroughSeq).toBe(0);
      expect(session.confirmedBasis.version).toBe(await session.call.version());
    } finally { await session.dispose(); }
  });

  test('refusal preserves content history and worker usability', async () => {
    const session = await createTestWorkbookSession(bytes);
    const acks: WorkbookAck[] = [];
    session.onAck((ack) => { acks.push(ack); });
    try {
      await session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '3'] }));
      const before = await session.save();
      const version = session.confirmedBasis.version;
      const refused = await session.submit(command(session, 2, 'applyEdits', { args: [{
        expectVersion: 'stale', steps: [{ op: 'setCellInputs', target: selected, inputs: [['9']] }],
      }] }));
      expect(refused).toMatchObject({ status: 'refused', reason: 'stale-version', committed: false, affectedSeqs: [2] });
      expect(await session.save()).toEqual(before);
      expect(session.confirmedBasis.version).toBe(version);
      expect(session.failure).toBeUndefined();
      expect(await session.submit(command(session, 3, 'undo', { args: [] }))).toMatchObject({ status: 'applied' });
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('1');
      expect(acks[acks.length - 1]?.editState).toMatchObject({ canUndo: false, canRedo: true });
    } finally { await session.dispose(); }
  });

  test('reports every seq including cancelled dependents', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    const acks: WorkbookAck[] = [];
    session.onAck((ack) => { acks.push(ack); });
    try {
      const pending = [
        session.submit(command(session, 1, 'editCell', { args: [99, 0, 0, 'bad'] })),
        session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, 'dependent'] }, 1)),
        session.submit(command(session, 3, 'editCell', { args: [0, 0, 0, 'transitive'] }, 2)),
        session.submit(command(session, 4, 'editCell', { args: [0, 0, 0, 'independent'] })),
      ];
      expect((await Promise.all(pending)).map((status) => status.status)).toEqual(['refused', 'cancelled', 'cancelled', 'applied']);
      expect(acks.flatMap((ack) => ack.statuses).map((status) => status.seq)).toEqual([1, 2, 3, 4]);
      expect(session.throughSeq).toBe(4);
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('independent');
    } finally { await session.dispose(); }
  });

  test('deduplicates command delivery', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const input = command(session, 1, 'editCell', { args: [0, 0, 0, '9'] });
      const first = await session.submit(input);
      await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '10'] }));
      const version = session.confirmedBasis.version;
      expect(await session.submit(input)).toEqual(first);
      expect(session.confirmedBasis.version).toBe(version);
      expect(session.throughSeq).toBe(2);
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('9');
    } finally { await session.dispose(); }
  });

  test('noops and invalid payloads advance throughSeq without moving version', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const before = session.confirmedBasis.version;
      expect(await session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '1'] })))
        .toMatchObject({ status: 'noop', committed: false });
      expect(await session.submit({ ...command(session, 2, 'undo', { args: [] }),
        payload: { args: ['invalid'] } } as unknown as WorkbookCommand))
        .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
      expect(session.throughSeq).toBe(2);
      expect(session.confirmedBasis.version).toBe(before);
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('refuses locked targets before changing content or history', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const saved = await session.save();
      expect(await session.submit(command(session, 1, 'editCell', { args: [0, 0, 4, 'locked'] })))
        .toMatchObject({ status: 'refused', reason: 'locked-target', committed: false });
      expect(await session.save()).toEqual(saved);
      expect(await session.submit(command(session, 2, 'undo', { args: [] }))).toMatchObject({ status: 'noop' });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('rejects wrong identity and epoch without consuming the sequence', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const input = command(session, 1, 'editCell', { args: [0, 0, 0, '3'] });
      await expect(session.call.command({ ...input, incarnation: 'retired' })).rejects.toThrow();
      await expect(session.call.command({ ...input, basis: { ...input.basis, epoch: input.basis.epoch + 1 } }))
        .rejects.toThrow();
      expect(await session.submit(input)).toMatchObject({ status: 'applied' });
      expect(session.throughSeq).toBe(1);
    } finally { await session.dispose(); }
  });

  test('known precommit op validation errors refuse and leave the worker usable', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const saved = await session.save();
      let seq = 0;
      for (const ops of [
        [{ type: 'notAnOperation' }],
        [{ type: 'insertRows', sheet: 0, at: 0, count: 0 }],
        [{ type: 'renameSheet', sheet: 1, name: 'Data' }],
        [{ type: 'removeSheet', index: 1 }, { type: 'removeSheet', index: 0 }],
        [{ type: 'setHyperlinks', sheet: 0, hyperlinks: [{
          range: { start: { row: 1, col: 0 }, end: { row: 1, col: 0 } },
        }] }],
      ]) {
        expect(await session.submit(command(session, ++seq, 'applyOps', { args: [ops] })))
          .toMatchObject({ status: 'refused', committed: false });
      }
      expect(await session.save()).toEqual(saved);
      expect(await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied' });
      await expect(session.call.applyEdits({ expectVersion: session.confirmedBasis.version, steps: [] })).rejects.toThrow();
    } finally { await session.dispose(); }
  });

  test('native structural refusal leaves earlier staged operations uncommitted', async () => {
    const calculation = { nowSerial: 46_000.5, randSeed: 123456789 };
    const { session, handle } = await trackedSession(calculation);
    const contexts = spyOn(handle, 'setCalculationContext');
    try {
      await session.submit(command(session, 1, 'applyOps', { args: [[{ type: 'setCell', sheet: 0,
        at: { row: 1, col: 0 }, cell: { value: { kind: 'empty' }, formula: 'SUM(', style: null } }]] }));
      const saved = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      const override = { nowSerial: 50_000.25, randSeed: 987654321 };
      expect(await session.submit(command(session, 2, 'applyOps', { args: [[
        { type: 'renameSheet', sheet: 1, name: 'Uncommitted' },
        { type: 'insertRows', sheet: 0, at: 0, count: 1 },
      ]], calculation: override }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
      expect(await session.save()).toEqual(saved);
      expect(handle.version()).toBe(version);
      expect(handle.historyState()).toEqual(history);
      expect(contexts.mock.calls).toEqual([[override], [calculation]]);
      expect(session.state.sheets[1].name).toBe('Other');
      expect(await session.submit(command(session, 3, 'editCell', { args: [0, 2, 0, '=NOW()'] })))
        .toMatchObject({ status: 'applied' });
      expect(handle.readCells({ ranges: [{ ...selected, range: { kind: 'a1', a1: 'A3' } }] }))
        .toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: calculation.nowSerial } }]] }] });
      expect(session.failure).toBeUndefined();
    } finally { contexts.mockRestore(); await session.dispose(); }
  });

  test('picture commands are refused in a shared workbook, which goes on', async () => {
    const source = wasm.openWorkbook(plainBytes);
    source.addPicture(0, 'B2', testPicture());
    const file = source.save();
    source.dispose();
    const reader = wasm.openWorkbook(file);
    const [{ id }] = reader.pictures(0);
    reader.dispose();
    const session = await createTestWorkbookSession(file, undefined, { collaborative: true, clientId: 9311 });
    try {
      const edges = { left: 0, top: 0, right: 12, bottom: 8 };
      const before = await session.save();
      const refused = async (seq: number, kind: WorkbookCommand['kind'], args: unknown[]) => {
        expect(await session.submit(command(session, seq, kind, { args })))
          .toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
        expect(await session.save()).toEqual(before);
        expect(session.failure).toBeUndefined();
      };
      await refused(1, 'addPicture', [0, 'C4', testPicture()]);
      await refused(2, 'movePicture', [0, id, 4, 4]);
      await refused(3, 'resizePicture', [0, id, edges]);
      await refused(4, 'removePicture', [0, id]);
      expect(await session.submit(command(session, 5, 'editCell', { args: [0, 0, 0, 'goes on'] }))).toMatchObject({ status: 'applied' });
    } finally { await session.dispose(); }
  });

  test('picture commands match direct edits and undo one at a time', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    const handle = wasm.openWorkbook(plainBytes);
    try {
      const draft = testPicture();
      const { pictureId: local, ...result } = handle.addPicture(0, 'B2', draft);
      const added = await session.submit(command(session, 1, 'addPicture', { args: [0, 'B2', draft] }));
      const { pictureId, ...worker } = added.result as typeof result & { pictureId: string };
      expect(worker).toEqual(result);
      expect(pictureId).not.toBe(local);
      const edges = { left: 0, top: 0, right: 12, bottom: 8 };
      let seq = 1;
      const check = async (kind: WorkbookReplayMethod, args: unknown[], expected: wasm.EditResult) => {
        const status = await session.submit(command(session, ++seq, kind, { args }));
        expect(status.result).toEqual(expected);
        expect(await session.save()).toEqual(handle.save());
      };
      await check('movePicture', [0, pictureId, 20, 10], handle.movePicture(0, local, 20, 10));
      await check('resizePicture', [0, pictureId, edges], handle.resizePicture(0, local, edges));
      await check('removePicture', [0, pictureId], handle.removePicture(0, local));
      for (let i = 0; i < 4; i++) await check('undo', [], handle.undo());
      expect(session.editState.canUndo).toBe(false);
      await check('redo', [], handle.redo());
    } finally { handle.dispose(); await session.dispose(); }
  });

  test('takes a picture whose bytes come from another frame', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    const bytes = runInNewContext('Uint8Array.from(bytes)', { bytes: [...testPicture().bytes] }) as Uint8Array;
    try {
      expect(bytes instanceof Uint8Array).toBe(false);
      expect(await session.submit(command(session, 1, 'addPicture', { args: [0, 'B2', { ...testPicture(), bytes }] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(bytes).toHaveLength(testPicture().bytes.length);
    } finally { await session.dispose(); }
  });

  test('invalid pictures and stale IDs leave the worker and workbook intact', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    const draft = testPicture();
    const pixels = draft.bytes.slice();
    new DataView(pixels.buffer).setUint32(16, 16_777_217);
    try {
      const before = await session.save();
      const version = session.confirmedBasis.version;
      let seq = 0;
      const refuse = async (reason: string, payload: unknown, kind: WorkbookCommand['kind'] = 'addPicture') => {
        expect(await session.submit(command(session, ++seq, kind, payload)))
          .toMatchObject({ status: 'refused', reason, committed: false });
        expect(session.confirmedBasis.version).toBe(version);
        expect(await session.save()).toEqual(before);
        expect(session.failure).toBeUndefined();
      };
      for (const pictureId of ['bad#id', '', 1, null]) {
        await refuse('invalid-command', { args: [0, 'A1', draft], pictureId });
      }
      for (const size of [{ width: NaN }, { height: Infinity }]) {
        await refuse('invalid-command', { args: [0, 'A1', { ...draft, ...size }] });
      }
      await refuse('invalid-command', { args: [0, 'A1', { ...draft, bytes: Uint16Array.from(draft.bytes) }] });
      await refuse('missing-target', { args: [99, 'A1', draft] });
      await refuse('invalid-step', { args: [0, 'XFE1', draft] });
      await refuse('stale-target', { args: [0, 'missing', 1, 0] }, 'movePicture');
      await refuse('invalid-command', { args: [0, 'A1', draft, { protectedSheets: 'allow' }] });
      for (const patch of [{ width: -1 }, { altText: '\u0001' }, { bytes: Uint8Array.of(0) }, { contentType: 'image/jpeg' }]) {
        await refuse('invalid-step', { args: [0, 'A1', { ...draft, ...patch }] });
      }
      for (const data of [pixels, new Uint8Array(8 * 1024 * 1024 + 1)]) {
        await refuse('limit-exceeded', { args: [0, 'A1', { ...draft, bytes: data }] });
      }
      await session.submit(command(session, ++seq, 'setReadOnly', { readOnly: true }));
      await refuse('read-only', { args: [0, 'A1', draft] });
    } finally { await session.dispose(); }
  });

  test('a remote sheet change invalidates a numeric picture target', async () => {
    const peer = wasm.openWorkbook(plainBytes, { collaborative: true, clientId: 850 });
    const session = await createTestWorkbookSession(plainBytes, undefined, { collaborative: true, clientId: 851 });
    try {
      const insert = command(session, 2, 'addPicture', { args: [0, 'B2', testPicture()] });
      peer.applyOps([{ type: 'addSheet', index: 2, name: 'New' }]);
      expect(await session.submit(command(session, 1, 'applyUpdate', { update: peer.encodeStateAsUpdate() })))
        .toMatchObject({ status: 'applied' });
      const before = await session.save();
      expect(await session.submit(insert)).toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(await session.save()).toEqual(before);
      expect(session.failure).toBeUndefined();
    } finally { peer.dispose(); await session.dispose(); }
  });

  test('protected sheets refuse picture commands without changing the file', async () => {
    const session = await createTestWorkbookSession(protectedBytes);
    try {
      const before = await session.save();
      expect(await session.submit(command(session, 1, 'addPicture', { args: [0, 'A1', testPicture()] })))
        .toMatchObject({ status: 'refused', reason: 'locked-target', committed: false });
      expect(await session.save()).toEqual(before);
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('raw inserts refuse bad IDs, positions and anchor kinds', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    const from = { row: 1, col: 1, rowOff: 0, colOff: 0 };
    const extent = { cx: 457200, cy: 457200 };
    const add = { type: 'addPicture', sheet: 0, picture: 'pixel', contentType: 'image/png',
      data: btoa(String.fromCharCode(...testPicture().bytes)), anchor: { kind: 'oneCell', from, extent } };
    try {
      const before = await session.save();
      let seq = 0;
      for (const [patch, reason] of [
        [{ picture: 'bad#id' }, 'invalid-command'],
        [{ index: 1 }, 'invalid-step'],
        [{ anchor: { kind: 'absolute', pos: { x: 0, y: 0 }, extent } }, 'invalid-step'],
      ] as const) {
        expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[{ ...add, ...patch }]] })))
          .toMatchObject({ status: 'refused', reason, committed: false });
        expect(await session.save()).toEqual(before);
        expect(session.failure).toBeUndefined();
      }
    } finally { await session.dispose(); }
  });

  for (const condition of ['full workbook', 'full drawing', 'unreadable drawing']) {
    test(`an insert into a ${condition} leaves the document and worker intact`, async () => {
      const zip = await JSZip.loadAsync(condition === 'full workbook' ? plainBytes : bytes);
      const path = 'xl/drawings/drawing1.xml';
      if (condition === 'full workbook') {
        for (let i = 0; i < 4980; i++) zip.file(`part${i}.xml`, '<part/>');
      } else if (condition === 'full drawing') {
        const anchor = '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9525" cy="9525"/><xdr:clientData/></xdr:absoluteAnchor>';
        const drawing = await zip.file(path)!.async('string');
        zip.file(path, drawing.replace('</xdr:wsDr>', anchor.repeat(4095) + '</xdr:wsDr>'));
      } else {
        zip.file(path, '<unsupported/>');
      }
      const session = await createTestWorkbookSession(await zip.generateAsync({ type: 'uint8array' }));
      try {
        const before = await session.save();
        const reason = condition === 'unreadable drawing' ? 'unsupported' : 'limit-exceeded';
        expect(await session.submit(command(session, 1, 'addPicture', { args: [0, 'A1', testPicture()] })))
          .toMatchObject({ status: 'refused', reason, committed: false });
        expect(await session.save()).toEqual(before);
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });
  }

  for (const kind of ['applyOps', 'moveChart', 'addPicture'] as const) {
    test(`native shared drawing ${kind} refusal leaves both sheets and the worker unchanged`, async () => {
      const zip = await JSZip.loadAsync(bytes);
      const columns = kind === 'moveChart' ? '<cols><col min="1" max="6" width="0" customWidth="1"/></cols>' : '';
      zip.file('xl/worksheets/sheet2.xml', `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${columns}<sheetData/><drawing r:id="rId1"/></worksheet>`);
      zip.file('xl/worksheets/_rels/sheet2.xml.rels', await zip.file('xl/worksheets/_rels/sheet1.xml.rels')!.async('string'));
      const session = await createTestWorkbookSession(await zip.generateAsync({ type: 'uint8array' }));
      try {
        const saved = await session.save();
        const version = session.confirmedBasis.version;
        const intent = kind === 'applyOps'
          ? command(session, 1, 'applyOps', { args: [[{ type: 'insertRows', sheet: 0, at: 4, count: 1 }]] })
          : kind === 'addPicture' ? command(session, 1, kind, { args: [0, 'A1', testPicture()] })
          : command(session, 1, 'moveChart', { args: [0, 'xl/drawings/drawing1.xml#0', 24, 12] });
        expect(await session.submit(intent))
          .toMatchObject({ status: 'refused', reason: kind === 'moveChart' ? 'invalid-step' : 'unsupported', committed: false });
        expect(await session.save()).toEqual(saved);
        expect(session.confirmedBasis.version).toBe(version);
        expect(await session.call.version()).toBe(version);
        expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '2'] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });
  }

  test('native chart frame drift refuses an anchor recorded before a move', async () => {
    const session = await createTestWorkbookSession(bytes);
    const anchor = { kind: 'twoCell', from: { col: 0, colOff: 0, row: 3, rowOff: 0 },
      to: { col: 5, colOff: 0, row: 15, rowOff: 0 }, edit_as: 'twoCell' };
    try {
      expect(await session.submit(command(session, 1, 'moveChart', { args: [0, 'xl/drawings/drawing1.xml#0', 24, 12] })))
        .toMatchObject({ status: 'applied', committed: true });
      const saved = await session.save();
      const version = session.confirmedBasis.version;
      expect(await session.submit(command(session, 2, 'applyOps', { args: [[{ type: 'setChartAnchor', sheet: 0,
        frame: 'xl/drawings/drawing1.xml#0', part: 'xl/charts/chart1.xml', from: anchor, to: anchor }]] })))
        .toMatchObject({ status: 'refused', reason: 'stale-target', committed: false });
      expect(await session.save()).toEqual(saved);
      expect(session.confirmedBasis.version).toBe(version);
      expect(await session.call.version()).toBe(version);
      expect(await session.submit(command(session, 3, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('native forced proposal acceptance refuses text made too long by a format change', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const proposed = await session.submit(command(session, 1, 'propose', {
        args: ['agent', null, [{ sheet: 0, row: 0, col: 0, input: `="${'x'.repeat(32_765)}"` }]],
      }));
      expect(proposed).toMatchObject({ status: 'applied', committed: false });
      expect(await session.submit(command(session, 2, 'setNumberFormat', { args: [0, 'A1', 'plainText'] })))
        .toMatchObject({ status: 'applied', committed: true });
      const saved = await session.save();
      const version = session.confirmedBasis.version;
      expect(await session.submit(command(session, 3, 'acceptProposal', { args: [(proposed.result as wasm.Proposal).id, { force: true }] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
      expect(await session.save()).toEqual(saved);
      expect(session.confirmedBasis.version).toBe(version);
      expect(await session.call.version()).toBe(version);
      expect(await session.submit(command(session, 4, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('native anchor validation refuses unsupported changes and invalid geometry', async () => {
    const session = await createTestWorkbookSession(bytes);
    const from = { kind: 'twoCell', from: { col: 0, colOff: 0, row: 3, rowOff: 0 },
      to: { col: 5, colOff: 0, row: 15, rowOff: 0 }, edit_as: 'twoCell' };
    try {
      let seq = 0;
      for (const [to, reason] of [
        [{ ...from, edit_as: 'oneCell' }, 'unsupported'],
        [{ kind: 'oneCell', from: from.from, extent: { cx: 800_000, cy: 1_000_000 } }, 'unsupported'],
        [{ ...from, from: { ...from.from, colOff: -1 } }, 'invalid-step'],
        [{ ...from, to: from.from }, 'invalid-step'],
        [{ ...from, to: { ...from.to, col: 16_384 } }, 'invalid-step'],
        [{ ...from, to: { ...from.to, colOff: 2 ** 40 } }, 'invalid-step'],
      ] as const) {
        const saved = await session.save();
        const version = session.confirmedBasis.version;
        expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[{ type: 'setChartAnchor', sheet: 0,
          frame: 'xl/drawings/drawing1.xml#0', part: 'xl/charts/chart1.xml', from, to }]] })))
          .toMatchObject({ status: 'refused', reason, committed: false });
        expect(await session.save()).toEqual(saved);
        expect(session.confirmedBasis.version).toBe(version);
        expect(await session.call.version()).toBe(version);
        expect(await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, String(seq)] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(session.failure).toBeUndefined();
      }
    } finally { await session.dispose(); }
  });

  for (const field of ['defined name', 'chart reference', 'chart xml'] as const) {
    test(`native rename refuses an invalid ${field} before commit`, async () => {
      const zip = await JSZip.loadAsync(bytes);
      const formula = `Data!$A$1&amp;"${'x'.repeat(32_755)}"`;
      if (field === 'defined name') {
        const workbook = await zip.file('xl/workbook.xml')!.async('string');
        zip.file('xl/workbook.xml', workbook.replace('</workbook>',
          `<definedNames><definedName name="NearLimit">${formula}</definedName></definedNames></workbook>`));
      } else if (field === 'chart reference') {
        const chart = await zip.file('xl/charts/chart1.xml')!.async('string');
        const reference = `(${Array(2_047).fill('Data!$A$1').join(',')},Data!$A1)`;
        zip.file('xl/charts/chart1.xml', chart.replace('Data!$A$1:$B$1', reference)
          .replace(/<c:numCache>.*?<\/c:numCache>/s, ''));
      }
      const session = await createTestWorkbookSession(await zip.generateAsync({ type: 'uint8array' }));
      try {
        const saved = await session.save();
        const version = session.confirmedBasis.version;
        expect(await session.submit(command(session, 1, 'applyOps', {
          args: [[{ type: 'renameSheet', sheet: 0, name: field === 'chart xml' ? 'Data\u0001' : 'LongerData' }]],
        }))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
        expect(await session.save()).toEqual(saved);
        expect(session.confirmedBasis.version).toBe(version);
        expect(await session.call.version()).toBe(version);
        expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '2'] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(session.failure).toBeUndefined();
      } finally { await session.dispose(); }
    });
  }

  test('staged style errors refuse without committing preceding operations', async () => {
    const { session, handle } = await trackedSession();
    try {
      const saved = await session.save();
      const version = handle.version();
      const history = handle.historyState();
      let seq = 0;
      for (const patch of [{ fontSize: 0 }, { fontSize: 401 }, { fontFamily: '' }, { textColor: 'invalid' }, { fillColor: 'invalid' }]) {
        expect(await session.submit(command(session, ++seq, 'applyOps', { args: [[
          { type: 'renameSheet', sheet: 1, name: 'Uncommitted' },
          { type: 'patchRangeStyle', sheet: 0, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 0 } }, patch },
        ]] }))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
        expect(await session.save()).toEqual(saved);
        expect(handle.version()).toBe(version);
        expect(handle.historyState()).toEqual(history);
      }
      expect(await session.submit(command(session, ++seq, 'patchRangeStyle', { args: [0, 'A1', { fontSize: 0 }] })))
        .toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false });
      expect(handle.historyState()).toEqual(history);
      expect(await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('patchRangeStyle refuses unknown style and border keys without failing the session', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const version = await session.call.version();
      let seq = 0;
      for (const patch of [
        { bold: true, underlin: true },
        { border: { preset: 'all', colour: '#000000' } },
        { fontFamily: '\ud800' },
      ]) {
        expect(await session.submit(command(session, ++seq, 'patchRangeStyle', { args: [0, 'A1', patch] })))
          .toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
        expect(await session.call.version()).toBe(version);
      }
      expect(await session.submit(command(session, ++seq, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  for (const refusal of [
    { method: 'setNumberFormat', message: 'number format table is full', reason: 'limit-exceeded' },
    { method: 'applyOps', message: 'formula at sheet 0, B1 cannot be safely rewritten', reason: 'unsupported' },
    { method: 'applyOps', message: 'defined name Dynamic cannot be safely rewritten', reason: 'unsupported' },
    { method: 'applyOps', message: 'chart reference in xl/charts/chart1.xml cannot be safely rewritten', reason: 'unsupported' },
    { method: 'applyOps', message: 'xl/tables/table1.xml references cells this edit would move, and it cannot be rewritten', reason: 'unsupported' },
    { method: 'applyOps', message: 'sheet name contains a character xml cannot carry, and the workbook references the sheet', reason: 'invalid-step' },
    { method: 'applyOps', message: "the data validation formulas on sheet 'Other' cannot follow the sheet rename", reason: 'invalid-step' },
    { method: 'applyOps', message: "the sparkline formulas on sheet 'Q1 Sales' cannot follow the sheet rename", reason: 'invalid-step' },
    { method: 'applyOps', message: "the extension data validation formulas on sheet 'Other' cannot follow the sheet removal", reason: 'invalid-step' },
  ] as const) {
    for (const fault of ['precommit', 'postcommit', 'trap'] as const) {
      test(`${fault} ${refusal.message} retains refusal and context guards`, async () => {
        const calculation = { nowSerial: 46_000.5, randSeed: 123456789 };
        const override = { nowSerial: 50_000.25, randSeed: 987654321 };
        const { session, handle } = await trackedSession(calculation);
        const contexts = spyOn(handle, 'setCalculationContext');
        const failing = spyOn(handle, refusal.method).mockImplementation(() => {
          if (fault === 'postcommit') handle.editCell(0, 2, 0, 'committed');
          throw fault === 'trap' ? new WebAssembly.RuntimeError(refusal.message) : new Error(refusal.message);
        });
        try {
          const saved = await session.save();
          const version = handle.version();
          const history = handle.historyState();
          const intent = refusal.method === 'setNumberFormat'
            ? command(session, 1, 'setNumberFormat', { args: [0, 'A1', { type: 'custom', pattern: '0.0000' }], calculation: override })
            : command(session, 1, 'applyOps', { args: [[{ type: 'insertRows', sheet: 0, at: 0, count: 1 }]], calculation: override });
          if (fault === 'precommit') {
            expect(await session.submit(intent)).toMatchObject({ status: 'refused', reason: refusal.reason, committed: false });
            expect(contexts.mock.calls).toEqual([[override], [calculation]]);
            expect(await session.save()).toEqual(saved);
            expect(handle.version()).toBe(version);
            expect(handle.historyState()).toEqual(history);
            failing.mockRestore();
            expect(await session.submit(command(session, 2, 'editCell', { args: [0, 2, 0, '=NOW()'] })))
              .toMatchObject({ status: 'applied' });
            expect(handle.readCells({ ranges: [{ ...selected, range: { kind: 'a1', a1: 'A3' } }] }))
              .toMatchObject({ ok: true, ranges: [{ cells: [[{ value: { kind: 'number', value: calculation.nowSerial } }]] }] });
            expect(session.failure).toBeUndefined();
          } else {
            await expect(session.submit(intent)).rejects.toBeInstanceOf(SessionFailure);
            expect(session.failure?.code).toBe(fault === 'trap' ? 'trap' : 'crash');
            expect(contexts.mock.calls).toEqual([[override]]);
          }
        } finally { failing.mockRestore(); contexts.mockRestore(); await session.dispose(); }
      });
    }
  }

  for (const fault of [
    { error: new WebAssembly.RuntimeError('bad ops: trap'), committed: false, code: 'trap' },
    { error: new Error('bad ops: failure after commit'), committed: true, code: 'crash' },
  ] as const) {
    test(`does not turn a ${fault.code} into a safe op refusal`, async () => {
      const { session, handle } = await trackedSession();
      const apply = handle.applyOps.bind(handle);
      const failing = spyOn(handle, 'applyOps').mockImplementation((...args) => {
        if (fault.committed) apply(...args);
        throw fault.error;
      });
      try {
        await expect(session.submit(command(session, 1, 'applyOps', {
          args: [[{ type: 'renameSheet', sheet: 1, name: 'Renamed' }]],
        }))).rejects.toBeInstanceOf(SessionFailure);
        expect(session.failure?.code).toBe(fault.code);
        await expect(session.save()).rejects.toBeInstanceOf(SessionFailure);
      } finally { failing.mockRestore(); await session.dispose(); }
    });
  }

  test('applies worker-captured formatting without a peer', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      await session.submit(command(session, 1, 'patchRangeStyle', { args: [0, 'B1', { bold: true }] }));
      const captured = await session.call.captureFormat(0, 'B1');
      expect(captured).toMatchObject({ rows: 1, columns: 1 });
      expect(await session.submit(command(session, 2, 'applyFormat', {
        target: selected, capturedFrom: { ...selected, range: { kind: 'a1', a1: 'B1' } },
      }))).toMatchObject({ status: 'applied', committed: true });
      await session.submit(command(session, 3, 'select', { selection: selected }));
      expect(session.editState.formatting?.bold).toBe(true);
      await session.submit(command(session, 4, 'patchRangeStyle', { args: [0, 'B1', { bold: false }] }));
      await session.submit(command(session, 5, 'applyFormat', { args: [0, 'A2', captured] }));
      await session.submit(command(session, 6, 'select', { selection: {
        ...selected, range: { kind: 'a1', a1: 'A2' },
      } }));
      expect(session.editState.formatting?.bold).toBe(true);
    } finally { await session.dispose(); }
  });

  test('formats merged ranges through every formatting mutator', async () => {
    const { session, handle } = await trackedSession();
    const main = wasm.openWorkbook(bytes);
    const validating = spyOn(handle, 'validateEdits');
    try {
      main.patchRangeStyle(0, 'B1', { bold: true });
      const format = main.captureFormat(0, 'B1');
      let seq = 0;
      for (const kind of ['patchRangeStyle', 'setNumberFormat', 'applyFormat'] as const) {
        const payload: WorkbookCommandPayload<typeof kind> = kind === 'patchRangeStyle'
          ? { args: [0, 'D1:E1', { bold: true }] } : kind === 'setNumberFormat'
          ? { args: [0, 'D1:E1', 'percent'] } : { args: [0, 'D1:E1', format] };
        const status = await session.submit(command(session, ++seq, kind, payload));
        expect(status).toMatchObject({ status: 'applied', committed: true });
        expect(handle.selectionFormatting(0, 'D1:E1')).toMatchObject(kind === 'setNumberFormat'
          ? { numberFormat: 'percent' } : { bold: true });
        expect(handle.mergedRanges(0, 'D1:E1')).toEqual([{ start: { row: 0, col: 3 }, end: { row: 0, col: 4 } }]);
        await session.submit(command(session, ++seq, 'undo', { args: [] }));
        expect(handle.selectionFormatting(0, 'D1:E1')).toMatchObject({ bold: false, numberFormat: 'automatic' });
      }
      expect(validating).not.toHaveBeenCalled();
      expect(session.failure).toBeUndefined();
    } finally { validating.mockRestore(); main.dispose(); await session.dispose(); }
  });

  test('save fences accepted commands and ordered reads', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const first = session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '11'] }));
      const second = session.submit(command(session, 2, 'editCell', { args: [0, 0, 1, '=A1+1'] }, 1));
      const saved = session.save();
      const read = session.call.cellInputs(0, 'A1:B1');
      const reopened = wasm.openWorkbook(await saved);
      try {
        expect(reopened.cell(0, 0, 0).input).toBe('11');
        expect(reopened.cell(0, 0, 1).input).toBe('=A1+1');
        expect((await read).cells[0][0].input).toBe('11');
        await Promise.all([first, second]);
      } finally { reopened.dispose(); }
    } finally { await session.dispose(); }
  });

  test('pushes formatting history calculation and catalog changes without unchanged fields', async () => {
    const session = await createTestWorkbookSession(bytes);
    const acks: WorkbookAck[] = [];
    session.onAck((ack) => { acks.push(ack); });
    try {
      await session.submit(command(session, 1, 'select', { selection: selected }));
      expect(acks[acks.length - 1]?.editState).toMatchObject({ canUndo: false, canRedo: false, formatting: { bold: false } });
      expect(acks[acks.length - 1]?.editState?.calculation).toBeDefined();
      expect(acks[acks.length - 1]?.editState?.sheets).toHaveLength(2);
      await session.submit(command(session, 2, 'patchRangeStyle', { args: [0, 'A1', { bold: true }] }));
      expect(acks[acks.length - 1]?.editState).toMatchObject({ canUndo: true, formatting: { bold: true } });
      expect(acks[acks.length - 1]?.editState?.sheets).toBeUndefined();
      await session.submit(command(session, 3, 'select', { selection: selected }));
      expect(acks[acks.length - 1]?.editState).toBeUndefined();
      await session.submit(command(session, 4, 'applyOps', { args: [[{ type: 'renameSheet', sheet: 0, name: 'Renamed' }]] }));
      expect(acks[acks.length - 1]?.editState?.sheets?.[0].name).toBe('Renamed');
    } finally { await session.dispose(); }
  });

  test('content-only Enter commits reuse selection formatting merges and catalogs', async () => {
    const { session, handle } = await trackedSession();
    await session.submit(command(session, 1, 'select', { selection: selected }));
    const formatting = spyOn(handle, 'selectionFormatting');
    const merges = spyOn(handle, 'mergedRanges');
    const catalog = spyOn(handle, 'readCells');
    const info = spyOn(handle, 'sheetInfo');
    const acks: WorkbookAck[] = [];
    session.onAck((ack) => { acks.push(ack); });
    try {
      for (let seq = 2; seq <= 21; seq++) {
        expect(await session.submit(command(session, seq, 'editCell', { args: [0, 1, 0, String(seq)] })))
          .toMatchObject({ status: 'applied', committed: true });
      }
      expect(formatting).not.toHaveBeenCalled();
      expect(merges).not.toHaveBeenCalled();
      expect(catalog).not.toHaveBeenCalled();
      expect(info).not.toHaveBeenCalled();
      expect(acks.every((ack) => !ack.editState?.formatting && !ack.editState?.mergedRanges && !ack.editState?.sheets)).toBe(true);
      await session.submit(command(session, 22, 'patchRangeStyle', { args: [0, 'A1', { bold: true }] }));
      expect(formatting).toHaveBeenCalledTimes(1);
      expect(merges).not.toHaveBeenCalled();
      expect(session.editState.formatting?.bold).toBe(true);
      await session.submit(command(session, 23, 'applyOps', { args: [[
        { type: 'mergeCells', sheet: 0, range: { start: { row: 0, col: 0 }, end: { row: 0, col: 1 } } },
      ]] }));
      expect(merges).toHaveBeenCalledTimes(1);
      expect(catalog).toHaveBeenCalledTimes(1);
      expect(session.editState.mergedRanges).toEqual([{ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }]);
      await session.submit(command(session, 24, 'undo', { args: [] }));
      expect(session.editState.mergedRanges).toEqual([]);
    } finally { info.mockRestore(); catalog.mockRestore(); merges.mockRestore(); formatting.mockRestore(); await session.dispose(); }
  });

  test('history anchors append without scans and truncate only discarded redo entries', async () => {
    const handle = wasm.openWorkbook(bytes);
    const identity = { session: 'history', incarnation: 'worker' };
    const state = createWorkbookCommandState(identity, { epoch: 1, version: handle.version() }, selected, handle.sheetInfo().sheetIds);
    const truncations: number[] = [];
    state.historySelections = new Proxy(state.historySelections, {
      ownKeys() { throw new Error('History anchors must not be scanned'); },
      get(target, property, receiver) {
        if (property === Symbol.iterator || ['keys', 'values', 'entries', 'forEach'].includes(String(property))) {
          throw new Error('History anchors must not be traversed');
        }
        return Reflect.get(target, property, receiver);
      },
      set(target, property, value, receiver) {
        if (property === 'length') truncations.push(value);
        return Reflect.set(target, property, value, receiver);
      },
    });
    let seq = 0;
    const host = createWorkbookCommandHost({ handle, state,
      frame: () => { throw new Error('Unexpected history frame'); } });
    const send = async <K extends WorkbookCommand['kind']>(kind: K, payload: WorkbookCommandPayload<K>) => {
      const result = await host.command({ ...identity, seq: ++seq, basis: { epoch: 1, version: handle.version() },
        kind, payload } as WorkbookCommand);
      return isTransferResult(result) ? result.value : result;
    };
    try {
      for (let at = 0; at < 40; at++) {
        await send('editCell', { args: [0, 1, 0, String(at)], selection: { ...selected, range: { kind: 'a1', a1: `A${at + 2}` } } });
      }
      expect(truncations).toEqual([]);
      await send('undo', { args: [] });
      await send('undo', { args: [] });
      const branchSelection = structuredClone(state.selection);
      const after = { ...selected, range: { kind: 'a1' as const, a1: 'C3' } };
      await send('editCell', { args: [0, 1, 0, 'branch'], selection: after });
      expect(truncations).toEqual([39]);
      expect((await send('redo', { args: [] })).statuses[0].status).toBe('noop');
      await send('undo', { args: [] });
      expect(state.selection).toEqual(branchSelection);
      await send('redo', { args: [] });
      expect(state.selection).toEqual({ ...selected, activeCell: { row: 1, col: 0 },
        range: { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 1, col: 0 } } });
      expect(handle.cell(0, 1, 0).input).toBe('branch');
    } finally { handle.dispose(); }
  });

  for (const targeted of [false, true]) {
    test(`redo selects the edited cell after Enter and independent navigation${targeted ? ' with a stable target' : ''}`, async () => {
      const { session, handle } = await trackedSession();
      const edited = { ...selected, activeCell: { row: 2, col: 2 },
        range: { kind: 'rowCol' as const, start: { row: 2, col: 2 }, end: { row: 2, col: 2 } } };
      const next = { ...selected, range: { kind: 'a1' as const, a1: 'C4' }, activeCell: { row: 3, col: 2 } };
      const elsewhere = { ...selected, range: { kind: 'a1' as const, a1: 'B2' } };
      const acks: WorkbookAck[] = [];
      session.onAck((ack) => { acks.push(ack); });
      try {
        await session.submit(command(session, 1, 'select', { selection: edited }));
        await session.submit(command(session, 2, 'editCell', {
          args: targeted ? [1, 0, 0, '4242'] : [0, 2, 2, '4242'],
          ...(targeted ? { target: edited } : {}), selection: next,
        }));
        expect(session.selection).toEqual(next);
        expect(handle.cell(0, 2, 2).input).toBe('4242');
        await session.submit(command(session, 3, 'select', { selection: elsewhere }));
        await session.submit(command(session, 4, 'undo', { args: [] }));
        expect(session.selection).toEqual(edited);
        expect(handle.cell(0, 2, 2).input).toBe('');
        await session.submit(command(session, 5, 'select', { selection: edited }));
        await session.submit(command(session, 6, 'redo', { args: [] }));
        expect(session.selection).toEqual(edited);
        expect(handle.cell(0, 2, 2).input).toBe('4242');
        await session.submit(command(session, 7, 'undo', { args: [] }));
        await session.submit(command(session, 8, 'select', { selection: elsewhere }));
        await session.submit(command(session, 9, 'redo', { args: [] }));
        expect(session.selection).toEqual(edited);
        expect(acks[acks.length - 1]?.selection).toEqual(edited);
        expect(handle.cell(0, 2, 2).input).toBe('4242');
      } finally { await session.dispose(); }
    });
  }

  test('undo redo restore worker selection and history availability', async () => {
    const session = await createTestWorkbookSession(bytes);
    const acks: WorkbookAck[] = [];
    session.onAck((ack) => { acks.push(ack); });
    try {
      await session.submit(command(session, 1, 'select', { selection: selected }));
      await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '5'], selection: {
        ...selected, range: { kind: 'a1', a1: 'A2' },
      } }));
      await session.submit(command(session, 3, 'undo', { args: [] }));
      expect(acks[acks.length - 1]?.selection).toEqual(selected);
      expect(acks[acks.length - 1]?.editState).toMatchObject({ canUndo: false, canRedo: true });
      await session.submit(command(session, 4, 'redo', { args: [] }));
      expect(acks[acks.length - 1]?.selection).toEqual({ ...selected, activeCell: { row: 0, col: 0 },
        range: { kind: 'rowCol', start: { row: 0, col: 0 }, end: { row: 0, col: 0 } } });
      expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe('5');
    } finally { await session.dispose(); }
  });

  test('setReadOnly is an ordered mode fence', async () => {
    const session = await createTestWorkbookSession(bytes, batchRequests);
    try {
      const commands = [
        command(session, 1, 'editCell', { args: [0, 0, 0, '2'] }),
        command(session, 2, 'setReadOnly', { readOnly: true }),
        command(session, 3, 'undo', { args: [] }),
        command(session, 4, 'select', { selection: { ...selected, range: { kind: 'a1', a1: 'A2' } } }),
        command(session, 5, 'setReadOnly', { readOnly: false }),
        command(session, 6, 'undo', { args: [] }),
      ];
      expect((await Promise.all(commands.map((item) => session.submit(item)))).map((status) => status.status))
        .toEqual(['applied', 'applied', 'refused', 'applied', 'applied', 'applied']);
    } finally { await session.dispose(); }
  });

  test('unknown failure after mutation starts is terminal', async () => {
    const original = wasm.openWorkbook;
    let handle: wasm.WorkbookHandle | undefined;
    const opening = spyOn(wasm, 'openWorkbook').mockImplementation((...args) => {
      handle = original(...args);
      return handle;
    });
    let session: WorkbookSession;
    try { session = await createTestWorkbookSession(bytes); }
    finally { opening.mockRestore(); }
    if (!handle) throw new Error('Missing worker handle');
    const edit = handle.editCell.bind(handle);
    const failing = spyOn(handle, 'editCell').mockImplementation((...args) => {
      edit(...args);
      throw new Error('post-commit failure');
    });
    try {
      await expect(session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '8'] })))
        .rejects.toBeInstanceOf(SessionFailure);
      expect(session.failure?.code).toBe('crash');
      await expect(session.save()).rejects.toBeInstanceOf(SessionFailure);
    } finally { failing.mockRestore(); await session.dispose(); }
  });

  test('reads a sheet edit in a workbook with a protected structure as a locked target', () => {
    const message = "the workbook's structure is protected against adding sheets";
    expect(classifyRefusal(new Error(message), 'applyOps')).toMatchObject({
      reason: 'locked-target', result: { ok: false, failure: { code: 'locked-target', message } },
    });
  });

  test('structural refusals carry the engine message and what the edit would have broken', () => {
    for (const [method, message, cause] of [
      ['applyOps', 'xl/charts/chart1.xml references cells this edit would move, and it cannot be rewritten', 'chart'],
      ['applyOps', 'xl/drawings/drawing2.xml references cells this edit would move, and it cannot be rewritten', 'chart'],
      ['applyOps', 'xl/tables/table1.xml references cells this edit would move, and it cannot be rewritten', 'table'],
      ['applyOps', 'xl/pivotTables/pivotTable1.xml references cells this edit would move, and it cannot be rewritten', 'pivot'],
      ['applyOps', 'xl/pivotCache/pivotCacheDefinition1.xml references cells this edit would move, and it cannot be rewritten', 'pivot'],
      ['applyOps', 'xl/workbook.xml references cells this edit would move, and it cannot be rewritten', 'other'],
      ['applyOps', 'chart reference in xl/charts/chart1.xml cannot be safely rewritten', 'chart'],
      ['applyOps', 'anchor 0 of xl/drawings/drawing1.xml is held by two sheets that disagree on where it sits', 'chart'],
      ['applyOps', 'chart xl/charts/chart1.xml cannot change how it follows a grid edit', 'chart'],
      ['resizeChart', 'chart xl/drawings/drawing1.xml#0 is pinned to the sheet and cannot be resized', 'chart'],
      ['resizeChart', 'chart xl/drawings/drawing1.xml#0 cannot be resized: a one-cell extent is not written back', 'chart'],
      ['applyOps', 'formula at sheet 0, B1 cannot be safely rewritten', 'other'],
      ['applyOps', 'defined name Dynamic cannot be safely rewritten', 'other'],
      ['editCell', 'table header edit is unsupported: formulas are not supported in Excel table headers', 'table'],
      ['editCells', 'table header edit is unsupported: cannot rename table Sales column Region: a reference in xl/tables/table1.xml cannot be safely rewritten', 'table'],
      ['applyOps', 'table header edit is unsupported: table header edits are not supported in a shared session', 'table'],
      ['applyOps', 'cannot move sheet 0 tracks: merged range B4:D5 crosses the moved tracks', 'other'],
      ['applyOps', 'cannot move sheet 0 tracks: table Sales covers the moved tracks', 'table'],
      ['applyOps', 'table "Sales" covers cells this edit would move, and tables cannot be moved yet', 'table'],
      ['applyOps', 'Table Sales cannot lose its header or totals row. Edit it in another application.', 'table'],
      ['undo', 'Table Sales keeps a formula that names cells. Edit it in another application.', 'table'],
      ['redo', 'Table Sales keeps a formula that names cells. Edit it in another application.', 'table'],
      ['undo', 'The workbook was changed outside the undo history since this step, so the step cannot be undone or redone.', 'other'],
      ['redo', 'The workbook was changed outside the undo history since this step, so the step cannot be undone or redone.', 'other'],
      ['undo', 'formula at sheet 0, A3 cannot be safely rewritten', 'other'],
      ['redo', 'formula at sheet 0, A3 cannot be safely rewritten', 'other'],
      ['undo', 'defined name Dynamic cannot be safely rewritten', 'other'],
      ['redo', 'defined name Dynamic cannot be safely rewritten', 'other'],
      ['undo', 'chart reference in xl/charts/chart1.xml cannot be safely rewritten', 'chart'],
      ['redo', 'chart reference in xl/charts/chart1.xml cannot be safely rewritten', 'chart'],
      ['undo', 'row insertion would discard content at the sheet boundary', 'other'],
      ['redo', 'row insertion would discard content at the sheet boundary', 'other'],
      ['undo', 'column insertion would discard content at the sheet boundary', 'other'],
      ['redo', 'column insertion would discard content at the sheet boundary', 'other'],
      ['undo', 'row insertion would push a chart anchor past the sheet boundary', 'other'],
      ['redo', 'row insertion would push a chart anchor past the sheet boundary', 'other'],
      ['undo', 'column insertion would push a chart anchor past the sheet boundary', 'other'],
      ['redo', 'column insertion would push a chart anchor past the sheet boundary', 'other'],
      ['applyOps', 'cannot move sheet 1 tracks: the run or its destination is outside the worksheet', 'other'],
      ['applyOps', 'In this workbook, insert or delete rows and columns in a step of their own.', 'other'],
      ['applyOps', 'cannot move sheet 0 tracks: the source run is outside the worksheet', 'other'],
      ['applyOps', 'cannot move sheet 0 tracks: moving rows or columns is not supported yet', 'other'],
      ['fillRange', 'fill cannot safely preserve hyperlinks', 'fill'],
      ['fillRange', 'fill cannot safely preserve comments', 'fill'],
      ['fillRange', 'fill cannot safely preserve data validations', 'fill'],
      ['fillRange', 'fill cannot safely preserve conditional formats', 'fill'],
      ['moveRange', 'range move cannot safely preserve charts', 'chart'],
      ['moveRange', 'range move cannot safely preserve Excel tables', 'table'],
      ['moveRange', 'range move cannot safely preserve merged cells', 'other'],
      ['moveRange', 'xl/pivotTables/pivotTable1.xml references cells this move would relocate, and it cannot be rewritten', 'pivot'],
      ['moveRange', 'xl/worksheets/sheet1.xml contains worksheet features a cell move cannot safely preserve', 'other'],
      ['moveRange', 'Cells with pictures stay where they are.', 'other'],
    ] as const) {
      expect(structuralRefusalCause(message)).toBe(cause);
      expect(classifyRefusal(new Error(message), method)).toMatchObject({
        reason: 'unsupported',
        result: { failure: { code: 'unsupported', cause, message } },
      });
    }
    for (const message of [
      'structural operations are unavailable in collaborative mode',
      'collaborative sheets can only be added at the end of the workbook',
    ]) {
      const refusal = classifyRefusal(new Error(message), 'applyOps');
      expect(refusal?.reason).toBe('unsupported');
      expect(refusal?.result).toBeUndefined();
    }
  });

  test('table header refusals keep the worker usable and preserve the batch failure code', async () => {
    const zip = await JSZip.loadAsync(plainBytes);
    const base = 'http://schemas.openxmlformats.org';
    const rels = `${base}/officeDocument/2006/relationships`;
    const main = `${base}/spreadsheetml/2006/main`;
    const types = await zip.file('[Content_Types].xml')!.async('string');
    zip.file('[Content_Types].xml', types.replace('</Types>',
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>'));
    const sheet = await zip.file('xl/worksheets/sheet1.xml')!.async('string');
    zip.file('xl/worksheets/sheet1.xml', sheet
      .replace('<c r="A1"><v>1</v></c>', '<c r="A1" t="inlineStr"><is><t>Region</t></is></c>')
      .replace('</worksheet>', `<tableParts count="1"><tablePart xmlns:r="${rels}" r:id="rIdTable"/></tableParts></worksheet>`));
    zip.file('xl/worksheets/_rels/sheet1.xml.rels',
      `<Relationships xmlns="${base}/package/2006/relationships"><Relationship Id="rIdTable" Type="${rels}/table" Target="../tables/table1.xml"/></Relationships>`);
    zip.file('xl/tables/table1.xml',
      `<table xmlns="${main}" id="1" displayName="Sales" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="Region"/></tableColumns></table>`);
    const session = await createTestWorkbookSession(await zip.generateAsync({ type: 'uint8array' }));
    try {
      const expectVersion = session.confirmedBasis.version;
      const message = 'table header edit is unsupported: formulas are not supported in Excel table headers';
      const unsupported = { status: 'refused', reason: 'unsupported', committed: false,
        result: { failure: { code: 'unsupported', cause: 'table', message } } };
      expect(await session.submit(command(session, 1, 'editCell', { args: [0, 0, 0, '=1+1'] })))
        .toMatchObject(unsupported);
      expect(await session.submit(command(session, 2, 'applyOps', { args: [[{
        type: 'setCell', sheet: 0, at: { row: 0, col: 0 },
        cell: { value: { kind: 'empty' }, formula: '1+1', style: null },
      }]] }))).toMatchObject(unsupported);
      expect(await session.submit(command(session, 3, 'applyEdits', { args: [{
        expectVersion, steps: [{ op: 'setCellInputs', target: selected, inputs: [['=1+1']] }],
      }] }))).toMatchObject({ status: 'refused', reason: 'invalid-step', committed: false,
        result: { failure: { code: 'invalid-step', message } } });
      expect(await session.submit(command(session, 4, 'applyOps', { args: [[
        { type: 'deleteRows', sheet: 0, at: 0, count: 1 },
      ]] }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false,
        result: { failure: { code: 'unsupported', cause: 'table',
          message: 'Table Sales cannot lose its header or totals row. Edit it in another application.' } } });
      expect(session.confirmedBasis.version).toBe(expectVersion);
      expect(session.failure).toBeUndefined();
      expect(await session.submit(command(session, 5, 'editCell', { args: [0, 2, 0, '8'] })))
        .toMatchObject({ status: 'applied', committed: true });
    } finally { await session.dispose(); }
  });

  test('an unsupported column move is an ordinary structural refusal', async () => {
    const session = await createTestWorkbookSession(bytes);
    try {
      const saved = await session.save();
      const version = session.confirmedBasis.version;
      expect(await session.submit(command(session, 1, 'applyOps', { args: [[
        { type: 'moveCols', sheet: 0, col: 3, count: 1, before: 5 },
      ]] }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false,
        result: { failure: { code: 'unsupported', cause: 'other',
          message: 'cannot move sheet 0 tracks: moving rows or columns is not supported yet' } } });
      expect(await session.save()).toEqual(saved);
      expect(session.confirmedBasis.version).toBe(version);
      expect(await session.submit(command(session, 2, 'editCell', { args: [0, 0, 0, '2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(session.failure).toBeUndefined();
    } finally { await session.dispose(); }
  });

  test('copy origin errors from batch edits are classified as invalid commands', () => {
    expect(classifyRefusal(new Error('bad edit args: copy origin is outside the grid'), 'editCells'))
      .toMatchObject({ reason: 'invalid-command' });
    expect(classifyRefusal(new Error('bad chart resize args: missing field `sheet`'), 'resizeChart'))
      .toMatchObject({ reason: 'invalid-command' });
  });

  test('out-of-grid copy origins are classified refusals without changing state', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      const before = await session.save();
      for (const [index, copyFrom] of [
        { row: 1_048_576, col: 0 }, { row: 0, col: 16_384 },
        { row: Number.MAX_SAFE_INTEGER, col: 0 },
      ].entries()) {
        expect(await session.submit(command(session, index + 1, 'editCells', {
          args: [0, [{ row: 2, col: 2, input: '=A1', copyFrom }]],
        }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
        expect(await session.save()).toEqual(before);
        expect(session.failure).toBeUndefined();
      }
      expect(await session.submit(command(session, 4, 'editCell', { args: [0, 2, 2, 'valid'] })))
        .toMatchObject({ status: 'applied', committed: true });
    } finally { await session.dispose(); }
  });

  test('copied formula origins survive worker command validation and undo', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      expect(await session.submit(command(session, 1, 'editCells', {
        args: [0, [
          { row: 2, col: 2, input: '=A1+$B$1+$A1+A$1', copyFrom: { row: 0, col: 2 } },
          { row: 3, col: 2, input: '=SUM(A1:B2)', copyFrom: { row: 0, col: 2 } },
          { row: 2, col: 3, input: '=A1' },
        ]],
      }))).toMatchObject({ status: 'applied', committed: true });
      const inputs = await session.call.cellInputs(0, 'C3:D4');
      expect(inputs.cells.map((row) => row.map((cell) => cell.input))).toEqual([
        ['=A3+$B$1+$A3+A$1', '=A1'], ['=SUM(A4:B5)', ''],
      ]);
      expect(await session.submit(command(session, 2, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(0, 'C3')).cells[0][0].input).toBe('');
    } finally { await session.dispose(); }
  });

  test('fillRange tiles copied cells and refuses protected features without mutating', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      expect(await session.submit(command(session, 1, 'editCell', {
        args: [0, 0, 0, '7'],
      }))).toMatchObject({ status: 'applied', committed: true });
      const before = session.confirmedBasis.version;
      expect(await session.submit(command(session, 2, 'fillRange', {
        args: [0, 'A1', 'A1:A3'],
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(session.confirmedBasis.version).not.toBe(before);
      expect((await session.call.cellInputs(0, 'A1:A3')).cells.map((row) => row[0].input))
        .toEqual(['7', '7', '7']);
      expect(await session.submit(command(session, 3, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('');
    } finally { await session.dispose(); }

    const refusing = await createTestWorkbookSession(bytes);
    try {
      const version = refusing.confirmedBasis.version;
      expect(await refusing.submit(command(refusing, 1, 'fillRange', {
        args: [0, 'A1', 'A1:E2'],
      }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
      expect(refusing.confirmedBasis.version).toBe(version);
      expect((await refusing.call.cellInputs(0, 'A1:E2')).cells.flat()
        .filter((cell) => cell.input !== '').map((cell) => cell.a1)).toEqual(['A1', 'B1']);
    } finally { await refusing.dispose(); }
  });

  test('fillRange refuses locked or restyled destinations on a protected sheet and fills unlocked ones', async () => {
    const session = await createTestWorkbookSession(protectedBytes);
    const inputs = async () => (await session.call.cellInputs(0, 'A1:C2')).cells
      .map((row) => row.map((cell) => cell.input));
    try {
      const version = session.confirmedBasis.version;
      let seq = 0;
      for (const [source, destination, message] of [
        ['B1', 'B1:C1', 'C1 is locked on protected sheet "Protected"'],
        ['B1', 'B1:C2', 'C1 is locked on protected sheet "Protected"'],
        ['A1', 'A1:B1', 'sheet "Protected" is protected'],
      ] as const) {
        expect(await session.submit(command(session, ++seq, 'fillRange', { args: [0, source, destination] })))
          .toMatchObject({ status: 'refused', reason: 'locked-target', committed: false,
            result: { failure: { code: 'locked-target', message } } });
        expect(session.confirmedBasis.version).toBe(version);
        expect(await inputs()).toEqual([['1', '2', ''], ['', '4', '']]);
      }
      expect(await session.submit(command(session, ++seq, 'fillRange', { args: [0, 'B1', 'B1:B2'] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(await inputs()).toEqual([['1', '2', ''], ['', '2', '']]);
    } finally { await session.dispose(); }
  });

  for (const calculation of [undefined, { nowSerial: 46_000.5, randSeed: 123456789 }]) {
    test(`applyEdits commands refuse a protectedSheets override ${calculation ? 'with' : 'without'} a calculation context`, async () => {
      const session = await createTestWorkbookSession(protectedBytes, undefined, { calculation });
      const edit = (a1: string, input: string) => ({
        expectVersion: session.confirmedBasis.version, source: 'agent',
        steps: [{ op: 'setCellInputs', target: { sheetId: 'sheet:0', range: { kind: 'a1', a1 } }, inputs: [[input]] }],
      });
      const inputs = async () => (await session.call.cellInputs(0, 'A1:B1')).cells[0].map((cell) => cell.input);
      try {
        const version = session.confirmedBasis.version;
        let seq = 0;
        for (const a1 of ['A1', 'B1']) {
          expect(await session.submit(command(session, ++seq, 'applyEdits', {
            args: [{ ...edit(a1, 'through'), protectedSheets: 'allow' }],
          }))).toMatchObject({ status: 'refused', reason: 'invalid-command', committed: false });
          expect(session.confirmedBasis.version).toBe(version);
          expect(await inputs()).toEqual(['1', '2']);
        }
        expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [edit('A1', 'through')] })))
          .toMatchObject({ status: 'refused', reason: 'locked-target', committed: false });
        expect(await inputs()).toEqual(['1', '2']);
        expect(await session.submit(command(session, ++seq, 'applyEdits', { args: [edit('B1', 'typed')] })))
          .toMatchObject({ status: 'applied', committed: true });
        expect(await inputs()).toEqual(['1', 'typed']);
      } finally { await session.dispose(); }
    });
  }

  test('moveRange rewrites dependent formulas and undoes through worker commands', async () => {
    const session = await createTestWorkbookSession(plainBytes);
    try {
      expect(await session.submit(command(session, 1, 'moveRange', {
        args: [0, 'A1', 'C3'],
      }))).toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(0, 'A1:C3')).cells).toEqual([
        [{ a1: 'A1', input: '', isFormula: false }, { a1: 'B1', input: '=C3*2', isFormula: true }, { a1: 'C1', input: '', isFormula: false }],
        [{ a1: 'A2', input: '', isFormula: false }, { a1: 'B2', input: '', isFormula: false }, { a1: 'C2', input: '', isFormula: false }],
        [{ a1: 'A3', input: '', isFormula: false }, { a1: 'B3', input: '', isFormula: false }, { a1: 'C3', input: '1', isFormula: false }],
      ]);
      expect(await session.submit(command(session, 2, 'editCell', {
        args: [0, 0, 2, '=SUM(B1:C3)'],
      }))).toMatchObject({ status: 'applied', committed: true });
      expect(await session.submit(command(session, 3, 'moveRange', {
        args: [0, 'C3', 'D4'],
      }))).toMatchObject({ status: 'refused', reason: 'unsupported', committed: false });
      expect(await session.submit(command(session, 4, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect(await session.submit(command(session, 5, 'undo', { args: [] })))
        .toMatchObject({ status: 'applied', committed: true });
      expect((await session.call.cellInputs(0, 'A1:B1')).cells[0]).toEqual([
        { a1: 'A1', input: '1', isFormula: false },
        { a1: 'B1', input: '=A1*2', isFormula: true },
      ]);
      expect((await session.call.cellInputs(0, 'C3')).cells[0][0].input).toBe('');
    } finally { await session.dispose(); }
  });

  for (const kind of Object.keys(WORKBOOK_REPLAY_MUTATORS) as WorkbookReplayMethod[]) {
    test(`applies replay mutator ${kind} without an edit peer`, async () => {
      const source = kind === 'moveRange' || kind === 'fillRange' ? plainBytes : bytes;
      const session = await createTestWorkbookSession(source);
      let seq = 0;
      const send = (op: WorkbookCommand) => session.submit(op);
      const main = wasm.openWorkbook(source);
      try {
        let payload: WorkbookCommandPayload<WorkbookReplayMethod>;
        switch (kind) {
          case 'editCell': payload = { args: [0, 0, 0, '7'] }; break;
          case 'editCells': payload = { args: [0, [{ row: 0, col: 0, input: '7' }]] }; break;
          case 'applyEdits': payload = { args: [{ expectVersion: session.confirmedBasis.version,
            steps: [{ op: 'setCellInputs', target: selected, inputs: [['7']] }] }] }; break;
          case 'applyOps': payload = { args: [[{ type: 'insertRows', sheet: 0, at: 3, count: 1 }]] }; break;
          case 'patchRangeStyle': payload = { args: [0, 'A1', { bold: true }] }; break;
          case 'setNumberFormat': payload = { args: [0, 'A1', 'percent'] }; break;
          case 'applyFormat':
            main.patchRangeStyle(0, 'B1', { bold: true });
            payload = { args: [0, 'A1', main.captureFormat(0, 'B1')] };
            break;
          case 'addPicture': payload = { args: [0, 'B2', testPicture()] }; break;
          case 'movePicture':
          case 'resizePicture':
          case 'removePicture': {
            const added = await send(command(session, ++seq, 'addPicture', { args: [0, 'B2', testPicture()] }));
            const { pictureId } = added.result as { pictureId: string };
            payload = kind === 'movePicture' ? { args: [0, pictureId, 24, 12] }
              : kind === 'resizePicture' ? { args: [0, pictureId, { left: 0, top: 0, right: 24, bottom: 12 }] }
              : { args: [0, pictureId] };
            break;
          }
          case 'moveChart': {
            const chart = main.displayList({ x: 0, y: 0, width: 800, height: 800 }).charts?.find((item) => item.movable);
            if (!chart) throw new Error('Missing synthetic movable chart');
            payload = { args: [0, chart.id, 24, 12] };
            break;
          }
          case 'resizeChart': {
            const chart = main.displayList({ x: 0, y: 0, width: 800, height: 800 }).charts?.find((item) => item.resizable);
            if (!chart) throw new Error('Missing synthetic resizable chart');
            payload = { args: [0, chart.id, { left: 0, top: 0, right: 24, bottom: 12 }] };
            break;
          }
          case 'moveRange': payload = { args: [0, 'A1', 'A2'] }; break;
          case 'fillRange': payload = { args: [0, 'A1', 'A1:A2'] }; break;
          case 'setActiveSheet': payload = { args: [1] }; break;
          case 'undo':
          case 'redo':
            await send(command(session, ++seq, 'editCell', { args: [0, 0, 0, '7'] }));
            if (kind === 'redo') await send(command(session, ++seq, 'undo', { args: [] }));
            payload = { args: [] };
            break;
          case 'propose': payload = { args: ['agent', null, [{ sheet: 0, row: 0, col: 0, input: '7' }]] }; break;
          case 'acceptProposal':
          case 'rejectProposal': {
            const proposed = await send(command(session, ++seq, 'propose', {
              args: ['agent', null, [{ sheet: 0, row: 0, col: 0, input: '7' }]],
            }));
            payload = { args: [(proposed.result as wasm.Proposal).id] };
            break;
          }
        }
        const before = session.confirmedBasis.version;
        const status = await send(command(session, ++seq, kind, payload));
        expect(status.status).toBe('applied');
        expect(session.failure).toBeUndefined();
        expect(session.throughSeq).toBe(seq);
        if (kind === 'setActiveSheet' || kind === 'propose' || kind === 'rejectProposal') {
          expect(status.committed).toBe(false);
          expect(session.confirmedBasis.version).toBe(before);
        } else {
          expect(status.committed).toBe(true);
          expect(session.confirmedBasis.version).not.toBe(before);
        }
        if (['editCell', 'editCells', 'applyEdits', 'acceptProposal', 'redo', 'undo'].includes(kind)) {
          expect((await session.call.cellInputs(0, 'A1')).cells[0][0].input).toBe(kind === 'undo' ? '1' : '7');
        }
        if (kind === 'moveRange') expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('1');
        if (kind === 'fillRange') expect((await session.call.cellInputs(0, 'A2')).cells[0][0].input).toBe('1');
        if (kind === 'patchRangeStyle' || kind === 'applyFormat') expect(session.editState.formatting?.bold).toBe(true);
        if (kind === 'setNumberFormat') expect(session.editState.formatting?.numberFormat).toBe('percent');
        if (kind === 'setActiveSheet') expect(session.state.activeSheet).toBe(1);
        if (kind === 'rejectProposal') expect(status.result).toBe(true);
      } finally { main.dispose(); await session.dispose(); }
    });
  }
});
