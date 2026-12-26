import { beforeAll, describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';

import type { DataValidationRule } from './loader';
import { initWasm, openWorkbook } from './loader';

const FIXTURE = resolve(import.meta.dir, '../../test-fixtures/defined-names.xlsx');
const WASM = resolve(import.meta.dir, './generated/xlsx_wasm_bg.wasm');

beforeAll(async () => {
  await initWasm(readFileSync(WASM));
});

const target = (a1: string) => ({ sheetId: 'sheet:0', range: { kind: 'a1' as const, a1 } });

describe('data validations', () => {
  test('a rule is added, read, saved, partly replaced, removed and undone', () => {
    const handle = openWorkbook(new Uint8Array(readFileSync(FIXTURE)));
    try {
      const rule: DataValidationRule = { type: 'list', values: ['Yes', 'No'], errorStyle: 'warning', error: 'Pick one' };
      const added = handle.applyEdits({ expectVersion: handle.version(),
        steps: [{ op: 'addDataValidation', target: target('X1:X9'), rule }] });
      expect(added).toMatchObject({ ok: true, applied: true });
      const reopened = openWorkbook(handle.save());
      try {
        expect(reopened.dataValidations(0, 'X4')).toMatchObject([{ ranges: ['X1:X9'], rule, extension: false }]);
        const range = { start: { row: 0, col: 23 }, end: { row: 3, col: 23 } };
        reopened.applyOps([{ type: 'addDataValidation', sheet: 0, range,
          rule: { type: 'whole', operator: 'between', formula1: '1', formula2: '9' } }]);
        const ranges = () => reopened.dataValidations(0, 'X1:X9').map((info) => info.ranges);
        expect(ranges()).toEqual([['X5:X9'], ['X1:X4']]);
        reopened.applyOps([{ type: 'removeDataValidation', sheet: 0, range }]);
        expect(ranges()).toEqual([['X5:X9']]);
        reopened.undo();
        expect(ranges()).toEqual([['X5:X9'], ['X1:X4']]);
      } finally { reopened.dispose(); }
      expect(handle.applyEdits({ expectVersion: handle.version(),
        steps: [{ op: 'addDataValidation', target: target('X1'), rule: { type: 'list', values: ['x'.repeat(256)] } }] }))
        .toMatchObject({ ok: false, failure: { code: 'invalid-step', stepIndex: 0 } });
      expect(() => handle.dataValidations(0, 'nowhere')).toThrow('invalid range nowhere');
      expect(() => handle.dataValidations(99)).toThrow();
    } finally { handle.dispose(); }
  });
});
