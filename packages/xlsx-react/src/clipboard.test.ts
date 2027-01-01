import { describe, expect, test } from 'bun:test';
import { toTsv } from '@betteroffice/xlsx';
import { CellClipboard, clipboardMarker, copyRangeStep, newClipboardMarker, parseCellClipboardText, readCellClipboard, readCellPaste } from './clipboard';
import { formatsGate } from './plugins/editGate';
import type { XlsxPluginHost } from './plugins/createXlsxPluginHost';

const owner = {};
const range = { top: 0, left: 2, bottom: 0, right: 2 };
const cells = [[{ input: '=A1+$B$1', isFormula: true }]];
const text = cells[0][0].input;

function captured(cut = false) {
  const clipboard = new CellClipboard();
  const token = clipboard.begin();
  clipboard.capture(token, { owner, sheet: 0, range, cells, cut }, true);
  const html = `<table data-betteroffice-clipboard="${token.marker}"></table>`;
  const paste = (target = range, sheet = 0) => clipboard.paste(owner, text, target, html, sheet);
  return { clipboard, token, html, paste };
}

async function withClipboard(clipboard: Partial<Clipboard>, operation: () => Promise<void>) {
  const original = Object.getOwnPropertyDescriptor(globalThis, 'navigator');
  Object.defineProperty(globalThis, 'navigator', { configurable: true, value: { clipboard } });
  try { await operation(); }
  finally {
    if (original) Object.defineProperty(globalThis, 'navigator', original);
    else Reflect.deleteProperty(globalThis, 'navigator');
  }
}

describe('cell clipboard', () => {
  function transfer(data: Record<string, string>) {
    return { types: Object.keys(data), getData: (type: string) => data[type] ?? '' };
  }

  test('missing, empty, HTML-only and image-only data paste like empty text', async () => {
    for (const data of [null, transfer({}), transfer({ 'text/html': '<b>value</b>' }), transfer({ 'image/png': 'image' })]) {
      const read = await readCellPaste(data);
      expect(read).toEqual({ text: '', html: null });
      expect(parseCellClipboardText(read.text)).toEqual([]);
    }
  });

  test('bounds pasted text and HTML in UTF-8 bytes', async () => {
    const large = '€'.repeat(6 * 1024 * 1024);
    for (const type of ['text/plain', 'text/html']) {
      await expect(readCellPaste(transfer({ 'text/plain': text, [type]: large }))).rejects.toThrow('Clipboard exceeds the 16 MiB limit');
    }
  });

  for (const cut of [false, true]) {
    test(`marked ${cut ? 'cut' : 'copy'} restores only negative numbers, even after Escape and another paste`, () => {
      const clipboard = new CellClipboard();
      const token = clipboard.begin();
      const numbers = ['-5', '-0.5', '-12345678901234567890', '-0'];
      const overflow = '-' + '9'.repeat(309);
      const strings = ["'-5", "'=1+1", '+x', '@x', '-abc', "'+1", '-1e5x', overflow];
      const guarded = ["'-5", "'=1+1", "'+x", "'@x", "'-abc", "'+1", "'-1e5x", "'" + overflow];
      const row = [...[...numbers, ...strings].map((input) => ({ input, isFormula: false })), cells[0][0]];
      const tsv = ["'-5", "'-0.5", "'-12345678901234567890", "'-0", ...guarded, text].join('\t');
      expect(toTsv([row])).toBe(tsv);
      clipboard.capture(token, { owner, sheet: 0, cut: false, cleared: cut, cells: [row],
        range: { ...range, left: 0, right: row.length - 1 } }, true);
      const target = { top: 2, left: 0, bottom: 3, right: row.length - 1 };
      const inputs = [...numbers, ...guarded];
      const block = (row: number) => [
        ...inputs.map((input, col) => ({ row, col, input })),
        { row, col: inputs.length, input: text, ...(cut ? {} : { copyFrom: { row: 0, col: inputs.length } }) },
      ];
      for (const sheet of [0, 1]) {
        clipboard.changed();
        const pasted = clipboard.paste(owner, tsv, target, token.marker, sheet)!;
        expect(pasted.edits).toEqual(cut ? block(2) : [...block(2), ...block(3)]);
        expect([pasted.bottom, pasted.right]).toEqual([cut ? 2 : 3, target.right]);
        clipboard.consume(pasted, true);
        clipboard.escape();
        expect(clipboard.paste(owner, 'outside', target, token.marker)).toBeNull();
      }
      expect(clipboard.paste({}, tsv, target, token.marker)).toBeNull();
      clipboard.begin();
      expect(clipboard.paste(owner, tsv, target, token.marker)).toBeNull();
    });

    for (const [change, input, received] of [
      ['CRLF', 'a\r\nb', '"a\nb"'],
      ['lone CR', 'a\rb', '"a\nb"'],
      ['no-break space', 'a\u00A0b', 'a b'],
      ['leading BOM', '\uFEFFabc', 'abc'],
    ]) {
      test(`marked ${cut ? 'cut' : 'copy'} preserves inputs and formula coordinates after a browser changes ${change}`, () => {
        const clipboard = new CellClipboard();
        const token = clipboard.begin();
        clipboard.capture(token, { owner, sheet: 0, cut, range: { ...range, left: 1 },
          cells: [[{ input, isFormula: false }, cells[0][0]]] }, true);
        const paste = clipboard.paste(owner, `${received}\t${text}`, { top: 4, left: 5, bottom: 4, right: 5 }, token.marker);
        expect(paste?.cut).toBe(cut);
        expect(paste?.edits).toEqual([
          { row: 4, col: 5, input },
          { row: 4, col: 6, input: text, copyFrom: { row: 0, col: 2 } },
        ]);
      });
    }

    test(`event and async reads recognize the same ${cut ? 'cut' : 'copy'} marker`, async () => {
      const { clipboard, html } = captured(cut);
      const data = transfer({ 'text/plain': text, 'text/html': html });
      const item = { types: data.types, getType: async () => new Blob([html]) } as unknown as ClipboardItem;
      await withClipboard({ readText: async () => text, read: async () => [item] }, async () => {
        const event = await readCellPaste(data);
        const asyncRead = await readCellClipboard();
        const paste = clipboard.paste(owner, event.text, range, event.html);
        expect(paste?.cut).toBe(cut);
        expect(paste).toEqual(clipboard.paste(owner, asyncRead.text, range, asyncRead.html));
      });
    });
  }

  test('copy retains source coordinates and tiles per destination cell', () => {
    const { paste } = captured();
    expect(paste({ top: 2, left: 2, bottom: 3, right: 3 })?.edits).toEqual([
      { row: 2, col: 2, input: text, copyFrom: { row: 0, col: 2 } },
      { row: 2, col: 3, input: text, copyFrom: { row: 0, col: 2 } },
      { row: 3, col: 2, input: text, copyFrom: { row: 0, col: 2 } },
      { row: 3, col: 3, input: text, copyFrom: { row: 0, col: 2 } },
    ]);
  });

  test('neither a cut nor a cleared capture can copy a range', () => {
    const copy = captured().paste()!;
    const step = (flags: { cut?: boolean; cleared?: boolean }, editable = true) =>
      copyRangeStep({ ...copy, ...flags }, copy.edits, 'sheet:0', 'sheet:0', [], () => editable);
    expect(step({})?.step.op).toBe('copyRange');
    expect(step({ cut: true })).toBeUndefined();
    expect(step({ cleared: true })).toBeUndefined();
    expect(step({}, false)).toBeUndefined();
  });

  test('a merged cell is pasted as its block unless a cell of the target is read-only', () => {
    const copy = { ...captured().paste()!, block: { top: 0, left: 2, bottom: 1, right: 3 } };
    const { row, col } = copy.edits[0];
    const area = (pasted: ReturnType<typeof copyRangeStep>) => [pasted?.step.source.range, pasted?.step.target.range];
    const cells = (top: number, left: number, bottom: number, right: number) =>
      ({ kind: 'rowCol' as const, start: { row: top, col: left }, end: { row: bottom, col: right } });
    const step = (readOnly?: { row: number; col: number }) => copyRangeStep(copy, copy.edits, 'sheet:0', 'sheet:0', copy.edits,
      (asked) => ![...asked].some((cell) => cell.row === readOnly?.row && cell.col === readOnly.col));
    expect(area(step())).toEqual([cells(0, 2, 1, 3), cells(row, col, row + 1, col + 1)]);
    expect(step()?.inputs).toEqual([[text]]);
    expect(area(step({ row: row + 1, col: col + 1 }))).toEqual([cells(0, 2, 0, 2), cells(row, col, row, col)]);
    let asked = 0;
    const single = copyRangeStep(copy, copy.edits, 'sheet:0', 'sheet:0', [], (hidden) => { asked += [...hidden].length; return true; }, () => false);
    expect(area(single)).toEqual([cells(0, 2, 0, 2), cells(row, col, row, col)]);
    expect(asked).toBe(0);
    expect(step({ row, col })).toBeUndefined();
  });

  test('a paste past the last row or column copies no range', () => {
    const { paste } = captured();
    const step = (top: number, left: number) => {
      const copy = paste({ top, left, bottom: top, right: left + 1 })!;
      return copyRangeStep(copy, copy.edits, 'sheet:0', 'sheet:0', [], () => true)?.step.op;
    };
    expect(step(0, 16_382)).toBe('copyRange');
    expect(step(0, 16_383)).toBeUndefined();
    expect(step(1_048_575, 0)).toBe('copyRange');
    expect(step(1_048_576, 0)).toBeUndefined();
  });

  test('formats change only where plugins take every cell as it stands', () => {
    const editable = (count: number, decide: (row: number) => { ok: boolean; input?: string } = () => ({ ok: true }), starting = false,
      readOnlyRow?: number, asked = 0) => formatsGate({
      gatesEdits: () => true, editGateStarting: () => starting,
      openGate: () => ({
        cellEditable: ({ row }: { row: number }) => row !== readOnlyRow,
        beforeCellCommit: ({ row, input }: { row: number; input: string }) => ({ input, ...decide(row) }),
      }),
    } as unknown as XlsxPluginHost, 'sheet:0', asked)(Array.from({ length: count }, (_, row) => ({ row, col: 0, input: 'as is' })));
    expect(editable(50_000)).toBe(true);
    expect(editable(50_001)).toBe(false);
    expect(editable(25_050, undefined, false, undefined, 25_050)).toBe(false);
    expect(editable(3, (row) => ({ ok: row !== 2 }))).toBe(false);
    expect(editable(3, (row) => ({ ok: true, input: row === 2 ? 'other' : 'as is' }))).toBe(false);
    expect(editable(3, undefined, true)).toBe(false);
    expect(editable(3, undefined, false, 2)).toBe(false);
  });

  test('refused and no-op moves retain the cut until a committed move', () => {
    const { clipboard, paste } = captured(true);
    const move = paste()!;
    clipboard.consume(move, false);
    expect(paste()?.cut).toBe(true);
    clipboard.consume(move, false);
    expect(paste()?.cut).toBe(true);
    clipboard.consume(move, true);
    expect(paste()).toBeNull();
  });

  test('cancel discards pending cuts and prevents a late write from arming one', () => {
    const { clipboard, paste } = captured(true);
    clipboard.cancelCut();
    expect(paste()).toBeNull();
    const token = clipboard.begin();
    clipboard.cancelCut();
    clipboard.capture(token, { owner, sheet: 0, range, cells, cut: true }, true);
    expect(clipboard.paste(owner, text, range, token.marker)).toBeNull();
  });

  test('a marker minted for a copy that never begins keeps the earlier capture, and a later begin writes under it', () => {
    const { clipboard, paste } = captured();
    const marker = newClipboardMarker();
    expect(paste()?.edits[0].copyFrom).toEqual({ row: 0, col: 2 });
    const token = clipboard.begin(undefined, marker);
    expect(token.marker).toBe(marker);
    clipboard.capture(token, { owner, sheet: 0, range, cells, cut: false }, true);
    const html = `<table data-betteroffice-clipboard="${marker}"></table>`;
    expect(clipboard.paste(owner, text, range, html, 0)?.edits[0].copyFrom).toEqual({ row: 0, col: 2 });
  });

  test('external text and replaced workbooks do not use internal copy metadata', () => {
    const { clipboard, html } = captured();
    for (const changed of ['=B1+$B$1', `${text} `, `${text}\r\nmore`]) {
      expect(clipboard.paste(owner, changed, range, html)).toBeNull();
    }
    expect(clipboard.paste({}, text, range, html)).toBeNull();
  });

  test('a marked paste stays external when a space replaces a tab', () => {
    const clipboard = new CellClipboard();
    const token = clipboard.begin();
    clipboard.capture(token, { owner, sheet: 0, cut: false, range: { ...range, right: 3 },
      cells: [[cells[0][0], { input: 'value', isFormula: false }]] }, true);
    expect(clipboard.paste(owner, text + ' value', range, token.marker)).toBeNull();
  });

  test('an edit cancels a captured cut and a cut whose clipboard write is pending', () => {
    const { clipboard, paste } = captured(true);
    clipboard.changed();
    expect(paste()).toBeNull();
    const token = clipboard.begin();
    clipboard.watch(token);
    clipboard.changed();
    clipboard.capture(token, { owner, sheet: 0, range, cells, cut: true }, true);
    expect(clipboard.paste(owner, text, range, token.marker)).toBeNull();
  });

  test('a copy repeated over its own row leaves the picture in it and fills the rows below', () => {
    const clipboard = new CellClipboard();
    const row = [['1'], ['#VALUE!', true], ['x']].map(([input, isPicture]) =>
      ({ input: String(input), isFormula: false, ...(isPicture ? { isPicture: true } : {}) }));
    const from = { top: 1, left: 0, bottom: 1, right: 2 };
    const token = clipboard.begin();
    clipboard.capture(token, { owner, sheet: 0, range: from, cells: [row], cut: false }, true);
    const copied = clipboard.current!.text;
    const written = (sheet: number, top: number) => clipboard.paste(owner, copied, { ...from, top, bottom: 4 }, token.marker, sheet)!
      .edits.filter((edit) => edit.col === 1).map((edit) => edit.row);
    expect(written(0, 1)).toEqual([2, 3, 4]);
    expect(written(0, 2)).toEqual([2, 3, 4]);
    expect(written(1, 1)).toEqual([1, 2, 3, 4]);
    expect(clipboard.paste(owner, copied, from, token.marker, 0)!.edits.map((edit) => edit.col)).toEqual([0, 2]);
  });

  test('a copy that begins with a picture is repeated from its first cell on', () => {
    const clipboard = new CellClipboard();
    const row = [{ input: '#VALUE!', isFormula: false, isPicture: true }, { input: 'x', isFormula: false }];
    const from = { top: 1, left: 0, bottom: 1, right: 1 };
    const token = clipboard.begin();
    clipboard.capture(token, { owner, sheet: 0, range: from, cells: [row], cut: false }, true);
    const paste = clipboard.paste(owner, clipboard.current!.text, { ...from, bottom: 3 }, token.marker, 0)!;
    expect(paste.edits[0]).toMatchObject({ row: 1, col: 1 });
    const { step, inputs, kept } = copyRangeStep(paste, paste.edits, 'sheet:0', 'sheet:0', [], () => true)!;
    expect([step.source.range, step.target.range]).toEqual([
      { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 1, col: 1 } },
      { kind: 'rowCol', start: { row: 1, col: 0 }, end: { row: 3, col: 1 } },
    ]);
    expect(inputs).toEqual([['#VALUE!', 'x']]);
    expect(kept).toEqual([{ row: 1, col: 0 }]);
  });

  test('escape after a cut is accepted keeps it from arming when its write starts later', () => {
    const clipboard = new CellClipboard();
    const accepted = clipboard.escaped;
    clipboard.changed();
    clipboard.escape();
    const token = clipboard.begin(accepted);
    clipboard.capture(token, { owner, sheet: 0, range, cells, cut: true }, true);
    expect(clipboard.paste(owner, text, range, token.marker)).toBeNull();
    const next = clipboard.begin(clipboard.escaped);
    clipboard.capture(next, { owner, sheet: 0, range, cells, cut: true }, true);
    expect(clipboard.paste(owner, text, range, next.marker)?.cut).toBe(true);
  });

  test('earlier edits settling before the source read do not cancel a new cut', () => {
    const clipboard = new CellClipboard();
    const token = clipboard.begin();
    clipboard.changed();
    clipboard.watch(token);
    clipboard.capture(token, { owner, sheet: 0, range, cells, cut: true }, true);
    expect(clipboard.paste(owner, text, range, token.marker)?.cut).toBe(true);
  });

  for (const cut of [false, true]) {
    for (const html of [undefined, null, '<table>foreign</table>']) {
      test(`matching external text cannot reuse ${cut ? 'cut' : 'copy'} metadata with ${html} HTML`, () => {
        const { clipboard } = captured(cut);
        expect(clipboard.paste(owner, text, range, html)).toBeNull();
      });
    }

    test(`unmarked ${cut ? 'cut' : 'copy'} snapshots cannot be armed`, () => {
      const clipboard = new CellClipboard();
      const token = clipboard.begin();
      clipboard.capture(token, { owner, sheet: 0, range, cells, cut });
      expect(clipboard.paste(owner, text, range, token.marker)).toBeNull();
    });
  }

  test('an overwritten clipboard disarms the cut even if the old HTML is restored', () => {
    const { clipboard, paste } = captured(true);
    expect(clipboard.paste(owner, text, range)).toBeNull();
    expect(paste()).toBeNull();
  });

  test('cancel keeps copied snapshots and a newer copy survives an older cut completion', () => {
    const { clipboard, paste } = captured();
    clipboard.cancelCut();
    expect(paste()?.cut).toBe(false);
    const cut = captured(true);
    const move = cut.paste()!;
    const token = cut.clipboard.begin();
    cut.clipboard.capture(token, { owner, sheet: 0, range, cells, cut: false }, true);
    cut.clipboard.consume(move, true);
    expect(cut.clipboard.paste(owner, text, range, token.marker)?.cut).toBe(false);
  });

  test('a refused cross-sheet cut is disarmed without changing its source snapshot', () => {
    const { paste } = captured(true);
    expect(() => paste(range, 1)).toThrow('Moving cells between worksheets is unavailable');
    expect(paste()).toBeNull();
    expect(cells).toEqual([[{ input: text, isFormula: true }]]);
    expect(captured().paste(range, 1)?.cut).toBe(false);
  });

  for (const input of ['=SUM(A1:A2)', '=SEQUENCE(2)', '']) {
    test(`refuses copying array and spill cells (${input || 'spill member'})`, () => {
      const clipboard = new CellClipboard();
      const token = clipboard.begin();
      clipboard.capture(token, { owner, sheet: 0, range, cut: false,
        cells: [[{ input, isFormula: input !== '', isArrayFormula: true }]] }, true);
      expect(() => clipboard.paste(owner, input, range, token.marker)).toThrow('Copying array or spill formula cells is unavailable');
    });
  }

  test('bounds tiled edits before materialising a huge target', () => {
    const { paste } = captured();
    expect(() => paste({ top: 0, left: 0, bottom: 1_048_575, right: 16_383 })).toThrow('100000-cell limit');
    expect(paste({ top: 0, left: 0, bottom: 99_999, right: 0 })?.edits).toHaveLength(100_000);
    expect(() => paste({ top: 0, left: 0, bottom: 100_000, right: 0 })).toThrow('100000-cell limit');
  });

  test('bounds source dimensions even for a single-cell destination', () => {
    const clipboard = new CellClipboard();
    const token = clipboard.begin();
    clipboard.capture(token, { owner, sheet: 0, cut: false, cells,
      range: { top: 0, left: 0, bottom: 100_000, right: 0 } }, true);
    expect(() => clipboard.paste(owner, text, range, token.marker)).toThrow('100000-cell limit');
  });

  test('bounds external text edits and clipboard bytes', () => {
    expect(() => parseCellClipboardText('x\t'.repeat(100_000))).toThrow('100000-cell limit');
    expect(() => parseCellClipboardText('x'.repeat(16 * 1024 * 1024 + 1))).toThrow('16 MiB limit');
    expect(() => parseCellClipboardText('€'.repeat(6 * 1024 * 1024))).toThrow('16 MiB limit');
    expect(parseCellClipboardText('"a\tb"\tc')).toEqual([['a\tb', 'c']]);
    expect(parseCellClipboardText('5" nail\t10\n6" nail\t20')).toEqual([['5" nail', '10'], ['6" nail', '20']]);
    expect(() => parseCellClipboardText('5" nail' + '\tx'.repeat(100_000))).toThrow('100000-cell limit');
    const quoted = '\t'.repeat(100_001);
    expect(parseCellClipboardText(`"${quoted}"`)).toEqual([[quoted]]);
    expect(parseCellClipboardText(`5"\t"${quoted}"`)).toEqual([['5"', quoted]]);
  });

  test('text-only clipboard reads keep formula text as ordinary input', async () => {
    await withClipboard({ readText: async () => text }, async () => {
      const data = await readCellClipboard();
      const { clipboard } = captured(true);
      expect(clipboard.paste(owner, data.text, range, data.html)).toBeNull();
      expect(parseCellClipboardText(data.text)).toEqual([[text]]);
    });
  });

  test('takes a picture only where no text lies beside it', async () => {
    const blob = new Blob(['pixels'], { type: 'image/png' });
    const holding = (types: string[]) => ({ types, getType: async () => blob }) as unknown as ClipboardItem;
    await withClipboard({ readText: async () => '', read: async () => [holding(['text/html', 'image/png'])] }, async () => {
      expect(await readCellClipboard()).toEqual({ text: '', html: null, picture: blob });
    });
    await withClipboard({ readText: async () => '1', read: async () => [holding(['text/plain', 'image/png'])] }, async () => {
      expect(await readCellClipboard()).toEqual({ text: '1', html: null });
    });
  });

  test('refuses oversized HTML before decoding its blob', async () => {
    let decoded = false;
    const blob = { size: 16 * 1024 * 1024 + 1, text: async () => { decoded = true; return ''; } } as Blob;
    const item = { types: ['text/plain', 'text/html'], getType: async () => blob } as unknown as ClipboardItem;
    await withClipboard({ readText: async () => text, read: async () => [item] }, async () => {
      await expect(readCellClipboard()).rejects.toThrow('16 MiB limit');
      expect(decoded).toBe(false);
    });
  });

  test('refuses oversized plain text even when HTML reading is unavailable', async () => {
    await withClipboard({ readText: async () => 'x'.repeat(16 * 1024 * 1024 + 1) }, async () => {
      await expect(readCellClipboard()).rejects.toThrow('16 MiB limit');
    });
  });

  test('clipboard marker escapes cell content', async () => {
    const { token } = captured();
    const html = await clipboardMarker(token, '<script>&').text();
    expect(html).toContain('&lt;script&gt;&amp;');
    expect(html).not.toContain('<script>');
  });
});
