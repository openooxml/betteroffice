import { describe, expect, test } from 'bun:test';
import { createEditSession } from '../wasm/edit';
import { rezipContainer, unzipContainer } from '../wasm/opc';
import { toBytes } from '../docx/rezip/parts';
import { DirtyProjectionStories } from './editorSave';
import { readTableFragment } from './clipboardFragment';
import type { YrsSession } from './index';
import { saveResidentDocument, type ResidentSaveRecord } from './residentSave';
import { SAVE_PATHS, W, W14, documentXml, setupStructuralPackageSaves, structuralFixture } from './structuralSaveTestSupport';
import { wrapOpenedEditSession } from './yrsSessionFacade';

const save = setupStructuralPackageSaves();
const root = `<w:document xmlns:w="${W}" xmlns:w14="${W14}">`;
const paragraph = (id: number, text = '', properties = '') =>
  `<w:p w14:paraId="0000000${id}">${properties}${text && `<w:r><w:t>${text}</w:t></w:r>`}</w:p>`;
const cell = (content: string, properties = '') => `<w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/>${properties}</w:tcPr>${content}</w:tc>`;
const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
const line = (side: string, color: string) => `<w:${side} w:val="single" w:sz="12" w:space="0" w:color="${color}"/>`;
const fill = (color: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${color}"/>`;
const change = '<w:tcPrChange w:id="7" w:author="Ann" w:date="2026-01-01T00:00:00Z"><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr></w:tcPrChange>';
const upper = (properties: string) => cell(paragraph(1, 'merged'), `<w:vMerge w:val="restart"/>${properties}`);
const LOWER = cell(paragraph(3), '<w:vMerge/><w:noWrap/>');
const LAST = cell(paragraph(5, '', '<w:pPr><w:jc w:val="center"/></w:pPr>') + paragraph(6),
  `<w:vMerge/><w:tcBorders>${line('bottom', 'FF0000')}</w:tcBorders>${fill('00FF00')}`);
// A row that is written anew loses the spelling mark.
const CHECKED = paragraph(8, 'left').replace('<w:r>', '<w:proofErr w:type="spellStart"/><w:r>');

function docx(properties = `<w:tcBorders>${line('top', '0000FF')}</w:tcBorders>${fill('CCCCCC')}`, first = [
  row(upper(properties), cell(paragraph(2, 'a'))), row(LOWER, cell(paragraph(4, 'b'))), row(LAST, cell(paragraph(7, 'c'))),
], inherited = '', last = row(cell(CHECKED), cell(paragraph(9, 'right')))): Uint8Array {
  const parts = unzipContainer(structuralFixture(root));
  parts['word/document.xml'] = toBytes(`${root}<w:body><w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>${inherited}</w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="2400"/><w:gridCol w:w="2400"/></w:tblGrid>${first.join('')}` +
    last + `</w:tbl>${last ? '' : paragraph(9)}</w:body></w:document>`);
  return rezipContainer(parts);
}

type Engine = Parameters<Parameters<typeof save>[2]>[0];
const at = (index: number, column = 0) => ({ story: 'body', tableIndex: 0, row: index, column });
const merged = { anchor: at(0), head: at(0) };
const drag = (engine: Engine) => void (engine as YrsSession).setColumnWidth(at(3), 3000);
const cells = (xml: string) => (xml.match(/<w:tc>.*?<\/w:tc>/g) ?? []).map((source) => source.replace(/<w:tcW[^>]*>/, ''));
const unshaded = (source: string) => source.replace(/<w:shd[^>]*>/, '');
const lower = (xml: string) => cells(xml).filter((source) => source.includes('<w:vMerge/>'));

describe.each([...SAVE_PATHS])('%s: the lower cells of a merge', (path) => {
  test('retain hidden text, its bookmark and empty formatted paragraphs when the table is rewritten', async () => {
    const marked = paragraph(3, 'hidden').replace('<w:r>', '<w:bookmarkStart w:id="14" w:name="Area"/><w:r>')
      .replace('</w:r>', '</w:r><w:bookmarkEnd w:id="14"/>');
    const empty = paragraph(5, '', '<w:pPr><w:spacing w:before="471"/></w:pPr><w:r><w:t></w:t></w:r>') + paragraph(6);
    const input = docx('', [
      row(upper(''), cell(paragraph(2, 'a'))),
      row(cell(marked, '<w:vMerge/>'), cell(paragraph(4, 'b'))),
      row(cell(empty, '<w:vMerge/>'), cell(paragraph(7, 'c'))),
    ]);
    const xml = documentXml(await save(path, input, drag));
    const [text, formatted] = lower(xml);
    expect(text).toMatch(/<w:bookmarkStart [^>]*w:id="14"[^>]*>.*>hidden<.*<w:bookmarkEnd [^>]*w:id="14"/);
    expect(formatted).toContain('w:before="471"');
    expect(formatted!.match(/<w:p[ >]/g)).toHaveLength(2);
  });

  test('stay as they were in the file when a column gets a new width', async () => {
    const xml = documentXml(await save(path, docx(), drag));
    expect(lower(xml)).toEqual(cells(LOWER + LAST));
  });

  test('take what is changed on the merged cell and keep the rest', async () => {
    const xml = documentXml(await save(path, docx(), (engine) => void (engine as YrsSession).setCellShading(merged, 'FFFF00')));
    expect(lower(xml).map((source) => source.match(/w:fill="(.*?)"/)?.[1])).toEqual(['FFFF00', 'FFFF00']);
    expect(lower(xml).map(unshaded)).toEqual(cells(LOWER + LAST).map(unshaded));
  });

  const PLAIN_ROW = row(cell(CHECKED), cell(paragraph(9, 'right')));
  const sides = (color: string, inside: string) => `<w:tblBorders>${['top', 'left', 'bottom', 'right'].map((side) => line(side, color)).join('')}${inside}</w:tblBorders>`;
  const grid = sides('000000', line('insideH', '000000') + line('insideV', '000000'));
  const lines = (...borders: string[]) => `<w:tcBorders>${borders.join('')}</w:tcBorders>`;
  const covered = (id: number, borders = '') => cell(paragraph(id), `<w:vMerge/>${borders}`);
  const wide = (source: string) => source.replace('<w:vMerge', '<w:gridSpan w:val="2"/><w:vMerge');
  const blue = { style: 'single', size: 8, color: { rgb: '0000FF' } };
  type Edit = (session: YrsSession) => void;
  const draw: Edit = (session) => {
    session.setCellBorders(merged, { tl2br: blue });
    expect(JSON.stringify(session.tablePayload('body', 0))).toContain('tl2br');
  };
  const green = (side: string) => line(side, '00FF00');
  test.each([
    ['a bottom line of the last one', [upper(lines(line('top', '0000FF'))), LOWER, LAST], grid, PLAIN_ROW, draw, ['tl2br single 8 0000FF']],
    ['a left line of the last one', [upper(''), covered(3, lines(line('left', 'FF0000')))], '', PLAIN_ROW, draw, ['tl2br single 8 0000FF']],
    ['no lines but those of the table', [upper(''), covered(3)], sides('FF0000', '<w:insideH w:val="nil"/>'), '', draw, ['tl2br single 8 0000FF']],
    ['whole rows in a grid', [wide(upper('')), wide(covered(3))], grid, PLAIN_ROW, draw, ['tl2br single 8 0000FF']],
    ['another diagonal in the file', [upper(lines(green('tl2br'))), covered(3, lines(green('tl2br')))], grid, PLAIN_ROW,
      ((session) => void session.setCellBorders(merged, { tr2bl: blue })) as Edit, ['tl2br single 12 00FF00', 'tr2bl single 8 0000FF']],
    ['diagonals of their own that are taken away', [upper(lines(green('tl2br'))), covered(3, lines(line('bottom', 'FF0000'), green('tr2bl')))], grid, PLAIN_ROW,
      ((session) => void session.setCellBorders(merged, { tl2br: null, tr2bl: null })) as Edit, []],
    ['a diagonal drawn and taken away', [upper(''), covered(3, lines(line('left', 'FF0000')))], `<w:tblBorders>${line('bottom', 'FF0000')}</w:tblBorders>`, '',
      ((session) => { draw(session); session.setCellBorders(merged, { tl2br: null }); }) as Edit, []],
  ] as const)('and the merged cell keep their own sides when only diagonals change: %s', async (_, column, inherited, last, edit, diagonals) => {
    const rows = column.map((source, index) => row(source, ...source.includes('gridSpan') ? [] : [cell(paragraph(10 + index, 'beside').replace('w14:paraId="0000000', 'w14:paraId="000000'))]));
    const xml = documentXml(await save(path, docx('', rows, inherited, last), (engine) => edit(engine as YrsSession)));
    const properties = (source: string) => source.match(/<w:tcPr>.*?<\/w:tcPr>/)![0];
    const bare = (source: string) => properties(source).replace(/<w:t[lr]2b[lr] [^>]*>/g, '').replace(/<w:tcBorders(?:\/>|><\/w:tcBorders>)/, '');
    const saved = cells(xml).filter((source) => source.includes('<w:vMerge'));
    expect(saved.map(bare)).toEqual(cells(column.join('')).map(bare));
    const drawn = (source: string) => Array.from(source.matchAll(/<w:(tl2br|tr2bl) ([^>]*)>/g), ([, name, attributes]) =>
      [name, ...['val', 'sz', 'color'].map((key) => new RegExp(`w:${key}="([^"]*)"`).exec(attributes!)?.[1])].join(' '));
    for (const source of saved) expect(drawn(source)).toEqual([...diagonals]);
  });

  test('and the merged cell keep the lines they are seen with when a row above moves them, or when they were pasted', async () => {
    const red = `<w:tblBorders>${line('top', 'FF0000')}</w:tblBorders>`;
    const rows = [row(upper(''), cell(paragraph(2, 'a'))), row(LOWER, cell(paragraph(4, 'b')))];
    const moved = documentXml(await save(path, docx('', rows, red), (engine) => {
      draw(engine as YrsSession);
      (engine as YrsSession).insertRow(at(0), 'above');
    }));
    expect(cells(moved).find((source) => source.includes('w:val="restart"'))).toMatch(/<w:top w:val="single"[^>]*w:color="FF0000"/);
    const framed = [row(upper(lines(line('left', 'FF0000'))), cell(paragraph(2, 'a'))), row(LOWER, cell(paragraph(4, 'b')))];
    const pasted = documentXml(await save(path, docx('', framed, '', ''), (engine) => {
      const session = engine as YrsSession;
      const fragment = readTableFragment(session, { story: 'body', tableIndex: 0 });
      session.insertTableFragment({ story: 'body', paraId: session.paragraphs('body').at(-1)!.paraId, offset: session.paragraphs('body').at(-1)!.text.length }, fragment);
      const second = { ...at(0), tableIndex: 1 };
      session.setCellBorders({ anchor: second, head: second }, { left: null });
    }));
    const [first, second] = pasted.split('</w:tbl>');
    expect(first).toContain('FF0000');
    expect(second).toContain('merged');
    expect(second).not.toContain('FF0000');
  });

  test.each([['alone', false], ['merged downwards', true]] as const)('and a citation in a cell %s keep their lines and data when a diagonal changes', async (_, down) => {
    const part = (type: string, data = '') => `<w:r><w:fldChar w:fldCharType="${type}"${data ? `>${data}</w:fldChar>` : '/>'}</w:r>`;
    const citation = part('begin', '<w:fldData xml:space="preserve">QUFBQUFB\nQkJCQkJC\n</w:fldData>') +
      '<w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE.DATA </w:instrText></w:r>' +
      part('separate') + '<w:r><w:t>(1)</w:t></w:r>' + part('end');
    const quoted = `<w:p w14:paraId="00000001"><w:r><w:t>Cited</w:t></w:r>${citation}<w:r><w:t>.</w:t></w:r></w:p>`;
    const red = line('left', 'FF0000');
    for (const [before, tl2br, after] of [['', blue, ['0000FF']], [green('tl2br'), null, []], [green('tl2br'), blue, ['0000FF']]] as const) {
      const owner = cell(quoted, `${down ? '<w:vMerge w:val="restart"/>' : ''}${lines(red, before)}`);
      const rows = [row(owner, cell(paragraph(2, 'a'))), row(down ? covered(3, lines(line('bottom', 'FF0000'))) : cell(paragraph(3, 'c')), cell(paragraph(4, 'b')))];
      const xml = documentXml(await save(path, docx('', rows, grid), (engine) => void (engine as YrsSession).setCellBorders(merged, { tl2br })));
      const [first, , below] = xml.match(/<w:tc>.*?<\/w:tc>/gs)!;
      expect(first).toContain(quoted);
      expect(first).toMatch(/<w:left w:val="single"[^>]*w:color="FF0000"/);
      expect(Array.from(first!.matchAll(/<w:tl2br [^>]*w:color="([^"]*)"/g), ([, color]) => color)).toEqual([...after]);
      if (down) expect(below).toMatch(/<w:bottom w:val="single"[^>]*w:color="FF0000"/);
    }
  });

  test('lose their own lines with those of the merged cell', async () => {
    const none = { top: null, bottom: null, left: null, right: null };
    const xml = documentXml(await save(path, docx(), (engine) => void (engine as YrsSession).setCellBorders(merged, none)));
    expect(lower(xml).join('')).not.toMatch(/<w:(top|bottom|left|right) w:val="(?!none)/);
  });

  test('do not take over a tracked change of the upper cell', async () => {
    const xml = documentXml(await save(path, docx(change), drag));
    expect(xml.match(/<w:tcPrChange /g)).toHaveLength(1);
    expect(lower(xml)).toEqual(cells(LOWER + LAST));
  });

  test('do not bring back what was deleted in them before they were merged', async () => {
    const deleted = '<w:del w:id="7" w:author="Ann"><w:r><w:delText>Secret</w:delText></w:r></w:del>';
    const source = docx('', [
      row(upper(''), cell(paragraph(2, 'a'), '<w:vMerge w:val="restart"/>')),
      row(cell(paragraph(3, 'Keep').replace('</w:p>', `${deleted}</w:p>`), '<w:vMerge/>'), cell(paragraph(4, 'b'), '<w:vMerge/>')),
    ]);
    const xml = documentXml(await save(path, source, (engine) => {
      const session = engine as YrsSession;
      for (const { revisionId } of session.listRevisions()) session.acceptChange({ revisionId });
      session.mergeCells({ anchor: at(0), head: at(1) });
      session.setColumnWidth(at(2), 3000);
    }));
    expect(xml).not.toContain('Secret');
    expect(xml.match(/Keep/g)).toHaveLength(1);
  });

  test('of a new row take nothing from a deleted one', async () => {
    const xml = documentXml(await save(path, docx('', [
      row(upper(''), cell(paragraph(2, 'a'))), row(LAST, cell(paragraph(4, 'b'))), row(LOWER, cell(paragraph(7, 'c'))),
    ]), (engine) => {
      const session = engine as YrsSession;
      session.deleteRow({ anchor: at(1, 1), head: at(1, 1) });
      session.insertRow(at(1, 1), 'above');
      session.setColumnWidth(at(3), 3000);
    }));
    expect(lower(xml)).toHaveLength(2);
    expect(xml).not.toContain('FF0000');
    expect(lower(xml)[1]).toBe(cells(LOWER)[0]!);
  });

  test('of whole rows keep their own settings when a row and a column are added', async () => {
    const whole = [
      row(cell(paragraph(1, 'merged'), '<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')),
      row(cell(paragraph(3), '<w:gridSpan w:val="2"/><w:vMerge/><w:noWrap/>')),
    ];
    const named = whole.map((source, index) => source.replace('<w:tr>', `<w:tr w14:paraId="0000001${index}">`));
    for (const rows of [whole, named]) {
      const xml = documentXml(await save(path, docx('', rows), (engine) => {
        const session = engine as YrsSession;
        session.insertRow(at(2), 'above');
        session.insertColumn(at(3, 1), 'right');
      }));
      expect(lower(xml)).toHaveLength(1);
      expect(lower(xml)[0]).toContain('<w:noWrap/>');
    }
  });

  test('of a whole row that stays apart get no inherited values as their own', async () => {
    const wide = '<w:gridSpan w:val="2"/>';
    const owner = row(cell(paragraph(1, 'merged'), `${wide}<w:vMerge w:val="restart"/>`));
    const covered = (text = '') => row(cell(paragraph(3, text), `${wide}<w:vMerge/>`));
    const deleted = (id: number, source: string) => source.replace('<w:tr>',
      `<w:tr><w:trPr><w:del w:id="${id}" w:author="Ann" w:date="2026-01-01T00:00:00Z"/></w:trPr>`);
    const inherited = `<w:tblBorders>${line('bottom', '0000FF')}</w:tblBorders><w:tblCellMar><w:left w:w="300" w:type="dxa"/></w:tblCellMar>`;
    for (const rows of [[owner, covered('kept')], [deleted(20, owner), deleted(21, covered())]]) {
      const xml = documentXml(await save(path, docx('', rows, inherited), (engine) => void (engine as YrsSession).setColumnWidth(at(2), 3000)));
      expect(lower(xml)).toEqual(cells(rows[1]!));
    }
  });

  test('take nothing from a deleted row where no other cell tells the rows apart', async () => {
    const changed = LAST.replace('</w:tcPr>', `${change}</w:tcPr>`);
    const xml = documentXml(await save(path, docx('', [
      row(upper(''), cell(paragraph(2, 'a'))), row(changed, cell(paragraph(4, 'b'))),
      row(LOWER, cell(paragraph(7, 'c'))), row(cell(paragraph(10), '<w:vMerge/>'), cell(paragraph(11, 'd'))),
    ]), (engine) => {
      const session = engine as YrsSession;
      session.deleteRow({ anchor: at(1, 1), head: at(2, 1) });
      session.deleteColumn({ anchor: at(0, 1), head: at(0, 1) });
      session.setColumnWidth(at(2), 3000);
    }));
    expect(lower(xml)).toHaveLength(1);
    expect(xml).not.toContain('FF0000');
    expect(xml).not.toContain('<w:tcPrChange');
  });

  test('lose the line of the last one when it is taken away from the merged cell', async () => {
    for (const first of ['', `<w:tcBorders>${line('top', '0000FF')}</w:tcBorders>`]) {
      const xml = documentXml(await save(path, docx(first), (engine) => {
        const session = engine as YrsSession;
        session.setCellBorders(merged, { bottom: { style: 'single', size: 8, color: { rgb: '00AA00' } } });
        session.setCellBorders(merged, { bottom: null });
        session.setColumnWidth(at(3), 3000);
      }));
      expect(xml).not.toContain('FF0000');
      expect(xml).not.toContain('00AA00');
    }
  });

  test('lose the line of the last one when it is taken away from the cell below, or where the upper cell already says none', async () => {
    const none = (engine: Engine) => void (engine as YrsSession).setCellBorders(merged, { bottom: { style: 'none' } });
    const below = (engine: Engine) => void (engine as YrsSession).setCellBorders({ anchor: at(3), head: at(3) }, { top: null });
    for (const [first, edit] of [['', below], ['<w:tcBorders><w:bottom w:val="none"/></w:tcBorders>', none]] as const) {
      const xml = documentXml(await save(path, docx(first), (engine) => {
        edit(engine);
        drag(engine);
      }));
      expect(lower(xml)).toHaveLength(2);
      expect(xml).not.toContain('FF0000');
    }
  });

  test('have the borders of the merged cell once it gets another one or the table other rows or columns', async () => {
    const top = `<w:tcBorders>${line('top', '0000FF')}</w:tcBorders>`;
    const edits: Array<(session: YrsSession) => void> = [
      (session) => void session.deleteRow({ anchor: at(1, 1), head: at(1, 1) }),
      (session) => void session.insertRow(at(1, 1), 'above'),
      (session) => void session.insertColumn(at(3), 'right'),
      (session) => void session.mergeCells({ anchor: at(0, 1), head: at(1, 1) }),
      (session) => void session.setCellBorders(merged, { top: null }),
      (session) => {
        session.deleteRow({ anchor: at(1, 1), head: at(1, 1) }, { name: 'Reviewer', date: '2026-12-30T00:00:00Z' });
        for (const { revisionId } of session.listRevisions()) session.acceptChange({ revisionId });
      },
    ];
    for (const edit of edits) {
      const xml = documentXml(await save(path, docx(top), (engine) => edit(engine as YrsSession)));
      const firsts = xml.match(/<w:tr[ >].*?<\/w:tr>/g)!.map((source) => cells(source)[0]!);
      const [owner, ...others] = firsts.filter((source) => source.includes('<w:vMerge')).map((source) => source.match(/<w:tcBorders>.*?<\/w:tcBorders>/)?.[0]);
      expect(others.length).toBeGreaterThan(0);
      for (const other of others) expect(other).toBe(owner);
      expect(xml).not.toContain('FF0000');
    }
  });

  test('stay as in the file when a border goes to the cells beside them, or a suggested row is rejected', async () => {
    const edits: Array<(session: YrsSession) => void> = [
      (session) => void session.setCellBorders({ anchor: at(0), head: at(2, 1) }, { right: { style: 'single', size: 8, color: { rgb: '00AA00' } } }),
      (session) => {
        session.insertRow(at(1, 1), 'above', { name: 'Reviewer', date: '2026-12-30T00:00:00Z' });
        for (const { revisionId } of session.listRevisions()) session.rejectChange({ revisionId });
      },
    ];
    for (const edit of edits) {
      const xml = documentXml(await save(path, docx(), (engine) => {
        edit(engine as YrsSession);
        drag(engine);
      }));
      expect(lower(xml)).toEqual(cells(LOWER + LAST));
    }
  });

  test('do not take over a tracked change of the upper cell with its new border', async () => {
    const top = { top: { style: 'single', size: 8, color: { rgb: '00AA00' } } };
    const xml = documentXml(await save(path, docx(change), (engine) => void (engine as YrsSession).setCellBorders(merged, top)));
    expect(xml.match(/<w:tcPrChange /g)).toHaveLength(1);
  });

  test('stay without a line in the file where the table has one, when that of the merged cell is cleared', async () => {
    const nil = '<w:tcBorders><w:bottom w:val="nil"/></w:tcBorders>';
    const rows = [row(cell(paragraph(1, 'merged'), '<w:vMerge w:val="restart"/>'), cell(paragraph(2, 'a'))), row(cell(paragraph(3), `<w:vMerge/>${nil}`), cell(paragraph(4, 'b')))];
    const outer = `<w:tblBorders>${line('bottom', 'FF0000')}<w:insideH w:val="nil"/></w:tblBorders>`;
    const xml = documentXml(await save(path, docx('', rows, outer), (engine) => void (engine as YrsSession).setCellBorders(merged, { bottom: null })));
    expect(lower(xml)[0]).toMatch(/<w:bottom w:val="(none|nil)"/);
  });

  test('are as in the file again once a change of the merged cell is undone', async () => {
    const edits: Array<(session: YrsSession) => void> = [
      (session) => void session.setCellBorders(merged, { top: { style: 'single', size: 8, color: { rgb: '00AA00' } } }),
      (session) => void session.setCellBorders(merged, { bottom: null }),
      (session) => void session.insertRow(at(1, 1), 'above'),
      (session) => void session.deleteRow({ anchor: at(1, 1), head: at(1, 1) }),
    ];
    for (const edit of edits) {
      const xml = documentXml(await save(path, docx(), (engine) => {
        const session = engine as YrsSession;
        session.beginUndoCapture();
        edit(session);
        session.undo();
        drag(engine);
      }));
      expect(lower(xml)).toEqual(cells(LOWER + LAST));
    }
  });

  test('of whole rows look like the merged cell after a change of its borders, so that they stay merged', async () => {
    const wide = '<w:gridSpan w:val="2"/>';
    const whole = [row(cell(paragraph(1, 'merged'), `${wide}<w:vMerge w:val="restart"/>`)), row(cell(paragraph(3), `${wide}<w:vMerge/>`))];
    const grid = `<w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((side) => line(side, '000000')).join('')}</w:tblBorders>`;
    const top = { top: { style: 'single', size: 8, color: { rgb: '00AA00' } } };
    const xml = documentXml(await save(path, docx('', whole, grid), (engine) => void (engine as YrsSession).setCellBorders(merged, top)));
    const [first, second] = cells(xml).map((source) => source.match(/<w:tcBorders>.*<\/w:tcBorders>/)?.[0]);
    expect(first).toContain('00AA00');
    expect(second).toBe(first);
  });

  test('of a row that is only now covered whole look like the merged cell, so that they stay merged', async () => {
    const rows = [row(upper(fill('CCCCCC')), cell(paragraph(2, 'a'))), row(LAST.replace('</w:tcPr>', `${change}</w:tcPr>`), cell(paragraph(4, 'b')))]
      .map((source, index) => source.replace('<w:tr>', `<w:tr w14:paraId="0000002${index}">`));
    const edits: Array<(session: YrsSession) => void> = [
      (session) => void session.mergeCells({ anchor: at(0, 1), head: at(1, 1) }),
      (session) => void session.mergeCells({ anchor: at(0), head: at(1, 1) }),
    ];
    for (const edit of edits) {
      const xml = documentXml(await save(path, docx('', rows), (engine) => edit(engine as YrsSession)));
      expect(xml).not.toMatch(/FF0000|00FF00|<w:tcPrChange/);
      expect(lower(xml)[0]).toContain('CCCCCC');
    }
    const beside = documentXml(await save(path, docx('', rows), (engine) => {
      const session = engine as YrsSession;
      session.insertColumn(at(0, 1), 'right');
      session.deleteColumn({ anchor: at(0, 1), head: at(0, 1) });
    }));
    expect(lower(beside)[0]).toContain('00FF00');
  });

  test('take nothing from a row that was replaced, once no other cell tells them apart', async () => {
    const xml = documentXml(await save(path, docx('', [
      row(upper(''), cell(paragraph(2, 'a'))), row(LAST.replace('</w:tcPr>', `${change}</w:tcPr>`), cell(paragraph(4, 'b'))), row(LOWER, cell(paragraph(7, 'c'))),
    ]), (engine) => {
      const session = engine as YrsSession;
      session.deleteRow({ anchor: at(1, 1), head: at(1, 1) });
      session.insertRow(at(1, 1), 'above');
      session.deleteColumn({ anchor: at(0, 1), head: at(0, 1) });
      session.setColumnWidth(at(3), 3000);
    }));
    expect(lower(xml)).toHaveLength(2);
    expect(xml).not.toMatch(/FF0000|00FF00|<w:tcPrChange/);
  });

  test('do not keep a new row from leaving the other rows as they were', async () => {
    const source = docx();
    const xml = documentXml(await save(path, source, (engine) => void (engine as YrsSession).insertRow(at(3), 'below')));
    for (const kept of documentXml(source).match(/<w:tr>.*?<\/w:tr>/g)!) expect(xml).toContain(kept);
    expect(xml.match(/<w:tr>/g)).toHaveLength(5);
  });
});

test('the lower cells of a merge are as in the file again when an edit is undone after a save', async () => {
  const edits: Array<(session: YrsSession) => void> = [
    (session) => void session.setCellBorders(merged, { top: { style: 'single', size: 8, color: { rgb: '00AA00' } } }),
    (session) => void session.insertRow(at(1, 1), 'above'),
    (session) => void session.deleteRow({ anchor: at(1, 1), head: at(1, 1) }),
    (session) => void session.setCellShading(merged, 'FFFF00'),
  ];
  for (const edit of edits) for (const full of [false, true]) {
    const bytes = docx();
    const raw = createEditSession(411);
    const hostJson = raw.open_docx(bytes, true);
    const { session, host } = wrapOpenedEditSession(raw, 411, bytes, hostJson);
    const record: ResidentSaveRecord = { full };
    const dirty = new DirtyProjectionStories();
    const write = async () => {
      dirty.add('body');
      return documentXml(new Uint8Array(await saveResidentDocument(raw, 411, bytes, hostJson, host.document, [], record, dirty)));
    };
    drag(session);
    session.beginUndoCapture();
    edit(session);
    expect(lower(await write())).not.toEqual(cells(LOWER + LAST));
    session.undo();
    expect(lower(await write())).toEqual(cells(LOWER + LAST));
    session.destroy();
  }
});
