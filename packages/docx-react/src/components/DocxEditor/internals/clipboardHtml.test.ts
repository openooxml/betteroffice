import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, test } from 'bun:test';
import type { DocxClipboardFragment, DocxTableFragment, DocxTableFragmentCell } from '@betteroffice/docx/yrs';
import { clipboardFragmentHtml, clipboardPaste, parseClipboardHtml, readClipboardFragment } from './clipboardHtml';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => {
  if (ownsDom) await GlobalRegistrator.unregister();
});

const borders = {
  top: { style: 'single', size: 4, color: { rgb: '000000' } },
  bottom: { style: 'single', size: 4, color: { rgb: '000000' } },
  left: { style: 'single', size: 4, color: { rgb: '000000' } },
  right: { style: 'single', size: 4, color: { rgb: '000000' } },
};

function cell(text: string, extraTcPr: Record<string, unknown> = {}, shading?: string): DocxTableFragmentCell {
  return {
    tcPr: { borders, ...extraTcPr },
    content: text
      ? [{ kind: 'text', text, format: { bold: true } }, { kind: 'pilcrow' }]
      : [{ kind: 'pilcrow' }],
    ...(shading ? { shading } : {}),
  };
}

function tableFragment(): DocxTableFragment {
  return {
    tblPr: { width: 4680, widthType: 'dxa' },
    grid: [2340, 2340],
    rows: [
      { trPr: {}, cells: [cell('A'), cell('B')] },
      { trPr: {}, cells: [cell('C'), cell('D')] },
    ],
  };
}

test('internal round trip returns the same fragment', () => {
  const fragment: DocxClipboardFragment = {
    paragraphs: [
      { text: 'before' },
      { tables: [tableFragment()], text: 'after' },
    ],
  };
  const html = clipboardFragmentHtml(fragment);
  expect(html).toContain('<table');
  const parsed = parseClipboardHtml(html);
  expect(parsed).toEqual(fragment);
});

test('synthetic Word html parses tables with bold and col widths', () => {
  const html = `<html><head><style>p { margin: 0; }</style></head><body>`
    + `<p class="MsoNormal">Intro</p>`
    + `<table><colgroup><col style="width:117pt"><col style="width:117pt"></colgroup>`
    + `<tbody><tr><td><p class="MsoNormal"><b><span>Bold</span></b></p></td>`
    + `<td><p class="MsoNormal"><o:p>&nbsp;</o:p></p></td></tr></tbody></table>`
    + `<!--StartFragment--><p class="MsoNormal">Tail</p><!--EndFragment--></body></html>`;
  const parsed = parseClipboardHtml(html);
  expect(parsed).not.toBeNull();
  expect(parsed!.paragraphs).toHaveLength(2);
  expect(parsed!.paragraphs[0]!.text).toBe('Intro');
  const table = parsed!.paragraphs[1]!.tables![0]!;
  expect(table.grid).toEqual([2340, 2340]);
  expect(table.rows[0]!.cells[0]!.content[0]).toMatchObject({ kind: 'text', text: 'Bold', format: { bold: true } });
  expect(table.rows[0]!.cells[1]!.content).toEqual([{ kind: 'pilcrow' }]);
  expect(parsed!.paragraphs[1]!.text).toBe('Tail');
});

test('synthetic Google Docs html cancels wrapper bold and keeps strong spans', () => {
  const html = `<body><div><b style="font-weight:normal">`
    + `<table><colgroup><col style="width:100px"><col style="width:100px"></colgroup>`
    + `<tbody><tr><td><p><span style="font-weight:700">Bold</span></p></td>`
    + `<td><p>Plain</p></td></tr></tbody></table>`
    + `</b></div></body>`;
  const parsed = parseClipboardHtml(html);
  expect(parsed).not.toBeNull();
  const table = parsed!.paragraphs[0]!.tables![0]!;
  expect(table.grid).toEqual([1500, 1500]);
  expect(table.rows[0]!.cells[0]!.content[0]).toMatchObject({ kind: 'text', text: 'Bold', format: { bold: true } });
  const plain = table.rows[0]!.cells[1]!.content[0] as { kind: string; format?: unknown };
  expect(plain.kind).toBe('text');
  expect(plain.format ?? {}).not.toMatchObject({ bold: true });
});

test('colspan rowspan expand the grid and ragged rows are padded', () => {
  const html = `<body><table><tbody>`
    + `<tr><td colspan="2">Wide</td></tr>`
    + `<tr><td>Only</td></tr>`
    + `</tbody></table></body>`;
  const parsed = parseClipboardHtml(html);
  expect(parsed).not.toBeNull();
  const table = parsed!.paragraphs[0]!.tables![0]!;
  expect(table.rows[0]!.cells[0]!.tcPr).toMatchObject({ colspan: 2 });
  expect(table.rows[1]!.cells).toHaveLength(2);
  expect(table.rows[1]!.cells[1]!.content).toEqual([{ kind: 'pilcrow' }]);
  const spanHtml = `<body><table><tbody>`
    + `<tr><td rowspan="2">Tall</td><td>Top</td></tr>`
    + `<tr><td>Bottom</td></tr></tbody></table></body>`;
  const spanParsed = parseClipboardHtml(spanHtml);
  expect(spanParsed!.paragraphs[0]!.tables![0]!.rows[0]!.cells[0]!.tcPr).toMatchObject({ rowspan: 2 });
});

test('paragraph table paragraph shares the table paragraph text', () => {
  const html = `<body><p>First</p><table><tbody><tr><td><p>Cell</p></td></tr></tbody></table><p>Last</p></body>`;
  const parsed = parseClipboardHtml(html);
  expect(parsed).not.toBeNull();
  expect(parsed!.paragraphs).toHaveLength(2);
  expect(parsed!.paragraphs[0]).toMatchObject({ text: 'First' });
  expect(parsed!.paragraphs[1]!.tables).toHaveLength(1);
  expect(parsed!.paragraphs[1]!.text).toBe('Last');
  const trailing = parseClipboardHtml(`<body><p>First</p><table><tbody><tr><td><p>Cell</p></td></tr></tbody></table></body>`);
  expect(trailing!.paragraphs[1]!.text).toBe('');
});

test('rowspan occupancy places the next row cell in the first free column', () => {
  const html = `<body><table><tbody>`
    + `<tr><td rowspan="2">A</td><td>B</td></tr>`
    + `<tr><td>C</td></tr></tbody></table></body>`;
  const parsed = parseClipboardHtml(html);
  expect(parsed).not.toBeNull();
  const table = parsed!.paragraphs[0]!.tables![0]!;
  expect(table.rows).toHaveLength(2);
  expect(table.rows[0]!.cells.map((c) => c.content[0])).toEqual([
    { kind: 'text', text: 'A' },
    { kind: 'text', text: 'B' },
  ]);
  expect(table.rows[0]!.cells[0]!.tcPr).toMatchObject({ rowspan: 2 });
  expect(table.rows[1]!.cells).toHaveLength(1);
  expect(table.rows[1]!.cells[0]!.content[0]).toMatchObject({ kind: 'text', text: 'C' });
  expect(table.grid.length === 0 || table.grid.length === 2).toBe(true);
});

test('huge colspan is clamped to a bounded table', () => {
  const parsed = parseClipboardHtml(
    `<body><table><tbody><tr><td colspan="1000000000">Wide</td></tr></tbody></table></body>`
  );
  expect(parsed).not.toBeNull();
  const table = parsed!.paragraphs[0]!.tables![0]!;
  expect(table.rows).toHaveLength(1);
  expect(table.rows[0]!.cells).toHaveLength(1);
  expect(table.rows[0]!.cells[0]!.tcPr).toMatchObject({ colspan: 1000 });
});

test('text only html returns null', () => {
  expect(parseClipboardHtml(`<body><p>Hello <b>world</b></p></body>`)).toBeNull();
  expect(parseClipboardHtml(`<body><div>Just text</div></body>`)).toBeNull();
});

test('unknown payload version or invalid shape falls back to the html table', () => {
  const fragment: DocxClipboardFragment = {
    paragraphs: [{ tables: [tableFragment()], text: '' }],
  };
  const html = clipboardFragmentHtml(fragment);
  const badVersion = html.replace('&quot;v&quot;:1', '&quot;v&quot;:999');
  expect(badVersion).not.toBe(html);
  const parsedVersion = parseClipboardHtml(badVersion);
  expect(parsedVersion).not.toBeNull();
  expect(parsedVersion!.paragraphs[0]!.tables).toHaveLength(1);
  const badShape = html.replace('&quot;paragraphs&quot;', '&quot;nope&quot;');
  expect(badShape).not.toBe(html);
  const parsedShape = parseClipboardHtml(badShape);
  expect(parsedShape).not.toBeNull();
  expect(parsedShape!.paragraphs[0]!.tables).toHaveLength(1);
});


test('picture fragment round trips with ordered HTML images and escaped attributes', () => {
  const fragment = { paragraphs: [{ text: 'abcd', inlines: [
    { text: 'ab' }, { image: { src: 'data:image/png;base64,AA==', alt: 'A "picture" <&>', width: 120, height: 60 } }, { text: 'cd' },
  ] }] };
  const html = clipboardFragmentHtml(fragment);
  expect(html).toContain('<img src="data:image/png;base64,AA=="');
  expect(html).toContain('width="120" height="60"');
  expect(html).toContain('alt="A &quot;picture&quot; &lt;&amp;&gt;"');
  expect(parseClipboardHtml(html)).toEqual(fragment);
});

test('version one text fragments remain readable', () => {
  expect(parseClipboardHtml(`<div data-betteroffice-docx='{"v":1,"fragment":{"paragraphs":[{"text":"old"}]}}'></div>`))
    .toEqual({ paragraphs: [{ text: 'old' }] });
});


test('clipboard HTML emits version one without pictures and version two with pictures', () => {
  const table: DocxClipboardFragment = { paragraphs: [{ text: '', tables: [tableFragment()] }] };
  const picture: DocxClipboardFragment = { paragraphs: [{ text: '', inlines: [{ image: { src: 'data:image/png;base64,AA==' } }] }] };
  for (const fragment of [table, { paragraphs: [{ text: 'plain' }] }]) {
    const html = clipboardFragmentHtml(fragment);
    expect(html).toContain('&quot;v&quot;:1');
    expect(parseClipboardHtml(html)).toEqual(fragment);
  }
  const html = clipboardFragmentHtml(picture);
  expect(html).toContain('&quot;v&quot;:2');
  expect(parseClipboardHtml(html)).toEqual(picture);
});

test('formatted runs round trip and read as styled html outside the editor', () => {
  const fragment: DocxClipboardFragment = { paragraphs: [{ text: 'a<b', runs: [
    { text: 'a', format: { other: { bold: true, textColor: { rgb: 'FF0000' }, fontSize: { size: 36 } } } },
    { text: '<b', format: { other: {} }, href: 'https://example.test/?a=1&b=2' },
  ] }] };
  const html = clipboardFragmentHtml(fragment);
  expect(parseClipboardHtml(html)).toEqual(fragment);
  const body = new DOMParser().parseFromString(html, 'text/html').body;
  expect(body.textContent).toBe('a<b');
  expect(body.querySelector('span')?.getAttribute('style')).toBe('font-weight:bold;color:#FF0000;font-size:18pt');
  expect(body.querySelector('a')?.getAttribute('href')).toBe('https://example.test/?a=1&b=2');
});

test('a crafted payload is refused and nothing of it reaches a paste', () => {
  for (const run of [
    { text: 'x', format: { other: { runStyle: { styleId: 'Evil' } } } },
    { text: 'x', format: { other: { fontFamily: { ascii: '<w:evil/>' } } } },
    { text: 'x', format: { other: { rPrChange: [] } } },
    { text: 'x', href: 'javascript:alert(1)' },
  ]) {
    const payload = JSON.stringify({ v: 1, fragment: { paragraphs: [{ text: 'x', runs: [run] }] } }).replaceAll('&', '&amp;').replaceAll('"', '&quot;');
    expect(parseClipboardHtml(`<div data-betteroffice-docx="${payload}"><p>x</p></div>`)).toBeNull();
  }
});

test('external html without a payload stays plain text', () => {
  expect(parseClipboardHtml('<p><b style="color:red">bold</b> <a href="https://example.test">link</a></p>')).toBeNull();
});

test('image-only HTML reads CSS dimensions before HTML attributes and natural size', async () => {
  const original = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 1200;
    naturalHeight = 600;
    onload: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => this.onload?.()); }
  } as never;
  const src = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aD1sAAAAASUVORK5CYII=';
  const pasteSize = async (html: string) => {
    const fragment = await clipboardPaste(html, undefined, true);
    const image = fragment?.paragraphs[0]?.inlines?.[0];
    return image && 'image' in image ? { width: image.image.width, height: image.image.height } : null;
  };
  try {
    expect(await pasteSize(`<img style="width:240px;height:120px" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:240px" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="height:120px" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:180pt;height:90pt" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:2.5in;height:1.25in" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:5.08cm;height:2.54cm" src="${src}">`)).toEqual({ width: 192, height: 96 });
    expect(await pasteSize(`<img style="width:25.4mm" src="${src}">`)).toEqual({ width: 96, height: 48 });
    expect(await pasteSize(`<img style="width:15pc" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:101.6q" src="${src}">`)).toEqual({ width: 96, height: 48 });
    expect(await pasteSize(`<img width="600" height="600" style="/* scaled */ width:240px !important; height:auto" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<style>img{width:300px;height:150px}</style><img src="${src}">`)).toEqual({ width: 300, height: 150 });
    expect(await pasteSize(`<body><style>.thumb{width:200px}</style><img class="thumb" src="${src}"></body>`)).toEqual({ width: 200, height: 100 });
    expect(await pasteSize(`<style>img{width:400px;height:200px}</style><img style="width:240px;height:120px" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img width="240" style="width:50%;height:0px" src="${src}">`)).toEqual({ width: 240, height: 120 });
    expect(await pasteSize(`<img style="width:-10px;height:0px" src="${src}">`)).toEqual({ width: 612, height: 306 });
    expect(await pasteSize(`<img style="width:1000px;height:500px" src="${src}">`)).toEqual({ width: 612, height: 306 });
  } finally {
    globalThis.Image = original;
  }
});

test('a picture file takes the alternative text of the only picture in the HTML beside it', async () => {
  const original = globalThis.Image;
  globalThis.Image = class {
    naturalWidth = 2;
    naturalHeight = 1;
    onload: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => this.onload?.()); }
  } as never;
  const file = new File([new Uint8Array([1])], 'image.png', { type: 'image/png' });
  const alt = async (html: string) => {
    const inline = (await clipboardPaste(html, [file], true))?.paragraphs[0]?.inlines?.[0];
    return inline && 'image' in inline ? inline.image.alt : null;
  };
  const web = (value: string) => `<img src="https://example.invalid/a.png" alt="${value}">`;
  try {
    expect(await alt(web('Green &amp; blue'))).toBe('Green & blue');
    expect(await alt('<img src="https://example.invalid/a.png">')).toBeUndefined();
    expect(await alt(web(' '))).toBeUndefined();
    expect(await alt(web('One') + web('Two'))).toBeUndefined();
    expect(await alt(web('Bad &#xFFFF; character'))).toBeUndefined();
    expect(await alt('')).toBeUndefined();
  } finally {
    globalThis.Image = original;
  }
});

test('a picture pasted from the menu takes no alternative text from a clipboard with several items', async () => {
  const original = globalThis.Image;
  const clipboard = Object.getOwnPropertyDescriptor(navigator, 'clipboard');
  globalThis.Image = class {
    naturalWidth = 2;
    naturalHeight = 1;
    onload: (() => void) | null = null;
    set src(_value: string) { queueMicrotask(() => this.onload?.()); }
  } as never;
  const item = (values: Record<string, string>) => ({ types: Object.keys(values),
    getType: async (type: string) => new Blob([values[type]!], { type }) });
  const alt = async (...items: ReturnType<typeof item>[]) => {
    Object.defineProperty(navigator, 'clipboard', { configurable: true, value: { read: async () => items } });
    const inline = (await readClipboardFragment({ formatted: true }))?.paragraphs[0]?.inlines?.[0];
    return inline && 'image' in inline ? inline.image.alt : null;
  };
  const picture = { 'image/png': 'p', 'text/html': '<img src="https://example.invalid/a.png" alt="Green">' };
  try {
    expect(await alt(item(picture))).toBe('Green');
    expect(await alt(item({ 'text/html': '<img src="https://example.invalid/b.png" alt="Other">' }), item(picture))).toBeUndefined();
    expect(await alt(item({ 'image/png': 'q' }), item(picture))).toBeUndefined();
  } finally {
    globalThis.Image = original;
    if (clipboard) Object.defineProperty(navigator, 'clipboard', clipboard);
    else Reflect.deleteProperty(navigator, 'clipboard');
  }
});
