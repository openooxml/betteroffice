import { describe, expect, it } from 'bun:test';

import { rezipPartsToArrayBuffer, toBytes, type PartsMap } from '../docx/rezip/parts';
import { unzipContainer } from '../docx/wasm';
import { createYrsSession, type DocxEditResult, type YrsSession, saveYrsDocx } from './index';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

let nextClientId = 83100;

/** The properties of an inline checkbox control as Word writes them: its state and both glyphs in MS Gothic. */
function properties(id: number, checked: boolean): string {
  return (
    `<w:sdt><w:sdtPr><w:id w:val="${id}"/>` +
    `<w14:checkbox><w14:checked w14:val="${checked ? '1' : '0'}"/>` +
    `<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>` +
    `<w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>` +
    `</w:sdtPr>`
  );
}

/** That control with its glyph run, red and in MS Gothic. */
function checkbox(id: number, checked: boolean): string {
  return (
    `${properties(id, checked)}<w:sdtContent><w:r><w:rPr>` +
    `<w:rFonts w:ascii="MS Gothic" w:eastAsia="MS Gothic" w:hAnsi="MS Gothic" w:hint="eastAsia"/>` +
    `<w:color w:val="FF0000"/>` +
    `</w:rPr><w:t>${checked ? '☒' : '☐'}</w:t></w:r></w:sdtContent></w:sdt>`
  );
}

const yes = '<w:r><w:t xml:space="preserve"> Yes</w:t></w:r>';

/** A body paragraph and a one-cell table, each holding a box labelled " Yes". */
function form(body: boolean, cell: boolean): string {
  return (
    `<w:p w14:paraId="1B000001">${checkbox(11, body)}${yes}</w:p>` +
    `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>` +
    `<w:p w14:paraId="1B000002">${checkbox(12, cell)}${yes}</w:p>` +
    `</w:tc></w:tr></w:tbl>` +
    `<w:p w14:paraId="1B000003"><w:r><w:t>End</w:t></w:r></w:p>`
  );
}

function documentXml(body: string): string {
  return `<w:document xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr/></w:body></w:document>`;
}

/** A package whose document defaults name a complex-script font, as Word's own templates do. */
function bodyPackage(body: string): Uint8Array {
  const parts: PartsMap = new Map();
  parts.set(
    '[Content_Types].xml',
    toBytes(
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>`
    )
  );
  parts.set(
    'word/_rels/document.xml.rels',
    toBytes(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/></Relationships>`
    )
  );
  parts.set(
    'word/styles.xml',
    toBytes(
      `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:cs="Times New Roman"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>`
    )
  );
  parts.set(
    '_rels/.rels',
    toBytes(
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`
    )
  );
  parts.set('word/document.xml', toBytes(documentXml(body)));
  return new Uint8Array(rezipPartsToArrayBuffer(parts));
}

async function open(bytes: Uint8Array): Promise<YrsSession> {
  const session = await createYrsSession({ clientId: nextClientId++ });
  session.openDocx(bytes, true);
  return session;
}

function applied(result: DocxEditResult): Extract<DocxEditResult, { ok: true }> {
  if (!result.ok) throw new Error(`${result.failure.code}: ${result.failure.message}`);
  return result;
}

function tick(ooxmlId: string, checked: boolean) {
  return { op: 'setCheckbox', target: { kind: 'ooxmlId', ooxmlId }, checked } as const;
}

async function savedDocument(session: YrsSession): Promise<string> {
  const entry = unzipContainer(new Uint8Array((await saveYrsDocx(session)).bytes))['word/document.xml'];
  if (!(entry instanceof Uint8Array)) throw new Error('missing word/document.xml');
  return new TextDecoder().decode(entry);
}

/** `xml` as the bytes before the control `id`, the control, and the bytes after it. */
function around(xml: string, id: number): [string, string, string] {
  const start = xml.indexOf(`<w:sdt><w:sdtPr><w:id w:val="${id}"/>`);
  if (start < 0) throw new Error(`control ${id} is missing`);
  const end = xml.indexOf('</w:sdt>', start) + '</w:sdt>'.length;
  return [xml.slice(0, start), xml.slice(start, end), xml.slice(end)];
}

/**
 * Asserts `saved` is `source` with the box `id` set to `checked`: the other paragraphs and the
 * box's label as the source has them, and in the control the state, the glyph, its font and the
 * run's colour.
 */
function expectOnlyBoxSet(saved: string, source: string, id: number, checked: boolean): void {
  const [before, control, after] = around(saved, id);
  const [sourceBefore, , sourceAfter] = around(source, id);
  expect(before).toBe(sourceBefore);
  expect(after).toBe(sourceAfter);
  expect(control.slice(0, control.indexOf('<w:sdtContent>'))).toBe(properties(id, checked));
  expect(control.match(/<w:t[ >].*?<\/w:t>/g)).toEqual([`<w:t>${checked ? '☒' : '☐'}</w:t>`]);
  for (const slot of ['ascii', 'hAnsi', 'eastAsia']) {
    expect(control).toContain(`w:${slot}="MS Gothic"`);
  }
  expect(control).not.toContain('w:cs=');
  expect(control).toContain('<w:color w:val="FF0000"/>');
}

describe('setCheckbox', () => {
  it('ticks a box in a body paragraph or a table cell and saves the rest as it was', async () => {
    const source = documentXml(form(false, false));
    for (const id of [11, 12]) {
      const session = await open(bodyPackage(form(false, false)));
      try {
        applied(session.applyEdits({ expectVersion: session.version(), steps: [tick(String(id), true)] }));
        expectOnlyBoxSet(await savedDocument(session), source, id, true);
      } finally {
        session.destroy();
      }
    }
  });

  it('clears a ticked box the same way', async () => {
    const session = await open(bodyPackage(form(true, true)));
    try {
      applied(session.applyEdits({ expectVersion: session.version(), steps: [tick('12', false)] }));
      expectOnlyBoxSet(await savedDocument(session), documentXml(form(true, true)), 12, false);
    } finally {
      session.destroy();
    }
  });

  it('reports each box as checked or not in the inventory, before and after a tick', async () => {
    const session = await open(bodyPackage(form(false, true)));
    try {
      const values = () => {
        const result = session.listContentControls();
        if (!result.ok) throw new Error(result.failure.message);
        return result.content.controls.map((control) => [control.ooxmlId, control.value]);
      };
      expect(values()).toEqual([
        ['11', { kind: 'checkbox', checked: false }],
        ['12', { kind: 'checkbox', checked: true }],
      ]);
      applied(session.applyEdits({ expectVersion: session.version(), steps: [tick('11', true)] }));
      expect(values()).toEqual([
        ['11', { kind: 'checkbox', checked: true }],
        ['12', { kind: 'checkbox', checked: true }],
      ]);
    } finally {
      session.destroy();
    }
  });

  it('applies a tag fill in the body after the editor ticks one copy of a header box', async () => {
    const header =
      `<w:hdr xmlns:w="${W}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">` +
      `<w:p w14:paraId="0D000001">${checkbox(21, false)}</w:p></w:hdr>`;
    const body =
      `<w:p w14:paraId="0D000002"><w:pPr><w:sectPr><w:headerReference w:type="default" r:id="rIdA"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p>` +
      `<w:p w14:paraId="0D000003"><w:sdt><w:sdtPr><w:tag w:val="name"/><w:id w:val="31"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Name</w:t></w:r></w:sdtContent></w:sdt></w:p>` +
      `<w:p w14:paraId="0D000004"><w:r><w:t>Two</w:t></w:r></w:p>`;
    const parts: PartsMap = new Map();
    parts.set(
      '[Content_Types].xml',
      toBytes(
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`
      )
    );
    parts.set(
      '_rels/.rels',
      toBytes(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`
      )
    );
    parts.set(
      'word/_rels/document.xml.rels',
      toBytes(
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdA" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rIdB" Type="${REL}/header" Target="header1.xml"/></Relationships>`
      )
    );
    parts.set(
      'word/document.xml',
      toBytes(
        `<w:document xmlns:w="${W}" xmlns:r="${REL}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>${body}<w:sectPr><w:headerReference w:type="default" r:id="rIdB"/></w:sectPr></w:body></w:document>`
      )
    );
    parts.set('word/header1.xml', toBytes(header));
    const session = await open(new Uint8Array(rezipPartsToArrayBuffer(parts)));
    try {
      session.setContentControlValue('21', { kind: 'checkbox', checked: true });
      applied(
        session.applyEdits({
          expectVersion: session.version(),
          steps: [{ op: 'setContentControlText', target: { kind: 'tag', tag: 'name' }, text: 'Final' }],
        })
      );
      const result = session.listContentControls();
      if (!result.ok) throw new Error(result.failure.message);
      expect(result.content.controls.find((control) => control.tag === 'name')?.value).toEqual({
        kind: 'text',
        text: 'Final',
      });
    } finally {
      session.destroy();
    }
  });

  it('saves a bare box as unchecked when a clear arrives only as a typed value', async () => {
    const bare = checkbox(11, true).replace('<w14:checked w14:val="1"/>', '<w14:checked/>');
    const session = await open(bodyPackage(`<w:p w14:paraId="1B000001">${bare}${yes}</w:p>`));
    try {
      session.setContentControlValue('11', { kind: 'checkbox', checked: false });
      const result = applied(
        session.applyEdits({ expectVersion: session.version(), steps: [tick('11', false)] })
      );
      expect(result.applied).toBe(true);
      const saved = await savedDocument(session);
      expect(saved).toContain('<w14:checked w14:val="0"/>');
      expect(saved).toContain('<w:t>☐</w:t>');
      expect(saved).not.toContain('☒');
    } finally {
      session.destroy();
    }
  });
});
