import { beforeAll, expect, test } from 'bun:test';
import { routingDocxEntries } from './__fixtures__/routingDocx';
import { preloadOpcWasm, rezipContainer } from './opc';
import { fontPreflight } from './preflight';

beforeAll(() => preloadOpcWasm());

const families = async (xml: Uint8Array): Promise<string[]> => {
  const bytes = rezipContainer({ ...routingDocxEntries, 'word/document.xml': xml });
  return (await fontPreflight(bytes)).faces.map((face) => face.family);
};

const part = (encoding: string, font: string): string =>
  `<?xml version="1.0" encoding="${encoding}"?>`
  + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r>'
  + `<w:rPr><w:rFonts w:ascii="${font}"/></w:rPr><w:t>Text</w:t></w:r></w:p></w:body></w:document>`;

const utf8 = (text: string) => new TextEncoder().encode(text);

test.each([['UTF-8', 'Café'], ['UTF-8', '明朝'], ['windows-1252', 'Cafe']])(
  'preflight reads a part declared as %s with the font %s', async (encoding, font) => {
    expect(await families(utf8(part(encoding, font)))).toContain(font);
  });

test.each([
  ['ISO-2022-JP', '\x1b$BL@D+\x1b(B'],
  ['windows-1252', 'Café'],
  ['UTF-16', 'Cafe'],
])('preflight refuses a part declared as %s instead of misreading it', async (encoding, font) => {
  const outcome = await families(utf8(part(encoding, font))).then((names) => names.join(), String);
  expect(outcome).toContain('Invalid or unsupported OOXML XML');
});
