import { describe, expect, test } from 'bun:test';
import JSZip from 'jszip';
import { readZip, writeZip } from '../src/zip';

describe('zip', () => {
  test('writeZip round-trips and gives the same bytes every time', async () => {
    const parts = { 'doc.xml': '<a/>', 'word/styles.xml': '<w/>' };
    const first = writeZip(parts);
    expect(writeZip(parts)).toEqual(first);
    const zip = await readZip(first);
    expect(zip.names).toEqual(['doc.xml', 'word/styles.xml']);
    expect(zip.parts.get('doc.xml')!.text()).toBe('<a/>');
    expect([...zip.parts.get('word/styles.xml')!.bytes()]).toEqual([...new TextEncoder().encode('<w/>')]);
  });

  test('writeZip writes a zip other readers open', async () => {
    const zip = await JSZip.loadAsync(writeZip({ 'a/b.xml': '<b x="1"/>' }));
    expect(await zip.file('a/b.xml')!.async('string')).toBe('<b x="1"/>');
  });

  test('readZip resolves names, skips folders and accepts an ArrayBuffer', async () => {
    const source = new JSZip();
    source.folder('word');
    source.file('word/document.xml', '<w:document/>');
    source.file('/abs.xml', '<abs/>');
    source.file('a/../b.xml', '<b/>');
    const bytes = await source.generateAsync({ type: 'uint8array' });
    const zip = await readZip(new Uint8Array(bytes).buffer);
    expect(zip.names).toEqual(['word/document.xml', '/abs.xml', 'b.xml']);
    expect(zip.parts.has('word/')).toBe(false);
    expect(zip.parts.get('/abs.xml')!.text()).toBe('<abs/>');
    expect(zip.parts.get('b.xml')!.text()).toBe('<b/>');
  });

  test('the include filter keeps the name of a skipped part', async () => {
    const source = new JSZip();
    source.file('word/document.xml', '<w/>');
    source.file('word/media/image1.bin', 'xx');
    const zip = await readZip(await source.generateAsync({ type: 'uint8array' }), name => name.endsWith('.xml'));
    expect(zip.names).toEqual(['word/document.xml', 'word/media/image1.bin']);
    expect([...zip.parts.keys()]).toEqual(['word/document.xml']);
  });

  test('readZip rejects bytes that are not a zip', async () => {
    await expect(readZip(new Uint8Array([1, 2, 3, 4]))).rejects.toThrow();
  });
});
