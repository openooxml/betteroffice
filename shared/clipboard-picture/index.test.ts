import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, spyOn, test } from 'bun:test';
import { clipboardPictureFiles, pictureFileType, readClipboardPictures } from './index';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('picture file types prefer the declared type and fall back to the extension', () => {
  for (const [name, type, expected] of [
    ['x', 'image/png', 'image/png'],
    ['x', 'image/jpeg', 'image/jpeg'],
    ['x', 'image/gif', 'image/gif'],
    ['x', 'image/bmp', 'image/bmp'],
    ['x', 'image/tiff', 'image/tiff'],
    ['x', 'image/webp', 'image/webp'],
    ['x', 'image/svg+xml', 'image/svg+xml'],
    ['x.png', 'image/jpg', 'image/jpeg'],
    ['x.gif', 'image/png', 'image/png'],
    ['x.png', '', 'image/png'],
    ['x.jpg', '', 'image/jpeg'],
    ['x.jpeg', '', 'image/jpeg'],
    ['x.gif', '', 'image/gif'],
    ['x.bmp', '', 'image/bmp'],
    ['x.tif', '', 'image/tiff'],
    ['x.tiff', '', 'image/tiff'],
    ['x.webp', '', 'image/webp'],
    ['x.svg', '', 'image/svg+xml'],
    ['x.y.PNG', '', 'image/png'],
    ['x', '', undefined],
    ['x.png', 'image/unknown', undefined],
    ['x.constructor', '', undefined],
    ['x.__proto__', '', undefined],
  ] as const) {
    expect(pictureFileType({ name, type })).toBe(expected);
  }
});

function clipboard(files: File[], text = '', html = ''): DataTransfer {
  return {
    files,
    getData: (type: string) => type === 'text/plain' ? text : type === 'text/html' ? html : '',
  } as unknown as DataTransfer;
}

const png = new File(['a'], 'a.png', { type: 'image/png' });
const jpeg = new File(['b'], 'b.jpg', { type: 'image/jpeg' });
const gif = new File(['c'], 'c.gif', { type: 'image/gif' });

test('only declared PNG and JPEG clipboard files are kept in order', () => {
  const jpg = new File(['d'], 'd.jpg', { type: 'image/jpg' });
  expect(clipboardPictureFiles(clipboard([png]))).toEqual([png]);
  expect(clipboardPictureFiles(clipboard([jpeg]))).toEqual([jpeg]);
  expect(clipboardPictureFiles(clipboard([jpeg, png]))).toEqual([jpeg, png]);
  expect(clipboardPictureFiles(clipboard([gif, jpg]))).toEqual([jpg]);
  expect(clipboardPictureFiles(clipboard([gif]))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([new File(['a'], 'a.png')]))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([], 'text'))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([], '', '<img>'))).toEqual([]);
  expect(clipboardPictureFiles(null)).toEqual([]);
});

test('clipboard text may list filenames or paths but no other text', () => {
  for (const text of ['a.png', 'https://example.com/a.png', 'C:\\Pictures\\a.png', ' \n\t']) {
    expect(clipboardPictureFiles(clipboard([png], text))).toEqual([png]);
  }
  expect(clipboardPictureFiles(clipboard([png, gif], 'a.png\r\n \nc.gif'))).toEqual([png]);
  expect(clipboardPictureFiles(clipboard([png], 'caption'))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([png], 'a.png\ncaption'))).toEqual([]);
});

test('clipboard HTML with a table or visible text takes precedence over pictures', () => {
  for (const html of ['<img>', '<style>img { color: red }</style><img>',
    '<title>x</title><script>x</script><template>x</template><noscript>x</noscript><img>']) {
    expect(clipboardPictureFiles(clipboard([png], '', html))).toEqual([png]);
  }
  expect(clipboardPictureFiles(clipboard([png], '', '<img><span>caption</span>'))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([png], '', '<table></table>'))).toEqual([]);
});

const pngBytes = Uint8Array.from([
  137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82,
  0, 0, 0, 1, 0, 0, 0, 1, 8, 4, 0, 0, 0, 181, 28, 12, 2,
  0, 0, 0, 11, 73, 68, 65, 84, 120, 218, 99, 100, 248, 15, 0, 1, 5, 1, 1, 39, 24, 227, 102,
  0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);
const jpegBytes = Uint8Array.from([
  0xff, 0xd8,
  0xff, 0xdb, 0, 67, 0, ...Array(64).fill(1),
  0xff, 0xc0, 0, 11, 8, 0, 2, 0, 3, 1, 1, 0x11, 0,
  0xff, 0xc4, 0, 38, 0, 1, ...Array(16).fill(0), 0x10, 1, ...Array(16).fill(0),
  0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, 0x3f, 0xff, 0xd9,
]);

test('picture bytes determine type and dimensions, preserving order across a failed read', async () => {
  const bad = new File(['bad'], 'bad.png');
  spyOn(bad, 'arrayBuffer').mockRejectedValue(new Error('read failed'));
  expect(await readClipboardPictures([
    new File([pngBytes], 'first.jpg', { type: 'image/jpeg' }), bad, new File([jpegBytes], 'last.jpg'),
  ])).toEqual({
    pictures: [
      { bytes: pngBytes.buffer, type: 'image/png', width: 1, height: 1, name: 'first.jpg' },
      { bytes: jpegBytes.buffer, type: 'image/jpeg', width: 3, height: 2, name: 'last.jpg' },
    ],
    refused: ['unsupported'],
  });
});

test('empty and truncated pictures are unsupported', async () => {
  const truncated = new File([pngBytes.slice(0, 33)], 'short.png');
  expect(await readClipboardPictures([new File([], 'empty.png'), truncated]))
    .toEqual({ pictures: [], refused: ['unsupported', 'unsupported'] });
});

test('the 8 MiB limit is inclusive and checked before reading', async () => {
  const bytes = new Uint8Array(8 * 1024 * 1024);
  bytes.set(pngBytes);
  const over = new File([bytes, 'x'], 'over.png');
  const read = spyOn(over, 'arrayBuffer');
  const result = await readClipboardPictures([new File([bytes], 'limit.png'), over]);
  expect(result.pictures.map((picture) => picture.name)).toEqual(['limit.png']);
  expect(result.refused).toEqual(['too-large']);
  expect(read).not.toHaveBeenCalled();
});

test('the pixel limit is inclusive and checked from the header alone', async () => {
  function header(width: number, height: number): File {
    const bytes = pngBytes.slice(0, 45);
    const view = new DataView(bytes.buffer);
    view.setUint32(16, width);
    view.setUint32(20, height);
    view.setUint32(33, 0);
    return new File([bytes], 'large.png');
  }
  const result = await readClipboardPictures([header(4096, 4096), header(257, 65_281)]);
  expect(result.pictures.map((picture) => picture.width)).toEqual([4096]);
  expect(result.refused).toEqual(['too-large']);
});

test('only the first eight files are read and excess files are refused once', async () => {
  const files = Array.from({ length: 8 }, (_, i) => new File([pngBytes], i + '.png'));
  const extra = new File([pngBytes], 'extra.png');
  const read = spyOn(extra, 'arrayBuffer');
  for (const rest of [[extra], [extra, extra]]) {
    const result = await readClipboardPictures([...files, ...rest]);
    expect(result.pictures.map((picture) => picture.name)).toEqual(files.map((file) => file.name));
    expect(result.refused).toEqual(['too-many']);
  }
  expect(read).not.toHaveBeenCalled();
});
