import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { afterAll, expect, spyOn, test } from 'bun:test';
import { clipboardPictureFiles, PICTURE_FILE_ACCEPT, pictureFileType, readClipboardPictures } from './index';

const ownsDom = !GlobalRegistrator.isRegistered;
if (ownsDom) GlobalRegistrator.register();
afterAll(async () => { if (ownsDom) await GlobalRegistrator.unregister(); });

test('the picture file picker accepts the supported image types in order', () => {
  expect(PICTURE_FILE_ACCEPT).toBe('image/png,image/jpeg,image/jpeg,image/gif,image/bmp,image/tiff,image/tiff,image/webp,image/svg+xml');
});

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
    files: {
      ...files,
      length: files.length,
      item: (index: number) => files[index] ?? null,
      [Symbol.iterator]: () => files.values(),
    },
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

test('clipboard text may list file names, absolute paths and matching addresses', () => {
  for (const text of ['a.png', ' \n\t', '/My Pictures/a.png', 'C:\\My Pictures\\a.png', 'C:/Pictures/a.png',
    '\\\\server\\My Pictures\\a.png', 'file:///home/a.png', 'file:///home/%61.png']) {
    expect(clipboardPictureFiles(clipboard([png], text))).toEqual([png]);
  }
  for (const [name, path] of [['Shot #1.png', '/home/me/Shot #1.png'], ['a#1.png', 'C:\\Shots\\a#1.png']] as const) {
    const file = new File(['x'], name, { type: 'image/png' });
    expect(clipboardPictureFiles(clipboard([file], path))).toEqual([file]);
  }
  const photo = new File(['x'], 'my photo.png', { type: 'image/png' });
  for (const text of ['my photo.png', '/home/user/my photo.png', 'file:///home/user/my%20photo.png']) {
    expect(clipboardPictureFiles(clipboard([photo], text))).toEqual([photo]);
  }
  const list = ' a.png \r\n \n http://example.com/c.gif?size=2#x \nhttps://example.com/a.png';
  expect(clipboardPictureFiles(clipboard([png, gif], list))).toEqual([png]);
  expect(clipboardPictureFiles(clipboard([png], list))).toEqual([]);
});

const image = new File(['x'], 'image.png', { type: 'image/png' });

test('a clipboard file list keeps only pictures it names', () => {
  const report = new File(['r'], 'report.pdf', { type: 'application/pdf' });
  const photo = new File(['p'], 'photo.png', { type: 'image/png' });
  expect(clipboardPictureFiles(clipboard([report, image], 'report.pdf'))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([photo, image], 'photo.png'))).toEqual([photo]);
  expect(clipboardPictureFiles(clipboard([png, gif], 'a.png\nc.gif'))).toEqual([png]);
});

test('an address names the decoded file and a filesystem path is never decoded', () => {
  const spaced = new File(['x'], 'a b.png', { type: 'image/png' });
  const escaped = new File(['x'], 'a%20b.png', { type: 'image/png' });
  expect(clipboardPictureFiles(clipboard([spaced, escaped], 'file:///x/a%20b.png\nfile:///x/a%2520b.png'))).toEqual([spaced, escaped]);
  expect(clipboardPictureFiles(clipboard([spaced, escaped], 'file:///x/a%20b.png'))).toEqual([spaced]);
  const question = new File(['x'], 'a?1.png', { type: 'image/png' });
  expect(clipboardPictureFiles(clipboard([png, question], '/home/a?1.png'))).toEqual([question]);
});

test('a lone web image address may differ from the clipboard file name', () => {
  for (const ext of ['png', 'jpg', 'JPEG', 'gif', 'webp', 'bmp', 'tif', 'tiff', 'svg', 'avif']) {
    expect(clipboardPictureFiles(clipboard([image], 'https://example.com/cat.' + ext + '?w=400'))).toEqual([image]);
  }
  expect(clipboardPictureFiles(clipboard([image], ' http://example.com/cat.jpg#top \n'))).toEqual([image]);
  expect(clipboardPictureFiles(clipboard([image], 'data:image/png;base64,AA=='))).toEqual([image]);
  expect(clipboardPictureFiles(clipboard([image], 'DATA:IMAGE/PNG;base64,AA=='))).toEqual([image]);
  const photo = new File(['p'], 'photo.png', { type: 'image/png' });
  expect(clipboardPictureFiles(clipboard([photo, image], 'https://example.com/photo.png'))).toEqual([photo]);
  expect(clipboardPictureFiles(clipboard([image], 'https://example.com/cat.jpg?w=400'))).toEqual([image]);
});

test('captions, relative paths and unrelated addresses take precedence over pictures', () => {
  expect(clipboardPictureFiles(clipboard([png], '/home/a.png?x=1#y'))).toEqual([]);
  for (const text of ['caption', 'image.png\ncaption', 'See docs/image.png', 'docs/image.png',
    'Revenue chart: https://app.example/charts/image.png', 'http://example.com/my folder/image.png',
    'https://example.com/image.png caption', 'data:image/png;base64,AA== caption', 'file:///my folder/image.png', 'ftp://example.com/image.png',
    'file:///home/%zz.png', 'https://[bad/image.png', '/home/cat.jpg', 'file:///home/cat.jpg',
    'https://example.com/cat.pdf?x=image.png', 'https://example.com/cat.jpg\nimage.png']) {
    expect(clipboardPictureFiles(clipboard([image], text))).toEqual([]);
  }
});

test('nonblank clipboard HTML must contain an image without tables or visible text', () => {
  for (const html of [' \n', '<img>', '<img><style>img { color: red }</style><script>x</script><template>x</template>']) {
    expect(clipboardPictureFiles(clipboard([png], '', html))).toEqual([png]);
  }
  for (const html of ['<p><br></p>', '<tr><td></td></tr>', '<table></table>', '<table><tr><td><img></td></tr></table>',
    '<img><span>caption</span>']) {
    expect(clipboardPictureFiles(clipboard([png], '', html))).toEqual([]);
  }
  expect(clipboardPictureFiles(clipboard([png], 'a.png', '<img>'))).toEqual([png]);
  expect(clipboardPictureFiles(clipboard([png], 'a.png', '<table></table>'))).toEqual([]);
  expect(clipboardPictureFiles(clipboard([png], 'caption', '<img>'))).toEqual([]);
});

test('clipboard HTML is parsed with DOMParser without changing the live document', () => {
  const before = document.documentElement.outerHTML;
  const html = '<img src=x>';
  const parse = spyOn(DOMParser.prototype, 'parseFromString');
  try {
    expect(clipboardPictureFiles(clipboard([png], '', html))).toEqual([png]);
    expect(parse).toHaveBeenCalledTimes(1);
    expect(parse).toHaveBeenCalledWith(html, 'text/html');
    expect(document.documentElement.outerHTML).toBe(before);
  } finally { parse.mockRestore(); }
});

const pngBytes = Uint8Array.from([
  137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82,
  0, 0, 0, 1, 0, 0, 0, 1, 8, 4, 0, 0, 0, 181, 28, 12, 2,
  0, 0, 0, 11, 73, 68, 65, 84, 120, 218, 99, 100, 248, 15, 0, 1, 5, 1, 1, 39, 24, 227, 102,
  0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
]);
const wideJpeg = Uint8Array.from([
  0xff, 0xd8,
  0xff, 0xdb, 0, 67, 0, ...Array(64).fill(1),
  0xff, 0xc0, 0, 11, 8, 0x03, 0xe8, 0x20, 0, 1, 1, 0x11, 0,
  0xff, 0xc4, 0, 38, 0, 1, ...Array(16).fill(0), 0x10, 1, ...Array(16).fill(0),
  0xff, 0xda, 0, 8, 1, 1, 0, 0, 63, 0, ...Array((8192 / 8) * (1000 / 8) / 4).fill(0), 0xff, 0xd9,
]);

test('a mislabeled PNG and an 8192 x 1000 JPEG keep their types and order across a failed read', async () => {
  const bad = new File(['bad'], 'bad.png');
  spyOn(bad, 'arrayBuffer').mockRejectedValue(new Error('read failed'));
  expect(await readClipboardPictures([
    new File([pngBytes], 'first.jpg', { type: 'image/jpeg' }), bad, new File([wideJpeg], 'last.jpg'),
  ])).toEqual({
    pictures: [
      { bytes: pngBytes.buffer, type: 'image/png', name: 'first.jpg' },
      { bytes: wideJpeg.buffer, type: 'image/jpeg', name: 'last.jpg' },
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

test('a 6016 x 3384 PNG and an 8064 x 6048 JPEG are accepted', async () => {
  const pngHeader = new DataView(pngBytes.slice().buffer);
  pngHeader.setUint32(16, 6016);
  pngHeader.setUint32(20, 3384);
  const jpegHeader = new DataView(wideJpeg.slice().buffer);
  jpegHeader.setUint16(76, 6048);
  jpegHeader.setUint16(78, 8064);
  const result = await readClipboardPictures([
    new File([pngHeader.buffer], png.name), new File([jpegHeader.buffer], jpeg.name),
  ]);
  expect(result.pictures.map((picture) => picture.type)).toEqual(['image/png', 'image/jpeg']);
  expect(result.refused).toEqual([]);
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
  const mixed = await readClipboardPictures([new File([], 'empty.png'), ...files.slice(1), extra]);
  expect(mixed.pictures.map((picture) => picture.name)).toEqual(files.slice(1).map((file) => file.name));
  expect(mixed.refused).toEqual(['unsupported', 'too-many']);
  expect(read).not.toHaveBeenCalled();
});
