import { expect, test } from 'bun:test';
import { createHmac } from 'node:crypto';
import { mkdir, mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { deflateSync, inflateSync } from 'node:zlib';
import { compactNumbered, numberedToken } from './numbered.mjs';
import { createPlan } from './plan.mjs';
import { mergeLargeImageManifests, publishLargeImages, runLargeImages, sanitizePng } from './publish-large-images.mjs';
import { validateLargeImagesScope } from './large-images-scope.mjs';

const sha = 'a'.repeat(40);
const key = 'synthetic-numbering-key-for-image-tests';
const signature = Buffer.from('89504e470d0a1a0a', 'hex');

function chunk(type: string, data = Buffer.alloc(0)) {
  const length = Buffer.alloc(4);
  length.writeUInt32BE(data.length);
  const payload = Buffer.concat([Buffer.from(type), data]);
  let crc = -1;
  for (const byte of payload) {
    crc ^= byte;
    for (let bit = 0; bit < 8; bit++) crc = (crc >>> 1) ^ (crc & 1 ? 0xedb88320 : 0);
  }
  const checksum = Buffer.alloc(4);
  checksum.writeUInt32BE(~crc >>> 0);
  return Buffer.concat([length, payload, checksum]);
}

function png() {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(4, 0);
  header.writeUInt32BE(2, 4);
  header[8] = 8;
  header[9] = 2;
  const row = [0, 20, 0, 0, 40, 0, 0, 60, 0, 0, 80, 0, 0];
  return Buffer.concat([signature, chunk('IHDR', header),
    ...['tEXt', 'iTXt', 'zTXt', 'eXIf', 'tIME', 'pHYs', 'sRGB', 'vpAg'].map((type) =>
      chunk(type, Buffer.from('CANARY private title'))),
    chunk('IDAT', deflateSync(Buffer.from([...row, ...row]))), chunk('IEND')]);
}

function samplePng(width: number, height: number, depth: number, raster: number[], palette?: Buffer) {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(width, 0);
  header.writeUInt32BE(height, 4);
  header[8] = depth;
  header[9] = palette ? 3 : 0;
  return Buffer.concat([signature, chunk('IHDR', header), ...(palette ? [chunk('PLTE', palette)] : []),
    chunk('IDAT', deflateSync(Buffer.from(raster))), chunk('IEND')]);
}

function chunks(bytes: Buffer) {
  const result = new Map<string, Buffer>();
  for (let offset = 8; offset < bytes.length;) {
    const length = bytes.readUInt32BE(offset);
    result.set(bytes.toString('ascii', offset + 4, offset + 8), bytes.subarray(offset + 8, offset + 8 + length));
    offset += length + 12;
  }
  return result;
}

const sample = (id: string) => ({
  id, format: 'docx',
  comparisons: [{ channel: 'commit', renderer_source_commit: sha, status: 'ok', actual_pages: 2, reference_pages: 1 }],
});
const first = sample('synthetic-document');
const scope = (mode: string, allow = {}, max_width_px: number | null = null) =>
  validateLargeImagesScope({ mode, allow, max_width_px });

function publisher(samples = [first], reportSamples = samples, image = png()) {
  const uploads: { objectKey: string; bytes: Buffer; type: string }[] = [];
  const reads: string[] = [];
  const publish = (selection: ReturnType<typeof scope>, run: string | null = '123-1') => publishLargeImages({
    plan: { commit: sha, samples },
    report: { commit: sha, samples: reportSamples },
    key,
    scope: selection,
    run,
    readPage: async (id: string) => { reads.push(id); return image; },
    put: async (objectKey: string, bytes: Buffer, type: string) => { uploads.push({ objectKey, bytes, type }); },
  });
  return { publish, uploads, reads };
}

const flags = { PUBLISH_LARGE_IMAGES: 'true', BENCHMARK_LARGE_IMAGES: 'true', QUALITY_PRIVATE: 'true' };

async function withPublishingInput(check: (environment: Record<string, string>, scopeFile: string) => Promise<void>) {
  const dir = await mkdtemp(join(tmpdir(), 'publish-large-images-'));
  try {
    const scopeFile = join(dir, 'scope.json');
    const planFile = join(dir, 'plan.json');
    const hash = 'b'.repeat(64);
    const plan = createPlan({
      source_sha: sha, commit: sha, versions: { docx: '1.0.0', pptx: '1.0.0', xlsx: '1.0.0' }, react_version: '1.0.0',
      samples: [{
        id: first.id, format: first.format, metadata: {
          format: first.format, source: { sha256: hash },
          reference: { status: 'ok', dpi: 150, sha256: hash, pages: 1 }, reference_pages: [{}],
        },
      }],
    });
    await writeFile(scopeFile, JSON.stringify(scope('all')));
    await writeFile(planFile, JSON.stringify(plan));
    await writeFile(join(dir, 'report.json'), JSON.stringify({ commit: sha, samples: [first] }));
    for (const side of ['commit', 'reference']) {
      const pages = join(dir, first.id, side);
      await mkdir(pages, { recursive: true });
      await writeFile(join(pages, 'page_0001.png'), png());
    }
    await check({ ...flags, QUALITY_PLAN: planFile, QUALITY_OUTPUT: dir, BENCHMARK_NUMBERING_KEY: key,
      GITHUB_RUN_ID: '123', GITHUB_RUN_ATTEMPT: '2' }, scopeFile);
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

test('all three opt-ins are required to reach the uploader with scope all', async () => {
  await withPublishingInput(async (environment, scopeFile) => {
    const uploads: string[] = [];
    const dependencies = { scopeFile, put: async (objectKey: string) => { uploads.push(objectKey); } };
    expect(await runLargeImages(environment, dependencies)).toBe(0);
    expect(uploads).toHaveLength(2);
    for (const flag of Object.keys(flags)) {
      for (const value of [undefined, 'false', 'TRUE']) {
        uploads.length = 0;
        expect(await runLargeImages({ ...environment, [flag]: value }, dependencies)).toBe(0);
        expect(uploads).toEqual([]);
      }
    }
  });
});

test('publishing refuses missing run metadata and attaches only receipts from the numbered run attempt', async () => {
  await withPublishingInput(async (environment, scopeFile) => {
    const uploads: string[] = [];
    const dependencies = { scopeFile, put: async (objectKey: string) => { uploads.push(objectKey); } };
    for (const field of ['GITHUB_RUN_ID', 'GITHUB_RUN_ATTEMPT']) {
      await expect(runLargeImages({ ...environment, [field]: undefined }, dependencies)).rejects.toThrow('GITHUB_RUN_ID and GITHUB_RUN_ATTEMPT');
    }
    expect(uploads).toEqual([]);
    await runLargeImages(environment, dependencies);
    const token = numberedToken(key, 'docx', first.id);
    expect(uploads).toEqual(['ours', 'ref'].map((side) => `large/${sha}/123-2/docx/${token}/page_0001.${side}.png`));

    const root = environment.QUALITY_OUTPUT!;
    const report = await readFile(join(root, 'report.json'), 'utf8');
    const shard = join(root, 'visual-fidelity-report-docx-0');
    await mkdir(shard);
    await writeFile(join(shard, 'report.json'), report);
    const numberedFile = join(root, 'large-set-numbered.json');
    const numbered = (attempt: number, schema = 1) => compactNumbered({
      schema, commit: sha, run_url: `https://github.com/openooxml/betteroffice/actions/runs/123/attempts/${attempt}`,
      formats: { docx: [{
        n: 1, similarity: 1, status: 'scored', pages: 2, reference_pages: 1, timing_ms: null,
        ...(schema === 2 ? { libreoffice_status: 'scored', libreoffice_similarity: 0.9, libreoffice_pages: 1, libreoffice_timing_ms: 20 } : {}),
      }], pptx: [], xlsx: [] },
    });
    const attach = (attempt: number) => runLargeImages({ ...environment, GITHUB_RUN_ATTEMPT: String(attempt),
      QUALITY_IMAGE_PHASE: 'attach', QUALITY_PARTS: root, QUALITY_LARGE_SET_NUMBERED: numberedFile }, dependencies);
    await writeFile(numberedFile, JSON.stringify(numbered(2)));
    await expect(attach(3)).rejects.toThrow('does not match the numbered run');
    await writeFile(numberedFile, JSON.stringify(numbered(3)));
    await expect(attach(3)).rejects.toThrow('does not match the shard run');
    expect(JSON.parse(await readFile(numberedFile, 'utf8'))).toEqual(numbered(3));
    for (const schema of [1, 2]) {
      const data = numbered(2, schema);
      await writeFile(numberedFile, JSON.stringify(data));
      expect(await attach(2)).toBe(0);
      expect(JSON.parse(await readFile(numberedFile, 'utf8'))).toEqual({ ...data, images: { docx: { 1: { token, pages: 1 } } } });
    }
  });
});

test('the checked-in scope defaults to numbers only and rejects malformed scope files', async () => {
  const checkedIn = JSON.parse(await readFile(new URL('large-images-scope.json', import.meta.url), 'utf8'));
  expect(validateLargeImagesScope(checkedIn)).toEqual({ mode: 'none', allow: {}, max_width_px: null });
  for (const invalid of [
    { ...checkedIn, extra: true }, { ...checkedIn, mode: 'some' }, { ...checkedIn, max_width_px: 0 },
    { ...checkedIn, max_width_px: -1 }, { ...checkedIn, max_width_px: 5.5 }, { ...checkedIn, max_width_px: '800' },
    { ...checkedIn, allow: [] }, { ...checkedIn, allow: { pdf: [] } }, { ...checkedIn, allow: { docx: {} } },
    { ...checkedIn, allow: { docx: ['a'.repeat(31)] } }, { ...checkedIn, allow: { docx: ['A'.repeat(32)] } },
    { ...checkedIn, allow: { docx: ['a'.repeat(32) + '\n'] } },
  ]) expect(() => validateLargeImagesScope(invalid)).toThrow('Invalid large-images scope');
});

test('none leaves numbers only, all uploads paired PNGs under opaque keys and applies the width cap', async () => {
  const { publish, uploads, reads } = publisher();
  expect(await publish(scope('none'))).toEqual({});
  expect(uploads).toEqual([]);
  expect(reads).toEqual([]);
  const token = numberedToken(key, 'docx', first.id);
  expect(token).toBe(createHmac('sha256', key).update(`docx\0${first.id}`).digest('hex').slice(0, 32));
  const prefix = `large/${sha}/123-1/docx/${token}/page_0001`;
  expect(await publish(scope('all', {}, 2))).toEqual({ docx: { 1: { token, pages: 1 } } });
  expect(uploads.map(({ objectKey, type }) => [objectKey, type])).toEqual([
    [`${prefix}.ours.png`, 'image/png'], [`${prefix}.ref.png`, 'image/png'],
  ]);
  for (const { bytes } of uploads) {
    const parts = chunks(bytes);
    expect([...parts.keys()]).toEqual(['IHDR', 'IDAT', 'IEND']);
    expect(parts.get('IHDR')!.readUInt32BE(0)).toBe(2);
    expect(parts.get('IHDR')!.readUInt32BE(4)).toBe(1);
    expect([...inflateSync(parts.get('IDAT')!)]).toEqual([0, 20, 0, 0, 60, 0, 0]);
  }
});

test('the same commit in another attempt or run writes a separate pair', async () => {
  const { publish, uploads } = publisher();
  const selection = scope('all');
  const images = await publish(selection, '123-1');
  expect(await publish(selection, '123-2')).toEqual(images);
  expect(await publish(selection, '124-1')).toEqual(images);
  expect(new Set(uploads.map(({ objectKey }) => objectKey)).size).toBe(6);
  await expect(publish(selection, null)).rejects.toThrow('Invalid large-image run');
  expect(uploads).toHaveLength(6);
});

test('packed scanlines discard padding bits without resizing while preserving their samples', () => {
  for (const depth of [1, 2, 4]) {
    const image = samplePng(1, 2, depth, [0, 0xff, 2, 0x80]);
    const mask = ((1 << depth) - 1) << (8 - depth);
    for (const maxWidth of [null, 1, 2]) {
      const output = chunks(sanitizePng(image, maxWidth));
      expect([...inflateSync(output.get('IDAT')!)]).toEqual([0, 0xff & mask, 0, 0x7f & mask]);
    }
  }
});

test('an out-of-range palette index is rejected even when resizing skips that sample', () => {
  const palette = Buffer.from([8, 24, 49]);
  for (const [depth, raster] of [[2, [0, 0b00010000]], [8, [0, 0, 1, 0, 0]]] as const) {
    const image = samplePng(4, 1, depth, [...raster], palette);
    for (const maxWidth of [null, 2]) expect(() => sanitizePng(image, maxWidth)).toThrow('Invalid PNG');
  }
  const padded = samplePng(1, 1, 1, [0, 0x7f], palette);
  expect([...inflateSync(chunks(sanitizePng(padded, null)).get('IDAT')!)]).toEqual([0, 0]);
});

test('PNG width caps reject anything except null or a positive integer', () => {
  const image = png();
  for (const cap of [0, -1, 1.5, Infinity, NaN, undefined]) {
    expect(() => sanitizePng(image, cap)).toThrow('Invalid PNG width cap');
    expect(() => validateLargeImagesScope({ mode: 'all', allow: {}, max_width_px: cap })).toThrow('Invalid large-images scope');
  }
  expect(chunks(sanitizePng(image, 1)).get('IHDR')!.readUInt32BE(0)).toBe(1);
});

test('metadata is stripped even without resizing and non-PNG bytes never reach storage', async () => {
  const parts = chunks(sanitizePng(png(), null));
  expect([...parts.keys()]).toEqual(['IHDR', 'IDAT', 'IEND']);
  expect(parts.get('IHDR')!.readUInt32BE(0)).toBe(4);
  const { publish, uploads } = publisher([first], [first], Buffer.from('%PDF-1.7'));
  await expect(publish(scope('all'))).rejects.toThrow('Expected a PNG');
  expect(uploads).toEqual([]);
});

test('resizing keeps the palette and transparency for packed indexed PNGs', () => {
  const header = Buffer.alloc(13);
  header.writeUInt32BE(4, 0);
  header.writeUInt32BE(1, 4);
  header[8] = 2;
  header[9] = 3;
  const palette = Buffer.from([8, 24, 49, 40, 50, 60, 70, 80, 90, 200, 220, 240]);
  const transparency = Buffer.from([0, 100, 200, 255]);
  const image = Buffer.concat([signature, chunk('IHDR', header), chunk('PLTE', palette), chunk('tRNS', transparency),
    chunk('IDAT', deflateSync(Buffer.from([0, 0b00011011]))), chunk('IEND')]);
  const output = chunks(sanitizePng(image, 2));
  expect(output.get('PLTE')).toEqual(palette);
  expect(output.get('tRNS')).toEqual(transparency);
  expect([...inflateSync(output.get('IDAT')!)]).toEqual([0, 0b00100000]);
});

test('an allow-listed token selects the same document when its rank shifts', async () => {
  const [earlier, selected] = [first, sample('synthetic-other')].sort((a, b) =>
    numberedToken(key, a.format, a.id).localeCompare(numberedToken(key, b.format, b.id)));
  const token = numberedToken(key, selected!.format, selected!.id);
  const selection = scope('allow-list', { docx: [token] });
  const old = publisher([selected!]);
  const next = publisher([selected!, earlier!], [selected!]);
  expect(await old.publish(selection)).toEqual({ docx: { 1: { token, pages: 1 } } });
  expect(await next.publish(selection)).toEqual({ docx: { 2: { token, pages: 1 } } });
  expect(next.reads).toEqual([selected!.id, selected!.id]);
  expect(next.uploads.map(({ objectKey }) => objectKey)).toEqual(old.uploads.map(({ objectKey }) => objectKey));
  expect(await publisher([selected!, earlier!], [earlier!]).publish(selection)).toEqual({});
});

test('unknown allow-listed tokens and duplicate document tokens refuse the entire upload', async () => {
  const unknown = publisher();
  await expect(unknown.publish(scope('allow-list', { docx: [numberedToken(key, 'docx', first.id), 'f'.repeat(32)] })))
    .rejects.toThrow('Unknown allow-listed token');
  const duplicate = publisher([first, { ...first }], [first]);
  await expect(duplicate.publish(scope('all'))).rejects.toThrow('Duplicate numbered token');
  for (const attempt of [unknown, duplicate]) {
    expect(attempt.reads).toEqual([]);
    expect(attempt.uploads).toEqual([]);
  }
});

test('only completed shard uploads are carried into the numbered manifest', () => {
  const entry = { token: numberedToken(key, 'docx', first.id), pages: 1 };
  const receipt = { docx: { 1: entry } };
  expect(mergeLargeImageManifests([{}, receipt])).toEqual(receipt);
  expect(mergeLargeImageManifests([{}, {}])).toEqual({});
  expect(() => mergeLargeImageManifests([receipt, undefined])).toThrow('Missing large-image shard manifest');
  expect(() => mergeLargeImageManifests([receipt, receipt])).toThrow('Duplicate large-image rank');
});
