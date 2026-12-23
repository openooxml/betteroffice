import { expect, test } from 'bun:test';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { runInNewContext } from 'node:vm';
import { ABSENT } from './plan.mjs';

const source = readFileSync(new URL('./run.mjs', import.meta.url), 'utf8');
const output = resolve('/tmp/quality-output');
const plan = {
  published_fonts: { docx: '0.5.0' },
  published_fonts_cjk: { docx: '0.5.1' },
  published_fonts_intl: { docx: '0.5.2' },
  published_fonts_latin: { docx: '0.5.3' },
};

function releaseFetch(fontPlan: object, corrupt = '') {
  const files = new Map<string, Buffer>();
  const packed: string[] = [];
  const extracted: string[] = [];
  const log: string[] = [];
  const fetchRoots = runInNewContext(`${source.slice(
    source.indexOf('function publishedFontsVersion'), source.indexOf('async function viewer('),
  )}\npublishedFontRoots('docx');`, {
    output, plan: fontPlan, ABSENT, createHash, resolve,
    mkdir: async () => {},
    readFile: async (path: string) => {
      const bytes = files.get(path);
      if (!bytes) throw new Error(`Missing file: ${path}`);
      return bytes;
    },
    console: { log: (message: string) => log.push(message) },
    command: async (program: string, args: string[]) => {
      if (program === 'tar') {
        const release = files.get(args[1])!.toString();
        extracted.push(release);
        if (release.startsWith('@betteroffice/fonts@')) {
          const dependencies = release === '@betteroffice/fonts@0.5.0'
            ? { '@betteroffice/fonts-latin': '0.5.3' }
            : {};
          files.set(resolve(args[3], 'package.json'), Buffer.from(JSON.stringify({ dependencies })));
        }
        return '';
      }
      const release = args[1];
      if (program === 'npm' && args[0] === 'pack') {
        const archive = `${release.slice(1).replace('/', '-').replace('@', '-')}.tgz`;
        files.set(resolve(args.at(-1)!, archive), Buffer.from(release));
        packed.push(release);
        return JSON.stringify([{ filename: archive }]);
      }
      if (program === 'npm' && args[0] === 'view' && args[2] === 'dist.integrity')
        return `sha512-${createHash('sha512').update(release === corrupt ? 'changed' : release).digest('base64')}\n`;
      throw new Error(`Unexpected command: ${program} ${args.join(' ')}`);
    },
  });
  return { fetchRoots, packed, extracted, log };
}

test('checks and unpacks the pinned Latin release and only planned intl releases', async () => {
  for (const intl of ['0.5.2', 'absent', undefined]) {
    const fetch = releaseFetch({ ...plan, published_fonts_intl: intl && { docx: intl } });
    const roots = await fetch.fetchRoots;
    const releases = ['@betteroffice/fonts@0.5.0', '@betteroffice/fonts-cjk@0.5.1', '@betteroffice/fonts-latin@0.5.3'];
    if (intl === '0.5.2') releases.push('@betteroffice/fonts-intl@0.5.2');
    expect(fetch.packed).toEqual(releases);
    expect(fetch.extracted).toEqual(releases);
    expect(roots.QUALITY_FONTS_LATIN_ROOT).toBe(resolve(output, 'packages/docx-fonts/fonts-latin'));
    expect(roots.QUALITY_FONTS_INTL_ROOT).toBe(intl === '0.5.2' ? resolve(output, 'packages/docx-fonts/fonts-intl') : undefined);
    expect(fetch.log).toHaveLength(releases.length);
    for (const [index, release] of releases.entries()) {
      const integrity = createHash('sha512').update(release).digest('base64');
      expect(fetch.log[index]).toBe(`${release} integrity sha512-${integrity} (matches the registry)`);
    }
  }
});

test('rejects a Latin pin that differs from the release dependency', async () => {
  const fetch = releaseFetch({ ...plan, published_fonts_latin: { docx: '0.5.4' } });
  await expect(fetch.fetchRoots).rejects.toThrow(/@betteroffice\/fonts-latin 0\.5\.3.*plan pins 0\.5\.4/);
  expect(fetch.extracted).toEqual(['@betteroffice/fonts@0.5.0']);
});

test('rejects a split release when the plan has no Latin pin', async () => {
  const fetch = releaseFetch({ published_fonts: plan.published_fonts, published_fonts_cjk: plan.published_fonts_cjk });
  await expect(fetch.fetchRoots).rejects.toThrow(/@betteroffice\/fonts-latin 0\.5\.3.*plan pins \(none\)/);
  expect(fetch.extracted).toEqual(['@betteroffice/fonts@0.5.0']);
});

test('fetches only the original font packages for an unsplit release', async () => {
  const fetch = releaseFetch({ published_fonts: { docx: '0.4.2' }, published_fonts_cjk: { docx: '0.4.2' } });
  expect(await fetch.fetchRoots).toEqual({
    QUALITY_FONTS_ROOT: resolve(output, 'packages/fonts'),
    QUALITY_FONTS_CJK_ROOT: resolve(output, 'packages/fonts-cjk'),
  });
  expect(fetch.packed).toEqual(['@betteroffice/fonts@0.4.2', '@betteroffice/fonts-cjk@0.4.2']);
  expect(fetch.extracted).toEqual(fetch.packed);
});

test('rejects a fonts-latin integrity mismatch before extraction', async () => {
  const latin = '@betteroffice/fonts-latin@0.5.3';
  const fetch = releaseFetch(plan, latin);
  await expect(fetch.fetchRoots).rejects.toThrow(`${latin} tarball integrity`);
  expect(fetch.extracted).toEqual(['@betteroffice/fonts@0.5.0', '@betteroffice/fonts-cjk@0.5.1']);
  expect(fetch.log.some((line) => line.startsWith(latin))).toBe(false);
});
