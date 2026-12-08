import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { PAGES, robots, sitemap } from './site';

test('robots disallows large image paths and names the sitemap', () => {
  expect(robots()).toBe('User-agent: *\nAllow: /\nDisallow: /large/\n\nSitemap: https://benchmarks.betteroffice.dev/sitemap.xml\n');
});

test('the sitemap lists every public page with a lastmod', () => {
  const xml = sitemap('2026-10-27');
  expect(xml).toContain('<loc>https://benchmarks.betteroffice.dev/</loc><lastmod>2026-10-27</lastmod>');
  expect(xml).not.toMatch(/\.dev\/(?:compare|large)/);
  expect(xml.match(/<url>/g)).toHaveLength(PAGES.length);
});

test('pages are canonical and the numbered rows are noindex', () => {
  for (const [file, path] of [['index.html', '/'], ['large.html', '/large']] as const) {
    const html = readFileSync(join(import.meta.dir, file), 'utf8');
    if (path === '/large') expect(html).toContain('<meta name="robots" content="noindex" />');
    expect(html).toContain(`<link rel="canonical" href="https://benchmarks.betteroffice.dev${path}" />`);
    expect(html).toMatch(/name="description"/);
  }
});

test('the index loads the large-set headline without the public report', () => {
  const index = readFileSync(join(import.meta.dir, 'index.html'), 'utf8');
  const dashboard = readFileSync(join(import.meta.dir, 'dashboard.ts'), 'utf8');
  expect(index).not.toMatch(/\/compare|Public set|id="(?:scoreboard|facts|kpis|formats)"|href="#(?:docx|pptx|xlsx)"/);
  expect(index).toContain('id="large-headline"');
  expect(index).toContain('id="method"');
  expect(dashboard).toContain("json('/large-set.json')");
  expect(dashboard).not.toMatch(/\/renders\/|reportUrl|compareHref/);
});
