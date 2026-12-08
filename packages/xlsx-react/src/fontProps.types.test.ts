import { expect, test } from 'bun:test';
import type { FontDefinition, FontLoading, FontProvider, FontSource } from '@betteroffice/fonts';
import type { XlsxAsyncEditorProps, XlsxEditorProps } from './index';

type SpecFontSource =
  | 'bundled'
  | { bundled: { packs?: ('latin' | 'intl' | 'cjk')[]; profile?: 'full' | 'lean'; baseUrl?: string | URL } }
  | 'google'
  | 'backstop'
  | FontProvider;
type SpecFontLoading = 'on-demand' | 'preload';
type SpecFontDefinition = { family: string; weight?: number | 'normal' | 'bold'; style?: 'normal' | 'italic' }
  & ({ src: string | URL } | { data: ArrayBuffer | Uint8Array });

type Equal<A, B> = (<T>() => T extends A ? 1 : 2) extends (<T>() => T extends B ? 1 : 2) ? true : false;

const source: Equal<FontSource, SpecFontSource> = true;
const loading: Equal<FontLoading, SpecFontLoading> = true;
const definition: Equal<FontDefinition, SpecFontDefinition> = true;
const props: Equal<Pick<XlsxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts'>, {
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  fonts?: readonly FontDefinition[];
}> = true;
const inThread: Equal<Pick<Exclude<XlsxEditorProps, XlsxAsyncEditorProps>, 'fontSource' | 'fontLoading' | 'fonts'>, {
  fontSource?: never;
  fontLoading?: never;
  fonts?: never;
}> = true;
const propSource: Equal<XlsxAsyncEditorProps['fontSource'], FontSource | undefined> = true;
const propLoading: Equal<XlsxAsyncEditorProps['fontLoading'], FontLoading | undefined> = true;
const propFaces: Equal<XlsxAsyncEditorProps['fonts'], readonly FontDefinition[] | undefined> = true;
const keys: Equal<Extract<keyof XlsxAsyncEditorProps, `font${string}`>,
  'fontSource' | 'fontLoading' | 'fonts' | 'fontFamilies'> = true;

test('matches the spreadsheet editor font props and binding types', () => {
  expect(source && loading && definition && props && inThread && propSource && propLoading && propFaces && keys).toBe(true);
});

test('documents the worker default, in-thread props and page-owned font downloads', async () => {
  const docs = await Bun.file(new URL('../../../apps/docs/content/docs/fonts.mdx', import.meta.url)).text();
  expect(docs).toMatch(/worker route, which is the default/);
  expect(docs).toMatch(/reads these three props when it opens\s+the workbook/);
  expect(docs).toMatch(/in-thread route keeps `defaultFonts`,\s+`remoteFonts`, and `loadFontFace`/);
  expect(docs).toMatch(/browser may still download fonts from the page's\s+own `@font-face` rules/);
});
