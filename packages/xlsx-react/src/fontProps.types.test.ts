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
const props: Equal<Pick<XlsxEditorProps, 'fontSource' | 'fontLoading' | 'fonts'>, {
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  fonts?: readonly FontDefinition[];
}> = true;
const propSource: Equal<XlsxAsyncEditorProps['fontSource'], FontSource | undefined> = true;
const propLoading: Equal<XlsxAsyncEditorProps['fontLoading'], FontLoading | undefined> = true;
const propFaces: Equal<XlsxAsyncEditorProps['fonts'], readonly FontDefinition[] | undefined> = true;
const keys: Equal<Extract<keyof XlsxAsyncEditorProps, `font${string}`>,
  'fontSource' | 'fontLoading' | 'fonts' | 'fontFamilies'> = true;

test('matches the spreadsheet editor font props and binding types', () => {
  expect(source && loading && definition && props && propSource && propLoading && propFaces && keys).toBe(true);
});
