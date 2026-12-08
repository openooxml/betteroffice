import { expect, test } from 'bun:test';
import type { FontDefinition, FontProvider } from '@betteroffice/fonts/options';
import type { FontDefinition as LegacyFontDefinition } from '@betteroffice/docx/utils';
import type { DocxAsyncEditorProps } from './index';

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

const source: Equal<DocxAsyncEditorProps['fontSource'], SpecFontSource | undefined> = true;
const loading: Equal<DocxAsyncEditorProps['fontLoading'], SpecFontLoading | undefined> = true;
const definition: Equal<FontDefinition, SpecFontDefinition> = true;
const newFaces: Equal<Exclude<NonNullable<DocxAsyncEditorProps['fonts']>[number], LegacyFontDefinition>, FontDefinition> = true;
const fonts: FontDefinition[] = [{ family: 'App Sans', data: Uint8Array.of(1) }];
const propFaces: DocxAsyncEditorProps['fonts'] = fonts;

test('matches the document editor font props and binding types', () => {
  expect(source && loading && definition && newFaces).toBe(true);
  expect(propFaces).toBe(fonts);
});
