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

test('documents the document editor font props', async () => {
  const docs = await Bun.file(new URL('../../../apps/docs/content/docs/fonts.mdx', import.meta.url)).text();
  expect(docs).toContain("Available on the document editor's worker route; its in-thread route keeps its existing props.");
  expect(docs).toContain("backstop makes no request to any font,\nstylesheet or decoder URL; its faces ship inside the editor's own code.");
  expect(docs).toContain('Combined with the new font props or with configureFonts, the deprecated font props are also read when a document opens.');
  expect(docs).toContain('With `fontSource`, `fontLoading` or a `configureFonts` default in play, a document loaded through the ref keeps the font props of the last prop-driven open.');
  expect(docs).toContain('| Document | Not yet: reports `UnsupportedSource` and uses the built-in faces | Same as on screen |');
});
