import { expect, test } from 'bun:test';
import type { FontDefinition, FontLoading, FontOptions, FontPack, FontProvider, FontSource } from './index';
import type { BundledFontSource } from './provider';

type Equal<X, Y> = (<T>() => T extends X ? 1 : 2) extends (<T>() => T extends Y ? 1 : 2) ? true : false;

const pack: Equal<FontPack, 'latin' | 'intl' | 'cjk'> = true;
const loading: Equal<FontLoading, 'on-demand' | 'preload'> = true;
const provider: Equal<FontProvider, BundledFontSource> = true;
const source: Equal<FontSource,
  | 'bundled'
  | { bundled: { packs?: ('latin' | 'intl' | 'cjk')[]; profile?: 'full' | 'lean'; baseUrl?: string | URL } }
  | 'google'
  | 'backstop'
  | FontProvider
> = true;
const definition: Equal<FontDefinition,
  { family: string; weight?: number | 'normal' | 'bold'; style?: 'normal' | 'italic' }
  & ({ src: string | URL } | { data: ArrayBuffer | Uint8Array })
> = true;
const options: Equal<FontOptions, {
  fontSource?:
    | 'bundled'
    | { bundled: { packs?: ('latin' | 'intl' | 'cjk')[]; profile?: 'full' | 'lean'; baseUrl?: string | URL } }
    | 'google'
    | 'backstop'
    | FontProvider;
  fontLoading?: 'on-demand' | 'preload';
  fonts?: ({ family: string; weight?: number | 'normal' | 'bold'; style?: 'normal' | 'italic' }
    & ({ src: string | URL } | { data: ArrayBuffer | Uint8Array }))[];
}> = true;

test('matches the public font option types', () => {
  expect(pack && loading && provider && source && definition && options).toBe(true);
});
