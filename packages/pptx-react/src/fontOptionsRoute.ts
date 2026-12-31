import { hasConfiguredFontDefaults, normalizeFontOptions, type FontEnvironment } from '@betteroffice/fonts/options';
import type { PptxFontFace } from '@betteroffice/pptx';
import { useEffect, useInsertionEffect, useRef, useState } from 'react';
import type { PptxAsyncCollaborationOptions, PptxAsyncEditorProps } from './PptxEditor';
import type { PptxBundledFont } from './bundledFonts';

/** @deprecated Use FontDefinition entries. */
export type LegacyFont = PptxFontFace | PptxBundledFont;
export type FontRouteProps = Pick<PptxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts' |
  'clientId' | 'defaultFonts' | 'loadFontFace' | 'experimentalSlicedFonts'> & {
  file?: Uint8Array;
  collaboration?: Pick<PptxAsyncCollaborationOptions, 'roomId' | 'clientId' | 'initialUpdate'>;
};
export type FontOptionsOpen = { props: FontRouteProps; defaults: FontEnvironment };

const empty: readonly LegacyFont[] = [];

function legacyFonts(fonts: FontRouteProps['fonts']): readonly LegacyFont[] | undefined {
  try {
    if (fonts === undefined) return empty;
    if (Array.isArray(fonts) && Array.prototype.every.call(fonts,
      (font: object) => !('src' in font || 'data' in font) && ('face' in font || 'bytes' in font))) {
      return fonts as readonly LegacyFont[];
    }
  } catch {}
}

export function useFontRoute(props: FontRouteProps, worker: boolean, load: () => Promise<typeof import('./FontOptionsHost')>) {
  const { file, clientId, collaboration } = props;
  const identity = [file, worker, clientId, Boolean(collaboration), collaboration?.roomId, collaboration?.clientId];
  const update = collaboration?.initialUpdate;
  const fonts = legacyFonts(props.fonts);
  const usesOptions = props.fontSource !== undefined || props.fontLoading !== undefined || fonts === undefined;
  const start = () => {
    const available = worker && typeof Worker === 'function' && typeof OffscreenCanvas === 'function';
    const host: FontOptionsOpen | null = file && available && (usesOptions || hasConfiguredFontDefaults())
      ? { props, defaults: normalizeFontOptions({}) } : null;
    return { identity, update, host, available };
  };
  const [state, setState] = useState(start);
  const lastProps = useRef<FontRouteProps>(undefined);
  const lastOpen = useRef<object>(undefined);
  const warned = useRef(false);
  let open = state;
  if (!identity.every((value, index) => Object.is(value, state.identity[index])) ||
    (state.update !== update && (state.update?.length !== update?.length ||
      !state.update?.every((byte, index) => byte === update?.[index])))) {
    open = start();
    setState(open);
  }
  const held = open.available && !open.host && usesOptions;
  const committed = lastOpen.current === open.identity ? lastProps.current : undefined;
  const previous = held ? committed : undefined;
  useInsertionEffect(() => {
    if (held || !fonts) {
      if (lastOpen.current !== open.identity) lastProps.current = undefined;
      return;
    }
    const { fonts: current, defaultFonts, loadFontFace, experimentalSlicedFonts } = props;
    lastProps.current = { fonts: current, defaultFonts, loadFontFace, experimentalSlicedFonts };
    lastOpen.current = open.identity;
  }, [held, open.identity, props.fonts, props.defaultFonts, props.loadFontFace, props.experimentalSlicedFonts]);
  const legacy = previous ? { fonts: legacyFonts(previous.fonts) ?? empty, defaultFonts: previous.defaultFonts,
    loadFontFace: previous.loadFontFace, experimentalSlicedFonts: previous.experimentalSlicedFonts }
    : !fonts || held ? { fonts: legacyFonts(committed?.fonts) ?? empty } : fonts === props.fonts ? undefined : { fonts };
  const shouldWarn = !!file && held;
  useEffect(() => {
    if (shouldWarn && !warned.current) {
      void load().then((module) => module.warnFontOptionsChange(warned)).catch(() => {});
    }
  }, [shouldWarn, load]);
  return { host: open.host, legacy, warned };
}
