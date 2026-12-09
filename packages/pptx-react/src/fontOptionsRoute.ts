import { normalizeFontOptions, type FontEnvironment } from '@betteroffice/fonts/options';
import type { PptxFontFace } from '@betteroffice/pptx';
import { useEffect, useRef, useState } from 'react';
import type { PptxAsyncCollaborationOptions, PptxAsyncEditorProps } from './PptxEditor';
import type { PptxBundledFont } from './bundledFonts';

/** @deprecated Use FontDefinition entries. */
export type LegacyFont = PptxFontFace | PptxBundledFont;
export type FontRouteProps = Pick<PptxAsyncEditorProps, 'fontSource' | 'fontLoading' | 'fonts' |
  'file' | 'clientId' | 'defaultFonts' | 'loadFontFace' | 'experimentalSlicedFonts'> & {
  collaboration?: Pick<PptxAsyncCollaborationOptions, 'roomId' | 'clientId' | 'initialUpdate'>;
};
export type FontOptionsOpen = { props: FontRouteProps; defaults: FontEnvironment };

const empty: readonly LegacyFont[] = [];
const runtimeKey = JSON.stringify(normalizeFontOptions({
  options: { fontSource: 'bundled', fontLoading: 'on-demand', fonts: [] },
}));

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
    let host: FontOptionsOpen | null = null;
    if (file && available) {
      const defaults = normalizeFontOptions({});
      if (usesOptions || defaults.source.kind !== 'bundled' || defaults.faces.length || JSON.stringify(defaults) !== runtimeKey) {
        host = { props, defaults };
      }
    }
    return { identity, update, host, fonts: fonts ?? empty, available };
  };
  const [state, setState] = useState(start);
  const warned = useRef(false);
  let open = state;
  if (!identity.every((value, index) => Object.is(value, state.identity[index])) ||
    (state.update !== update && (state.update?.length !== update?.length ||
      !state.update?.every((byte, index) => byte === update?.[index])))) {
    open = start();
    setState(open);
  } else if (!open.host && (!open.available || !usesOptions) && fonts && fonts !== open.fonts) {
    open = { ...open, fonts };
    setState(open);
  }
  const shouldWarn = !!file && open.available && !open.host && usesOptions;
  useEffect(() => {
    if (shouldWarn && !warned.current) {
      void load().then((module) => module.warnFontOptionsChange(warned)).catch(() => {});
    }
  }, [shouldWarn, load]);
  return { host: open.host, fonts: open.fonts, warned };
}
