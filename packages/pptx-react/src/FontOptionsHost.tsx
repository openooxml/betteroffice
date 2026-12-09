import {
  FontOptionsError, fontPropsKey, normalizeFontOptions,
  type FontDefinition, type FontEnvironment, type FontOptions,
} from '@betteroffice/fonts/options';
import { useEffect, useRef, type ReactNode } from 'react';
import { shouldSlicePresentationFonts } from '../../../shared/office-session/render/pptxSlicedFonts';
import type { FontPolicyOption } from '../../../shared/pptxDefaultFonts';
import type { FontOptionsOpen, FontRouteProps, LegacyFont } from './fontOptionsRoute';
import type { PptxAsyncEditorProps } from './PptxEditor';
import type { PptxBundledFont } from './bundledFonts';

type SessionFontProps = Pick<FontRouteProps, 'defaultFonts' | 'loadFontFace'> & FontPolicyOption & {
  fonts: readonly LegacyFont[];
  experimentalSlicedFonts: boolean;
};

function explicitDefaults({ source, loading, faces }: FontEnvironment): Required<FontOptions> {
  return {
    fontSource: source.kind === 'bundled'
      ? { bundled: { packs: source.packs, profile: source.profile, baseUrl: source.baseUrl } }
      : source.kind === 'provider' ? source.provider : source.kind,
    fontLoading: loading,
    fonts: faces.map(({ family, weight, style, src, data }) => ({
      family, weight, style, ...(src === undefined ? { data: data! } : { src }),
    })),
  };
}

function toSessionFontProps(environment: FontEnvironment, descriptors: PptxBundledFont[], {
  defaultFonts, loadFontFace, experimentalSlicedFonts,
}: Omit<SessionFontProps, 'fonts' | 'fontPolicy'>): SessionFontProps {
  const { source } = environment;
  const fontPolicy = source.kind === 'bundled' && (source.packs.length !== 3 || source.baseUrl !== undefined)
    ? { kind: source.kind, packs: source.packs, ...(source.baseUrl === undefined ? {} : { baseUrl: source.baseUrl }) }
    : undefined;
  return {
    fonts: [...environment.faces.flatMap(({ family, bold, italic, data }) => data === undefined ? [] : [{
      family, bold, italic, bytes: data instanceof Uint8Array ? data : new Uint8Array(data),
    }]), ...descriptors],
    defaultFonts, loadFontFace, experimentalSlicedFonts: !fontPolicy && experimentalSlicedFonts,
    ...(fontPolicy ? { fontPolicy } : {}),
  };
}

function rawKey({ fontSource, fontLoading, fonts }: FontRouteProps) {
  return fontPropsKey({ fontSource, fontLoading, fonts: fonts as readonly FontDefinition[] | undefined });
}

const snapshots = new WeakMap<FontOptionsOpen, { key: string; session: SessionFontProps | FontOptionsError }>();

export function warnFontOptionsChange(warned: { current: boolean }) {
  if (warned.current || typeof process === 'undefined' || process.env?.NODE_ENV === 'production') return;
  warned.current = true;
  console.warn('PptxEditor reads fontSource, fontLoading and fonts when a presentation opens. Changes apply at the next open.');
}

function readOpen(open: FontOptionsOpen) {
  const cached = snapshots.get(open);
  if (cached) return cached;
  const { props, defaults } = open;
  const { fontSource, fontLoading, fonts, defaultFonts, loadFontFace, experimentalSlicedFonts } = props;
  const key = rawKey(props);
  let session: SessionFontProps | FontOptionsError;
  try {
    const descriptors: PptxBundledFont[] = [];
    const definitions: FontDefinition[] = [];
    const isArray = Array.isArray(fonts);
    if (isArray) {
      for (const font of fonts as NonNullable<FontRouteProps['fonts']>) {
        if (font && typeof font === 'object' && !('src' in font || 'data' in font)) {
          if ('face' in font) {
            descriptors.push(font);
            continue;
          }
          if ('bytes' in font) {
            definitions.push({ family: font.family, data: font.bytes,
              weight: font.bold ? 700 : 400, style: font.italic ? 'italic' : 'normal' });
            continue;
          }
        }
        definitions.push(font as FontDefinition);
      }
    }
    const aliasSource = defaultFonts === false ? 'backstop' : loadFontFace ? 'bundled' : undefined;
    const fallback = explicitDefaults(defaults);
    const environment = normalizeFontOptions({
      options: {
        fontSource: fontSource === undefined && aliasSource === undefined ? fallback.fontSource : fontSource,
        fontLoading: fontLoading === undefined ? fallback.fontLoading : fontLoading,
        fonts: isArray ? definitions : fonts === undefined ? fallback.fonts : fonts as readonly FontDefinition[],
      },
      aliases: { fontSource: aliasSource },
      aliasNames: { fontSource: defaultFonts === false ? 'defaultFonts' : 'loadFontFace' },
    });
    if (environment.source.kind === 'backstop' && descriptors.length) {
      throw new FontOptionsError('InvalidFontOptions', 'Bundled font descriptors are incompatible with fontSource "backstop"');
    }
    session = toSessionFontProps(environment, descriptors, {
      defaultFonts: environment.source.kind === 'backstop' ? false : fontSource === undefined ? defaultFonts : undefined,
      loadFontFace: fontSource === undefined && aliasSource === 'bundled' ? loadFontFace : undefined,
      experimentalSlicedFonts: shouldSlicePresentationFonts(experimentalSlicedFonts),
    });
  } catch (error) {
    session = error instanceof FontOptionsError ? error : new FontOptionsError('InvalidFontOptions', 'Invalid options');
  }
  const snapshot = { key, session };
  snapshots.set(open, snapshot);
  return snapshot;
}

export function FontOptionsHost({ open, editorProps, warned, render, Failure }: {
  open: FontOptionsOpen;
  editorProps: PptxAsyncEditorProps;
  warned: { current: boolean };
  render: (props: PptxAsyncEditorProps & SessionFontProps, legacy: boolean, sliced: boolean) => ReactNode;
  Failure: (props: Pick<PptxAsyncEditorProps, 'className' | 'style'> & { error: Error }) => ReactNode;
}) {
  const { key, session } = readOpen(open);
  const reported = useRef<FontOptionsError | undefined>(undefined);
  useEffect(() => {
    if (!warned.current && rawKey(editorProps) !== key) warnFontOptionsChange(warned);
    if (session instanceof FontOptionsError && session !== reported.current) {
      reported.current = session;
      try { editorProps.onError?.(session); } catch {}
    }
  });
  return session instanceof FontOptionsError
    ? <Failure error={session} className={editorProps.className} style={editorProps.style} />
    : render({ ...editorProps, ...session }, false, session.experimentalSlicedFonts);
}
