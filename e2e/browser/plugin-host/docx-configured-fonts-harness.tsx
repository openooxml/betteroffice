import { createRoot } from 'react-dom/client';
import { useEffect, useState } from 'react';
import { DocxEditor } from '@betteroffice/docx-react';
import { configureDefaultFonts } from '@betteroffice/docx/layout';
import { setGoogleFontsEnabled } from '@betteroffice/docx/utils';
import * as fonts from '@betteroffice/fonts';
import '../../../packages/docx-react/src/styles/editor.css';

configureDefaultFonts({ fonts });
setGoogleFontsEnabled(false);
type AppFaceInput = { data: number[] } | { src: string } | 'control';
type FontLoading = 'on-demand' | 'preload';
type OpenInput = { buffer: ArrayBuffer; appFace?: AppFaceInput; fontLoading?: FontLoading };
let open: (input: OpenInput) => void = () => {};
const probe = {
  errors: [] as string[],
  ready: false,
  fontsReady: [] as number[],
  load(bytes: number[], appFace?: AppFaceInput, fontLoading?: FontLoading) { open({ buffer: Uint8Array.from(bytes).buffer, appFace, fontLoading }); },
};
(window as unknown as { __configuredFonts: typeof probe }).__configuredFonts = probe;
const fontsLoaded = () => { probe.fontsReady.push(performance.now()); };

function Harness() {
  const [input, setInput] = useState<OpenInput | null>(null);
  open = setInput;
  useEffect(() => { probe.ready = true; }, []);
  if (!input) return null;
  const { appFace, buffer, fontLoading = 'on-demand' } = input;
  const appFonts = !appFace || appFace === 'control' ? undefined : [{ family: 'Synthetic', ...('data' in appFace
    ? { data: Uint8Array.from(appFace.data) } : appFace) }];
  return <DocxEditor documentBuffer={buffer} onFontsLoaded={fontsLoaded} onError={(error) => probe.errors.push(error.message)}
    {...(appFace && { fontSource: { bundled: { packs: [] } }, fontLoading, fonts: appFonts })} />;
}
createRoot(document.getElementById('root')!).render(<Harness />);
