import type { ResolvedFontProps } from '../bundledFonts';
import type { PptxInThreadEditorProps } from '../PptxEditor';
import { LEGACY_SYNC_API } from '../runtimeOptions';
import { PptxEditorContent } from '../PptxEditorContent';
import type { PptxWorkerEditorApi } from './createWorkerEditorApi';
import { useEditableSessionPresentation } from './useEditableSessionPresentation';

export type PptxWorkerEditorProps = Omit<PptxInThreadEditorProps, 'onReady' | 'readOnly' | 'experimentalWorkerOpen' | 'collaboration'> & {
  /** @deprecated Available through 0.x, planned for removal in 1.0.0. Omit for the async editor. */
  [LEGACY_SYNC_API]: true;
  collaboration?: undefined;
  /** Edits in the worker; without it the legacy runtime runs in-thread. */
  experimentalWorkerOpen: true;
  readOnly?: false;
  /** Without `Worker`, falls back to the in-thread engine and passes `PptxEditorApi`. */
  onReady?: (api: PptxWorkerEditorApi) => void;
};

export function PptxWorkerEditor(props: ResolvedFontProps<PptxWorkerEditorProps>) {
  const backend = useEditableSessionPresentation(props);
  const { onReady, ...content } = props;
  return <PptxEditorContent {...content} backend={backend} onWorkerReady={onReady} />;
}
