import type { FontLoading, FontSource } from '@betteroffice/fonts/options';
import type { CSSProperties, ReactNode } from 'react';
import type { AutosaveProps } from '../autosave/useAutosave';
import type { ShortcutIssue } from '../keyboard/resolve';

export interface EditorHostProps<Api, ReadyReturn> extends AutosaveProps {
  file?: Uint8Array | ArrayBuffer | Blob | File | null | undefined;
  fileName?: string;
  onReady?: (api: Api) => ReadyReturn;
  onDocumentChange?: (change: { version: string }) => void;
  onError?: (error: Error, info?: { recoverable: boolean }) => void;
  readOnly?: boolean;
  initialZoom?: number;
  loadingIndicator?: ReactNode;
  className?: string;
  style?: CSSProperties;
  toolbar?: ReactNode;
  showToolbar?: boolean;
  onShortcutIssue?: (issue: ShortcutIssue) => void;
  fontSource?: FontSource;
  fontLoading?: FontLoading;
  onSaveRequest?: () => boolean | void | Promise<boolean | void>;
  downloadOnSave?: boolean;
}
