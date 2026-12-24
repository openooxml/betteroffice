/**
 * The formatting rail. Without children it renders the default arrangement of
 * built-in controls; children replace that arrangement. Every control is bound
 * to the editor's command store, so the default and host-composed rails share
 * one authority for state, gating and shortcuts.
 */

import type { CSSProperties, ReactNode } from 'react';
import { useDocxCommandState } from '../commands/hooks';
import { useTranslation } from '../i18n';
import { DocxPluginToolbar } from '../plugins/DocxPluginToolbar';
import { useEditorChrome } from './EditorToolbarContext';
import { ToolbarCommand } from './toolbar/ToolbarCommand';
import { ToolbarRail, YIELDS_FIRST } from './toolbar/ToolbarOverflow';
import { ToolbarGroup, ToolbarSeparator } from './toolbar/ToolbarPrimitives';

/** @experimental */
export interface ToolbarProps {
  /** The complete arrangement; omit to render the default controls. */
  children?: ReactNode;
  className?: string;
  style?: CSSProperties;
}

function DefaultToolbarItems() {
  const { t } = useTranslation();
  const chrome = useEditorChrome();
  const table = useDocxCommandState('tableAction');
  const image = useDocxCommandState('imageWrap');
  const imageProperties = useDocxCommandState('imageProperties');
  const inTable = table.value != null;
  const imageSelected = image.value != null || imageProperties.enabled;
  return (
    <>
      <ToolbarGroup label={t('dialogs.keyboardShortcuts.categories.clipboard')}>
        <ToolbarCommand id="paste" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.history')}>
        <ToolbarCommand id="undo" />
        <ToolbarCommand id="redo" />
      </ToolbarGroup>
      {(chrome?.showZoomControl ?? true) && (
        <ToolbarGroup label={t('formattingBar.groups.zoom')}>
          <ToolbarCommand id="zoom" />
        </ToolbarGroup>
      )}
      <ToolbarGroup label={t('formattingBar.groups.styles')}>
        <ToolbarCommand id="paragraphStyle" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.font')}>
        <ToolbarCommand id="fontFamily" />
        <ToolbarCommand id="fontSize" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.textFormatting')}>
        <ToolbarCommand id="bold" />
        <ToolbarCommand id="italic" />
        <ToolbarCommand id="underline" />
        <ToolbarCommand id="strikethrough" />
        <ToolbarCommand id="textColor" />
        <ToolbarCommand id="highlightColor" />
        <ToolbarCommand id="insertLink" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.script')} className={YIELDS_FIRST}>
        <ToolbarCommand id="superscript" />
        <ToolbarCommand id="subscript" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.alignment')}>
        <ToolbarCommand id="alignment" />
      </ToolbarGroup>
      <ToolbarGroup label={t('formattingBar.groups.listFormatting')}>
        <ToolbarCommand id="bulletList" />
        <ToolbarCommand id="numberedList" />
        <ToolbarCommand id="outdent" />
        <ToolbarCommand id="indent" />
        <ToolbarCommand id="lineSpacing" />
      </ToolbarGroup>
      {imageSelected && (
        <ToolbarGroup label={t('formattingBar.groups.image')}>
          <ToolbarCommand id="imageWrap" />
          <ToolbarCommand id="imageTransform" />
          <ToolbarCommand id="imageProperties" />
        </ToolbarGroup>
      )}
      {inTable && (
        <ToolbarGroup label={t('formattingBar.groups.table')}>
          <ToolbarCommand id="tableAction" />
        </ToolbarGroup>
      )}
      <span className={`inline-flex flex-shrink-0 items-center ${YIELDS_FIRST}`}>
        <ToolbarCommand id="clearFormatting" />
        <ToolbarSeparator />
      </span>
      <ToolbarCommand id="commentsSidebar" />
      <ToolbarSeparator />
      <ToolbarCommand id="editingMode" />
      <DocxPluginToolbar />
      {chrome?.toolbarExtra}
    </>
  );
}

/** The formatting rail, with overflow into an accessible "More" menu. */
export function Toolbar({ children, className, style }: ToolbarProps) {
  return (
    <ToolbarRail className={className} style={style} testId="formatting-bar">
      {children ?? <DefaultToolbarItems />}
    </ToolbarRail>
  );
}

export default Toolbar;
