# @betteroffice/docx-i18n

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- c2f058e: **New:** The `insertFootnote` and `deleteFootnote` commands of the worker-based DOCX editor add a footnote at the caret and delete one. A footnote whose number is deleted from the text is left out when saving.
- c96829b: **New:** The `insertEquation` command puts an Office Math (OMML) equation at the caret or in place of the selection, inline or as a display equation. OMML that is not valid is refused. **Breaking:** `LocaleStrings` gains the required key `commands.insertEquation`.
- e29b233: When the Word editor restarts its worker and a change cannot be restored, it says so in a notice. **Breaking:** `LocaleStrings` gains the required key `errors.changesNotRestored`.
- 1c5da93: "Replace All" in the DOCX editor replaces up to 10,000 matches at once, as one undo step, and goes through tracked changes as Word does. The dialog counts the matches in locked text, which stay as they are. **Breaking:** `LocaleStrings` gains one required key.
- 20fff4e: **Breaking:** `ParagraphPatchV1` in `betteroffice-docx-parse` gains the field `atom_edits`; set it to an empty list to keep the previous result. `DocxEditorRef` implementers must add `readShape`. `LocaleStrings` gains two required keys under `commands`.
- 20fff4e: **New:** The `insertShape` command puts a shape, line or text box in a Word document. `setShape` changes the size, position, wrapping, fill and outline of an existing one, and `readShape` on the editor ref reads them. New shapes work in shared documents too.
- 1d08c9d: In the worker-based DOCX editor, the table menu now sets the vertical alignment and no-wrap of all selected cells, and Table Properties sets each of their margins; `setTableProperties` takes them as `cells`. Turning no-wrap off also overrides the table style, and saved files keep it.
- eee9272: The table border menu of the worker-based DOCX editor now draws and removes diagonal lines in cells, and `setCellBorders` takes `tl2br` and `tr2bl`. **Breaking:** `LocaleStrings` gains two required keys under `table.borders`.
- b51253f: In the worker-based DOCX editor, Table Properties now sets a table's indent from the left margin and its title and description for screen readers. `setTableProperties` takes them as `indent`, `caption` and `description`. **Breaking:** `LocaleStrings` gains four required keys.
- 3e92853: In the DOCX editor, clicking beside a table row or on its top border now selects the row or column; dragging selects several. The table menu selects them too, and `selectTableCells` takes an optional `cells` range. **Breaking:** `LocaleStrings` gains two required keys under `table`.
- 79d50c5: Table rows take an exact, minimum or automatic height and can stay on one page, and columns take a width in Table Properties. Rows and columns can also be made equal. `tableAction` adds `rowCantSplit`, `columnWidth` and `distributeRows`. **Breaking:** `LocaleStrings` gains seven required keys.
- d1be6dc: The table menu sorts rows by the current column, and a dialog by up to three columns as text, numbers or dates (`tableAction` types `sortTable` and `openTableSort`). **Breaking:** `LocaleStrings` gains required keys for the menu, the dialog and refused sorts.
- 6f0cdf3: **Breaking:** `LocaleStrings` gains required keys. All packages: four under `connection`. DOCX: `errors.browserTooOld`, `commands.insertFootnote`, `commands.deleteFootnote`, `commands.reasons.lockedContent`, `editor.leaveDocument`. XLSX: `commands.reasons.editUnsupportedCellPicture`, and under `editor` `browserTooOld`, `recoveryDescription`, `downloadRecovery`, `recoveryIncomplete`, `recoveryFailed`, `slowSave`. PPTX: `editor.browserTooOld`.

### Patch Changes

- cd6878d: In the default editor, Shift+Tab in a plain paragraph no longer moves the keyboard out of the document, where the next letters were lost. Escape, then Tab or Shift+Tab, leaves it, and screen readers now say so when the document gets the focus.

## 0.8.1

### Patch Changes

- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.

## 0.8.0

### Minor Changes

- 9c88e71: Contents page numbers can be updated through `DocxEditorRef.refreshPageNumbers()` and the right-click menu, as one undoable edit. A linked contents line holds its number as one unit. Edited contents lines keep their page references when saved, and comments ending behind a one-line contents save correctly.
- 6f9d814: `<ToolbarCommand id="paste" />` now renders a split button with Paste and Paste text only. Its `className` now lands on the wrapper around both buttons, so CSS aimed at the button must target the inner button. **Breaking:** `LocaleStrings` gains four required keys under `pasteOptions`.

## 0.7.1

## 0.7.0

### Minor Changes

- 581d663: `createT`, `deepMerge` and `TFunction` are now exported from `@betteroffice/docx-i18n/runtime` as well as the package root. The editor uses the new entry, which loads no locale data.

  **Breaking:** `@betteroffice/docx-react` now imports `@betteroffice/docx-i18n/runtime` and `@betteroffice/docx-i18n/en`, so add both entries to your import map.

- 1581e2a: **Breaking:** `LocaleCode` now includes Danish, so add `da` to exhaustive switches and lookup tables.
- 9a9dc4b: Adds `da` (Danish): the docx, xlsx and pptx editors now ship every UI string in Danish with Office terminology, its plurals and the shared glossary. The desktop app opens in Danish, and each package exposes the locale as a `da` subpath.

## 0.6.1

## 0.6.0

### Minor Changes

- ba48e63: `DocxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts in worker and non-worker modes, and menus, tooltips and the shortcuts dialog show the result.
- 4fb3025: The `de`, `fr`, `he`, `hi`, `id`, `pl`, `pt-BR`, `tr` and `zh-CN` editor strings are now fully translated with Office terminology and correct plurals. Removes 185 unused locale keys. Update custom dictionaries and translations to use the remaining `LocaleStrings` keys.
- 7b30d80: Adds `ar`, `es`, `it`, `ja`, `ko`, `nl`, `ru`, `uk`, `vi` and `zh-TW` (`zhTW`), and every shipped locale now translates every string with Office terminology and its language's plural forms.

### Patch Changes

- fb7f6da: Suggesting mode now tracks character formatting and hyperlink edits through optional `suggesting` authors on `toggleMark`, `formatRange`, `clearFormatting` and `setHyperlink`. Character formatting over fields or inline content controls is refused with `SuggestedFormattingOverContainerError`; commands return `unsupported-suggesting`. Rust matches must handle `OpError::SuggestedFormattingOverContainer`, and `RunFormatting` literals must set `format_change`.
- b7fa550: Adds Clear formatting shortcuts by default: Ctrl+Space on Windows and Linux, and ⌘\ on macOS, with translated shortcut help in every locale. Shortcut bindings can now be restricted to a platform through the optional `platform` field.
- 6887ab6: A cut (Ctrl+X or Shift+Delete) whose selection holds objects the clipboard cannot carry, such as notes, shapes, charts, equations, content controls or page and column breaks, is now refused with a notice and a recoverable `onError` report instead of deleting them. `DocxClipboardSlice` gains `leftOut`.
- afffd29: Adds a Layout menu by default with margin presets, orientation, paper sizes, and indentation controls in both DOCX editors. Preset dimensions follow `rulerUnit`, and labels are translated in every locale.
- e639401: `docxMiniToolbar()` from the new `@betteroffice/docx-react/mini-toolbar` subpath is an opt-in plugin: a floating toolbar above selected text with bold, italic, underline, strikethrough, clear formatting and paste as plain text, or the items a host lists.
- 57fa9d7: Screen reader page mirrors read a visible list bullet as a localised word, never its stored character. `DocAttrs` gains `listMarkerBullet` and `MirrorLabels` gains `bullet`; without either, a bullet stays hidden. Rust `DocAttrs` literals must set `list_marker_bullet`.
- 736fcba: Screen reader page mirrors read a picture without alternative text as "Picture", and no longer expose a shape without a name as an unnamed image. A shape's text still reads.
- 2a2f92b: The error page for a document that cannot open now says whether the file looks damaged or uses something the editor can't read yet, when the engine's message tells them apart.
- 6708632: Adds the `paragraphSpacing` command and paragraph spacing controls in the line spacing menu for both editors. The menu and spacing dialog are available by default with translated labels.
- 5c56e62: Preserves paste formatting choices and later edits when the DOCX editor recovers. If recovery fails, the editor explains that the file itself is undamaged.
- 5edcbc3: Paste Options: after pasting formatted content copied in the editor, or a table, a small menu offers keeping the source formatting, merging it with the surrounding text, or keeping text only. Set `pasteOptions={false}` to turn it off.
- 11ce6ac: Ruler margin and indent markers show a tooltip with their name and value in `rulerUnit` while hovered, focused or dragged, and tab stop titles follow `rulerUnit`.
- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".

## 0.5.1

## 0.5.0

### Minor Changes

- 43f168f: **Breaking:** A complete `LocaleStrings` object needs the new keys, including the PPTX `worker` group. `Translations` and `PartialLocaleStrings` are unaffected.

### Patch Changes

- 3690563: A document that cannot open now shows a short explanation, with the technical message under Show details. When the editor itself fails to load, a Reload page button fetches it again. A failed save reports a plain reason instead of internal text.
- e030e1d: Tracked-change cards are one compact row: author icon, name, time and icon-only accept and reject buttons. Adds `trackedChanges` with an opt-in `display: 'dots'` margin mode, `getAuthorAppearance` and `renderCard`.
- a205b2a: Typing into a document that is still opening no longer disappears silently: the editor says typing is paused until the document is ready, and leaves the document unchanged.
- 3690563: Worker editor labels, context menu items, object dialogs, note buttons, the draft recovery notice and the document reader now follow the editor locale. New keys have English values; other locales fall back to English for them.

## 0.4.3

## 0.4.2

## 0.4.1

## 0.4.0

## 0.3.0

### Minor Changes

- c28b2d4: Expose the DOCX editor's commands as `DocxEditorRef.commands`: serializable state with a stated reason for every disabled command, descriptors with shortcuts, and `execute` that runs after accepted input and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` prop, `DocxCommandProvider`, `useDocxCommand`/`useDocxCommandState`, `EditorToolbar` (now including `EditorToolbar.Review`), `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect`, `ToolbarButton`, `ToolbarGroup`, `ToolbarSeparator` and `ToolbarOverflow`, inside or outside the editor. Dialogs and pickers a command opens apply to the document and selection they opened with (failing with `document-replaced` or `target-changed` otherwise), replacements and print wait for accepted input, and engine refusals fail the command. Narrow toolbars move groups into a keyboard-accessible More menu that keeps every choice of the built-in controls, and the keyboard help lists the command bindings. The selection context reports superscript, subscript and highlight, and `toggleMark` accepts superscript and subscript. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases.
- 4cf2e55: Host editor plugins in `DocxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `defineDocxPlugin` can contribute a docked panel (left, right or bottom), an overlay positioned with `geometry.toOverlayRect`, which returns null once its layout is no longer rendered, sidebar cards anchored to versioned paragraphs, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`DocxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `useDocxCommand` and `useDocxCommandState` accept those ids. Each activation receives `load`, `document-change`, `selection-change`, `mode-change`, `layout-change` and `grants-change` events, a restricted read, command, edit and navigation client, version-guarded state and `onCleanup` disposers that run on removal, document replacement, revision change, unmount or failure. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with the editor mode and document policy immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context, and a failing plugin is stopped and reported without affecting the editor or other plugins. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons. The snapshot-based `EditorPluginCore`, `PluginPanelProps`, `PanelConfig` and `SidebarItemContext` types in `@betteroffice/docx/plugin-api` are deprecated in favour of this API; `pluginOverlays`, `pluginSidebarItems` and `pluginRenderedDomContext` remain as deprecated unmanaged inputs.

## 0.2.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.

## 0.2.0

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.

## 0.1.0

## 0.0.4

## 0.0.3

## 0.0.2
