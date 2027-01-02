# @betteroffice/xlsx-i18n

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 6f0cdf3: **Breaking:** `LocaleStrings` gains required keys. All packages: four under `connection`. DOCX: `errors.browserTooOld`, `commands.insertFootnote`, `commands.deleteFootnote`, `commands.reasons.lockedContent`, `editor.leaveDocument`. XLSX: `commands.reasons.editUnsupportedCellPicture`, and under `editor` `browserTooOld`, `recoveryDescription`, `downloadRecovery`, `recoveryIncomplete`, `recoveryFailed`, `slowSave`. PPTX: `editor.browserTooOld`.
- 295cfb6: **Breaking:** `LocaleStrings` gains `editor.joinError` and `editor.joinErrorDescription`, both required.
- 3179e63: **Breaking:** `LocaleStrings` gains `toolbar.insertImage`, `toolbar.removeImage`, `a11y.picture`, eight `a11y.pictureResize…` keys and `imageUnsupported` and `imageSelectionRequired` in `commands.reasons`, all required.
- eda1ecc: **Breaking:** `LocaleStrings` gains the required key `structureProtected` under `commands.reasons`.
- cb80cc2: `XlsxEditor` offers the recovered workbook for download with a button, as `PptxEditor` does. Text in an open cell is part of it, also with `recoverySave()`.
- cb80cc2: `XlsxEditor` says when a save takes longer than usual.

## 0.8.1

### Patch Changes

- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.

## 0.8.0

### Patch Changes

- a147b43: Deleting rows or columns that would leave a picture or shape without height or width is now refused instead of making it disappear. The editor's alert now names charts, pictures and shapes as what can be in the way.

## 0.7.1

## 0.7.0

### Minor Changes

- 1581e2a: **Breaking:** `LocaleCode` now includes Danish, so add `da` to exhaustive switches and lookup tables.
- 9a9dc4b: Adds `da` (Danish): the docx, xlsx and pptx editors now ship every UI string in Danish with Office terminology, its plurals and the shared glossary. The desktop app opens in Danish, and each package exposes the locale as a `da` subpath.
- 91df531: `createT`, `deepMerge` and `TFunction` are now available from `@betteroffice/xlsx-i18n/runtime` without loading locale data and remain available from the package root. The XLSX editor now uses the runtime entry.

## 0.6.1

## 0.6.0

### Minor Changes

- 4fb3025: The `de`, `fr`, `he`, `hi`, `id`, `pl`, `pt-BR`, `tr` and `zh-CN` editor strings are now fully translated with Office terminology and correct plurals. Removes 185 unused locale keys. Update custom dictionaries and translations to use the remaining `LocaleStrings` keys.
- 7b30d80: Adds `ar`, `es`, `it`, `ja`, `ko`, `nl`, `ru`, `uk`, `vi` and `zh-TW` (`zhTW`), and every shipped locale now translates every string with Office terminology and its language's plural forms.
- 57a2246: Selecting a chart now shows eight resize handles. Dragging one resizes a grid-anchored, two-cell chart and commits the new size in a single undo step. Pinned and one-cell charts remain non-resizable.
- 1519377: `XlsxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts, clipboard keys included, in every engine mode; tooltips and context menus follow. Ctrl+Shift+V in the grid now pastes plain text.

### Patch Changes

- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- c14aa20: README corrections: the docx package lists `@betteroffice/fonts` as a dependency, not an optional peer; the xlsx and pptx locale READMEs show the German result of a German lookup and say that untranslated strings appear in English.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- 1a02fb8: Find and replace text in a sheet or the workbook. Matches compare displayed values and ignore case unless `matchCase` is set; searches without `sheetIds` or `range` skip hidden sheets, as Excel does. Replacing edits entered text, refusing replacements that would break a formula.
- 7815a8f: Add opt-in column and row header bands via `showSheetHeaders` (off by default): select whole rows or columns, resize, select all, and freeze or unfreeze panes or insert and delete from a header menu. Hiding, unhiding and moving rows or columns are refused for now.
- e2cc9dd: The experimental plugin edit gate now also covers paste and cut: plugins see each changed cell, pasted formulas already moved, with `source` `paste` or `cut`, and any refusal refuses the whole gesture before the clipboard or cells change. Exhaustive handlers must accept both sources.
- 45da678: Adds experimental `cellEditable` and `beforeCellCommit` plugin hooks: plugins can lock cells for typing and clearing, rewrite typed input, or refuse it with `host-refused`. Works in the in-thread and default worker editors; the legacy worker editor ends plugins that define them.
- ae849a2: Adds an experimental `rowDecorations` plugin hook to the XLSX editor: plugins show badges and dots in a row gutter left of the grid, and a click or Enter sends `row-decoration-activate` to the owning plugin. Exhaustive `XlsxPluginEvent` handlers must handle this event.
- 9ff8a3f: Protected cell entries now report `sheet-protected` with a localized message by default. Unlocked cells on protected sheets remain editable.
- 9ff8a3f: Typing into a locked cell on a protected sheet now reports `sheet-protected` ("This cell is on a protected sheet.") instead of a failed save; unlocked cells there can be edited. `XlsxCommandFailureCode` and `XlsxCommandAdmissionCode` gain `sheet-protected`, so exhaustive switches need a case.
- 210f855: Adds context menus for cells and sheet tabs (right-click, Menu key or Shift+F10) and the commands behind them: `cut`, `copy`, `paste`, `pastePlainText`, `clearContents`, `insertRows`, `insertColumns`, `deleteRows`, `deleteColumns`, `insertSheet`, `deleteSheet`, `renameSheet` and `moveSheet`.
- 4b9381b: A refused structural edit, such as a row insert a chart cannot follow, now shows why in the editor banner and says the workbook is unchanged, instead of "The cell entry before this could not be saved." Command results report it as `edit-unsupported`.
- 8d59669: Pending proposals now survive structural edits and undo/redo by default. Targets and formulas rebase; optional `ProposalCell.stale` reports drift, and optional `Proposal.forceBlocked` hides force with a translated reason when deleted targets or unrewritable formulas prevent acceptance. Rust `ProposedEdit` literals must set `stale`.
- 91f06b0: Screen readers now hear the active cell (address, value, "has formula"), range size and sheet switches in the spreadsheet editor. The grid, cell editor and sheet tabs are labelled, sheet tabs use arrow keys, and F6 moves between toolbar, grid and tabs.

## 0.5.1

## 0.5.0

### Minor Changes

- 9e828cd: A workbook that fails to open, or an editor that fails to load, shows a styled, localized state; a failed load offers Reload page. Save and Export PNG move to a File group after history; Search menus is hidden. Zoom spans 10% to 500%.

## 0.3.0

### Minor Changes

- f07e295: Expose the XLSX editor's commands as `XlsxEditorApi.commands`: serializable state with a stated reason for every disabled command, descriptors with shortcuts, and `execute`, which runs in order with the pastes, cell entries and chart moves accepted before it, ends an IME composition and writes the text typed so far, and checks availability again, failing with `target-changed` when its selection moved meanwhile; print waits for the canvas to paint that text and fails with `render-failed` otherwise. The synchronous `api.save()` throws the new `XlsxSaveRefusedError` (`input-pending`, `input-failed`) instead of returning bytes without accepted input. A cell entry the engine refuses keeps the cell editor open with its error, and Save and Mod+S fail with `input-failed` until the entry is corrected or cancelled with Escape. Hosts compose built-in controls with their own actions through the `toolbar` and `showToolbar` props, `XlsxCommandProvider`, `useXlsxCommands`/`useXlsxCommandState`/`useXlsxCommand`, `EditorToolbar mode="commands"` (with `EditorToolbar.FormulaBar`), `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect` and `ToolbarOverflow`, inside or outside the editor. The prop-based `EditorToolbar`, `Toolbar` and `useEditorToolbar` keep working in the default legacy mode. Toolbars, shortcuts and the proposals panel share one gate: read-only mode, cell selection, merge shape, collaboration and PNG support each disable commands with a coded reason. Shortcuts dispatch from the descriptors with platform-aware labels (now including Mod+B and Mod+I), only for the editor that owns the event, and leave text undo to the cell editor. Narrow toolbars move trailing groups into a keyboard-accessible More menu with radio choices, custom size and zoom prompts and color pickers, and `ToolbarDropdown` popups follow menu or dialog semantics by their content. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases.
- 667fae3: Host editor plugins in `XlsxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `defineXlsxPlugin` can contribute a docked panel (left, right or bottom of the grid, above the sheet tabs), an overlay on the grid, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`XlsxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `useXlsxCommand` and `useXlsxCommandState` accept those ids. Each activation receives `load`, `document-change` (the committed version after recalculation), `selection-change` (sheet, cells in their direction, chart), `mode-change`, `layout-change` and `grants-change` events, restricted clients (versioned `readCells`, `findText` and `validateEdits`, commands, granted edit batches, and `selectCells` and `scrollToCell` navigation that keeps focus unless asked), grid geometry that returns cell and range rectangles in overlay pixels for the painted frame, zoom, scroll and frozen panes, version-guarded state and `onCleanup` disposers. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with `readOnly` immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context and without the editor's formula bar binding, its keys and clicks never reach the grid, and a failing plugin is stopped and reported without affecting the editor or other plugins. Plugin shortcuts must use Mod or Alt, or a function key; built-in shortcuts win and a clashing plugin shortcut, including one the grid handles itself, is reported and not bound. The proposals panel now opens inside the grid area. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons.

## 0.2.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.

## 0.2.0

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.

## 0.1.0

## 0.0.8

## 0.0.7

### Patch Changes

- c6ad184: Add a Google Sheets-style toolbar to the XLSX editor backed by new engine
  APIs for range styling, number formats, selection-format aggregation, format
  painting, merge queries, and history state. Formatting is fully collaborative
  through a content-addressed style catalog (collaboration schema v3; v2 state
  does not migrate). Merging replaces intersecting ranges like Excel, parsing
  repairs overlapping merges in third-party files, and display-list font fields
  now serialize correctly so styled text renders with its real font, size, and
  weight.

## 0.0.6
