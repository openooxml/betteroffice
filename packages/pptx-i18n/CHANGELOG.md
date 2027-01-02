# @betteroffice/pptx-i18n

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- 6f0cdf3: **Breaking:** `LocaleStrings` gains required keys. All packages: four under `connection`. DOCX: `errors.browserTooOld`, `commands.insertFootnote`, `commands.deleteFootnote`, `commands.reasons.lockedContent`, `editor.leaveDocument`. XLSX: `commands.reasons.editUnsupportedCellPicture`, and under `editor` `browserTooOld`, `recoveryDescription`, `downloadRecovery`, `recoveryIncomplete`, `recoveryFailed`, `slowSave`. PPTX: `editor.browserTooOld`.
- 431c8be: **Breaking:** `LocaleStrings` gains two required keys under `proposals`: `slideHidden` and `slideShown`, the names the review panel gives a proposal that hides a slide or shows it again.
- 89aa89b: When the latest changes to a PowerPoint presentation cannot be recovered, the editor offers the last whole file and says from what time it is. **Breaking:** `LocaleStrings` gains the required key `worker.recoveryOlder`.
- 6f0cdf3: `PptxEditor` says when the recovered presentation could not be downloaded and when the last changes may be missing from it. **Breaking:** `LocaleStrings` gains two required keys under `worker`.
- ad9feda: **Breaking:** `LocaleStrings` gains the required key `transitionChanged` under `proposals`, the name the review panel gives a proposal that changes the transition of a slide.
- ad9feda: **New:** `setSlideTransition` and Python `set_slide_transition` set or remove the cut, fade, push, wipe or split transition of one or more slides, with its duration and advance timing. Edit batches and proposals accept it too. It works outside shared sessions.

## 0.8.1

### Patch Changes

- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.

## 0.8.0

## 0.7.1

## 0.7.0

### Minor Changes

- 1581e2a: **Breaking:** `LocaleCode` now includes Danish, so add `da` to exhaustive switches and lookup tables.
- 9a9dc4b: Adds `da` (Danish): the docx, xlsx and pptx editors now ship every UI string in Danish with Office terminology, its plurals and the shared glossary. The desktop app opens in Danish, and each package exposes the locale as a `da` subpath.
- 4b7787b: Adds the locale-free `@betteroffice/pptx-i18n/runtime` entry, which exports `createT`, `deepMerge`, and `TFunction`. Existing root and `./editor` exports remain available.
- 1581e2a: **Breaking:** Add `toolbar.layouts` and `editor.placeholders` to complete `LocaleStrings` objects.

  **Breaking:** The `PptxEditor` new-slide command now always creates layout placeholders, so for an empty slide call the handle’s `insertSlide`, which omits placeholders unless you pass `instantiatePlaceholders: true`.

- 6a3e2d8: Adds opt-in `instantiatePlaceholders` to `insertSlide`, exposes `layouts` as `PresentationSlideLayoutSummary` in the worker command open result, and adds `placeholderType` to `TextBoxPrimitive`. In `PptxEditor`, inserting a slide now instantiates layout placeholders by default; untouched ones follow their layout and show its prompt or a localized guide.

## 0.6.1

## 0.6.0

### Minor Changes

- 4fb3025: The `de`, `fr`, `he`, `hi`, `id`, `pl`, `pt-BR`, `tr` and `zh-CN` editor strings are now fully translated with Office terminology and correct plurals. Removes 185 unused locale keys. Update custom dictionaries and translations to use the remaining `LocaleStrings` keys.
- 7b30d80: Adds `ar`, `es`, `it`, `ja`, `ko`, `nl`, `ru`, `uk`, `vi` and `zh-TW` (`zhTW`), and every shipped locale now translates every string with Office terminology and its language's plural forms.
- e4b365a: `PptxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts, clipboard keys included; tooltips and context menus follow. New `pasteAsPlainText` command on Ctrl+Shift+V.
- c10ba8c: Adds opt-in `addTextBox`, `addShape`, `addPicture`, and `removeShape` proposals with local shape and story refs, insertion outlines, deletion strikes, and an 8 MB decoded media total limit. Exports `decodeBrowserPresentationImage` for browser image decoding without WASM.
- 3313017: Adds opt-in `setSlideLayout` and `setSlideBackground` proposals with `@ref` slide targets. Review previews show layout artwork and inherited picture backgrounds, with translated labels for both changes.
- c664499: Adds opt-in slide structure proposals with local refs, `proposalSlideStrip`, and `layoutProposalDiffSlideById`. The editor previews inserted, deleted, and moved slides before acceptance, and `office_propose` accepts slide structure edits for PPTX.
- 34b5676: Adds opt-in `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` proposals, including Python proposal dictionaries. Review previews show table structure changes with translated labels, and acceptance applies the proposal as one undo step.
- 3e30099: Adds opt-in `reorderShape` proposals for moving shapes to the front, back, forward or backward, including Python dictionaries and agent tools. Review previews show the new stacking order with translated labels, and acceptance applies the proposal as one undo step.

### Patch Changes

- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- b6f8ae7: Adds context menus for text, objects, tables, and slide thumbnails in the default worker editor, enabled by default. Adds `cut`, `copy`, `paste`, `deleteObject`, `deleteSlide`, `duplicateSlide`, `tableInsert`, and `tableDelete` commands and worker support for `duplicateSlide`.
- 3072028: Screen reader slide mirrors describe a chart with no cached values as having no data.
- 60336bd: Screen readers can now read the current slide in the presentation editor: its text in whole words, alt text for pictures and shapes, and table text. Slide changes and shape selection are announced, and slide thumbnails are named.
- bd6c8b5: Adds `strike` formatting and the `strikethrough` editor command and toolbar button. Single and double strikethrough render by default, preserving inherited formatting and explicit overrides; deck schema moves to 2.4, so older peers refuse documents migrated by this version.
- c14aa20: README corrections: the docx package lists `@betteroffice/fonts` as a dependency, not an optional peer; the xlsx and pptx locale READMEs show the German result of a German lookup and say that untranslated strings appear in English.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".

## 0.5.1

## 0.5.0

### Minor Changes

- 43f168f: **Breaking:** A complete `LocaleStrings` object needs the new keys, including the PPTX `worker` group. `Translations` and `PartialLocaleStrings` are unaffected.
- c688743: Adds the `editor.textInput` and `editor.selectionAnnouncement` strings.
- 820feec: A presentation that fails to open, or an editor that fails to load, shows a styled, localized state with details; a failed load offers Reload page. Zoom spans 10% to 500%; Ctrl+Y redoes. Renamed test ids and attributes: `pptx-worker-editor`, `pptx-caret`, `pptx-caret-clip`, `pptx-preedit`, `data-pptx-resize`.

## 0.2.0

### Minor Changes

- affeb36: Expose the PPTX editor's commands as `PptxEditorApi.commands`: serializable state with a stated reason for every disabled command, descriptors with platform-aware shortcuts, and `execute` that runs after pending input such as a decoding picture and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` and `showToolbar` props, `PptxCommandProvider`, `usePptxCommand`/`usePptxCommandState`, `EditorToolbar mode="commands"`, `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect` and `ToolbarOverflow`, inside or outside the editor. The prop-based `EditorToolbar`, `Toolbar` and `useEditorToolbar` keep working and are deprecated. Canvas and panel proposal review, keyboard shortcuts and the default toolbar run through the same commands; a picture lands on the slide it was chosen for. Narrow toolbars move groups into a keyboard-accessible More menu, and `ToolbarDropdown` follows the menu or dialog pattern of its content. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases. `@betteroffice/pptx` adds `anchorCaret` and `resolveCaretAnchor`: plain-data caret positions that follow later edits, undo, redo and remote updates.
- 911a294: Insert a picture onto a slide from the editor. The image mints its own media part, content-type default and relationship on save; `PptxEditor` gains a small "Insert image" icon button next to the text-box tool, and `PresentationHandle` gains `addPicture`. `addPicture` takes PNG, JPEG, GIF, BMP, TIFF, WebP and SVG images up to 8 MiB, checked before the picture reaches the deck, keeping oversized bytes out of collaboration updates.
- d11dff3: Host editor plugins in `PptxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `definePptxPlugin` can contribute a docked panel (left, right or bottom of the slide), an overlay on the slide canvas, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`PptxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `usePptxCommand` and `usePptxCommandState` accept those ids. Each activation receives `load`, `document-change`, `selection-change`, `mode-change`, `layout-change` and `grants-change` events, restricted clients (versioned `readContent`, `findText` and `validateEdits`, commands, granted edit batches, and `goToSlide`, `selectShape` and `selectText` navigation that keeps focus unless asked), slide geometry that converts slide EMU or pixels into overlay pixels and reports rendered shape bounds, version-guarded state and `onCleanup` disposers. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with `readOnly` immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context, and a failing plugin is stopped and reported without affecting the editor or other plugins. A superseded slide paint no longer draws over the slide painted after it. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons.
- 911a294: Reorder a shape's paint order on its slide: bring to front, send to back, and step it forward or backward. `PresentationHandle` gains `bringShapeToFront`, `sendShapeToBack`, `bringShapeForward` and `sendShapeBackward`, and `PptxEditor`'s shape-formatting toolbar gains an "Arrange" menu for them.

## 0.1.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.

## 0.1.0

### Minor Changes

- d6ba9da: Add session-local PPTX agent proposals with atomic acceptance, stale-target checks, rendered previews, and one-step Undo. Expose the workflow in Rust, TypeScript, and Python. Show inline text diffs and previous/proposed shape bounds on the React slide canvas, with proposal selection, accept/reject controls, and a review panel for before/after previews.

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- 915dbaa: Translate the 0.1.0 toolbar, presentation, speaker-notes, and agent-proposal strings for every shipped locale so non-English users no longer see English fallback on the new controls.

## 0.0.4

### Patch Changes

- 34541ae: PPTX decks now save with edits included, across every surface. The engine diffs the live CRDT state against a freshly seeded copy of the source package and writes back only what changed: untouched slides keep their exact source part bytes, edited slides are patched at the XML level so unmodeled markup — transitions, timing, unknown attributes — survives, and inserted or deleted slides rewrite `presentation.xml`, its relationships, and `[Content_Types].xml`. `Presentation::save()` in `betteroffice-pptx` no longer discards edits, `PresentationHandle.save()` returns the bytes on the npm core, `PptxEditor` gains a save toolbar button, Ctrl/Cmd+S, `onSave` and `fileName` props, and `save` on its `onReady` api, and the Python binding's `save`/`save_path` serialize edited decks instead of raising — `UnsupportedWriteError` is gone.

  Inside an edited paragraph, untouched runs keep their exact source markup; an edit contained in a single source run is rebuilt onto that run's properties, so hyperlinks, strikethrough, and spacing survive it. An edit spanning several source runs rewrites the span from the modeled styling — hyperlink and field bindings inside that span do not survive, which is the known write-back limitation.

## 0.0.3

### Patch Changes

- 5212690: Google Slides-style editor toolbar for the PPTX editor: new-slide split button
  with layout picker, undo/redo, zoom, select and text-box tools, and contextual
  text formatting that also applies to whole shapes on selection. Text formatting
  now spans paragraph boundaries as a single undoable operation, double/triple
  click select word/paragraph, and roundRect corners render circular per the
  OOXML adj value instead of stretching with the shape.
- b87185f: Shape insertion and styling: a Slides-style shape picker inserts preset
  geometries (rectangles, ellipse, polygons, stars, arrows, chevron) by click
  or drag, and selected shapes get contextual fill, border color, border width,
  and corner-radius controls backed by new undoable, collaboration-native
  addShape/setShapeFill/setShapeStroke/setShapeAdjust engine operations.

## 0.0.2
