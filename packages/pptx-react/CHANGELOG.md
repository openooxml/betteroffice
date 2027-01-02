# @betteroffice/pptx-react

## 0.9.0

### Minor Changes

- c296ebc: When sharing ends, `ended` on the provider and in `onStatus` tells apps whether to call `connect()` again or reload the page. By default, the DOCX, XLSX and PPTX editors show a message above the document with a button for that action.
- ee8af4a: In the default DOCX, XLSX and PPTX editors, `onError` tells an app when the engine could not be loaded in the worker: the error has the `reason` `engine-load-failed`.
- 30a55ea: The browser engines now use SIMD instructions. The editors need Safari 16.4, Chrome or Edge 101, Firefox 125 or newer, and in an older browser they say so.
- 1481092: **New:** `groupShapes` and `ungroupShapes` (Python `group_shapes` and `ungroup_shapes`) group shapes on a PowerPoint slide and take a group apart again, without moving anything. Edit batches and proposals accept both, in decks that are not shared.
- 431c8be: **New:** `setSlideHidden` and Python `set_slide_hidden` leave a slide out of the slide show or put it back in, outside shared sessions. Batches and proposals accept it; an agent's review says `hidden` or `shown`. The slide show passes over hidden slides.
- 7e97b08: **New:** `addTable` and Python `add_table` insert a table on a PowerPoint slide from a `TableDraft` with rows, columns, position, size and optional cell texts, in the deck's default table style. Edit batches and proposals accept it too. It works outside shared sessions.
- 1f49caa: **New:** `setParagraphBullet` and Python `set_paragraph_bullet` number or bullet paragraphs in a presentation, or remove their marker. A list can start at any number.
- 89aa89b: When the latest changes to a PowerPoint presentation cannot be recovered, the editor offers the last whole file and says from what time it is. **Breaking:** `LocaleStrings` gains the required key `worker.recoveryOlder`.
- 6f0cdf3: `PptxEditor` says when the recovered presentation could not be downloaded and when the last changes may be missing from it. **Breaking:** `LocaleStrings` gains two required keys under `worker`.
- 10172f9: **New:** `setSlideSize` and Python `set_slide_size` change the width and height of every slide, such as 4:3 or A4. Edit batches accept it too, with the new target `deck`. Shapes keep their position and size. It works outside shared sessions.
- ad9feda: **New:** `setSlideTransition` and Python `set_slide_transition` set or remove the cut, fade, push, wipe or split transition of one or more slides, with its duration and advance timing. Edit batches and proposals accept it too. It works outside shared sessions.
- 2d80a0c: All three React editors take a `File`, `Blob`, `ArrayBuffer`, `Uint8Array` or `null` as `file`, and `onError` says in `info.recoverable` whether the editor keeps working. In Word, `documentBuffer` and `documentName` are deprecated: use `file` and `fileName`.
- 2d80a0c: The three React editors share more of one API: `ref` and `onReady` with a cleanup function, `collaboration.presence`, `flushPendingInput()`, `version()`, `clearSelection()`, `readPositionAtPoint()`, `proposeChanges()` and `readProposals()` work the same way in Word, Excel and PowerPoint. `PptxEditor` also gets `renderPng()`, `mediaBytes()` and the types `PptxProposalRequest` and `PptxProposalResult`.

### Patch Changes

- 2c104d2: Photos in DOCX, PPTX and XLSX files are shown the way Word and Excel show them, on screen and in PNG and PDF exports: turned by the rotation that the file gives the picture.
- 741ce58: The font button says which font is selected, and slides and shapes in a proposal review say how they changed. The editor stage describes itself as read-only instead of setting `aria-readonly`, which its role does not allow.
- 6e2b8ce: Tab and Shift+Tab into a table cell select all of its text when a slide number in it is shown with more digits than the file holds.
- 10c7360: Typing in a long presentation is faster while an app listens with `onChange`: the worker sends only the slides that changed.
- 4df2c1c: When several people edit a presentation, the changes of a colleague arrive faster, most of all in decks with many pictures.
- 18a44c2: A click on a bullet or number in slide text with columns puts the cursor into its own line, no longer into the column beside it.
- 7b522eb: A text size given to a line break inside a paragraph is kept in the saved PowerPoint file, so the line below it stays in its place.
- d212010: A saved presentation keeps the links in front of the caret when a line is split with Enter.
- f185fbd: A bullet or list number takes the characters its own font lacks from a font that has them, in PNG and PDF exports of slides and in the editor.
- 8f93d9a: Slides with Arabic, Hebrew, Thai and other text with marks are drawn as in PowerPoint in PDF and PNG exports. In lines that mix writing directions, the editor places words, numbers, brackets and spaces as PowerPoint does.
- 788d2d4: A PowerPoint presentation is recovered in seconds after the editor stopped, also after long typing: its changes are applied in one step.
- c0cd118: Selecting, moving and resizing a shape or picture is faster in long presentations.
- 47d771d: The WebAssembly of the PowerPoint editor is smaller.
- 0c9f8c6: A paste that would give a text on a slide more than 20,000 paragraphs is refused, and the editing session goes on.
- 2ef153a: `DocxEditor`, `XlsxEditor` and `PptxEditor` keep the open document, with everything typed into it, while a React `Suspense` boundary around them shows its fallback. Autosave goes on meanwhile.
- Updated dependencies [1c01768]
- Updated dependencies [3bfc577]
- Updated dependencies [c296ebc]
- Updated dependencies [d4cd98a]
- Updated dependencies [ee8af4a]
- Updated dependencies [30a55ea]
- Updated dependencies [4f1f613]
- Updated dependencies [6f0cdf3]
- Updated dependencies [2c104d2]
- Updated dependencies [c958606]
- Updated dependencies [7cf4a38]
- Updated dependencies [a669330]
- Updated dependencies [1ce3fe7]
- Updated dependencies [6e2b8ce]
- Updated dependencies [10c7360]
- Updated dependencies [91b033f]
- Updated dependencies [4df2c1c]
- Updated dependencies [18a44c2]
- Updated dependencies [b6228a2]
- Updated dependencies [109eae9]
- Updated dependencies [278e866]
- Updated dependencies [14182fe]
- Updated dependencies [7d7c8d1]
- Updated dependencies [83facca]
- Updated dependencies [e55a63f]
- Updated dependencies [1481092]
- Updated dependencies [431c8be]
- Updated dependencies [431c8be]
- Updated dependencies [5a22296]
- Updated dependencies [7e97b08]
- Updated dependencies [51c6d8d]
- Updated dependencies [278e866]
- Updated dependencies [0eaa415]
- Updated dependencies [7b522eb]
- Updated dependencies [416b201]
- Updated dependencies [d212010]
- Updated dependencies [e237806]
- Updated dependencies [f185fbd]
- Updated dependencies [8e438f2]
- Updated dependencies [6f9321f]
- Updated dependencies [8e438f2]
- Updated dependencies [1f49caa]
- Updated dependencies [278e866]
- Updated dependencies [8f93d9a]
- Updated dependencies [89aa89b]
- Updated dependencies [788d2d4]
- Updated dependencies [6f0cdf3]
- Updated dependencies [f85cb8f]
- Updated dependencies [c0cd118]
- Updated dependencies [c1a4744]
- Updated dependencies [c958606]
- Updated dependencies [41d1f4d]
- Updated dependencies [c958606]
- Updated dependencies [acad3cc]
- Updated dependencies [10172f9]
- Updated dependencies [ad9feda]
- Updated dependencies [ad9feda]
- Updated dependencies [4230c18]
- Updated dependencies [47d771d]
- Updated dependencies [18313ed]
- Updated dependencies [cb2008c]
- Updated dependencies [0c9f8c6]
- Updated dependencies [d1f7df7]
- Updated dependencies [1117e5c]
- Updated dependencies [278e866]
- Updated dependencies [8f694ba]
- Updated dependencies [f5ad084]
- Updated dependencies [ee85d75]
- Updated dependencies [4ccbf86]
  - @betteroffice/pptx@0.9.0
  - @betteroffice/pptx-i18n@0.9.0
  - @betteroffice/fonts@0.7.0

## 0.8.1

### Patch Changes

- cb113ff: When the download of the editor engine fails on the network, it is tried once more. If the engine still cannot be loaded, the editor says so and offers to reload the page, instead of saying that the file may be damaged.
- 1dd03ba: When saving by key, button or command fails, the page now says that the file could not be saved and your changes are still here. A complete translation of your own may leave the new text out; it then shows in English.
- 1dd03ba: Inside a shadow root, for example in a web component, the menus of the Word and Excel editors take the mouse, and the Word editor's shortcuts work. A field of your own in Word's toolbar keeps its own undo, also in a web component.
- 1d19e9c: Pasting text with Windows line endings into a slide no longer leaves a stray character at the end of each line.
- 7b430cd: Undoing a move or resize that somebody else made to the same shape at the same moment no longer stops the editor or cuts everybody in the shared presentation off from each other.
- Updated dependencies [cb113ff]
- Updated dependencies [1dd03ba]
- Updated dependencies [90d5fe4]
- Updated dependencies [46db3d3]
- Updated dependencies [1d19e9c]
- Updated dependencies [5b95838]
- Updated dependencies [7ace6c3]
- Updated dependencies [7b430cd]
- Updated dependencies [cb113ff]
- Updated dependencies [cb113ff]
  - @betteroffice/pptx@0.8.1
  - @betteroffice/pptx-i18n@0.8.1
  - @betteroffice/fonts@0.6.2

## 0.8.0

### Minor Changes

- e6b8d59: Slide text links now open by default when clicked in the `readOnly` view. The optional `onLinkClick` prop receives the destination and can cancel navigation with `event.preventDefault()`.
- b5e0137: Add `blockMarkers`, on by default, to PowerPoint Markdown exports in a new last argument `markdownOptions` (Rust: `export_markdown_with_options`, `export_pptx_markdown_with_options`; Python: `block_markers`); `false` omits numbered comments and leaves `anchors` empty. Rust literals listing every field of `PptxMarkdownOptions` must add `block_markers`.
- f39f162: The `paste` command now pastes copied PNG or JPEG pictures onto the slide by default in the worker editor.
- 8ce08be: Paste a copied PNG or JPEG picture onto the slide with the keyboard. Enabled by default in the worker editor.
- 1b57f74: **Breaking:** `PptxEditStep`, `ProposalEdit` and `PptxProposalEdit` gain `setShapeRotation`, which has no `expect`. Handle it in exhaustive switches.
- 1b57f74: `setShapeRotation` and Python `set_shape_rotation` turn a shape, picture or group around its center to an angle in clockwise degrees. Edit batches and proposals accept it too. Tables and charts cannot be rotated.
- 2a35bca: PowerPoint Markdown exports now show text in symbol fonts as the characters a reader sees. Structured text and field runs include `displayText` (`display_text` in Rust) when the displayed characters differ from the stored `text`.
- 67f5423: Adds `showSlidePanel` and `showNotes` to `PptxEditor`. Set either to `false` to hide the slide panel or the speaker notes field. Both are shown by default.

### Patch Changes

- ad80b88: Opening large files no longer spends extra time on a checksum in Chromium.
- 0bd0e0d: When the toolbar has an overflow menu, the first menu you open no longer waits for its code after a busy start.
- 05ff174: `addLine` and Python `add_line` can route a bent connector between box sides with `fromSide` and `toSide`, an optional `detour`, and `adjustValues` for its bends. The slide canvas also paints the parts of a shape that lie outside its frame, such as a callout's tail.
- bf92408: Deleting an animated shape or group now removes its animations from the saved PowerPoint file. The other animations keep playing in the same order, as in PowerPoint.
- 7165144: In Safari, Backspace and Delete now remove text from slides in the default PowerPoint editor.
- 998a512: The package README now says that the `fonts` prop is optional.
- e5eae0f: You can keep editing and saving when the PowerPoint editor rejects a shape adjustment or paragraph deletion without changing the slide.
- f983a03: Slide previews in the presentation editor now finish loading when the browser is busy.
- fd355bc: SmartArt labels are placed where PowerPoint puts them. In the worker editor, a click on SmartArt selects the graphic as one object, which can be moved, and a click on artwork from the slide layout or master clears the selection.
- e5eae0f: Typing in a presentation stays fast after you insert a picture.
- 802541a: Share one picture file check between the editors. No user-visible change.
- Updated dependencies [6c06b4f]
- Updated dependencies [f3611bd]
- Updated dependencies [2ab98a4]
- Updated dependencies [439482c]
- Updated dependencies [a18e167]
- Updated dependencies [05000e6]
- Updated dependencies [ad80b88]
- Updated dependencies [2929668]
- Updated dependencies [e40d305]
- Updated dependencies [102981d]
- Updated dependencies [c4ff0ef]
- Updated dependencies [05ff174]
- Updated dependencies [bf92408]
- Updated dependencies [c489126]
- Updated dependencies [b5e0137]
- Updated dependencies [8a77280]
- Updated dependencies [b5e0137]
- Updated dependencies [2a35bca]
- Updated dependencies [b5e0137]
- Updated dependencies [b5e0137]
- Updated dependencies [e5eae0f]
- Updated dependencies [e5eae0f]
- Updated dependencies [e5eae0f]
- Updated dependencies [e5eae0f]
- Updated dependencies [b9f725a]
- Updated dependencies [ef3735e]
- Updated dependencies [c389727]
- Updated dependencies [07a9605]
- Updated dependencies [467dc13]
- Updated dependencies [1b57f74]
- Updated dependencies [1b57f74]
- Updated dependencies [fd355bc]
- Updated dependencies [f8249bc]
- Updated dependencies [2a35bca]
- Updated dependencies [e5eae0f]
  - @betteroffice/pptx@0.8.0
  - @betteroffice/fonts@0.6.1
  - @betteroffice/pptx-i18n@0.8.0

## 0.7.1

### Patch Changes

- Updated dependencies [ce0323e]
  - @betteroffice/pptx@0.7.1
  - @betteroffice/pptx-i18n@0.7.1

## 0.7.0

### Minor Changes

- 053aec2: Adds `autosave`, which saves through the editor's own save path after a quiet period, plus `onSaveState` for host chrome and errors, and exports the `AutosaveState`, `AutosaveInfo` and `AutosavePolicy` types. Off by default; `autosave={false}` pauses.
- ba183f0: The PowerPoint and Excel editors accept `fontFamilies`, which sets the font menu's families, and `loadFontFace` (with its `FontFaceRequest` type), which supplies a missing face before bundled or remote faces. Both are optional; without them the editors behave as before.
- cf24fc3: Adds `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, and `metafileSvg` to `handleAsync()` in both editor modes by default.

  **Breaking:** Implement `addLine` on `PresentationHandle` and `PptxAsyncEditorAccess`, and add `isProposalsAvailable`, `anchorCaret`, `resolveCaretAnchor`, `mediaBytes`, `readCommandContent`, `layouts`, `metafileSvg`, `replaceExportFace`, `renderPng`, `setStoryParagraphs`, `insertParagraphBreak`, `addTextBox`, `addShape`, `addPicture`, `insertText` and `setSlideLayout` to `PptxAsyncEditorAccess`.

- 73f741c: Adds `handleAsync().renderPng` to both editor routes by default. Worker PNG exports now render SVG pictures and vector EMF/WMF images, leaving pictures that fail to decode blank.
- a71adea: Both async editor routes now accept optional font settings in `save(options)` and provide `handleAsync().replaceExportFace(family, bytes)` for PNG export.
- 1581e2a: **Breaking:** `PptxEditor`’s `fonts` prop is now optional and accepts `FontDefinition` entries, so iterate over `props.fonts ?? []` and check `'bytes' in font` before reading `font.bytes`.
- 23b0177: `PptxEditor` accepts `fontSource`, `fontLoading` and `FontDefinition` entries in `fonts`, now optional. Deprecates `defaultFonts`, `loadFontFace` and `fonts` entries with `bytes` or `face`. Hosts without a bundler must map `@betteroffice/fonts/options` in their import map.
- af30d36: `hiddenToolbarCommands` optionally hides built-in controls in toolbars and More, including host replacements, while preserving shortcuts. Removing a focused toolbar control returns focus to the editor, and removing a focused More menu item returns focus to the More button if available or to the editor.
- ca8b6c1: Adds opt-in `addLine` (and `addLine` proposal edits) for native connector lines, extends `ShapeStroke` with optional `dash`, `headEnd`, and `tailEnd` properties, and renders OOXML preset dash styles and line ends in canvas and PNG output. Existing strokes keep their defaults.
- a12beb4: `onError` now reports refused input as the exported `PptxCommandRefusedError` (`code: 'command-refused'`) instead of `PptxWorkerEditorFailedError`. A click queued behind refused notes or comment edits is no longer refused.
- 1581e2a: **Breaking:** Add `toolbar.layouts` and `editor.placeholders` to complete `LocaleStrings` objects.

  **Breaking:** The `PptxEditor` new-slide command now always creates layout placeholders, so for an empty slide call the handle’s `insertSlide`, which omits placeholders unless you pass `instantiatePlaceholders: true`.

- 6a3e2d8: Adds opt-in `instantiatePlaceholders` to `insertSlide`, exposes `layouts` as `PresentationSlideLayoutSummary` in the worker command open result, and adds `placeholderType` to `TextBoxPrimitive`. In `PptxEditor`, inserting a slide now instantiates layout placeholders by default; untouched ones follow their layout and show its prompt or a localized guide.

### Patch Changes

- 504f163: Word and PowerPoint draw corrected bent connector paths and preserve dash alignment and opacity in PNG exports. Word arrowheads follow the connector’s direction, and PowerPoint bent connectors are selectable along the path, including mitered corners.
- 3e1c6c2: `handleAsync()` now supports `setStoryParagraphs`, `insertParagraphBreak`, `addTextBox`, `addShape`, `addLine`, `addPicture`, and `insertText` with optional styling on both editor routes.
- 6a66e09: `handleAsync()` applies the worker’s proposal overlap, proposal count, and notes length limits in-thread. Both routes accept six-digit hex with or without `#`, legacy replies, and single-axis comment positions, refuse blank font families, and return `false` when rejecting missing proposals.
- 2d75e43: `handleAsync()` now supports `setSlideLayout` with optional placeholder mapping in both editor modes.
- bf13bae: Slides autosave now saves an edit made while the page was hidden once the page is shown again. Before, autosave stopped retrying while the slides were not painted and left the document dirty.
- 31db688: The presentation editor loads `fontSource.bundled.baseUrl` packs in the versioned layout on screen, when preloading and in PNG export, and reports a missing pack file once per open through `onError`.
- d24ea08: The slide text caret is now black or white by the background behind it, as PowerPoint draws it, instead of taking the text colour. Text being composed keeps its colour.
- b888d2b: PowerPoint keeps queued typing and IME input when a refused host edit leaves the document unchanged and the worker confirms the expected text target.
- fc72c4a: Text that overflows its text box can now be clicked, hovered and drag-selected where it spills past the box, not only inside it.
- e14e1f3: On a narrow screen the PPTX editor shows the slide strip as a row under the slide, so the slide uses the full width, and a two-finger pinch zooms and pans the slide. Desktop layout is unchanged.
- f3c8e40: The presentation editor now accepts WOFF2 faces in its `fonts` option, as `data` or `src`. A WOFF2 face that cannot be decoded reports a `FontOptionsError`, except an on-demand `src` face, which falls back with a warning.
- 4208ebb: Hides editing cursors, the caret, selection outlines, and empty speaker notes in read-only presentations. Text selection and copying remain available when selection is enabled.
- 06b9ec0: Adds `readOnlySelection` to `PptxEditor`. Set it to false with `readOnly` to stop users selecting text and shapes while navigation, scrolling and zoom keep working. Defaults to true.
- d13df4c: Stop allocating a canvas per text line and shape when painting slide thumbnails and exporting PNGs in the async editor.
- 08094a4: PowerPoint editors load Chinese, Japanese, and Korean fonts in slices by default in Chromium and Firefox with worker rendering, and use whole fonts in other browsers. If slices fail, browser fallback keeps text visible.

  **Breaking:** For whole CJK fonts, disable default slicing with `experimentalSlicedFonts={false}`.

- 2c06c15: Use Up, Down, Page Up, Page Down, Home, or End to move between slide thumbnails. On the slide canvas, Up and Down switch slides when nothing is selected.
- a672c00: Clicking into text keeps the text cursor instead of switching to the arrow until the mouse moves.
- 01cd2da: The outline around a text box being edited is now a thin solid line instead of a thick dashed one.
- 662a971: Arabic text in Latin fonts uses bundled Noto Naskh Arabic in document, presentation, and spreadsheet editors and in PNG exports, bringing its appearance closer to Office.
- 5686608: Clarifies that the deprecated `legacySyncApi` and `experimentalWorkerOpen` props stay available through 0.x and are planned for removal in 1.0.0. The same timeline applies to deprecated XLSX and DOCX font options, including string `weight` values in DOCX `fonts`.
- af30d36: Fixes memory retention when toolbar groups or submenu triggers are removed.
- Updated dependencies [f790982]
- Updated dependencies [87ce177]
- Updated dependencies [7b2aee7]
- Updated dependencies [3a284a9]
- Updated dependencies [504f163]
- Updated dependencies [ba183f0]
- Updated dependencies [926fbd3]
- Updated dependencies [a252262]
- Updated dependencies [e3868a7]
- Updated dependencies [ca6d115]
- Updated dependencies [e452fb5]
- Updated dependencies [2fe9952]
- Updated dependencies [71c52b6]
- Updated dependencies [21815d4]
- Updated dependencies [bfaa2b6]
- Updated dependencies [1581e2a]
- Updated dependencies [9a9dc4b]
- Updated dependencies [3e1c6c2]
- Updated dependencies [cf24fc3]
- Updated dependencies [6a66e09]
- Updated dependencies [73f741c]
- Updated dependencies [a71adea]
- Updated dependencies [2d75e43]
- Updated dependencies [31db688]
- Updated dependencies [3ffe6ad]
- Updated dependencies [23b0177]
- Updated dependencies [dc42992]
- Updated dependencies [4b7787b]
- Updated dependencies [e163044]
- Updated dependencies [ca8b6c1]
- Updated dependencies [fc72c4a]
- Updated dependencies [2a7580d]
- Updated dependencies [20d5f79]
- Updated dependencies [d13df4c]
- Updated dependencies [08094a4]
- Updated dependencies [1581e2a]
- Updated dependencies [6a3e2d8]
- Updated dependencies [8996c46]
- Updated dependencies [ca155b5]
- Updated dependencies [c91e3b4]
- Updated dependencies [fd324a2]
- Updated dependencies [2c71ca8]
- Updated dependencies [662a971]
  - @betteroffice/pptx@0.7.0
  - @betteroffice/fonts@0.6.0
  - @betteroffice/pptx-i18n@0.7.0

## 0.6.1

### Patch Changes

- @betteroffice/pptx@0.6.1
- @betteroffice/pptx-i18n@0.6.1

## 0.6.0

### Minor Changes

- 269d242: Adds `snapshot.focused`, `snapshot.locale`, `focus-change`, and `locale-change` for installed plugins by default. DOCX and PPTX also expose `geometry.viewport` and `viewport-change`; the experimental event unions gain variants affecting exhaustive switches.
- 86b9ec4: Granted mutating built-ins now run from a trusted gesture in the plugin's own UI until that event's dispatch and queued microtasks finish; other plugins and later calls refuse with `unsupported-policy`. Plugin panels, overlays and sidebar cards sit in a `display: contents` wrapper.
- e65df1c: Editors given `fonts` now load bundled faces for the other families a deck uses, including light members such as Calibri Light, so their text keeps its metrics. Supplied families keep the app's faces. Pass `defaultFonts={false}` to fetch no default fonts.
- e4b365a: `PptxEditor` gains `shortcuts` and `onShortcutIssue`: hosts can remap or disable keyboard shortcuts, clipboard keys included; tooltips and context menus follow. New `pasteAsPlainText` command on Ctrl+Shift+V.
- 9f46a22: Text in a PowerPoint text box now reflows while you drag a resize handle, and releasing it commits one undoable resize. `PptxRenderer` gains `previewShapeRectJson`.
- 43f4bb3: Adds experimental `PptxGeometryTarget`, `PptxAnchorGeometryResult`, `getAnchorGeometry`, and `readAnchorGeometries` for selection and versioned text range anchors in overlay pixels. Available to installed plugins by default. Custom plugin geometry must implement both methods.
- 0979b79: Adds `title`, `description` and `decorative` to pptx read shapes, from shape alternative text at every depth. Sessions seeded before this change read them as absent until reseeded.
- c10ba8c: Adds opt-in `addTextBox`, `addShape`, `addPicture`, and `removeShape` proposals with local shape and story refs, insertion outlines, deletion strikes, and an 8 MB decoded media total limit. Exports `decodeBrowserPresentationImage` for browser image decoding without WASM.
- c664499: Adds opt-in slide structure proposals with local refs, `proposalSlideStrip`, and `layoutProposalDiffSlideById`. The editor previews inserted, deleted, and moved slides before acceptance, and `office_propose` accepts slide structure edits for PPTX.
- bd6c8b5: Adds `strike` formatting and the `strikethrough` editor command and toolbar button. Single and double strikethrough render by default, preserving inherited formatting and explicit overrides; deck schema moves to 2.4, so older peers refuse documents migrated by this version.
- e4b365a: `resolveDocxShortcuts`, `resolveXlsxShortcuts` and `resolvePptxShortcuts` load from each package's `./shortcuts` subpath, keeping them out of the editor bundle. They were never released from the package root, so nothing breaks.

### Patch Changes

- 1d5efb7: The editors keep a left-to-right layout on right-to-left host pages, so the spreadsheet grid paints and menus stay on screen in Arabic or Hebrew apps.
- 2919067: The deprecation warning for `legacySyncApi` and the `@deprecated` comments that named 0.6.0 as the release removing the synchronous editor API now name 0.7.0. 0.6.0 still ships it.
- cc65f8e: READMEs state API compatibility as a versioning policy: releases are versioned with Changesets, the API can change between minor versions with every change in the changelog, and deprecations are announced before removal. The Python packages drop the development status classifier.
- ce6d66a: On XLSX and PPTX, focusing an input inside a plugin overlay now reports `focused` false, as DOCX does. On every engine, replacing the editor surface while it has focus reports `focused` false, and an editor opened in an unfocused window starts unfocused.
- 87f79c9: `api.save()` now hands its bytes to `onSave`, as docx and xlsx do. It still never downloads and still skips `onSaveRequest`; before, it only returned the bytes.
- 2d06e2b: The in-thread editor's `selectText` accepts backward ranges and keeps their direction, as the worker editor does, within the bounds it already accepts for forward ranges.
- 0f2f9d9: Adds opt-in `PptxBundledFont` descriptors to `PptxEditor`'s `fonts` prop, decoded in the editor worker before opening. Existing byte faces remain supported.
- a45ba76: Breaking: `slideToPng` and `SlideToPngOptions` are gone. The handle's `renderPng` replaces them: it resolves to a `Uint8Array`, not a `Blob`, and decodes images itself.

  ```ts
  await slideToPng(handle.layoutSlide(i), { scale: 2, resolveImage }); // before
  await handle.renderPng({ slide: i }, { scale: 2 }); // after
  ```

- 17214d6: The slide text caret and IME preedit text take the colour of the text under them and stay visible on dark slides and dark shape fills, instead of a fixed dark grey or the host page's text colour.
- b6f8ae7: Adds context menus for text, objects, tables, and slide thumbnails in the default worker editor, enabled by default. Adds `cut`, `copy`, `paste`, `deleteObject`, `deleteSlide`, `duplicateSlide`, `tableInsert`, and `tableDelete` commands and worker support for `duplicateSlide`.
- fe7a975: Unconfigured editors now load bundled fonts per family before the first paint. App fonts still take precedence, and uncovered characters retain browser font fallback.
- 24179a4: Bold and italic runs in families whose bundled face has only a regular style, such as Chinese, Japanese and Korean fonts, are now drawn bold and slanted instead of upright regular. Lighter members such as Calibri Light keep their own weight.
- e67e831: The default PowerPoint editor downloads about two thirds less code up front: the deprecated legacy editor and the in-thread fallback editor now load only when used.
- 40f8868: Metafile pictures with labels, bitmaps or complex paint now draw through a lazy SVG replay in editors and native PNG exports, keeping the original media when saving. Adds `metafileSvg` and `metafileImageBytes` for hosts resolving display bytes.
- 7daa244: Adds an optional `data` to chart display-list primitives with categories and each series' values as its data labels format them. Screen reader slide mirrors read a chart as a figure holding its values as a table; charts without data keep their summary. Supply `Primitive::Chart`'s `data`.
- 3072028: Screen reader slide mirrors describe a chart with no cached values as having no data.
- d675bea: Adds paragraph `links` to slide display lists. Screen reader slide mirrors expose safe external links and slide navigation as keyboard accessible links by default. Rust `TextParagraph` literals must set `links`.
- 96a3fb3: Adds paragraph `languages` to slide display lists. Screen readers use authored text languages by default, including mixed-language paragraphs and titles, while paragraphs with one language remain a single text node. Rust `TextParagraph` literals must set `languages`.
- f73c684: Adds an optional `grid` to table display-list primitives with rows, columns, spans and header cells. Screen reader slide mirrors read tables as rows of header and data cells; older engines keep the flat reading. Rust callers constructing `Primitive::Table` must supply `grid`.
- 3e7d0f6: Adds opt-in `setStoryParagraphs` proposals for paragraph rewrites with bullets, alignment, styled runs and `@ref` story targets. Review previews show inserted and deleted text and mark shapes changed by paragraph properties.
- ec2f180: Pinch on a trackpad or use Ctrl+wheel to zoom the slide around the pointer.
- 01a0e1f: Plugin reads include `headerFooter` with visible slide footer, slide number and date text, plus stored settings in `layout.headerFooter`. These facts are included by default and optional for older engines. Rust `SlideSnapshot` and `SlideLayoutSnapshot` literals must set `header_footer`.
- 18b3628: New `experimentalSlicedFonts` editor option, off by default: in Chromium and Firefox it loads only the Chinese, Japanese or Korean outlines a slide needs. In `@betteroffice/fonts`, `ensureText` and `prefetch` also load the characters shaping composes text into.
- 9e8097c: The PowerPoint editor keeps its private crash-recovery copy of the opened file as a Blob instead of in page memory, lowering page memory by the file's size.
- eb1ac5d: Crash recovery in the PowerPoint editor now works on picture-heavy decks: it reopens the original file and replays the edits instead of loading an open-time state export that could exceed the 64 MiB update limit, and opening no longer spends time exporting that state.
- d4667b6: Lower PowerPoint editor memory on large decks: crash recovery keeps one copy of the opening state and the edits since then, instead of re-encoding and copying the whole presentation at every automatic checkpoint.
- 93a46d6: When a presentation is recovered after a worker failure, edits made just before the failure whose outcome is unknown are reported through onError and in the recovery result instead of being left out silently.
- 98beb7f: Resize handles stay on a PowerPoint text box while you edit its text, so it can be resized without leaving editing. Worker selections report `canResize`, `setShapeRect` accepts a handle and delta, and `SubmitOptions` gains `waitForAfter`.
- 60336bd: Screen readers can now read the current slide in the presentation editor: its text in whole words, alt text for pictures and shapes, and table text. Slide changes and shape selection are announced, and slide thumbnails are named.
- 5b8a7b9: Ctrl or Cmd+A now selects all text in the active text box or table cell in the worker editor, and no longer selects the page's own text when nothing on the slide is selected.
- d75e1b7: Keep the shape selection outline a constant-width rectangle while resizing. The worker overlay now positions the outline from the preview bounds instead of applying a non-uniform CSS scale to the original box, so the 2px border no longer stretches on one axis during a drag.
- 3313017: Adds opt-in `setSlideLayout` and `setSlideBackground` proposals with `@ref` slide targets. Review previews show layout artwork and inherited picture backgrounds, with translated labels for both changes.
- fea115a: Slide thumbnails in the PowerPoint editor no longer keep their full-resolution pictures decoded after painting, lowering memory on picture-heavy decks.
- c485cb0: Typing no longer repaints the active slide's thumbnail on every keystroke; it updates once input pauses, and switching slides still shows each thumbnail's latest edits.
- 34b5676: Adds opt-in `insertTableRow`, `deleteTableRow`, `insertTableColumn`, and `deleteTableColumn` proposals, including Python proposal dictionaries. Review previews show table structure changes with translated labels, and acceptance applies the proposal as one undo step.
- ec768e6: Slide thumbnails in the PowerPoint editor decode pictures at thumbnail size instead of full resolution, lowering memory on picture-heavy decks.
- 7f372fa: Clicking a slide thumbnail in the PowerPoint editor shows the slide one frame sooner. The worker starts painting it when the pointer is pressed, and the click shows that picture if the deck and view are unchanged.
- 61c7e5e: Typing in a PowerPoint text box no longer allocates and repaints a full slide canvas per keystroke: the editor reuses the slide raster and repaints only the lines that changed.
- 534a010: Undoing the deletion of a presentation's only slide paints the restored slide again.
- 66a0623: Moves active slide painting into the editor worker by default. Slides opened before the worker is ready paint on the main thread, and the main painter remains the fallback for unsupported environments and images.
- 3e30099: Adds opt-in `reorderShape` proposals for moving shapes to the front, back, forward or backward, including Python dictionaries and agent tools. Review previews show the new stacking order with translated labels, and acceptance applies the proposal as one undo step.
- c1d5485: Context menus, table tools, the shortcut dialog, rulers, error screens, presence chips and other labels that were always English now follow the editor locale, and numbers, units and times in them use its formatting.
- ad45f86: Editors decode packed fonts with their engine by default instead of downloading a separate decoder. Standalone font providers can opt into a decoder with `runtime.decoder`.
- 3af54c4: A menu opened while its list is still loading always appears once the list arrives, and keys pressed meanwhile no longer reach the document behind it; Escape and Tab still dismiss it.
- 8c70d22: Toolbar overflow and context menus now load their menu list separately and preload it when the browser is idle, so the editors' initial download is smaller. A menu that cannot load stays closed and retries.
- e6d5c52: Package exports now carry a `default` condition next to `import`, so webpack consumers (`next build --webpack`, including editors loaded with `next/dynamic`) resolve every entry instead of failing with "Package path is not exported".
- 3d988e4: `XlsxEditor` and `PptxEditor` with `legacySyncApi` now call `onReady` once the first frame is painted. A hidden or zero-size editor calls it once it is shown.
- Updated dependencies [f99e53a]
- Updated dependencies [8875bfa]
- Updated dependencies [de8f092]
- Updated dependencies [d17d538]
- Updated dependencies [9e9309a]
- Updated dependencies [1a82d79]
- Updated dependencies [3609ce4]
- Updated dependencies [fa2717d]
- Updated dependencies [5999962]
- Updated dependencies [57f4975]
- Updated dependencies [56c2c6c]
- Updated dependencies [f44c229]
- Updated dependencies [a9897ef]
- Updated dependencies [d60b8e4]
- Updated dependencies [9ab2b61]
- Updated dependencies [fe023f2]
- Updated dependencies [ad45f86]
- Updated dependencies [b8395eb]
- Updated dependencies [39ae19a]
- Updated dependencies [f52a44a]
- Updated dependencies [b8395eb]
- Updated dependencies [53502c6]
- Updated dependencies [58a8ca6]
- Updated dependencies [ec04baa]
- Updated dependencies [d60b8e4]
- Updated dependencies [21a60e5]
- Updated dependencies [6aefa34]
- Updated dependencies [19c20c3]
- Updated dependencies [4fb3025]
- Updated dependencies [7b30d80]
- Updated dependencies [df33f6a]
- Updated dependencies [37199d9]
- Updated dependencies [78ad2e2]
- Updated dependencies [13a0dc0]
- Updated dependencies [681b02e]
- Updated dependencies [cc65f8e]
- Updated dependencies [bd0a37d]
- Updated dependencies [6378188]
- Updated dependencies [842d624]
- Updated dependencies [d56440d]
- Updated dependencies [86b9ec4]
- Updated dependencies [5945e66]
- Updated dependencies [e68fbf4]
- Updated dependencies [08d1b7d]
- Updated dependencies [3418edd]
- Updated dependencies [a45ba76]
- Updated dependencies [2dacc3c]
- Updated dependencies [cade718]
- Updated dependencies [53151fd]
- Updated dependencies [b6f8ae7]
- Updated dependencies [1398cff]
- Updated dependencies [fe7a975]
- Updated dependencies [2bc7678]
- Updated dependencies [24179a4]
- Updated dependencies [ccbdbf5]
- Updated dependencies [e65df1c]
- Updated dependencies [cc67df9]
- Updated dependencies [84578e1]
- Updated dependencies [a5a8ddb]
- Updated dependencies [0530412]
- Updated dependencies [e4b365a]
- Updated dependencies [e664196]
- Updated dependencies [9f46a22]
- Updated dependencies [4edcf4f]
- Updated dependencies [40f8868]
- Updated dependencies [7daa244]
- Updated dependencies [3072028]
- Updated dependencies [d675bea]
- Updated dependencies [96a3fb3]
- Updated dependencies [f73c684]
- Updated dependencies [7f6277c]
- Updated dependencies [4cfcf6e]
- Updated dependencies [fd20aa2]
- Updated dependencies [3e7d0f6]
- Updated dependencies [1676610]
- Updated dependencies [01a0e1f]
- Updated dependencies [c45b6ff]
- Updated dependencies [0f2f9d9]
- Updated dependencies [18b3628]
- Updated dependencies [eb1ac5d]
- Updated dependencies [d4667b6]
- Updated dependencies [93a46d6]
- Updated dependencies [8b61ea4]
- Updated dependencies [98beb7f]
- Updated dependencies [6329841]
- Updated dependencies [dfd1833]
- Updated dependencies [906e337]
- Updated dependencies [60336bd]
- Updated dependencies [1398cff]
- Updated dependencies [0979b79]
- Updated dependencies [c10ba8c]
- Updated dependencies [01a0e1f]
- Updated dependencies [3313017]
- Updated dependencies [f3ac970]
- Updated dependencies [c664499]
- Updated dependencies [bd6c8b5]
- Updated dependencies [34b5676]
- Updated dependencies [ec768e6]
- Updated dependencies [7f372fa]
- Updated dependencies [b523c8f]
- Updated dependencies [dc78510]
- Updated dependencies [4f03ee2]
- Updated dependencies [4310ba5]
- Updated dependencies [66a0623]
- Updated dependencies [76515fc]
- Updated dependencies [47edf38]
- Updated dependencies [3e30099]
- Updated dependencies [f1e7906]
- Updated dependencies [c14aa20]
- Updated dependencies [486e205]
- Updated dependencies [54d400a]
- Updated dependencies [7cf70f8]
- Updated dependencies [55c25ba]
- Updated dependencies [ad45f86]
- Updated dependencies [5013cfc]
- Updated dependencies [fd25d97]
- Updated dependencies [1175683]
- Updated dependencies [e6d5c52]
- Updated dependencies [9e9309a]
- Updated dependencies [763916f]
- Updated dependencies [f2df1e8]
  - @betteroffice/fonts@0.5.0
  - @betteroffice/pptx@0.6.0
  - @betteroffice/pptx-i18n@0.6.0

## 0.5.1

### Patch Changes

- fa6fd11: Registers supplied fonts at their actual weight and style by default, allowing browser synthesis when only a regular face is available. Avoids duplicate registrations for the same family, weight, and style.
- 70e3441: Presentations open and show every slide when font downloads fail. Text falls back to available fonts and the editor logs one console warning.
- 375cbc3: Adds effective paragraph lists and slide titles, visibility and layout details to plugin content reads. Available by default with optional fields for compatibility with older engines.
- Updated dependencies [3d4b60c]
- Updated dependencies [baf21df]
- Updated dependencies [acbd0df]
- Updated dependencies [b1fb96b]
- Updated dependencies [27590d9]
- Updated dependencies [d9c0a82]
- Updated dependencies [70e3441]
- Updated dependencies [375cbc3]
- Updated dependencies [4eaba8b]
- Updated dependencies [59deeda]
- Updated dependencies [02818de]
  - @betteroffice/pptx@0.5.1
  - @betteroffice/pptx-i18n@0.5.1

## 0.5.0

### Minor Changes

- c688743: **Breaking:** Worker-only editing is now the default, and `onReady` receives `PptxAsyncEditorApi`. Until 0.6.0, the deprecated `legacySyncApi` keeps the synchronous API on the in-thread engine; `experimentalWorkerOpen={false}` selects the deprecated in-thread engine with the async API. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** `onReady` receives `PptxAsyncEditorApi`: use `handleAsync()` instead of `handle` and `saveAsync()` instead of `save()`, and await `goToSlide`, `selectText`, `clearSelection`, `getPositionAtPoint`, `refresh` and `refreshProposals`, which now return promises.
- c688743: **Breaking:** `collaboration.onReplica` receives an `AsyncCollaborationReplica` from `@betteroffice/pptx`. Migrate to its promise-returning `encodeStateVector`, `encodeStateAsUpdate` and `applyUpdate`.
- 43f168f: **Breaking:** `DocxEditorProps`, `XlsxEditorProps` and `PptxEditorProps` are unions, so interfaces can no longer extend them and `Omit` or `Pick` keep only shared props. Extend `DocxAsyncEditorProps`, `XlsxAsyncEditorProps` or `PptxAsyncEditorProps` instead. See https://docs.betteroffice.dev/docs/migrating-to-0-5.
- c688743: **Breaking:** Collaboration refuses client ids of `Number.MAX_SAFE_INTEGER - 1` and above. Pin lower ids.
- 5cf8c6d: Adds `onDocumentChange`, `downloadOnSave`, `initialZoom`, `loadingIndicator` and `style` to `PptxEditor`, accepts an `ArrayBuffer` `file`, generates `collaboration.clientId` when omitted, adds `exportStructured()` and `exportMarkdown()` to the async editor API, and exports `PptxCommandAdmissionError`.
- c688743: The default editor supports plugins, notes, comments, proposal review, slideshows, exports, zoom, collaboration and `recoverySave`, and reports `onReady` failures through `onError`.
- 820feec: A presentation that fails to open, or an editor that fails to load, shows a styled, localized state with details; a failed load offers Reload page. Zoom spans 10% to 500%; Ctrl+Y redoes. Renamed test ids and attributes: `pptx-worker-editor`, `pptx-caret`, `pptx-caret-clip`, `pptx-preedit`, `data-pptx-resize`.

### Patch Changes

- 5cf8c6d: Fixes `onDocumentChange` and `onChange` notifications after API edits in the in-thread PPTX editor.
- 2bc343b: Worker editors now join collaboration rooms faster without visibly replaying each retained edit.
- e571025: An edit made just before the presentation worker fails now still reaches `onChange`, so hosts keep their unsaved-changes prompt after a crash.
- 098b2f7: Speaker notes typed just before or after switching slides now stay on the slide they were typed on, instead of being copied into the next slide's notes.
- df9c19c: Exporting a slide as PNG names the image after the presentation and slide number again (for example `Quarterly-slide-3.png`), and a failed export is reported through `onError`.
- 57887c4: `save()` on the default editor's `onReady` API now returns a promise with the presentation bytes, like XLSX and DOCX. `saveAsync()` keeps working as a deprecated alias.
- c688743: Fixes locked picture corner drags, typed toolbar fields, clicks on empty slide space and in table cells, Backspace and Delete on shapes, and typing into new text boxes.
- 2f9b322: The default editor centres the slide in the editing area again, with the white page and shadow of the previous editor.
- ba5ea2a: In the default editor, agent proposal cards name the slide and shape each change applies to, and slide thumbnails show their number beside the preview with a highlighted current slide, as before.
- 7bc019d: The worker-only editor shows the text cursor over slide text, the move cursor over shapes and the crosshair while an insert tool is armed, as the in-thread editor did.
- 9c6b82f: The default editor's agent proposals panel is docked beside the slide and styled like before, and the Add slide, Delete slide and speaker notes controls are styled again.
- 92f8e0a: The default editor and the read-only viewer show the Present button again. The slideshow starts on the current slide, and edits made while presenting show on the slide being presented.
- 136b29c: The default editor shows the agent proposals button again, with the number of pending proposals, and opens the proposals panel from it. The button is hidden in read-only viewers and when proposals are not available.
- 258cbb4: Runs collaboration inside the presentation worker by default for worker editors. Incoming update bursts merge together to keep the interface responsive and reduce repeated paints.
- fa13da2: In the worker editor, Tab and Shift+Tab inside a table cell select the next or previous cell's text, wrapping across rows. Tab in the last cell keeps the selection there; adding a row from it is not supported yet.
- Updated dependencies [43f168f]
- Updated dependencies [f18a42d]
- Updated dependencies [efa2982]
- Updated dependencies [c5f2b75]
- Updated dependencies [5cf8c6d]
- Updated dependencies [2bc343b]
- Updated dependencies [67c7645]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [c688743]
- Updated dependencies [820feec]
- Updated dependencies [c688743]
- Updated dependencies [fefa072]
- Updated dependencies [22f572a]
- Updated dependencies [1002e7e]
- Updated dependencies [5455c30]
- Updated dependencies [136b29c]
- Updated dependencies [258cbb4]
- Updated dependencies [fa13da2]
  - @betteroffice/pptx-i18n@0.5.0
  - @betteroffice/pptx@0.5.0

## 0.2.0

### Minor Changes

- ad64aa4: **Breaking:** collaboration updates now carry deck schema 2.2, and a 0.1.x update is migrated to 2.2 when it is opened. 0.1.x clients cannot open a document this version saved or migrated, so mixed-version collaboration across this upgrade is not supported: upgrade every client that shares a stored update.
- 7665432: Add version-checked, all-or-nothing PPTX edit batches. `PresentationHandle.version()`, `readContent()` and `findText()` return slides and story text with the session version they were read at; `validateEdits()` and `applyEdits()` resolve every step against that version and either commit text insertion, replacement, deletion and formatting, paragraph alignment, speaker notes, and shape rectangle, fill and outline changes as one transaction and one undo step, or return a typed refusal (`stale-version`, `missing-target`, `ambiguous-target`, `content-mismatch`, `overlapping-steps`, `unsupported`, `invalid-step`, `limit-exceeded`) with the deck untouched. `history: "none"` keeps a batch out of undo history, and `source` records provenance only. `PptxEditorApi` gains the same operations, flushing pending input first, refreshing the editor once after an applied batch, and refusing with `read-only` while the editor is read-only. The Rust `DeckSession` and `Presentation` and the Python `Presentation` expose the same API, and proposal previews and acceptance now share the batch staging. Ids and versions are session-scoped. The Rust `EditStep` and `EditFailureCode` enums are non-exhaustive.
- affeb36: Expose the PPTX editor's commands as `PptxEditorApi.commands`: serializable state with a stated reason for every disabled command, descriptors with platform-aware shortcuts, and `execute` that runs after pending input such as a decoding picture and checks availability again. Hosts compose built-in controls with their own actions through the `toolbar` and `showToolbar` props, `PptxCommandProvider`, `usePptxCommand`/`usePptxCommandState`, `EditorToolbar mode="commands"`, `ToolbarCommand`, `ToolbarCommandButton`, `ToolbarCommandSelect` and `ToolbarOverflow`, inside or outside the editor. The prop-based `EditorToolbar`, `Toolbar` and `useEditorToolbar` keep working and are deprecated. Canvas and panel proposal review, keyboard shortcuts and the default toolbar run through the same commands; a picture lands on the slide it was chosen for. Narrow toolbars move groups into a keyboard-accessible More menu, and `ToolbarDropdown` follows the menu or dialog pattern of its content. New locale keys cover command labels and disabled reasons. The command and toolbar composition API is experimental and may change in minor releases. `@betteroffice/pptx` adds `anchorCaret` and `resolveCaretAnchor`: plain-data caret positions that follow later edits, undo, redo and remote updates.
- 2eb2c55: Expose host save interception, awaited input flushing, and pointer position queries. Add manual undo capture, explicit boundaries, and undoable comment repositioning. `PptxEditorApi.save()` now throws while input or a pointer gesture is pending (await `flushPendingInput()` first) and after the presentation is replaced, instead of returning bytes that miss accepted input.
- 3d77b4f: Add host-controlled viewing mode, initial slide selection, and imperative slide and text navigation APIs.
- 911a294: Insert a picture onto a slide from the editor. The image mints its own media part, content-type default and relationship on save; `PptxEditor` gains a small "Insert image" icon button next to the text-box tool, and `PresentationHandle` gains `addPicture`. `addPicture` takes PNG, JPEG, GIF, BMP, TIFF, WebP and SVG images up to 8 MiB, checked before the picture reaches the deck, keeping oversized bytes out of collaboration updates.
- d11dff3: Host editor plugins in `PptxEditor` through the new `plugins`, `pluginGrants` and `onPluginError` props. The plugin API is experimental and may change in minor releases. A plugin created with `definePptxPlugin` can contribute a docked panel (left, right or bottom of the slide), an overlay on the slide canvas, and commands registered as `plugin:<pluginId>/<id>`, whose results carry the plugin's own failure codes or a refused edit batch unchanged, with toolbar entries (`PptxPluginToolbar` places them in replacement chrome) and shortcuts; `ToolbarCommandButton`, `ToolbarCommand`, `usePptxCommand` and `usePptxCommandState` accept those ids. Each activation receives `load`, `document-change`, `selection-change`, `mode-change`, `layout-change` and `grants-change` events, restricted clients (versioned `readContent`, `findText` and `validateEdits`, commands, granted edit batches, and `goToSlide`, `selectShape` and `selectText` navigation that keeps focus unless asked), slide geometry that converts slide EMU or pixels into overlay pixels and reports rendered shape bounds, version-guarded state and `onCleanup` disposers. Plugins read, validate and navigate by default; built-in commands and edit batches need an explicit grant, rechecked with `readOnly` immediately before every write, and mutating built-in commands refuse plugins with `unsupported-policy`. Every contribution renders behind its own error boundary with a plugin-scoped command context, and a failing plugin is stopped and reported without affecting the editor or other plugins. A superseded slide paint no longer draws over the slide painted after it. New locale keys cover plugin panels, the plugin toolbar group and the new disabled reasons.
- 911a294: Reorder a shape's paint order on its slide: bring to front, send to back, and step it forward or backward. `PresentationHandle` gains `bringShapeToFront`, `sendShapeToBack`, `bringShapeForward` and `sendShapeBackward`, and `PptxEditor`'s shape-formatting toolbar gains an "Arrange" menu for them.
- 8a5e6b8: Render PPTX pictures stored as SVG in both backends. The browser packages decode them with the browser's own SVG support, and the Rust and Python `render_png` paths rasterize them natively: shapes, paths, fills, strokes, gradients, clip paths, `<use>` and class-based stylesheets draw, under a sandbox that budgets the cost of expanding and painting a document before any of it runs. A tiled SVG repeats at its intrinsic size.

### Patch Changes

- 5114756: Drag and resize placeholders that take their geometry from the layout or master, from the frame they are drawn in, and draw them with the rotation and flips they inherit. The snapshot carries that geometry as `inherited`; the first `moveShape`, `resizeShape` or `setShapeRect` makes the whole transform the placeholder's own, so it keeps its size and orientation live and after a save. The Rust crates add `Placeholder::matches`, the placeholder matching that rendering and editing share, and the facade re-exports `InheritedGeometry`.
- 7faab61: A text box or shape drawn while a picture is still decoding now lands on the slide it was drawn on, even when you move to another slide before the picture finishes, and that slide's thumbnail shows it.
- Updated dependencies [6c30f4a]
- Updated dependencies [9639a6b]
- Updated dependencies [80341ac]
- Updated dependencies [6963a67]
- Updated dependencies [3fb2bf7]
- Updated dependencies [c02a145]
- Updated dependencies [030505a]
- Updated dependencies [ad64aa4]
- Updated dependencies [7665432]
- Updated dependencies [affeb36]
- Updated dependencies [8e8f97a]
- Updated dependencies [030505a]
- Updated dependencies [3e0c311]
- Updated dependencies [2eb2c55]
- Updated dependencies [5114756]
- Updated dependencies [911a294]
- Updated dependencies [030505a]
- Updated dependencies [6963a67]
- Updated dependencies [d11dff3]
- Updated dependencies [58f9bfb]
- Updated dependencies [60c79dd]
- Updated dependencies [7faab61]
- Updated dependencies [ad64aa4]
- Updated dependencies [7f158c7]
- Updated dependencies [3830d79]
- Updated dependencies [911a294]
- Updated dependencies [6963a67]
- Updated dependencies [27bf1fc]
- Updated dependencies [e0d12f3]
- Updated dependencies [18e1f32]
- Updated dependencies [73d405c]
- Updated dependencies [d76b4db]
- Updated dependencies [8a5e6b8]
- Updated dependencies [c5f1467]
- Updated dependencies [6c30f4a]
- Updated dependencies [ab3d722]
- Updated dependencies [030505a]
- Updated dependencies [af6292e]
- Updated dependencies [1f84618]
  - @betteroffice/pptx@0.2.0
  - @betteroffice/pptx-i18n@0.2.0

## 0.1.1

### Patch Changes

- 16d33a7: Fix locale declarations for TypeScript consumers with `skipLibCheck: false` and update React editors to depend on the corrected i18n packages.
- Updated dependencies [16d33a7]
  - @betteroffice/pptx-i18n@0.1.1
  - @betteroffice/pptx@0.1.1

## 0.1.0

### Minor Changes

- d6ba9da: Add session-local PPTX agent proposals with atomic acceptance, stale-target checks, rendered previews, and one-step Undo. Expose the workflow in Rust, TypeScript, and Python. Show inline text diffs and previous/proposed shape bounds on the React slide canvas, with proposal selection, accept/reject controls, and a review panel for before/after previews.
- 21b48f3: Edit per-slide speaker notes that persist through saves and collaboration updates, and present slides fullscreen from the React editor with keyboard navigation.

### Patch Changes

- 93971b5: Remove outdated early-release warnings from package READMEs and link the JavaScript guide and changelogs.
- bc34dfc: Parse connector shapes and preserve legacy collaboration updates when editing and saving.
- 69167fe: Paint justified lines at their caret positions and keep editor gestures consistent.
- b1f5c91: Render embedded TIFF pictures in browser presentations by converting them to PNG inside the PPTX WASM boundary. Uncompressed, LZW, PackBits and deflate sources are supported, including grayscale, RGB, palette and CMYK images; other compressions are skipped.
- 7ce54d6: Render bitmap-only WMF images in the slide editor and expose presentationImageBlob for canvas image resolvers. Preserve original media bytes when saving.
- Updated dependencies [93971b5]
- Updated dependencies [bd69e9e]
- Updated dependencies [d926fb0]
- Updated dependencies [cae162d]
- Updated dependencies [d6ba9da]
- Updated dependencies [6ae0b92]
- Updated dependencies [010865c]
- Updated dependencies [2877aba]
- Updated dependencies [1f30ea0]
- Updated dependencies [abb1e2c]
- Updated dependencies [899aac5]
- Updated dependencies [c4985a8]
- Updated dependencies [bfc3231]
- Updated dependencies [89a2134]
- Updated dependencies [d2aaf9c]
- Updated dependencies [c9b72bf]
- Updated dependencies [d6e6e91]
- Updated dependencies [bc34dfc]
- Updated dependencies [0c9b52e]
- Updated dependencies [69167fe]
- Updated dependencies [413499c]
- Updated dependencies [2044df7]
- Updated dependencies [8b48e8d]
- Updated dependencies [54fdaa0]
- Updated dependencies [cca2618]
- Updated dependencies [915dbaa]
- Updated dependencies [2b639b9]
- Updated dependencies [2c90c17]
- Updated dependencies [a61781d]
- Updated dependencies [25c7ea3]
- Updated dependencies [d280c87]
- Updated dependencies [22ce4e9]
- Updated dependencies [bf84789]
- Updated dependencies [3d95068]
- Updated dependencies [088d177]
- Updated dependencies [875d556]
- Updated dependencies [70e7394]
- Updated dependencies [acab663]
- Updated dependencies [0824bff]
- Updated dependencies [069e4d6]
- Updated dependencies [1e86217]
- Updated dependencies [89f8f7b]
- Updated dependencies [f5d9fd9]
- Updated dependencies [e5c4521]
- Updated dependencies [387f239]
- Updated dependencies [5c015e9]
- Updated dependencies [9274a2b]
- Updated dependencies [25d4ee4]
- Updated dependencies [7fdc0ee]
- Updated dependencies [21b48f3]
- Updated dependencies [ef5cdee]
- Updated dependencies [60113a3]
- Updated dependencies [253d680]
- Updated dependencies [a139ae9]
- Updated dependencies [051830e]
- Updated dependencies [07d72ce]
- Updated dependencies [1af946f]
- Updated dependencies [a3b2acd]
- Updated dependencies [2710a41]
- Updated dependencies [b1f5c91]
- Updated dependencies [bbd80c5]
- Updated dependencies [7ce54d6]
- Updated dependencies [863b70e]
  - @betteroffice/pptx@0.1.0
  - @betteroffice/pptx-i18n@0.1.0

## 0.0.4

### Patch Changes

- b962e66: Every OOXML chart family now draws with its own renderer instead of falling through to bars: area, scatter, bubble, radar, stock and surface join bar, line and pie. Stacked and percent-stacked grouping, gap width and overlap, marker symbols, data labels composed from `c:dLbls`, chart text from `c:txPr`, log scales, reversed axes, tick marks, gridlines and secondary value axes are all honoured, and `lumMod`, `lumOff` and `satMod` colour modifiers resolve so themed charts no longer draw oversaturated. Fixes horizontal bar charts, which ignored the zero baseline and drew negative values as nothing.
- 1b6a249: Charts in a presentation render for real instead of drawing a grey placeholder. Chart parts are loaded through the slide, layout and master relationship cascade, their colours resolve against the deck theme, and the plot streams into slide primitives with an accessible label. Data labels, axis titles and per-point colours draw, and an `ofPie` group now plots as a pie rather than as columns.
- 34541ae: PPTX decks now save with edits included, across every surface. The engine diffs the live CRDT state against a freshly seeded copy of the source package and writes back only what changed: untouched slides keep their exact source part bytes, edited slides are patched at the XML level so unmodeled markup — transitions, timing, unknown attributes — survives, and inserted or deleted slides rewrite `presentation.xml`, its relationships, and `[Content_Types].xml`. `Presentation::save()` in `betteroffice-pptx` no longer discards edits, `PresentationHandle.save()` returns the bytes on the npm core, `PptxEditor` gains a save toolbar button, Ctrl/Cmd+S, `onSave` and `fileName` props, and `save` on its `onReady` api, and the Python binding's `save`/`save_path` serialize edited decks instead of raising — `UnsupportedWriteError` is gone.

  Inside an edited paragraph, untouched runs keep their exact source markup; an edit contained in a single source run is rebuilt onto that run's properties, so hyperlinks, strikethrough, and spacing survive it. An edit spanning several source runs rewrites the span from the modeled styling — hyperlink and field bindings inside that span do not survive, which is the known write-back limitation.

- 6c7e94a: A deck snapshot persisted by the previous release opens again. Charts made the stored package a version 2 document, and the version check demanded an exact match, so every version 1 snapshot — every presentation a collaborator had already edited and saved — came back as `unsupported deck schema version` and could not be reopened.

  `open_from_update` now migrates instead of refusing. A version 1 document hydrates, its stored package is read back and rewritten in the current shape, and the document is stamped version 2, so the next snapshot the session writes is a version 2 one and the upgrade happens once. Nothing else in the document changes: the slide order, slide, shape and story containers were already identical between the two versions, and the only difference was the chart list the stored package gained. That list is optional when reading, so a package written before charts existed loads with none rather than failing on a missing field. Two clients opening the same old snapshot write the same migration and converge.

  A version this build does not know — a document from a newer release, or one whose version is missing or nonsense — is still rejected, and still reported before the stored package is parsed so the version is the error the caller sees.

- Updated dependencies [b962e66]
- Updated dependencies [1b6a249]
- Updated dependencies [6947366]
- Updated dependencies [34541ae]
- Updated dependencies [6c7e94a]
  - @betteroffice/pptx@0.0.4
  - @betteroffice/pptx-i18n@0.0.4

## 0.0.3

### Patch Changes

- 5212690: Google Slides-style editor toolbar for the PPTX editor: new-slide split button
  with layout picker, undo/redo, zoom, select and text-box tools, and contextual
  text formatting that also applies to whole shapes on selection. Text formatting
  now spans paragraph boundaries as a single undoable operation, double/triple
  click select word/paragraph, and roundRect corners render circular per the
  OOXML adj value instead of stretching with the shape.
- c134b2f: Collaborative presence: remote collaborators' shape selections render as colored outlines with name flags, with toolbar avatar chips and filmstrip dots showing which slide each peer is viewing.
- b87185f: Shape insertion and styling: a Slides-style shape picker inserts preset
  geometries (rectangles, ellipse, polygons, stars, arrows, chevron) by click
  or drag, and selected shapes get contextual fill, border color, border width,
  and corner-radius controls backed by new undoable, collaboration-native
  addShape/setShapeFill/setShapeStroke/setShapeAdjust engine operations.
- Updated dependencies [5212690]
- Updated dependencies [c134b2f]
- Updated dependencies [b87185f]
  - @betteroffice/pptx@0.0.3
  - @betteroffice/pptx-i18n@0.0.3

## 0.0.2

### Patch Changes

- 64e5940: Add pointer-based shape movement and text range selection to the PPTX editor.
- 69d62f1: Refine the XLSX and PPTX editor toolbars with compact DOCX-style control rails,
  grouped icon actions, and responsive value fields.
  - @betteroffice/pptx@0.0.2
  - @betteroffice/pptx-i18n@0.0.2
