# betteroffice-pptx

Open, inspect, edit, collaborate on, and render PPTX presentations from native
Rust. Parsed PresentationML and Yrs deck state are plain Rust structs; calls do
not cross a JSON or `JsValue` boundary.

```rust
use betteroffice_pptx::{EditCtx, Presentation};

let mut presentation = Presentation::open(&pptx_bytes)?;
let snapshot = presentation.snapshot()?;
let slide = &snapshot.slides[0];
let shape = &slide.shapes[0];

presentation.move_shape(
    &EditCtx::local("example"),
    &slide.id,
    &shape.id,
    914_400,
    914_400,
)?;

presentation.register_font("Inter", false, false, &font_bytes)?;
let rendered = presentation.render_slide(0)?;
let saved = presentation.save()?;
```

PNG rendering is enabled by default. Set `default-features = false` to omit
raster support. Targets use zero-based slide indexes; the default scale is 1.0.

```rust
use betteroffice_pptx::{RenderOptions, PngTarget};

let png = presentation.render_png(PngTarget { slide: 0 }, &RenderOptions::default())?;
```

With the opt-in `pdf` feature, `export_pdf` writes the deck as vector PDF pages
through the shared `betteroffice-ooxml-pdf` writer: one page per slide at the
slide size, with selectable text, embedded fonts, shapes, gradients, pictures
and hyperlinks. `PdfOptions::slides` and `PdfExport::warnings` use zero-based
positions in the edited deck, counting hidden slides. Hidden slides are skipped
unless you call `.include_hidden(true)`. Slides with unknown visibility are exported
with a warning. Reopen the session with its source file to recover visibility.
With the default `raster` feature, PDF export includes picture filters, tiled fills,
and outer shadows on shapes and pictures. `PdfExport::warnings` lists omitted
effects such as text shadows.

```rust
use betteroffice_pptx::PdfOptions;

let pdf = presentation.export_pdf(&PdfOptions::default().slides([0, 2]))?;
std::fs::write("deck.pdf", &pdf.bytes)?;
```

Display lists carry vector geometry, images, shaped text, caret data, and
hit-test metadata. With no registered font face, `render_slide` and `render_png`
fall back to a built-in face and list it (`font_substitutions` for display
lists, `substitutions` on PNGs) unless the policy is `FontPolicy::Strict`.

`read_content`, `find_text`, `validate_edits` and `apply_edits` run
version-checked edit batches: every step resolves against the version the host
read, and the batch commits as one transaction or comes back as an
`EditRefusal` with nothing changed. The request types are the JSON contract of
the JavaScript core.

`export_structured` and `export_markdown` return the committed deck as
structured content or Markdown with the version it was read at;
`export_pptx_structured`, `export_pptx_markdown` and `render_pptx_markdown` do
the same for bytes and for content read earlier. Slides, shapes, stories,
paragraphs, tables and placeholders for unrepresented objects carry session or
snapshot anchors and source provenance, and every omission is a diagnostic.
Text anchors are `PptxAnchor::Range` batch targets.
When a symbol font changes what a reader sees in a text or field run, Markdown
uses `display_text` (`displayText` in JSON) while offsets and edit guards use
the stored `text`.

Markdown includes numbered block comments by default. Set
`PptxMarkdownOptions::block_markers` to `Some(false)` in
`export_markdown_with_options`, `export_pptx_markdown_with_options` or
`render_pptx_markdown` to omit them and leave `anchors` empty. The smaller
supplied `max_bytes` applies, defaulting to 8 MiB.

`pptx-edit` keeps the wasm surface for JavaScript clients. This facade exposes
the same engine operations without its JSON argument and result wrappers.

Releases are versioned with Changesets. The API can change between minor versions; every change
is listed in the changelog, and deprecations are announced before removal.

## Saving

`save` writes Yrs edits back into PresentationML. Parts an edit did not touch
keep their exact source bytes; edited slides, notes, and comment parts are
patched at the XML level, so unmodeled markup (transitions, timing, hyperlinks,
fields, unknown attributes) survives; inserted and removed slides rewrite
`presentation.xml`, its relationships, and `[Content_Types].xml`. Saving
rebuilds the ZIP container.

## Support matrix

| Capability | Native facade |
| --- | --- |
| Presentation, slide, master, layout, shape, text, theme, and media inspection | Yes |
| Yrs slide, shape, and text editing | Yes |
| Version-checked edit batches | Yes |
| Structured JSON and Markdown export with anchors | Yes |
| Yrs v1 state vectors, diffs, updates, undo, and redo | Yes |
| Slide display lists and hit testing | Yes |
| Part-preserving package save | Yes |
| Persist Yrs edits into PresentationML | Yes |

Part of [BetterOffice](https://betteroffice.dev). Apache-2.0.
