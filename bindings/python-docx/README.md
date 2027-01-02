# betteroffice-docx

Read, edit, lay out, and rasterize DOCX documents from Python. `python-docx`
reads a document and writes one back; this also *paginates* it (page boxes, a
display list, PNG pages) because the Rust
[BetterOffice](https://betteroffice.dev) DOCX core is compiled into the wheel:
no Word, no LibreOffice subprocess, no COM.

```bash
pip install betteroffice-docx
```

The distribution is hyphenated, the module is not: `import betteroffice_docx`.

## Read a document

```python
from betteroffice_docx import Document

document = Document.open_path("report.docx")

print(document.structure())          # Structure(body_paragraphs=42, body_tables=3, sections=2)
for paragraph in document:
    print(paragraph.id, paragraph.style, repr(paragraph.text))

for table in document.tables():
    for row in table.rows:
        print([cell.text for cell in row.cells])
```

`paragraphs()` walks the body in document order and descends into table cells
and content controls, so a cell paragraph is reachable both ways.
`document[key]` and `document.paragraph(key)` take either a `w14:paraId` or a
body index. Everything a read returns is a value, not a live view. Read again
after an edit.

Page geometry is in twips (1440 to the inch). The module exports
`TWIPS_PER_INCH` and `TWIPS_PER_POINT`.

```python
section = document.sections()[0]
print(section.page_width, section.page_height, section.margin_left)
print(document.headers()[0].text)
```

## Edit text

```python
edit = document.replace_text("11111111", "Edited from Python")
print(edit.para_id, edit.start, edit.end)

document.save_path("report-edited.docx")
```

`replace_paragraph_text(para_id, text)` is an alias of `replace_text`.
`replace_text` rewrites one paragraph and keeps its style, alignment, and the
run formatting it already had. The engine rebuilds the paragraph from a single
run, so a paragraph that mixes runs (half bold, a hyperlink, a field) raises
`UnsupportedEditError` rather than flattening the formatting you did not ask it
to touch. An unknown `w14:paraId` raises `KeyError`.

`replace_text` uses non-`None` entries from `paragraph_ids`. Repeated IDs
receive fresh identities that are saved after editing.

## Write

`save()` serializes the edited model; reopening it returns the edited text.

```python
document = Document.open_path("report.docx")
document.replace_text(document.paragraph_ids[0], "New first line")
print(Document.open(document.save()).paragraph(0).text)
```

Saving is deterministic. The engine has no clock, so timestamps come from
`document.timestamp` (the epoch until you set one), and the same input plus the
same edits produce the same bytes. `save(now=..., update_modified_date=True,
modified_by=...)` overrides that for one call.

Saving rebuilds the ZIP container and preserves untouched retained parts.

## Export structured content

```python
content = document.export_structured(revision_view="accepted", stories=["body", "comments"])
for block in content["stories"][0]["blocks"]:
    print(block["kind"], block["anchor"])

markdown = document.export_markdown(revision_view="markup")
print(markdown["markdown"])
```

`export_structured` returns plain dicts in the same camelCase schema the
JavaScript and Rust APIs produce: ordered stories of paragraphs, headings, list
items, tables and content controls, each with the location it was read from, and
`diagnostics` for everything omitted or not represented. `revision_view` is
required (`accepted`, `original`, or `markup`); only the body is exported unless
`stories` selects `headers`, `footers`, `footnotes`, `endnotes` or `comments`.
Fields export cached results; images export alt text and relationship metadata;
equations export LaTeX.
Only direct Markdown export includes the text of text boxes and the state
of empty checkbox and drop-down fields and empty checkbox controls.
`max_blocks` and `max_bytes` stop the export at a whole block, or at a whole row
of a table, and set `truncated`; `max_bytes` counts the compact JSON of a
structured export and the text of a Markdown export. `export_markdown` and
`render_docx_markdown(content)` add a `<!-- docx-export:N -->` marker per block,
mapped to its anchor in `anchors`. Pass `block_markers=False` to either to omit
the markers and return an empty `anchors` list; neighbouring lists then alternate
their signs (`-` and `*`, `1.` and `1)`).
Content with no location of its own is anchored
`{"kind": "unlocated", "story": ..., "reason": ...}`, never as a paragraph.

## List content controls

```python
for control in document.list_content_controls()["controls"]:
    print(control["tag"], control["controlType"], control["value"])

matches = document.find_content_controls({"kind": "tag", "tag": "customer.name"})
```

Controls come in document order with the same camelCase fields the JavaScript and
Rust APIs produce: the control's id, `w:id`, type, tag, alias, lock and
placeholder state, whether it is data-bound, its placement, anchor, parent,
current `value` and effective lock. `stories` defaults to every category, and
`max_controls` or `max_bytes` refuse with `ExportError` rather than returning a
partial list. Tags, aliases and `ooxmlId`s match exactly.

## Lay a document out

Layout is a two-stage contract. Something else measures text (the browser, or
`ooxml-text`), and the engine paginates the measured blocks and compiles them
into a display list:

```python
layout = document.layout(open("layout-input.json").read())
print(len(layout), layout.pages)
layout.write("layout.json")

pages = layout.display_list
print(len(pages), pages.primitives)
```

`layout()` takes the envelope as a `dict` or as a JSON string, and returns the
page boxes (`layout.json`, `layout.to_dict()`) beside the display list that
paints them.

## Read by page

`read_pages(start=0, limit=None)` tells what stands on each page, with the page
breaks of `render_png`, and draws nothing:

```python
pages = document.read_pages()
print(pages.page_count)
for page in pages:
    print(page.index, page.text)
    for table in page.tables:
        print([[cell.text for cell in row.cells] for row in table.rows])
    for chart in page.charts:
        print(chart.title, chart.categories, [(s.name, s.values) for s in chart.series])
```

`start` is zero-based; `limit=None` reads to the end. Every call lays the whole
document out once, so read the pages you need in one call. The layout releases
the GIL.

A font that is neither bundled nor registered is measured with another one, which
can move page breaks. Each call then gives one `RuntimeWarning` that names the
missing fonts; `register_font` adds them. Symbol and maths fonts, such as Symbol,
Wingdings and Cambria Math, are not named.

A paragraph or table row that runs over a page break is read on each page with
the lines that stand there. Text deleted with tracked changes is left out and
inserted text is in. `page.header`, `page.footer` and `page.notes` are separate
from `page.text`. Edits are read without saving first.

Chart values are the numbers cached in the file, with `number_format` beside
them. `omitted_series` and `omitted_points` count what a chart past the reader's
limits (64 plots, 1,024 series, 100,000 points a series, 200,000 a chart)
leaves out. An equation reads as its characters, without its structure.

## Rasterize

Text renders with the bundled fonts, which the package installs as the
`betteroffice-fonts-latin`, `-intl` and `-cjk` wheels and reads from disk
(Carlito stands in for Calibri, for example):

```python
png = document.render_png({"page": 0}, scale=1.0)
png.write("page-0.png")
print(len(png), png.skipped_images)
```

`render_png` accepts a `PngTarget` dictionary. For an existing layout, use
`document.render_display_list_png(layout.display_list, 0)`.

`register_font` adds a family or replaces a bundled one:

```python
from pathlib import Path

document.register_font("Brand Sans", Path("BrandSans-Regular.ttf").read_bytes())
```

Without the font wheels (installed with `--no-deps`), text whose family has no
registered face raises `RenderError` naming the chain it wanted
(``missing font chain for `calibri|0|0` ``).

`png.skipped_images` counts unresolved references, and `png.skipped_effects` maps each effect kind the renderer could not draw yet (for example `text.textOutline`) to how often it was left out. Register image bytes under
the relationship ID and owning part:

```python
document.register_image(
    "rId9", Path("header.png").read_bytes(), scope="header_footer", part="rId7"
)
```

Images the display list already carries as `data:` URLs need no registration.
A page past `MAX_PIXMAP_DIM` per side or `MAX_PIXMAP_PIXELS` in area is refused
before any surface is allocated.

## Compared with python-docx

| | `python-docx` | `betteroffice-docx` |
| --- | --- | --- |
| Read paragraphs, tables, sections | yes | yes |
| Write text back to a file | yes | yes, single-run paragraphs |
| Paginate (page boxes, display list) | no | yes |
| Rasterize pages to PNG | no | yes |
| Engine | pure Python | Rust, compiled |

`python-docx` is a far broader authoring library. If what you need is
pagination, page images, or an engine that reads what Word actually wrote, that
is the gap this fills.

## API

| | |
| --- | --- |
| `Document.open(data)` / `open_path(path)` | open from bytes or a path |
| `document.structure()` | paragraph, table, section, and note counts |
| `document.paragraphs()` / `tables()` / `sections()` | body content |
| `document.headers()` / `footers()` | header and footer stories |
| `document[key]` / `document.paragraph(key)` | one paragraph by ID or index |
| `document.paragraph_ids` / `text` | body IDs, and the whole text |
| `document.warnings` / `template_variables` | what the parser found |
| `document.replace_text(para_id, text)` | rewrite one paragraph |
| `document.replace_text_at(index, text)` | rewrite one paragraph by index, ID or not |
| `document.export_structured(...)` / `export_markdown(...)` | read-only structured content or Markdown |
| `document.list_content_controls(...)` / `find_content_controls(query)` | the document's content controls |
| `render_docx_markdown(content)` | render exported content as Markdown including hidden text, which `export_markdown` leaves out |
| `document.author` / `origin` / `timestamp` | how an edit is attributed and stamped |
| `document.layout(input)` | paginate a measured envelope |
| `document.read_pages(start=0, limit=None)` | read text, tables, pictures and chart values by page |
| `document.register_font` / `register_image` | raster resources |
| `document.render_png(target, *, scale=1.0)` | rasterize a zero-based page; from the second picture on, the layout is kept |
| `document.render_display_list_png(display_list, page=0)` | rasterize an existing layout |
| `document.save()` / `save_path(path)` | serialize to DOCX |

Errors raise `DocxError` or a more specific subclass: `ParseError`,
`EditError`, `UnsupportedEditError`, `LayoutError`, `RenderError`,
`ExportError` (export or content-control read options the engine refuses; its `failure` is the refusal
as a dict). An unknown
paragraph ID raises `KeyError`, an out-of-range index `IndexError`, and a bad
argument (an unknown parse limit, an unknown image scope, malformed font bytes)
raises `ValueError`.

Parser bounds can be tightened for untrusted input:

```python
Document.open_path("untrusted.docx", limits={"max_paragraphs": 5_000, "max_tables": 500})
```

An unknown limit name raises `ValueError` rather than being ignored.

## Threads

A `Document` is not pinned to a thread: the engine's document type is `Send` and
`Sync`, so opening on one thread and dropping on another is fine. Parsing,
layout, rasterization, and saving release the GIL for their duration, so several
documents genuinely proceed in parallel.

## Compatibility

Releases are versioned with Changesets. The API can change between minor versions; every change
is listed in the changelog, and deprecations are announced before removal.

Text replacement preserves
paragraph and run formatting.

Wheels are built for Linux (x86_64, aarch64), macOS (arm64, x86_64), and Windows
(x86_64) against the stable ABI for CPython 3.9 and up.

## Links

- [BetterOffice](https://betteroffice.dev): the project
- [Documentation](https://docs.betteroffice.dev/docs/python)
- [Source](https://github.com/openooxml/betteroffice): `bindings/python-docx`
- [betteroffice-docx on crates.io](https://crates.io/crates/betteroffice-docx): the engine this wraps

Apache-2.0.
