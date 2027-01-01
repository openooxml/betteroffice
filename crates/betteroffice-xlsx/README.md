# betteroffice-xlsx

Open, edit, calculate, render, and save XLSX workbooks from native Rust. Sheet
state lives in Yrs and is materialized eagerly into the calculation, rendering,
and OOXML pipelines.

```rust
use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, PngTarget, RenderOptions, SheetId, Workbook,
};

let mut workbook = Workbook::open_recalculated(
    &xlsx_bytes,
    CalculationOptions::default(),
)?;

workbook.edit_cell(
    SheetId(0),
    CellRef::parse_a1("A1").unwrap(),
    "42",
    CalculationOptions::default(),
)?;

let png = workbook.render_png(
    PngTarget::Range { sheet: SheetId(0), range: CellRange::parse_a1("A1:B2").unwrap() },
    &RenderOptions::default(),
)?;
let saved = workbook.save()?;
```

PNG rendering is enabled by default. Set `default-features = false` to omit
raster support. `PngTarget::Viewport { sheet, viewport }` renders a pixel window;
`PngTarget::Range { sheet, range }` renders a cell range.
`PngTarget::UsedRange { sheet }` delegates to `render_sheet` with the same options,
framing the sheet's used range at call time by default. Sheet indexes are zero-based
and `RenderOptions::default()` uses scale 1.0 for all forms.

Saving preserves the source package: parts and sheets an edit did not touch are
copied through byte for byte, and only what changed is reserialized.

Releases are versioned with Changesets. The API can change between minor versions; every change
is listed in the changelog, and deprecations are announced before removal.

## PDF export

Enable the optional `pdf` feature — it paints through `betteroffice-xlsx-pdf` and does not require the `raster` feature, so it builds for wasm — and call
`workbook.export_pdf(&PdfOptions::default())?` to print visible worksheets with
content. Use `sheets([SheetId(0)])` to select sheets in workbook order and
`include_hidden(true)` to allow hidden sheets. Supply `file_name`, `date` and
`time` for header and footer fields that otherwise print as empty strings.
`title` and `author` set PDF metadata. `max_bytes` caps output size and
`max_pages` can lower the 5,000-page limit. Exceeding either returns an error.

`PdfExport` contains `bytes`, `warnings` and `page_sources`: for each page, its
sheet ID and its zero-based page number within that sheet. Unsupported print
settings produce one warning per setting on the sheet's first PDF page.
Undecodable pictures are skipped with a warning.

## Edit batches

`read_cells` and `find_text` return cells with the session version they were
read at. `apply_edits` resolves every step of an `EditRequest` against its
`expect_version` and commits them as one recalculated change and one undo step,
publishing the update only after recalculation, or returns an `EditRefusal`
with the workbook, history and proposals untouched. `validate_edits` stages and
rehearses the same batch without adopting it. Steps set cell inputs, formulas,
number formats and style patches. The request and outcome types serialize to
the JSON the JavaScript and Python bindings share; `read_cells_json`,
`find_text_json`, `validate_edits_json` and `apply_edits_json` are those
bindings' entry points, refusing requests over `MAX_REQUEST_BYTES` and results over
`MAX_RESPONSE_BYTES` with `limit-exceeded`. A `recalculate_all` that changes
values, or what a structured export reports about results, moves `version()` and
notifies observers with an empty `UpdateOrigin::Recalculation` event, which
carries no update for peers.

## Structured export

`export_structured` reads the committed workbook, with the version it was read
at, as sparse cells (value, formula, display text, number format, merge
membership), merges, tables, hyperlinks, hidden spans, drawing placeholders and
defined names, anchored by sheet id, index and name and A1; a cell or range
anchor's sheet id and A1 are its edit-batch `RangeTarget`. It never
recalculates: formula results are the stored values, flagged `missing`,
`uncertain`, `cycle` or `limited` where the workbook knows, and one version
with one set of options always exports the same content. Hidden sheets, rows,
columns and names are opt-in, and a sheet without source visibility (from
`from_model`, or a replica's peers) counts as hidden unless it was added in this
session; omissions are diagnostics. Reading the retained package is budgeted,
and a part past a parser cap or the budget truncates the export. For structured
export, `max_cells` and `max_bytes` stop at a complete record with `truncated`.
The export's `max_cells` limit on stored cells can also stop Markdown before later sheets.
`export_markdown` reads only the cells its grids can show. The smaller supplied
`max_bytes` limit applies to the UTF-8 bytes of the returned Markdown, including
anchor markers, escaped text and links. Markers are on by default. Set
`XlsxMarkdownOptions::block_markers` to `Some(false)` to omit the comments
and leave `anchors` empty. Links can point only to `http`,
`https` and `mailto` destinations.
`export_xlsx_structured`, `export_xlsx_markdown` and `render_xlsx_markdown`
work from bytes (opened for reading, never recalculated) or content without a
session.

## Collaboration

Every replica needs an explicit client ID, assigned by the host. Yrs cannot
detect a duplicate once two replicas have started authoring. Exchange a state
vector, encode the missing v1 update, apply it on the peer:

```rust
use betteroffice_xlsx::{CalculationOptions, Workbook};

let mut left = Workbook::open_collaborative(&xlsx_bytes, 101)?;
let mut right = Workbook::open_collaborative(&xlsx_bytes, 202)?;

let update = left.encode_diff_v1(&right.encode_state_vector_v1())?;
right.apply_update_v1(&update, CalculationOptions::default())?;
```

Incoming updates cap at 64 MiB, state vectors at 65,536 client entries, and
4,096 unresolved updates. Updates stage on a separate Yrs document before they
can touch the live workbook. Sheet and nested shared maps are frozen by logical
identity, so replacing one is rejected even when its visible contents match. The
one structural change accepted is a sheet joining or leaving the end of the
workbook; undoing and redoing an added sheet replaces its map.

Only the schema this library emits is accepted. Use authenticated,
authorized transports: the byte and collection limits reduce resource exposure,
they do not make hostile Yrs `Any` payloads safe.

Cell formats live in a content-addressed `xlsx:cell-formats` map that per-sheet
style maps reference by key, so concurrent style creation does not depend on
local style-table indices. Undo and redo track local user-origin transactions.

## Charts

A classic `c:chartSpace` reached from a worksheet or chartsheet drawing is
modelled: every `c:f` reference, the `c:numCache` and `c:strCache` beside it,
and the `xdr:` anchor that pins it. Structural edits move all three together, or
are refused.

A chart on a sheet is a frame, addressed by the drawing part and the anchor
index within it (`ChartRegion::id`, what `move_chart` and `Op::SetChartAnchor`
take). Two anchors may point at one chart part, so the part names no single
frame; each frame hit-tests, moves and saves as itself. An index names a
position, not an object, so `Op::SetChartAnchor` is a compare-and-set: it
carries the chart part and the anchor the frame held when the op was recorded,
and a replay onto a drawing another editor has since added to, reordered or
thinned is refused as `Error::ChartFrameShifted` rather than landing on
whichever frame now sits at that index.

A chart part is refused, and with it every rename, sheet removal and row or
column edit on the workbook, when it is a ChartEx (`cx:chartSpace`) part, when
no sheet claims it, when it carries a pivot source, an external data cache, a
reference outside the chart namespace or a `sqref` extension reference, or when
a cache sits beside a reference this crate cannot resolve: a defined name, a
union, an external book, an area spanning two dimensions, or a multi-level
category cache. Part types are resolved the way OPC resolves them, an
`Override` first and the `Default` for the extension after, so a chart typed by
extension alone is found too.

A moved reference's cache is rebuilt from its new cells. A save is refused,
naming the chart part and series, when a moved reference names a sheet the
workbook does not hold, when a string cache covers cells that are not text,
when a cache would hold more points than a chart can carry, or when the cache
carries content this crate does not model, such as an `extLst` or a per-point
`formatCode`. A cache that cannot be rebuilt is kept byte for byte instead when
its moved reference's cells still read what its old cells read, as after rows
or columns inserted or deleted outside it.

Charts retain their source package. A model carrying charts with no source
package is refused, as is a chart that appeared on or vanished from a sheet
between open and save, and an anchor change beyond the row and column a save
writes back.

## Capabilities

Standalone and collaborative workbooks support cell content, formatting, row
heights, column widths, edit batches, structured export and proposals.
Collaborative replicas exchange Yrs updates and track local user edits for undo,
and can merge cells, freeze panes, edit defined names, add and remove conditional
formats, set and clear auto filters, and add sheets at the end of the workbook.
Standalone workbooks additionally support the other structural edits and remap
chart references and anchors.

Part of [BetterOffice](https://betteroffice.dev). Apache-2.0.
