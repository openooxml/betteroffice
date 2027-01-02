use crate::{
    CalculationRequest, Cell, CellAddress, CellRef, CellValue, EditOperation, EditRequest,
    EditStep, ProposalEditInput, ProposalRequest, RangeAddress, RangeTarget, UpdateEvent, Viewport,
    WorkbookModel, XlsxExportOptions,
};
use xlsx_model::{CellProvider, CellRange};
use xlsx_ops::{CellState, Op};

use super::*;

fn budgets() -> [SnapshotBudget; 3] {
    [
        SnapshotBudget::new(1, 16 * 1024).unwrap(),
        SnapshotBudget::new(7, 16 * 1024).unwrap(),
        SnapshotBudget::new(usize::MAX, usize::MAX).unwrap(),
    ]
}

fn context() -> CalculationOptions {
    CalculationOptions {
        now_serial: Some(45_001.25),
    }
}

fn source(protected: bool, unpatchable: bool) -> Vec<u8> {
    let workbook = br#"<workbook
        xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <bookViews><workbookView activeTab="1"/></bookViews>
        <sheets><sheet name="Data" sheetId="1" r:id="s1"/>
        <sheet name="Other" sheetId="2" r:id="s2"/>
        <sheet name="Empty" sheetId="3" r:id="s3"/></sheets>
        <definedNames><definedName name="Input">Data!$A$1</definedName>
        <definedName name="Local" localSheetId="0" hidden="1">Data!$A$5</definedName>
        </definedNames></workbook>"#;
    let worksheet = br#"<worksheet
        xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <sheetViews><sheetView workbookViewId="0"><pane ySplit="1"
        topLeftCell="A2" state="frozen"/></sheetView></sheetViews>
        <sheetFormatPr defaultRowHeight="15"/>
        <cols><col min="1" max="1" width="12" customWidth="1" style="0"/></cols>
        <sheetData><row r="1"><c r="A1" s="0"><v>2</v></c>
        <c r="B1" s="1"><f>A1+1</f><v>3</v></c>
        <c r="C1" t="s"><v>0</v></c><c r="D1" t="s"><v>1</v></c>
        <c r="E1"><f>NOW()</f><v>45000</v></c>
        <c r="F1"><f>RAND()</f><v>0.5</v></c>
        <c r="G1"><f t="array" ref="G1:H2">SEQUENCE(2,2)</f><v>1</v></c>
        <c r="H1"><v>2</v></c></row>
        <row r="2"><c r="A2"><v>-0</v></c><c r="B2" s="0"><v>42</v></c>
        <c r="C2" t="inlineStr"><is><t></t></is></c>
        <c r="G2"><v>3</v></c><c r="H2"><v>4</v></c></row>
        <row r="3"><c r="A3"><f>SUM(Items[Qty])+Input</f><v>8</v></c></row>
        <row r="4"><c r="A4" t="inlineStr"><is><t>Qty</t></is></c>
        <c r="B4" t="inlineStr"><is><t>Cost</t></is></c></row>
        <row r="5"><c r="A5"><v>2</v></c><c r="B5"><v>3</v></c></row>
        <row r="6"><c r="A6"><v>4</v></c><c r="B6"><v>5</v></c></row>
        </sheetData><mergeCells count="1"><mergeCell ref="I1:J1"/></mergeCells>
        <drawing r:id="drawing"/><tableParts count="1"><tablePart r:id="table"/>
        </tableParts></worksheet>"#;
    let other = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
        <sheetData><row r="1"><c r="A1"><f>Data!A1+1</f><v>3</v></c></row></sheetData>
        {}</worksheet>"#,
        if protected {
            r#"<sheetProtection sheet="1"/>"#
        } else {
            ""
        }
    );
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
            <Default Extension="rels"
            ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
            <Default Extension="xml" ContentType="application/xml"/>
            <Override PartName="/xl/workbook.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
            <Override PartName="/xl/worksheets/sheet1.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            <Override PartName="/xl/worksheets/sheet2.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            <Override PartName="/xl/worksheets/sheet3.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
            <Override PartName="/xl/styles.xml"
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
            <Override PartName="/xl/sharedStrings.xml"
    ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
            <Override PartName="/xl/tables/table1.xml"
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>
            <Override PartName="/xl/drawings/drawing1.xml"
            ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>
            <Override PartName="/xl/charts/chart1.xml"
            ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
            </Types>"#
                .to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="workbook" Target="xl/workbook.xml"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/>
            </Relationships>"#
                .to_vec(),
        ),
        ("xl/workbook.xml".to_owned(), workbook.to_vec()),
        (
            "xl/_rels/workbook.xml.rels".to_owned(),
            br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="s1" Target="worksheets/sheet1.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/>
            <Relationship Id="s2" Target="worksheets/sheet2.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/>
            <Relationship Id="s3" Target="worksheets/sheet3.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/>
            <Relationship Id="styles" Target="styles.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"/>
            <Relationship Id="strings" Target="sharedStrings.xml"
    Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"/>
            </Relationships>"#
                .to_vec(),
        ),
        ("xl/worksheets/sheet1.xml".to_owned(), worksheet.to_vec()),
        ("xl/worksheets/sheet2.xml".to_owned(), other.into_bytes()),
        (
            "xl/worksheets/sheet3.xml".to_owned(),
            br#"<worksheet
            xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <sheetData/></worksheet>"#
                .to_vec(),
        ),
        (
            "xl/styles.xml".to_owned(),
            br#"<styleSheet
            xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
            <numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>
            <fonts count="1"><font><name val="Arial"/><sz val="11"/></font></fonts>
            <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
            <borders count="1"><border><left/><right/><top/><bottom/></border></borders>
            <cellXfs count="2"><xf fontId="0" fillId="0" borderId="0" numFmtId="0"/>
            <xf fontId="0" fillId="0" borderId="0" numFmtId="164"/></cellXfs>
            <colors><indexedColors><rgbColor rgb="FF123456"/></indexedColors></colors>
            </styleSheet>"#
                .to_vec(),
        ),
        (
            "xl/sharedStrings.xml".to_owned(),
            br#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            count="2" uniqueCount="2"><si><t>duplicate</t></si><si><t>duplicate</t></si></sst>"#
                .to_vec(),
        ),
        (
            "xl/tables/table1.xml".to_owned(),
            br#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
            id="1" name="Items" displayName="Items" ref="A4:B6" headerRowCount="1"
            totalsRowCount="0"><autoFilter ref="A4:B6"/><tableColumns count="2">
            <tableColumn id="1" name="Qty"/><tableColumn id="2" name="Cost"/>
            </tableColumns></table>"#
                .to_vec(),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="drawing" Target="../drawings/drawing1.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"/>
            <Relationship Id="table" Target="../tables/table1.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"/>
            </Relationships>"#
                .to_vec(),
        ),
        (
            "xl/drawings/drawing1.xml".to_owned(),
            br#"<xdr:wsDr
            xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
            xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
            <xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>
            <xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
            <xdr:ext cx="914400" cy="914400"/><xdr:graphicFrame><a:graphic><a:graphicData>
            <c:chart r:id="chart"/></a:graphicData></a:graphic></xdr:graphicFrame>
            <xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#
                .to_vec(),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
            br#"<Relationships
            xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
            <Relationship Id="chart" Target="../charts/chart1.xml"
            Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"/>
            </Relationships>"#
                .to_vec(),
        ),
        (
            "xl/charts/chart1.xml".to_owned(),
            br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
            <c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/><c:order val="0"/>
            <c:cat><c:numRef><c:f>Data!$A$5:$A$6</c:f><c:numCache><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt>
            </c:numCache></c:numRef></c:cat>
            <c:val><c:numRef><c:f>Data!$B$5:$B$6</c:f><c:numCache><c:ptCount val="2"/>
            <c:pt idx="0"><c:v>3</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt>
            </c:numCache></c:numRef></c:val></c:ser></c:barChart></c:plotArea>
            </c:chart></c:chartSpace>"#
                .to_vec(),
        ),
    ];
    if unpatchable {
        parts.push((
            "xl/pivotcache/pivotCacheDefinition1.xml".to_owned(),
            br#"<pivotCacheDefinition><cacheSource>
            <worksheetSource sheet="Data" ref="A1:B6"/>
            </cacheSource></pivotCacheDefinition>"#
                .to_vec(),
        ));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn worker(bytes: &[u8]) -> Workbook {
    Workbook::open_recalculated_with_seed(bytes, context(), Some(123)).unwrap()
}

fn encode(workbook: &Workbook, budget: SnapshotBudget) -> Vec<Vec<u8>> {
    let mut encoder = WorkbookSnapshotEncoder::new(workbook, Some(context()), budget).unwrap();
    let mut chunks = Vec::new();
    while let Some(chunk) = encoder.next(workbook).unwrap() {
        assert!(chunk.len() <= budget.max_bytes());
        chunks.push(chunk);
    }
    assert!(encoder.next(workbook).unwrap().is_none());
    chunks
}

fn completed_builder(chunks: &[Vec<u8>], budget: SnapshotBudget) -> WorkbookSnapshotBuilder {
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in chunks {
        assert!(!builder.push(chunk).unwrap().is_ready());
        builder.advance(budget).unwrap();
    }
    for _ in 0..100_000 {
        if builder.advance(budget).unwrap().is_ready() {
            return builder;
        }
    }
    panic!("snapshot hydration did not complete");
}

fn hydrate(workbook: &Workbook, budget: SnapshotBudget) -> Workbook {
    let chunks = encode(workbook, budget);
    let (peer, received_context) = completed_builder(&chunks, budget)
        .finish()
        .unwrap()
        .into_parts();
    assert_eq!(received_context, Some(context()));
    assert_eq!(peer.proposals().len(), 0);
    assert!(!peer.can_undo());
    assert!(!peer.can_redo());
    peer
}

fn rich_text_source() -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
    for (path, bytes) in &mut parts {
        if path == "xl/sharedStrings.xml" || path == "xl/worksheets/sheet1.xml" {
            *bytes = String::from_utf8(std::mem::take(bytes))
                .unwrap()
                .replace("<t>duplicate</t>", "<r><rPr><b/></rPr><t>duplicate</t></r>")
                .replace(
                    "<is><t></t></is>",
                    "<is><r><rPr><i/></rPr><t>inline</t></r></is>",
                )
                .into_bytes();
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

#[test]
fn snapshot_restores_initial_runs_and_refuses_content_edit_history() {
    let bytes = rich_text_source();
    for budget in budgets() {
        let mut workbook = Workbook::open(&bytes).unwrap();
        let peer = hydrate(&workbook, budget);
        for at in [CellRef::new(0, 2), CellRef::new(1, 2)] {
            let original = workbook.cell_text_runs(SheetId(0), at).unwrap();
            assert_eq!(peer.cell_text_runs(SheetId(0), at).unwrap(), original);
        }
        let at = CellRef::new(0, 2);
        workbook
            .edit_cell(SheetId(0), at, "changed", context())
            .unwrap();
        for undo in [false, true] {
            if undo {
                workbook.undo(context()).unwrap();
                assert_eq!(
                    workbook.model.sheets[0].cell(at).unwrap().value,
                    CellValue::Text {
                        value: "duplicate".into()
                    }
                );
            }
            assert_eq!(workbook.cell_text_runs(SheetId(0), at).is_some(), undo);
            let failure = WorkbookSnapshotEncoder::new(&workbook, None, budget)
                .err()
                .unwrap();
            assert_eq!(failure.to_string(), "snapshot requires an initial workbook");
        }
    }
}

#[test]
fn snapshot_with_adopted_committed_version_restores_without_runs() {
    let bytes = rich_text_source();
    for budget in budgets() {
        let mut workbook = Workbook::open(&bytes).unwrap();
        let version = format!("{}-1", workbook.version_nonce);
        workbook.adopt_peer_version(&version).unwrap();
        assert!(!workbook.edited_since_open);
        assert_eq!(workbook.committed_changes, 1);
        let peer = hydrate(&workbook, budget);
        assert_eq!(peer.version(), workbook.version());
        assert!(peer.invalidated_text_sources.is_none());
        for at in [CellRef::new(0, 2), CellRef::new(1, 2)] {
            assert!(workbook.cell_text_runs(SheetId(0), at).is_some());
            assert!(peer.cell_text_runs(SheetId(0), at).is_none());
        }
        assert!(peer.source_package_is_unmaterialized_for_test());
    }
}

#[test]
fn deferred_snapshot_run_queries_skip_non_strings_and_cells_without_sources() {
    let workbook = Workbook::open(&rich_text_source()).unwrap();
    let mut peer = hydrate(&workbook, budgets()[0]);
    for (sheet, at) in [
        (SheetId(0), CellRef::new(0, 0)),
        (SheetId(0), CellRef::new(0, 1)),
        (SheetId(0), CellRef::new(0, 25)),
        (SheetId(99), CellRef::new(0, 0)),
    ] {
        assert!(peer.cell_text_runs(sheet, at).is_none());
        assert!(peer.source_package_is_unmaterialized_for_test());
    }
    peer.model.shared_strings[0].push('!');
    assert!(
        peer.cell_text_runs(SheetId(0), CellRef::new(0, 2))
            .is_none()
    );
    assert!(peer.source_package_is_unmaterialized_for_test());
    assert_eq!(peer.model.shared_strings[0].pop(), Some('!'));
    peer.edit_cell(SheetId(0), CellRef::new(0, 0), "new", context())
        .unwrap();
    assert!(peer.source_package_is_unmaterialized_for_test());
    assert!(
        peer.cell_text_runs(SheetId(0), CellRef::new(0, 0))
            .is_none()
    );
    assert!(peer.source_package_is_unmaterialized_for_test());
    assert!(
        peer.cell_text_runs(SheetId(0), CellRef::new(0, 2))
            .is_some()
    );
    assert!(!peer.source_package_is_unmaterialized_for_test());
}

fn rich_text_viewport() -> Viewport {
    Viewport {
        x: 0.0,
        y: 0.0,
        width: 600.0,
        height: 400.0,
    }
}

fn paints_runs(command: &crate::DrawCmd) -> bool {
    matches!(command, crate::DrawCmd::Text { runs, .. } if !runs.is_empty())
}

fn calibri_print_metrics() -> crate::PrintMetrics {
    crate::PrintMetrics {
        dpi: 72.0,
        max_digit_width: 6.0,
        default_row_height_pt: 12.0,
        default_column_width: None,
        font_size_pt: 11.0,
        font_family: "Calibri".into(),
        font_ascent: 10.0,
        font_descent: 3.0,
    }
}

fn with_calibri_normal(styles: Vec<u8>) -> Vec<u8> {
    String::from_utf8(styles)
        .unwrap()
        .replace("Arial", "Calibri")
        .replace(
            "<cellXfs",
            r#"<cellStyleXfs count="1"><xf fontId="0"/></cellStyleXfs><cellXfs"#,
        )
        .replace(
            "</cellXfs>",
            r#"</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>"#,
        )
        .into_bytes()
}

#[test]
fn snapshot_print_keeps_main_row_heights_and_leaves_source_deferred() {
    let metrics = calibri_print_metrics();
    let sheet = SheetId(0);
    let range = CellRange::parse_a1("A1:C1").unwrap();
    let png_options = crate::RenderOptions {
        range: Some(range),
        ..Default::default()
    };
    let default_row = CellRange::parse_a1("A8").unwrap();
    for (page_setup, custom_pt, default_pt) in
        [("", 93.0, 11.0), (r#"<pageSetup scale="85"/>"#, 99.0, 12.0)]
    {
        let mut parts = ooxml_opc::unzip_parts(&rich_text_source()).unwrap();
        for (path, bytes) in &mut parts {
            if path == "xl/styles.xml" {
                *bytes = with_calibri_normal(std::mem::take(bytes));
            } else if path == "xl/worksheets/sheet1.xml" {
                *bytes = String::from_utf8(std::mem::take(bytes))
                    .unwrap()
                    .replace(
                        r#"<row r="1">"#,
                        r#"<row r="1" ht="99.95" customHeight="1">"#,
                    )
                    .replace(r#"defaultRowHeight="15""#, r#"defaultRowHeight="12""#)
                    .replace("</worksheet>", &format!("{page_setup}</worksheet>"))
                    .into_bytes();
            }
        }
        let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let peer = hydrate(&workbook, budgets()[0]);
        let parses = crate::snapshot::package::rebuild_count();
        let viewport = rich_text_viewport();
        let screen = peer.display_list_for(sheet, &viewport).unwrap();
        let png = peer
            .range_png_display_list_for(sheet, &png_options)
            .unwrap();
        assert!(!screen.commands.iter().any(paints_runs));
        let ordinary = workbook
            .print_display_list(sheet, range, &metrics, false)
            .unwrap();
        let deferred = peer
            .print_display_list(sheet, range, &metrics, false)
            .unwrap();
        assert_eq!(
            ordinary.height,
            xlsx_render::geometry::row_pt_to_px(custom_pt)
        );
        assert_eq!(deferred.height, xlsx_render::geometry::row_pt_to_px(99.0));
        for (workbook, points) in [(&workbook, default_pt), (&peer, 12.0)] {
            let list = workbook
                .print_display_list(sheet, default_row, &metrics, false)
                .unwrap();
            assert!((list.height - xlsx_render::geometry::row_pt_to_px(points)).abs() < 0.01);
        }
        assert!(!deferred.commands.iter().any(paints_runs));
        assert_eq!(peer.display_list_for(sheet, &viewport).unwrap(), screen);
        assert_eq!(
            peer.range_png_display_list_for(sheet, &png_options)
                .unwrap(),
            png
        );
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert_eq!(crate::snapshot::package::rebuild_count(), parses);
    }
}

fn serialized_without(list: &crate::DisplayList, skipped: &[usize]) -> Vec<u8> {
    let mut list = list.clone();
    list.commands = std::mem::take(&mut list.commands)
        .into_iter()
        .enumerate()
        .filter(|(index, _)| !skipped.contains(index))
        .map(|(_, command)| command)
        .collect();
    serde_json::to_vec(&list).unwrap()
}

#[test]
fn snapshot_restores_saved_sheet_scroll_without_loading_the_worksheet() {
    let frozen = r#"<pane ySplit="1" topLeftCell="D5" state="frozen"/>"#;
    let split = r#"<pane ySplit="1000" topLeftCell="D5" state="split"/>"#;
    for (top_left, pane, address, origin) in [
        ("C40", "", "C40", "A1"),
        ("C40", frozen, "D5", "A2"),
        ("C40", split, "A1", "A1"),
        ("C0", "", "A1", "A1"),
    ] {
        let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        let (_, bytes) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        let xml = String::from_utf8(std::mem::take(bytes)).unwrap();
        *bytes = xml
            .replace(
                concat!(
                    "<sheetView workbookViewId=\"0\"><pane ySplit=\"1\"\n",
                    "        topLeftCell=\"A2\" state=\"frozen\"/></sheetView>",
                ),
                &format!(
                    r#"<sheetView workbookViewId="0" topLeftCell="{top_left}">{pane}</sheetView>"#
                ),
            )
            .into_bytes();
        let workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        let sheet = SheetId(0);
        let target = workbook
            .cell_rect(sheet, CellRef::parse_a1(address).unwrap())
            .unwrap();
        let origin = workbook
            .cell_rect(sheet, CellRef::parse_a1(origin).unwrap())
            .unwrap();
        let mut peer = hydrate(&workbook, budgets()[0]);
        assert!(peer.source_package_is_unmaterialized_for_test());
        let rebuilds = crate::snapshot::package::rebuild_count();
        let info = peer.sheet_info_for(sheet).unwrap();
        assert_eq!(
            (info.initial_scroll_x, info.initial_scroll_y),
            (target.x - origin.x, target.y - origin.y),
            "{top_left} {pane}"
        );
        peer.set_active_sheet(sheet).unwrap();
        assert_eq!(peer.sheet_info().unwrap(), info);
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert_eq!(crate::snapshot::package::rebuild_count(), rebuilds);
    }
}

#[test]
fn snapshot_rich_text_paints_plain_until_the_package_is_parsed_then_with_its_runs() {
    let workbook = Workbook::open(&rich_text_source()).unwrap();
    let viewport = rich_text_viewport();
    for parse_by_save in [false, true] {
        let peer = hydrate(&workbook, budgets()[0]);
        assert!(peer.source_package_is_unmaterialized_for_test());
        let parses = crate::snapshot::package::rebuild_count();
        let plain = peer.display_list_for(SheetId(0), &viewport).unwrap();
        assert_eq!(crate::snapshot::package::rebuild_count(), parses);
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert!(!plain.commands.iter().any(paints_runs));
        let (version, epoch) = (peer.version(), peer.model_epoch);
        if parse_by_save {
            peer.save().unwrap();
        } else {
            assert!(
                peer.cell_text_runs(SheetId(0), CellRef::new(0, 2))
                    .is_some()
            );
        }
        assert_eq!(crate::snapshot::package::rebuild_count(), parses + 1);
        assert!(!peer.source_package_is_unmaterialized_for_test());
        assert_eq!((peer.version(), peer.model_epoch), (version, epoch));
        let painted = peer.display_list_for(SheetId(0), &viewport).unwrap();
        assert_eq!(painted.commands.len(), plain.commands.len());
        let rich: Vec<usize> = painted
            .commands
            .iter()
            .enumerate()
            .filter(|(_, command)| paints_runs(command))
            .map(|(index, _)| index)
            .collect();
        let mut texts: Vec<&str> = rich
            .iter()
            .filter_map(|&index| match &painted.commands[index] {
                crate::DrawCmd::Text { text, .. } => Some(&**text),
                _ => None,
            })
            .collect();
        texts.sort_unstable();
        texts.dedup();
        assert_eq!(texts, ["duplicate", "inline"]);
        assert_eq!(
            serialized_without(&plain, &rich),
            serialized_without(&painted, &rich)
        );
        for &index in &rich {
            let mut command = painted.commands[index].clone();
            if let crate::DrawCmd::Text { runs, .. } = &mut command {
                runs.clear();
            }
            assert_eq!(command, plain.commands[index]);
        }
    }
}

#[test]
fn snapshot_with_adopted_committed_version_paints_plain_after_the_package_is_parsed() {
    let mut workbook = Workbook::open(&rich_text_source()).unwrap();
    let version = format!("{}-1", workbook.version_nonce);
    workbook.adopt_peer_version(&version).unwrap();
    let peer = hydrate(&workbook, budgets()[0]);
    let viewport = rich_text_viewport();
    let plain = peer.display_list_for(SheetId(0), &viewport).unwrap();
    assert!(!plain.commands.iter().any(paints_runs));
    peer.save().unwrap();
    assert!(!peer.source_package_is_unmaterialized_for_test());
    let repainted = peer.display_list_for(SheetId(0), &viewport).unwrap();
    assert_eq!(repainted, plain);
}

#[test]
fn format_facets_bounded_snapshot_and_replay() {
    let expected = serde_json::json!({
        "font": null, "fill": null, "border": null, "num_fmt_id": null,
        "alignment": {
            "h": "Distributed", "v": null, "wrap_text": false, "shrink_to_fit": false,
            "text_rotation": 255, "indent": 4, "relative_indent": -2,
            "justify_last_line": true, "reading_order": 2
        },
        "protection": {"locked": false, "hidden": true},
        "xf_id": 1, "quote_prefix": true, "pivot_button": true
    });
    let xf = serde_json::from_value(expected.clone()).unwrap();
    let mut model = WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..Default::default()
    };
    model.styles.cell_xfs.push(xf);
    let at = CellRef::new(0, 0);
    let range = CellRange::new(at, at);
    model.sheets[0].set_cell(
        at,
        Cell {
            style: Some(0),
            value: CellValue::Number { value: 7.0 },
            ..Default::default()
        },
    );
    let patches = [
        crate::StylePatch {
            bold: Some(true),
            ..Default::default()
        },
        crate::StylePatch {
            italic: Some(true),
            ..Default::default()
        },
    ];
    for budget in budgets() {
        let mut worker = Workbook::from_model(model.clone()).unwrap();
        let mut peer = hydrate(&worker, budget);
        assert_eq!(
            serde_json::to_value(&peer.model().styles.cell_xfs[0]).unwrap(),
            expected
        );
        for (step, patch) in patches.iter().enumerate() {
            for workbook in [&mut worker, &mut peer] {
                workbook
                    .patch_range_style(SheetId(0), range, patch.clone(), context())
                    .unwrap();
            }
            assert_edited_identity(&worker, &peer);
            for workbook in [&worker, &peer] {
                let style = workbook.model().sheets[0].cell(at).unwrap().style;
                let format =
                    serde_json::to_value(workbook.model().styles.cell_format(style)).unwrap();
                assert_eq!(format["font"]["bold"], true);
                assert_eq!(format["font"]["italic"], step == 1);
                assert_eq!(format["protection"], expected["protection"]);
                assert_eq!(format["alignment"], expected["alignment"]);
                assert_eq!(format["xfId"], expected["xf_id"]);
                assert_eq!(format["quotePrefix"], expected["quote_prefix"]);
                assert_eq!(format["pivotButton"], expected["pivot_button"]);
            }
        }
    }
}

fn canonical_model(model: &WorkbookModel) -> Vec<Vec<u8>> {
    let budget = SnapshotBudget::new(1, usize::MAX).unwrap();
    let mut encoder = ModelSnapshotEncoder::new();
    let mut chunks = Vec::new();
    while let Some(chunk) = encoder.next(model, budget).unwrap() {
        chunks.push(chunk);
    }
    chunks
}

fn canonical_base(workbook: &Workbook) -> Vec<Vec<u8>> {
    let budget = SnapshotBudget::new(1, usize::MAX).unwrap();
    let mut encoder = AuthoritySnapshotEncoder::new(workbook.authority_for_test(), budget).unwrap();
    let mut chunks = Vec::new();
    while let Some(chunk) = encoder.next(budget).unwrap() {
        if unframe(&chunk).unwrap().0 == ChunkKind::AuthorityBase {
            chunks.push(chunk);
        }
    }
    chunks
}

fn canonical_preserved(workbook: &Workbook) -> Result<Vec<Vec<u8>>, String> {
    let budget = SnapshotBudget::new(1, usize::MAX).unwrap();
    let mut encoder = PreservedSnapshotEncoder::new();
    let mut chunks = Vec::new();
    while let Some(chunk) = encoder
        .next(&workbook.preserved, budget)
        .map_err(|error| error.to_string())?
    {
        chunks.push(chunk);
    }
    Ok(chunks)
}

fn assert_current_identity(worker: &Workbook, peer: &Workbook) {
    assert_eq!(
        canonical_model(worker.model()),
        canonical_model(peer.model())
    );
    assert_eq!(canonical_base(worker), canonical_base(peer));
    let reindexed = worker
        .preserved
        .axes
        .iter()
        .flatten()
        .any(|axes| !axes.rows.is_identity() || !axes.cols.is_identity());
    if reindexed {
        for workbook in [worker, peer] {
            assert_eq!(
                canonical_preserved(workbook).unwrap_err(),
                "snapshot preservation axes are not identity"
            );
        }
    } else {
        assert_eq!(
            canonical_preserved(worker).unwrap(),
            canonical_preserved(peer).unwrap()
        );
    }
    assert_eq!(worker.preserved.origins, peer.preserved.origins);
    assert_eq!(
        worker.preserved.shared_string_cells,
        peer.preserved.shared_string_cells
    );
    assert_eq!(worker.preserved.axes, peer.preserved.axes);
    assert_eq!(worker.preserved.created, peer.preserved.created);
    assert_eq!(
        worker
            .source_container
            .as_ref()
            .map(SourceContainer::as_bytes),
        peer.source_container
            .as_ref()
            .map(SourceContainer::as_bytes),
    );
    let facts = |slot: &Option<PackageSlot>| {
        slot.as_ref().map(|slot| match slot {
            PackageSlot::Present(package) => xlsx_parse::PackageFacts::from_package(package),
            PackageSlot::Deferred { facts, .. } => facts.clone(),
        })
    };
    assert_eq!(facts(&worker.source_package), facts(&peer.source_package));
    assert_eq!(worker.active_sheet, peer.active_sheet);
    assert_eq!(worker.rand_seed, peer.rand_seed);
    assert_eq!(worker.model_epoch, peer.model_epoch);
    assert_eq!(worker.version(), peer.version());
    assert_eq!(worker.last_calculation(), peer.last_calculation());
    assert_eq!(worker.edited_since_open, peer.edited_since_open);
    assert_eq!(worker.recalculated_since_open, peer.recalculated_since_open);
    assert_eq!(
        worker.moved_references_since_open,
        peer.moved_references_since_open
    );
    assert_eq!(worker.opened_anchors, peer.opened_anchors);
    assert_eq!(worker.graph.is_some(), peer.graph.is_some());
    assert_eq!(
        worker.encode_state_vector_v1(),
        peer.encode_state_vector_v1()
    );
    assert!(peer.pending_remote_updates.is_empty());
    assert!(!peer.authority_for_test().has_pending_updates());
}

fn assert_step_budget(budget: SnapshotBudget) -> crate::snapshot::step::StepWork {
    let work = crate::snapshot::step::current();
    assert!(work.records <= budget.max_records(), "{work:?}");
    assert!(work.bytes <= budget.max_bytes(), "{work:?}");
    work
}

fn initial_string_workbook(count: usize) -> Workbook {
    Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        shared_strings: (0..count)
            .map(|index| char::from(b'a' + index as u8).to_string().repeat(2_048))
            .collect(),
        ..WorkbookModel::default()
    })
    .unwrap()
}

#[test]
fn snapshot_pending_singleton_string_survives_a_larger_allowance() {
    let worker = initial_string_workbook(2);
    let small = SnapshotBudget::new(1, 1024).unwrap();
    let large = SnapshotBudget::new(1, 4096).unwrap();
    let chunks = encode(&worker, small);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
        assert_step_budget(small);
    }
    let mut pending = None;
    for _ in 0..200_000 {
        let progress = builder.advance(small).unwrap();
        assert_step_budget(small);
        assert!(!progress.is_ready());
        pending = builder
            .model
            .as_ref()
            .and_then(|model| model.pending_string_record());
        if pending.is_some() {
            let chunk = builder.queue.front().unwrap();
            assert_eq!(chunk[0], crate::snapshot::wire::FORMAT_VERSION);
            let (kind, ordinal, payload) = unframe(chunk).unwrap();
            assert_eq!(kind, ChunkKind::Model);
            assert_eq!(pending, Some((ordinal, 0)));
            let mut reader = Reader::new(payload);
            assert_eq!(reader.u8().unwrap(), 2);
            assert_eq!(reader.str().unwrap(), worker.model().shared_strings[0]);
            reader.finish().unwrap();
            break;
        }
    }
    let pending = pending.expect("first singleton string did not enter pending decoding");
    let mut completed = false;
    for _ in 0..16 {
        assert!(!builder.advance(large).unwrap().is_ready());
        assert_step_budget(large);
        if builder.model.as_ref().unwrap().pending_string_record() != Some(pending) {
            completed = true;
            break;
        }
    }
    assert!(completed);
    assert!(
        builder
            .model
            .as_ref()
            .unwrap()
            .pending_string_record()
            .is_none()
    );
    let mut ready = false;
    let mut second_pending = false;
    for _ in 0..200_000 {
        ready = builder.advance(small).unwrap().is_ready();
        assert_step_budget(small);
        second_pending |= builder
            .model
            .as_ref()
            .and_then(|model| model.pending_string_record())
            .is_some_and(|record| record != pending);
        if ready {
            break;
        }
    }
    assert!(second_pending);
    assert!(ready);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.authority_for_test().encode_state_as_update_v1(),
        peer.authority_for_test().encode_state_as_update_v1()
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
fn snapshot_singleton_strings_survive_alternating_allowances() {
    let worker = initial_string_workbook(6);
    let small = SnapshotBudget::new(1, 1024).unwrap();
    let large = SnapshotBudget::new(1, 4096).unwrap();
    let chunks = encode(&worker, small);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
        assert_step_budget(small);
    }
    let mut pending = std::collections::BTreeSet::new();
    let mut ready = false;
    // One record per advance and 2,048 > 1,024 guarantee pending decoding while copies and
    // migrations use the small allowance; switch only once the string is pending.
    for _ in 0..200_000 {
        let budget = if builder
            .model
            .as_ref()
            .and_then(|model| model.pending_string_record())
            .is_some()
        {
            large
        } else {
            small
        };
        ready = builder.advance(budget).unwrap().is_ready();
        assert_step_budget(budget);
        if let Some(record) = builder
            .model
            .as_ref()
            .and_then(|model| model.pending_string_record())
        {
            pending.insert(record);
        }
        if ready {
            break;
        }
    }
    assert!(
        pending.len() >= 3,
        "too few strings entered pending decoding: {pending:?}"
    );
    assert!(ready);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.authority_for_test().encode_state_as_update_v1(),
        peer.authority_for_test().encode_state_as_update_v1()
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
#[cfg(target_pointer_width = "64")]
fn snapshot_empty_workbook_refuses_small_authority_scaffolding_and_retries() {
    let worker = initial_string_workbook(0);
    let small = SnapshotBudget::new(1, size_of::<xlsx_model::Sheet>().max(512)).unwrap();
    let chunks = encode(&worker, small);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
        assert_step_budget(small);
    }
    let mut refused = false;
    for _ in 0..256 {
        let result = builder.advance(small);
        assert_step_budget(small);
        match result {
            Ok(progress) => assert!(!progress.is_ready()),
            Err(failure) => {
                assert_eq!(
                    failure.to_string(),
                    "snapshot authority exceeds advance byte budget"
                );
                refused = true;
                break;
            }
        }
    }
    assert!(refused, "snapshot authority scaffolding remained pending");
    assert_eq!(
        builder.advance(small).unwrap_err().to_string(),
        "snapshot authority exceeds advance byte budget"
    );
    assert_eq!(assert_step_budget(small).records, 0);
    let larger = SnapshotBudget::new(1, 1024).unwrap();
    let mut ready = false;
    for _ in 0..200_000 {
        ready = builder.advance(larger).unwrap().is_ready();
        assert_step_budget(larger);
        if ready {
            break;
        }
    }
    assert!(ready);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.authority_for_test().encode_state_as_update_v1(),
        peer.authority_for_test().encode_state_as_update_v1()
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
fn snapshot_packed_cells_drain_within_step_budget() {
    let cells = 2_048usize;
    let mut sheet = crate::Sheet::new("Data");
    for index in 0..cells {
        sheet.set_cell(
            CellRef::new((index / 20) as u32, (index % 20) as u32),
            Cell {
                value: CellValue::Number {
                    value: index as f64,
                },
                ..Cell::default()
            },
        );
    }
    let worker = Workbook::from_parts(
        WorkbookModel {
            sheets: vec![sheet],
            ..WorkbookModel::default()
        },
        None,
        SheetId(0),
        false,
        None,
    )
    .unwrap();
    let transport = SnapshotBudget::new(256, 16_384).unwrap();
    let chunks = encode(&worker, transport);
    let packed = decoded_snapshot(&chunks)
        .into_iter()
        .filter(|(kind, _, _)| *kind == ChunkKind::Cells)
        .map(|(_, _, payload)| {
            let mut reader = Reader::new(&payload);
            reader.var_usize().unwrap();
            reader.var_u32().unwrap();
            reader.var_u32().unwrap();
            reader.var_usize().unwrap()
        })
        .collect::<Vec<_>>();
    assert!(packed.iter().any(|count| *count > 1));
    assert!(packed.iter().all(|count| *count <= 64));
    assert_eq!(packed.iter().sum::<usize>(), cells);
    for budget in [transport, SnapshotBudget::new(1, 1024).unwrap()] {
        let mut builder = WorkbookSnapshotBuilder::new();
        for chunk in &chunks {
            builder.push(chunk).unwrap();
            assert_step_budget(transport);
        }
        let limit = if budget == transport {
            cells.div_ceil(64) + 64
        } else {
            200_000
        };
        let mut ready = false;
        for _ in 0..limit {
            let progress = builder.advance(budget).unwrap();
            assert_step_budget(budget);
            assert_eq!(progress.is_ready(), builder.ready.is_some());
            ready = progress.is_ready();
            if ready {
                break;
            }
        }
        assert!(ready, "snapshot exceeded {limit} advances at {budget:?}");
        assert!(builder.advance(budget).unwrap().is_ready());
        assert_eq!(assert_step_budget(budget).records, 0);
        let (peer, _) = builder.finish().unwrap().into_parts();
        assert_current_identity(&worker, &peer);
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
    }
}

#[test]
fn snapshot_partial_byte_allowance_defers_packed_records() {
    let mut sheet = crate::Sheet::new("Data");
    for row in 0..128 {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Text {
                    value: format!("{row:03}{}", "x".repeat(125)),
                },
                ..Cell::default()
            },
        );
    }
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    let transport = SnapshotBudget::new(256, 16_384).unwrap();
    let budget = SnapshotBudget::new(256, 1024).unwrap();
    let chunks = encode(&worker, transport);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
        assert_step_budget(transport);
    }
    let mut ready = false;
    let mut drained = false;
    for _ in 0..200_000 {
        ready = builder.advance(budget).unwrap().is_ready();
        let work = assert_step_budget(budget);
        drained |= work.records > 1;
        if ready {
            break;
        }
    }
    assert!(ready);
    assert!(drained);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

fn completed_builder_with_step_budget(
    chunks: &[Vec<u8>],
    budget: SnapshotBudget,
) -> (WorkbookSnapshotBuilder, usize) {
    completed_builder_with_step_budgets(chunks, budget, budget)
}

fn completed_builder_with_step_budgets(
    chunks: &[Vec<u8>],
    transport: SnapshotBudget,
    budget: SnapshotBudget,
) -> (WorkbookSnapshotBuilder, usize) {
    let mut builder = WorkbookSnapshotBuilder::new();
    let mut deleted = 0;
    for chunk in chunks {
        builder.push(chunk).unwrap();
        assert_step_budget(transport);
        deleted += crate::snapshot::step::deleted_clocks();
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
        deleted += crate::snapshot::step::deleted_clocks();
    }
    for _ in 0..200_000 {
        let ready = builder.advance(budget).unwrap().is_ready();
        assert_step_budget(budget);
        deleted += crate::snapshot::step::deleted_clocks();
        if ready {
            return (builder, deleted);
        }
    }
    panic!("snapshot hydration did not complete");
}

fn deleted_clock_total(workbook: &Workbook) -> usize {
    use yrs::updates::decoder::Decode;

    let update = yrs::Update::decode_v1(&workbook.encode_state_as_update_v1()).unwrap();
    update
        .delete_set()
        .iter()
        .map(|(_, ranges)| {
            ranges
                .iter()
                .map(|range| (range.end - range.start) as usize)
                .sum::<usize>()
        })
        .sum()
}

fn decoded_snapshot(chunks: &[Vec<u8>]) -> Vec<(ChunkKind, u64, Vec<u8>)> {
    let mut records = Vec::new();
    let mut logical = Vec::new();
    for chunk in chunks {
        let (_, _, payload) = unframe(chunk).unwrap();
        let mut reader = Reader::new(payload);
        reader.var_u64().unwrap();
        reader.var_u64().unwrap();
        let length = reader.var_usize().unwrap();
        let offset = reader.var_usize().unwrap();
        assert_eq!(offset, logical.len());
        logical.extend_from_slice(reader.rest());
        if logical.len() != length {
            continue;
        }
        let (kind, ordinal, payload) = unframe(&logical).unwrap();
        if kind == ChunkKind::Header && ordinal == 0 {
            let mut reader = Reader::new(payload);
            let mut header = SnapshotHeader::decode(reader.bytes().unwrap()).unwrap();
            header.snapshot_id = 0;
            let mut writer = Writer::new();
            writer.bytes(&header.encode());
            writer.raw(reader.rest());
            records.push((kind, ordinal, writer.into_bytes()));
        } else if kind != ChunkKind::End {
            records.push((kind, ordinal, payload.to_vec()));
        }
        logical.clear();
    }
    assert!(logical.is_empty());
    records
}

#[test]
fn snapshot_read_cells_reports_visibility_without_package_rebuild() {
    let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
    let workbook = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/workbook.xml")
        .unwrap();
    workbook.1 = String::from_utf8(std::mem::take(&mut workbook.1))
        .unwrap()
        .replace(r#"name="Other""#, r#"name="Other" state="hidden""#)
        .replace(r#"name="Empty""#, r#"name="Empty" state="veryHidden""#)
        .into_bytes();
    let worker = worker(&ooxml_opc::rezip_parts(&parts).unwrap());
    for budget in budgets() {
        let peer = hydrate(&worker, budget);
        assert!(peer.source_package_is_unmaterialized_for_test());
        let rebuilds = crate::snapshot::package::rebuild_count();
        let catalog = peer
            .read_cells(&crate::ReadRequest::default())
            .unwrap()
            .unwrap();
        let cells = peer
            .read_cells(&crate::ReadRequest {
                ranges: vec![RangeTarget {
                    sheet_id: catalog.sheets[0].sheet_id.clone(),
                    range: RangeAddress::A1 {
                        a1: "A1".to_owned(),
                    },
                }],
                ..Default::default()
            })
            .unwrap()
            .unwrap();
        for read in [catalog, cells] {
            let read = serde_json::to_value(read).unwrap();
            assert_eq!(
                read["sheets"]
                    .as_array()
                    .unwrap()
                    .iter()
                    .map(|sheet| sheet["visibility"].clone())
                    .collect::<Vec<_>>(),
                vec![
                    serde_json::json!("visible"),
                    serde_json::json!("hidden"),
                    serde_json::json!("veryHidden"),
                ]
            );
            assert_eq!(crate::snapshot::package::rebuild_count(), rebuilds);
            assert!(peer.source_package_is_unmaterialized_for_test());
        }
    }
}

#[test]
fn snapshot_unchanged_hydrated_peer_recaptures_without_package_parse() {
    for budget in budgets() {
        for bytes in [source(false, false), source(true, true)] {
            let worker = worker(&bytes);
            let parses = crate::snapshot::package::rebuild_count();
            let chunks = encode(&worker, budget);
            let (peer, _) = completed_builder(&chunks, budget)
                .finish()
                .unwrap()
                .into_parts();
            assert_current_identity(&worker, &peer);
            assert!(peer.source_package_is_unmaterialized_for_test());
            let recaptured = encode(&peer, budget);
            assert_eq!(decoded_snapshot(&chunks), decoded_snapshot(&recaptured));
            assert_eq!(crate::snapshot::package::rebuild_count(), parses);
            assert!(peer.source_package_is_unmaterialized_for_test());
        }
        let worker = Workbook::from_model(WorkbookModel {
            sheets: vec![crate::Sheet::new("Empty")],
            ..WorkbookModel::default()
        })
        .unwrap();
        let chunks = encode(&worker, budget);
        let (peer, _) = completed_builder(&chunks, budget)
            .finish()
            .unwrap()
            .into_parts();
        assert_eq!(
            decoded_snapshot(&chunks),
            decoded_snapshot(&encode(&peer, budget))
        );
    }
}

#[test]
fn snapshot_active_sheet_change_recaptures_with_package_parse() {
    for budget in budgets() {
        for restore in [false, true] {
            let mut worker = worker(&source(false, false));
            let mut peer = hydrate(&worker, budget);
            assert_eq!(peer.active_sheet(), SheetId(1));
            assert!(peer.source_package_is_unmaterialized_for_test());
            for workbook in [&mut worker, &mut peer] {
                workbook.set_active_sheet(SheetId(0)).unwrap();
                if restore {
                    workbook.set_active_sheet(SheetId(1)).unwrap();
                }
            }
            let parses = crate::snapshot::package::rebuild_count();
            let recaptured = encode(&peer, budget);
            assert_eq!(crate::snapshot::package::rebuild_count(), parses + 1);
            assert!(!peer.source_package_is_unmaterialized_for_test());
            assert_eq!(
                decoded_snapshot(&recaptured),
                decoded_snapshot(&encode(&worker, budget)),
            );
            assert_current_identity(&worker, &peer);
        }
    }
}

#[test]
fn snapshot_in_flight_encoder_refuses_restored_retained_permission() {
    let budget = budgets()[0];
    let worker = worker(&source(false, false));
    let mut peer = hydrate(&worker, budget);
    let mut encoder = WorkbookSnapshotEncoder::new(&peer, Some(context()), budget).unwrap();
    assert!(encoder.retained_package_facts);
    assert!(encoder.next(&peer).unwrap().is_some());
    let sheet = peer.active_sheet();
    peer.set_active_sheet(SheetId(0)).unwrap();
    peer.set_active_sheet(sheet).unwrap();
    assert!(encoder.lineage.matches(&peer).unwrap());
    assert!(peer.snapshot_package_lineage.is_none());
    let failure: SnapshotError = encoder.next(&peer).unwrap_err();
    assert_eq!(
        failure.to_string(),
        "snapshot retained package permission has changed",
    );
    assert!(peer.source_package_is_unmaterialized_for_test());
}

#[test]
fn snapshot_large_deletion_history_respects_step_budget_and_worker_identity() {
    let worker = worker(&source(false, false));
    worker
        .authority_for_test()
        .snapshot_deletion_history_for_test(20_000);
    let deleted_total = deleted_clock_total(&worker);
    assert!(deleted_total >= 20_000);
    for budget in [budgets()[0], budgets()[1]] {
        let chunks = encode(&worker, budget);
        let (builder, deleted) = completed_builder_with_step_budget(&chunks, budget);
        assert_eq!(deleted, deleted_total);
        let (peer, received_context) = builder.finish().unwrap().into_parts();
        assert_eq!(received_context, Some(context()));
        assert_current_identity(&worker, &peer);
        assert_eq!(
            worker.encode_state_as_update_v1(),
            peer.encode_state_as_update_v1(),
        );
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
    }
}

#[test]
fn snapshot_deletion_parts_accept_a_smaller_receiver_record_budget() {
    let worker = worker(&source(false, false));
    worker
        .authority_for_test()
        .snapshot_deletion_history_for_test(21);
    let deleted_total = deleted_clock_total(&worker);
    assert!(deleted_total >= 21);
    let encode_budget = SnapshotBudget::new(7, 16_384).unwrap();
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let chunks = encode(&worker, encode_budget);
    let mut largest_deletion = 0;
    for (kind, _, payload) in decoded_snapshot(&chunks) {
        if kind == ChunkKind::Yrs {
            let mut cursor = crate::snapshot::yrs_split::UpdateCursor::default();
            while let Some(part) = cursor.next(&payload, usize::MAX, usize::MAX).unwrap() {
                if part.bytes[0] == 0 {
                    largest_deletion = largest_deletion.max(part.records);
                }
            }
        }
    }
    assert_eq!(largest_deletion, 7);
    let (builder, deleted) = completed_builder_with_step_budget(&chunks, budget);
    assert_eq!(deleted, deleted_total);
    let (peer, received_context) = builder.finish().unwrap().into_parts();
    assert_eq!(received_context, Some(context()));
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.encode_state_as_update_v1(),
        peer.encode_state_as_update_v1(),
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
fn snapshot_object_any_values_match_worker() {
    use yrs::{Any, Array, Map, WriteTxn};

    let worker = worker(&source(false, false));
    {
        let mut txn = worker.authority_for_test().snapshot_transaction_for_test();
        let value = Any::Map(Arc::new(HashMap::from([("a".to_owned(), Any::from(0))])));
        let array = txn.get_or_insert_array("snapshot-json");
        array.push_back(&mut txn, value.clone());
        let map = txn.get_or_insert_map("snapshot-json-map");
        map.insert(&mut txn, "value", value);
    }
    for budget in [budgets()[0], budgets()[1]] {
        let encode_budget = SnapshotBudget::new(7, 16_384).unwrap();
        let chunks = encode(&worker, encode_budget);
        let (builder, _) = completed_builder_with_step_budget(&chunks, budget);
        let (peer, received_context) = builder.finish().unwrap().into_parts();
        assert_eq!(received_context, Some(context()));
        assert_current_identity(&worker, &peer);
        assert_eq!(
            worker.encode_state_as_update_v1(),
            peer.encode_state_as_update_v1(),
        );
    }
}

#[test]
fn snapshot_gc_reclaims_deleted_nested_map_children_before_hydration() {
    use yrs::{Map, MapPrelim, ReadTxn, WriteTxn};

    let mut worker = Workbook::from_model_collaborative(
        WorkbookModel {
            sheets: vec![crate::Sheet::new("Data")],
            ..WorkbookModel::default()
        },
        37,
    )
    .unwrap();
    assert!(worker.is_collaborative());
    let (client, start, end) = {
        let mut txn = worker.authority_for_test().snapshot_transaction_for_test();
        assert!(!txn.doc().skip_gc());
        let client = txn.doc().client_id();
        let root = txn.get_or_insert_map("snapshot-gc");
        let nested = root.insert(&mut txn, "nested", MapPrelim::default());
        let start = txn.state_vector().get(&client);
        for index in 0..10_000 {
            nested.insert(&mut txn, index.to_string(), index);
        }
        (client.get(), start, txn.state_vector().get(&client))
    };
    assert_eq!(end - start, 10_000);
    {
        let mut txn = worker.authority_for_test().snapshot_transaction_for_test();
        let root = txn.get_or_insert_map("snapshot-gc");
        root.insert(&mut txn, "nested", 0);
    }
    worker.mode = WorkbookMode::Standalone;
    let deleted_total = deleted_clock_total(&worker);
    assert!(deleted_total >= 10_001);
    let encode_budget = SnapshotBudget::new(7, 16_384).unwrap();
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let chunks = encode(&worker, encode_budget);
    let mut deleted_struct_clocks = 0;
    for (kind, _, payload) in decoded_snapshot(&chunks) {
        if kind == ChunkKind::Yrs {
            deleted_struct_clocks += crate::snapshot::yrs_split::deleted_struct_clocks_for_test(
                &payload, client, start, end,
            )
            .unwrap();
        }
    }
    assert_eq!(deleted_struct_clocks, 10_000);
    let (builder, deleted) = completed_builder_with_step_budget(&chunks, budget);
    assert_eq!(deleted, deleted_total);
    let (peer, received_context) = builder.finish().unwrap().into_parts();
    assert_eq!(received_context, Some(context()));
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.encode_state_as_update_v1(),
        peer.encode_state_as_update_v1(),
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
fn snapshot_cell_edit_recapture_parses_and_matches_worker_refusal() {
    for budget in budgets() {
        let mut worker = worker(&source(false, false));
        let mut peer = hydrate(&worker, budget);
        let parses = crate::snapshot::package::rebuild_count();
        for workbook in [&mut worker, &mut peer] {
            workbook
                .edit_cell(SheetId(0), CellRef::new(0, 0), "7", context())
                .unwrap();
        }
        assert_eq!(crate::snapshot::package::rebuild_count(), parses);
        assert!(peer.source_package_is_unmaterialized_for_test());
        let peer_error = WorkbookSnapshotEncoder::new(&peer, Some(context()), budget)
            .err()
            .unwrap();
        assert_eq!(crate::snapshot::package::rebuild_count(), parses + 1);
        assert!(!peer.source_package_is_unmaterialized_for_test());
        let worker_error = WorkbookSnapshotEncoder::new(&worker, Some(context()), budget)
            .err()
            .unwrap();
        assert_eq!(peer_error, worker_error);
        assert_eq!(
            peer_error.to_string(),
            "snapshot requires an initial workbook"
        );
        assert_current_identity(&worker, &peer);
    }
}

#[test]
fn snapshot_table_header_delete_refusal_matches_source() {
    let mut worker = worker(&source(false, false));
    let mut peer = hydrate(&worker, budgets()[0]);
    assert_edited_identity(&worker, &peer);
    for workbook in [&mut worker, &mut peer] {
        workbook
            .edit_cell(SheetId(0), CellRef::new(0, 0), "7", context())
            .unwrap();
        workbook.recalculate_all(context());
        workbook.set_active_sheet(SheetId(0)).unwrap();
    }
    let operation = Op::DeleteRows {
        sheet: SheetId(0),
        at: 3,
        count: 1,
    };
    for workbook in [&mut worker, &mut peer] {
        let before = canonical_model(workbook.model());
        let failure = workbook
            .apply_ops(vec![operation.clone()], context())
            .unwrap_err();
        assert!(matches!(
            failure,
            crate::Error::Operation(xlsx_ops::OpError::InvalidTable(_))
        ));
        assert_eq!(canonical_model(workbook.model()), before);
    }
    assert_edited_identity(&worker, &peer);
}

#[test]
fn snapshot_push_rejects_every_skipped_chunk_without_advance() {
    let worker = worker(&source(false, false));
    for budget in budgets() {
        let chunks = encode(&worker, budget);
        for skipped in 1..chunks.len() - 1 {
            let mut builder = WorkbookSnapshotBuilder::new();
            for chunk in &chunks[..skipped] {
                builder.push(chunk).unwrap();
                assert_step_budget(budget);
            }
            assert!(
                builder.push(&chunks[skipped + 1]).is_err(),
                "skipped {skipped}"
            );
            assert_step_budget(budget);
        }
    }
}

fn corrupt_header_counts(
    chunk: &[u8],
    source_length: Option<usize>,
    calculation_counts: Option<[usize; 3]>,
) -> Vec<u8> {
    let (kind, ordinal, payload) = unframe(chunk).unwrap();
    let mut reader = Reader::new(payload);
    let snapshot_id = reader.var_u64().unwrap();
    let logical_ordinal = reader.var_u64().unwrap();
    let length = reader.var_usize().unwrap();
    assert_eq!(reader.var_usize().unwrap(), 0);
    let rest = reader.rest();
    assert_eq!(rest.len(), length);
    let (_, _, payload) = unframe(rest).unwrap();
    let mut reader = Reader::new(payload);
    let mut header = SnapshotHeader::decode(reader.bytes().unwrap()).unwrap();
    let flags = [
        reader.bool().unwrap(),
        reader.bool().unwrap(),
        reader.bool().unwrap(),
    ];
    let source_length = source_length.or(reader.option(Reader::var_usize).unwrap());
    let mut styles = [0; 7];
    for count in &mut styles {
        *count = reader.var_usize().unwrap();
    }
    let mut counts = [0; 3];
    for count in &mut counts {
        *count = reader.var_usize().unwrap();
    }
    reader.finish().unwrap();
    if let Some(declared) = calculation_counts {
        counts = declared;
        header.chunk_counts[index(ChunkKind::Header)] =
            1 + counts.iter().map(|n| *n as u64).sum::<u64>();
    }
    let mut writer = Writer::new();
    writer.bytes(&header.encode());
    for flag in flags {
        writer.bool(flag);
    }
    writer.option(source_length, Writer::var_usize);
    for count in styles.into_iter().chain(counts) {
        writer.var_usize(count);
    }
    let logical = frame(kind, logical_ordinal, &writer.into_bytes());
    let mut writer = Writer::new();
    writer.var_u64(snapshot_id);
    writer.var_u64(logical_ordinal);
    writer.var_usize(logical.len());
    writer.var_usize(0);
    writer.raw(&logical);
    frame(kind, ordinal, &writer.into_bytes())
}

#[test]
fn snapshot_huge_source_length_is_rejected_before_allocation() {
    let budget = budgets()[0];
    let worker = worker(&source(false, false));
    let mut chunks = encode(&worker, budget);
    chunks[0] = corrupt_header_counts(&chunks[0], Some(usize::MAX / 4), None);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks[..chunks.len() - 1] {
        builder.push(chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_eq!(assert_step_budget(budget).initialized_bytes, 0);
        assert!(builder.source.is_none());
    }
    let failure = builder.push(chunks.last().unwrap()).unwrap_err();
    assert_eq!(failure.to_string(), "snapshot source length differs");
    assert_step_budget(budget);
    assert!(builder.source.is_none());
}

#[test]
fn snapshot_huge_calculation_counts_do_not_allocate_declared_storage() {
    let budget = budgets()[0];
    let worker = worker(&source(false, false));
    let chunks = encode(&worker, budget);
    let header = corrupt_header_counts(&chunks[0], None, Some([usize::MAX / 4, 0, 0]));
    let mut builder = WorkbookSnapshotBuilder::new();
    builder.push(&header).unwrap();
    assert_step_budget(budget);
    builder.advance(budget).unwrap();
    assert_step_budget(budget);
    let state = builder.header.as_ref().unwrap();
    assert_eq!(state.header.last_calculation.changed.capacity(), 0);
    assert_eq!(state.header.last_calculation.cycle_cells.capacity(), 0);
    assert_eq!(state.header.last_calculation.limited_cells.capacity(), 0);
    let mut refused = false;
    for chunk in &chunks[1..] {
        match builder.push(chunk) {
            Ok(_) => {
                assert_step_budget(budget);
            }
            Err(failure) => {
                assert_eq!(
                    failure.to_string(),
                    "snapshot chunks are missing or reordered"
                );
                assert_step_budget(budget);
                refused = true;
                break;
            }
        };
    }
    assert!(refused);
}

#[test]
fn snapshot_calculation_storage_growth_respects_step_budget() {
    let budget = budgets()[0];
    let mut worker = worker(&source(false, false));
    worker.last_calculation.changed = (0..257)
        .map(|row| CellAddress {
            sheet: SheetId(0),
            cell: CellRef::new(row, 0),
        })
        .collect();
    let chunks = encode(&worker, budget);
    let mut builder = WorkbookSnapshotBuilder::new();
    builder.push(&chunks[0]).unwrap();
    assert_step_budget(budget);
    builder.advance(budget).unwrap();
    assert_step_budget(budget);
    let state = builder.header.as_ref().unwrap();
    assert_eq!(state.header.last_calculation.changed.capacity(), 0);
    assert_eq!(state.header.last_calculation.cycle_cells.capacity(), 0);
    assert_eq!(state.header.last_calculation.limited_cells.capacity(), 0);
    assert!(state.calculation_storage.is_none());
    let mut capacity = 0;
    let mut growth_steps = 0;
    let mut migration_steps = 0;
    for chunk in &chunks[1..] {
        let calculation = unframe(chunk).unwrap().0 == ChunkKind::Header;
        builder.push(chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
        if calculation {
            for _ in 0..=worker.last_calculation.changed.len() {
                let state = builder.header.as_ref().unwrap();
                let list = &state.header.last_calculation.changed;
                assert!(list.capacity() >= capacity);
                if list.capacity() > capacity {
                    assert!(list.capacity() <= list.len().saturating_mul(2).max(16));
                    capacity = list.capacity();
                    growth_steps += 1;
                }
                let copied = state.calculation_storage.as_ref().map(|storage| {
                    assert_eq!(list.len(), list.capacity());
                    assert!(storage.capacity() <= list.len().saturating_mul(2).max(16));
                    assert!(storage.len() < list.len());
                    storage.len()
                });
                if builder.queue.is_empty() {
                    break;
                }
                builder.advance(budget).unwrap();
                let work = assert_step_budget(budget);
                if let Some(copied) = copied {
                    let state = builder.header.as_ref().unwrap();
                    let migrated = state
                        .calculation_storage
                        .as_ref()
                        .map_or(state.header.last_calculation.changed.len(), Vec::len);
                    assert!(migrated > copied);
                    assert!(migrated - copied <= budget.max_records());
                    assert_eq!(work.records, migrated - copied);
                    assert_eq!(work.bytes, work.records * size_of::<CellAddress>());
                    migration_steps += 1;
                }
            }
            assert!(builder.queue.is_empty());
        }
    }
    assert!(growth_steps > 1);
    assert!(migration_steps > 1);
    assert!(capacity >= worker.last_calculation.changed.len());
    let mut ready = false;
    for _ in 0..100_000 {
        ready = builder.advance(budget).unwrap().is_ready();
        assert_step_budget(budget);
        if ready {
            break;
        }
    }
    assert!(ready);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_long_defined_name_chain_respects_single_record_budget() {
    let mut model = WorkbookModel::default();
    let mut sheet = crate::Sheet::new("Data");
    sheet.set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 2.0 },
            formula: None,
            style: None,
        },
    );
    sheet.set_cell(
        CellRef::new(0, 1),
        Cell {
            value: CellValue::Number { value: 3.0 },
            formula: Some("N_0".to_owned()),
            style: None,
        },
    );
    model.sheets = vec![sheet];
    let names = 2_048;
    model.defined_names = (0..names)
        .map(|index| xlsx_model::DefinedName {
            name: format!("N_{index}"),
            formula: if index + 1 == names {
                "Data!A1+NOW()".to_owned()
            } else {
                format!("N_{}", index + 1)
            },
            local_sheet: None,
            hidden: false,
        })
        .collect();
    let mut worker = Workbook::from_model(model).unwrap();
    worker.graph = Some(xlsx_calc::graph::DepGraph::build(worker.model()));
    assert!(worker.graph.is_some());
    let budget = SnapshotBudget::new(1, 1_024).unwrap();
    let chunks = encode(&worker, budget);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in chunks {
        builder.push(&chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
    }
    let mut graph_steps = 0;
    let mut ready = false;
    for _ in 0..100_000 {
        let graph = builder.graph.is_some();
        ready = builder.advance(budget).unwrap().is_ready();
        let work = assert_step_budget(budget);
        graph_steps += usize::from(graph && work.records != 0);
        if ready {
            break;
        }
    }
    assert!(ready);
    assert!(graph_steps >= names * 2);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    let graph = peer.graph.as_ref().unwrap();
    assert_eq!(
        graph
            .dependents_of(SheetId(0), CellRef::new(0, 0))
            .collect::<Vec<_>>(),
        vec![(SheetId(0), CellRef::new(0, 1))]
    );
    assert_eq!(
        graph.volatile_cells().collect::<Vec<_>>(),
        vec![(SheetId(0), CellRef::new(0, 1))]
    );
}

fn single_large_sheet_snapshot(rows: u32) {
    let mut model = WorkbookModel::default();
    let mut sheet = xlsx_model::Sheet::new("Large");
    for row in 0..rows {
        for col in 0..20 {
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value: CellValue::Number {
                        value: f64::from(row * 20 + col),
                    },
                    formula: None,
                    style: None,
                },
            );
        }
    }
    let mut small = xlsx_model::Sheet::new("Small");
    small.set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 7.0 },
            formula: Some("Large!A1+7".to_owned()),
            style: None,
        },
    );
    model.sheets = vec![sheet, small];
    let bytes = ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap();
    drop(model);
    let worker = worker(&bytes);
    let budget = SnapshotBudget::new(256, 16 * 1024).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, Some(context()), budget).unwrap();
    assert_eq!(encoder.split_fallback_reason(), None);
    let mut builder = WorkbookSnapshotBuilder::new();
    let mut updates = 0;
    let mut initialized = 0;
    let mut initialization_steps = 0;
    let mut max_push = std::time::Duration::ZERO;
    let mut max_advance = std::time::Duration::ZERO;
    let mut max_records = 0;
    let mut max_bytes = 0;
    while let Some(chunk) = encoder.next(&worker).unwrap() {
        assert!(chunk.len() <= budget.max_bytes());
        let (kind, _, payload) = unframe(&chunk).unwrap();
        let mut reader = Reader::new(payload);
        reader.var_u64().unwrap();
        reader.var_u64().unwrap();
        reader.var_usize().unwrap();
        let offset = reader.var_usize().unwrap();
        if kind == ChunkKind::Yrs && offset == 0 {
            updates += 1;
        }
        let start = std::time::Instant::now();
        builder.push(&chunk).unwrap();
        max_push = max_push.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        let start = std::time::Instant::now();
        builder.advance(budget).unwrap();
        max_advance = max_advance.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        initialized += work.initialized_bytes;
        initialization_steps += usize::from(work.initialized_bytes != 0);
    }
    assert!(updates > 2, "the large sheet authority was not subdivided");
    let mut steps = 0;
    loop {
        let start = std::time::Instant::now();
        let ready = builder.advance(budget).unwrap().is_ready();
        max_advance = max_advance.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        initialized += work.initialized_bytes;
        initialization_steps += usize::from(work.initialized_bytes != 0);
        if ready {
            break;
        }
        steps += 1;
        assert!(steps < rows as usize * 40 + bytes.len().div_ceil(budget.max_bytes()) + 10_000);
    }
    eprintln!(
        "{rows} x 20: max push={max_push:?}, max advance={max_advance:?}, \
         max records={max_records}/{}, max bytes={max_bytes}/{}",
        budget.max_records(),
        budget.max_bytes(),
    );
    assert_eq!(initialized, bytes.len());
    assert_eq!(
        initialization_steps,
        bytes.len().div_ceil(budget.max_bytes())
    );
    assert!(initialization_steps > 1);
    let (peer, received_context) = builder.finish().unwrap().into_parts();
    assert_eq!(received_context, Some(context()));
    assert_eq!(peer.source_container.as_ref().unwrap().as_bytes(), bytes);
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.authority_for_test().encode_state_as_update_v1(),
        peer.authority_for_test().encode_state_as_update_v1()
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

#[test]
fn snapshot_single_large_sheet_and_source_steps_respect_budget() {
    single_large_sheet_snapshot(5_000);
}

#[test]
#[ignore]
fn snapshot_single_million_cell_sheet_and_source_steps_respect_budget() {
    single_large_sheet_snapshot(50_000);
}

#[test]
#[ignore]
fn snapshot_single_million_cell_sheet_cleared_history_steps_respect_budget() {
    if cfg!(debug_assertions) {
        panic!("run this measurement in release mode");
    }
    let rows = 50_000;
    let mut sheet = xlsx_model::Sheet::new("Large");
    for row in 0..rows {
        for col in 0..20 {
            sheet.set_cell(
                CellRef::new(row, col),
                Cell {
                    value: CellValue::Number {
                        value: f64::from(row * 20 + col),
                    },
                    formula: None,
                    style: None,
                },
            );
        }
    }
    let mut small = xlsx_model::Sheet::new("Small");
    small.set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 7.0 },
            formula: Some("Large!A1+7".to_owned()),
            style: None,
        },
    );
    let mut worker = Workbook::from_model_collaborative(
        WorkbookModel {
            sheets: vec![sheet, small],
            ..WorkbookModel::default()
        },
        37,
    )
    .unwrap();
    assert!(worker.is_collaborative());
    assert_eq!(worker.model().sheets[0].iter_cells().count(), 1_000_000);
    let edits: Vec<_> = (0..rows)
        .flat_map(|row| {
            (0..20).map(move |col| crate::CellInput {
                cell: CellRef::new(row, col),
                input: String::new(),
            })
        })
        .collect();
    assert!(
        worker
            .edit_cells(SheetId(0), &edits, context())
            .unwrap()
            .applied
    );
    drop(edits);
    assert_eq!(
        worker.cell(SheetId(0), CellRef::new(0, 0)).unwrap().input,
        "",
    );
    assert_eq!(
        worker
            .cell(SheetId(0), CellRef::new(rows - 1, 19))
            .unwrap()
            .input,
        "",
    );
    assert!(
        worker.model().sheets[0]
            .iter_cells()
            .all(|(_, cell)| cell.value == CellValue::Empty && cell.formula.is_none())
    );
    worker
        .authority_mut_for_test()
        .snapshot_checkpoint_for_test();
    worker.mode = WorkbookMode::Standalone;
    worker.edited_since_open = false;
    assert!(!worker.can_undo());
    assert!(!worker.can_redo());
    let budget = SnapshotBudget::new(256, 16 * 1024).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, Some(context()), budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    let mut max_push = std::time::Duration::ZERO;
    let mut max_advance = std::time::Duration::ZERO;
    let mut max_records = 0;
    let mut max_bytes = 0;
    let mut push_steps = 0;
    let mut advance_steps = 0;
    let mut deleted = 0;
    while let Some(chunk) = encoder.next(&worker).unwrap() {
        assert!(chunk.len() <= budget.max_bytes());
        let start = std::time::Instant::now();
        builder.push(&chunk).unwrap();
        max_push = max_push.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        push_steps += 1;
        let start = std::time::Instant::now();
        builder.advance(budget).unwrap();
        max_advance = max_advance.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        deleted += crate::snapshot::step::deleted_clocks();
        advance_steps += 1;
    }
    loop {
        let start = std::time::Instant::now();
        let ready = builder.advance(budget).unwrap().is_ready();
        max_advance = max_advance.max(start.elapsed());
        let work = assert_step_budget(budget);
        max_records = max_records.max(work.records);
        max_bytes = max_bytes.max(work.bytes);
        deleted += crate::snapshot::step::deleted_clocks();
        advance_steps += 1;
        if ready {
            break;
        }
        assert!(advance_steps < rows as usize * 40 + 10_000);
    }
    eprintln!(
        "50000 x 20 cleared: max push={max_push:?}, max advance={max_advance:?}, \
         max records={max_records}/{}, max bytes={max_bytes}/{}",
        budget.max_records(),
        budget.max_bytes(),
    );
    eprintln!(
        "50000 x 20 cleared: total steps={}, push steps={push_steps}, advance steps={advance_steps}",
        push_steps + advance_steps,
    );
    assert!(deleted >= 1_000_000);
    assert!(max_records <= budget.max_records());
    assert!(max_bytes <= budget.max_bytes());
    let (peer, received_context) = builder.finish().unwrap().into_parts();
    assert_eq!(received_context, Some(context()));
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.encode_state_as_update_v1(),
        peer.encode_state_as_update_v1(),
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

fn short_formula_worker(rows: u32) -> Workbook {
    let mut sheet = crate::Sheet::new("Data");
    for row in 0..rows {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Number { value: 1.0 },
                formula: Some(format!("B{}+1", row + 1)),
                style: None,
            },
        );
    }
    let mut worker = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    worker.graph = Some(xlsx_calc::graph::DepGraph::build(worker.model()));
    worker
}

fn measure_snapshot_steps(worker: &Workbook, label: &str) {
    let peer = measure_snapshot_receiver(worker, label);
    assert_current_identity(worker, &peer);
    assert_eq!(
        worker.encode_state_as_update_v1(),
        peer.encode_state_as_update_v1()
    );
}

fn measure_snapshot_receiver(worker: &Workbook, label: &str) -> Workbook {
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(worker, Some(context()), budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    let mut max_push = std::time::Duration::ZERO;
    let mut max_advance = std::time::Duration::ZERO;
    let mut push_steps = 0;
    let mut advance_steps = 0;
    while let Some(chunk) = encoder.next(worker).unwrap() {
        let start = std::time::Instant::now();
        builder.push(&chunk).unwrap();
        max_push = max_push.max(start.elapsed());
        assert_step_budget(budget);
        push_steps += 1;
        let start = std::time::Instant::now();
        builder.advance(budget).unwrap();
        max_advance = max_advance.max(start.elapsed());
        assert_step_budget(budget);
        advance_steps += 1;
    }
    loop {
        let start = std::time::Instant::now();
        let ready = builder.advance(budget).unwrap().is_ready();
        max_advance = max_advance.max(start.elapsed());
        assert_step_budget(budget);
        advance_steps += 1;
        if ready {
            break;
        }
    }
    eprintln!(
        "{label}: max push={max_push:?}, max advance={max_advance:?}, max advance ms={:.3}",
        max_advance.as_secs_f64() * 1_000.0
    );
    eprintln!(
        "{label}: total steps={}, push steps={push_steps}, advance steps={advance_steps}",
        push_steps + advance_steps
    );
    let (peer, _) = builder.finish().unwrap().into_parts();
    peer
}

#[test]
fn snapshot_fifty_thousand_short_formulas_hydrate_with_a_small_budget() {
    let worker = short_formula_worker(50_000);
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    while let Some(chunk) = encoder.next(&worker).unwrap() {
        builder.push(&chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
    }
    let mut graph_steps = 0;
    let mut migrated = 0;
    loop {
        let graph = builder.graph.is_some();
        let ready = builder.advance(budget).unwrap().is_ready();
        let work = assert_step_budget(budget);
        graph_steps += usize::from(graph && work.records != 0);
        let count = crate::snapshot::step::migrated_entries();
        assert!(count <= work.records);
        migrated += count;
        if ready {
            break;
        }
    }
    assert!(graph_steps >= 50_000);
    assert!(migrated >= 50_000);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
#[ignore]
fn snapshot_flat_conflict_history_steps_respect_budget() {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, ReadTxn, StateVector, Transact, Update, WriteTxn};

    if cfg!(debug_assertions) {
        panic!("run this measurement in release mode");
    }
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap();
    for client in 1..=4_000 {
        let peer = Doc::with_client_id(client);
        {
            let mut txn = peer.transact_mut();
            txn.get_or_insert_map("snapshot-flat-conflicts").insert(
                &mut txn,
                "scalar",
                client as i64,
            );
        }
        let bytes = peer
            .transact()
            .encode_state_as_update_v1(&StateVector::default());
        worker
            .authority_for_test()
            .snapshot_transaction_for_test()
            .apply_update(Update::decode_v1(&bytes).unwrap())
            .unwrap();
    }
    measure_snapshot_steps(&worker, "4000 flat conflicts");
}

#[test]
#[ignore]
fn snapshot_ungc_conflict_history_steps_respect_budget() {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, ReadTxn, StateVector, Transact, Update, WriteTxn};

    if cfg!(debug_assertions) {
        panic!("run this measurement in release mode");
    }
    let mut worker = Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap();
    worker.authority_mut_for_test().snapshot_skip_gc_for_test();
    for client in 1..=4_000 {
        let writer = Doc::with_client_id(client);
        {
            let mut txn = writer.transact_mut();
            txn.get_or_insert_map("snapshot-ungc-conflicts").insert(
                &mut txn,
                "scalar",
                client as i64,
            );
        }
        let bytes = writer
            .transact()
            .encode_state_as_update_v1(&StateVector::default());
        let mut txn = worker.authority_for_test().snapshot_transaction_for_test();
        assert!(txn.doc().skip_gc());
        assert_eq!(txn.state_vector().get(&writer.client_id()), 0);
        txn.apply_update(Update::decode_v1(&bytes).unwrap())
            .unwrap();
    }
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let chunks = encode(&worker, budget);
    let mut retained = 0;
    for (kind, _, payload) in decoded_snapshot(&chunks) {
        if kind != ChunkKind::Yrs {
            continue;
        }
        let mut cursor = crate::snapshot::yrs_split::UpdateCursor::default();
        while let Some(part) = cursor
            .next(&payload, budget.max_records(), budget.max_bytes())
            .unwrap()
        {
            let mut reader = Reader::new(&part.bytes);
            if reader.var_usize().unwrap() == 0 {
                continue;
            }
            assert_eq!(reader.var_usize().unwrap(), 1);
            let client = reader.var_u64().unwrap();
            if (1..=4_000).contains(&client) {
                assert_eq!(reader.var_u32().unwrap(), 0);
                assert_eq!(
                    reader.u8().unwrap() & 0x0f,
                    yrs::block::BLOCK_ITEM_ANY_REF_NUMBER
                );
                retained += 1;
            }
        }
    }
    assert_eq!(retained, 4_000);
    let peer = measure_snapshot_receiver(&worker, "4000 un-GC'd conflicts");
    assert_current_identity(&worker, &peer);
    let txn = peer.authority_for_test().snapshot_transaction_for_test();
    assert_eq!(
        txn.get_map("snapshot-ungc-conflicts")
            .unwrap()
            .get(&txn, "scalar"),
        Some(yrs::Out::Any(yrs::Any::from(4_000_i64)))
    );
}

#[test]
#[ignore]
fn snapshot_many_short_formulas_steps_respect_budget() {
    if cfg!(debug_assertions) {
        panic!("run this measurement in release mode");
    }
    let worker = short_formula_worker(50_000);
    measure_snapshot_steps(&worker, "50000 short formulas");
}

#[test]
fn snapshot_authority_steps_accept_a_smaller_record_budget() {
    let worker = worker(&source(false, false));
    let encode_budget = SnapshotBudget::new(256, 16 * 1024).unwrap();
    let budget = SnapshotBudget::new(1, 16 * 1024).unwrap();
    let chunks = encode(&worker, encode_budget);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in chunks {
        builder.push(&chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
    }
    loop {
        let ready = builder.advance(budget).unwrap().is_ready();
        assert_step_budget(budget);
        if ready {
            break;
        }
    }
    let (peer, received_context) = builder.finish().unwrap().into_parts();
    assert_eq!(received_context, Some(context()));
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.authority_for_test().encode_state_as_update_v1(),
        peer.authority_for_test().encode_state_as_update_v1()
    );
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

fn assert_edited_identity(worker: &Workbook, peer: &Workbook) {
    assert_current_identity(worker, peer);
    assert_eq!(worker.history_state(), peer.history_state());
    assert_eq!(worker.save().unwrap(), peer.save().unwrap());
}

fn observe(workbook: &Workbook) -> (Arc<Mutex<Vec<UpdateEvent>>>, crate::UpdateSubscription) {
    let events = Arc::new(Mutex::new(Vec::new()));
    let captured = events.clone();
    let subscription = workbook
        .observe_update_v1(move |event| captured.lock().unwrap().push(event))
        .unwrap();
    (events, subscription)
}

fn assert_events(worker: &Arc<Mutex<Vec<UpdateEvent>>>, peer: &Arc<Mutex<Vec<UpdateEvent>>>) {
    assert_eq!(*worker.lock().unwrap(), *peer.lock().unwrap());
}

#[test]
fn snapshot_finish_only_moves_completed_state() {
    fn send_sync<T: Send + Sync>() {}
    send_sync::<Workbook>();
    let bytes = source(false, false);
    for budget in budgets() {
        let worker = worker(&bytes);
        let chunks = encode(&worker, budget);
        let builder = completed_builder(&chunks, budget);
        let ready = builder.ready.as_ref().unwrap();
        let sheets = ready.workbook.model.sheets.as_ptr();
        let source = ready
            .workbook
            .source_container
            .as_ref()
            .unwrap()
            .as_bytes()
            .as_ptr();
        let changed = ready.workbook.last_calculation.changed.as_ptr();
        let nonce = ready.workbook.version_nonce.as_ptr();
        assert!(ready.workbook.source_package_is_unmaterialized_for_test());
        let (peer, received_context) = builder.finish().unwrap().into_parts();
        assert_eq!(peer.model.sheets.as_ptr(), sheets);
        assert_eq!(
            peer.source_container.as_ref().unwrap().as_bytes().as_ptr(),
            source
        );
        assert_eq!(peer.last_calculation.changed.as_ptr(), changed);
        assert_eq!(peer.version_nonce.as_ptr(), nonce);
        assert_eq!(received_context, Some(context()));
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert_current_identity(&worker, &peer);
    }
}

#[test]
fn snapshot_rejects_noninitial_or_incomplete_state() {
    let bytes = source(false, false);
    let budget = SnapshotBudget::new(1, usize::MAX).unwrap();
    let mut edited = worker(&bytes);
    edited
        .edit_cell(SheetId(0), CellRef::new(0, 0), "9", context())
        .unwrap();
    assert!(WorkbookSnapshotEncoder::new(&edited, None, budget).is_err());
    edited.undo(context()).unwrap();
    assert!(edited.can_redo());
    assert!(WorkbookSnapshotEncoder::new(&edited, None, budget).is_err());
    let mut proposed = worker(&bytes);
    let proposal = proposed.propose(proposal(), context()).unwrap();
    assert!(WorkbookSnapshotEncoder::new(&proposed, None, budget).is_err());
    proposed.reject_proposal(&proposal.id);
    assert!(WorkbookSnapshotEncoder::new(&proposed, None, budget).is_err());
    let collaborative = Workbook::open_collaborative(&bytes, 37).unwrap();
    assert!(WorkbookSnapshotEncoder::new(&collaborative, None, budget).is_err());
    let observed = worker(&bytes);
    let subscription = observed.observe_update_v1(|_| {}).unwrap();
    assert!(WorkbookSnapshotEncoder::new(&observed, None, budget).is_err());
    drop(subscription);
    assert!(WorkbookSnapshotEncoder::new(&observed, None, budget).is_err());
    let mut pending = worker(&bytes);
    pending
        .pending_remote_updates
        .push(crate::authority::WaitingUpdate {
            bytes: vec![0],
            awaited: Default::default(),
            tried_at: 0,
        });
    assert!(WorkbookSnapshotEncoder::new(&pending, None, budget).is_err());
    let in_flight = worker(&bytes);
    let transaction = in_flight
        .authority_for_test()
        .snapshot_transaction_for_test();
    assert!(WorkbookSnapshotEncoder::new(&in_flight, None, budget).is_err());
    drop(transaction);
    let mut changed = worker(&bytes);
    let mut encoder = WorkbookSnapshotEncoder::new(&changed, None, budget).unwrap();
    changed.set_active_sheet(SheetId(0)).unwrap();
    assert!(encoder.next(&changed).is_err());

    let worker = worker(&bytes);
    let chunks = encode(&worker, budget);
    let mut wrong = WorkbookSnapshotBuilder::new();
    let (kind, ordinal, payload) = unframe(&chunks[0]).unwrap();
    assert!(wrong.push(&frame(kind, ordinal + 1, payload)).is_err());
    assert!(wrong.push(&chunks[0]).is_err());
    let mut missing = WorkbookSnapshotBuilder::new();
    missing.push(&chunks[0]).unwrap();
    assert!(missing.push(&chunks[2]).is_err());
    let other = encode(&worker, budget);
    let mut stale = WorkbookSnapshotBuilder::new();
    stale.push(&chunks[0]).unwrap();
    assert!(stale.push(&other[1]).is_err());
    assert!(WorkbookSnapshotBuilder::new().finish().is_err());
    let mut premature = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        premature.push(chunk).unwrap();
    }
    assert!(premature.finish().is_err());
    let mut missing_end = WorkbookSnapshotBuilder::new();
    for chunk in &chunks[..chunks.len() - 1] {
        missing_end.push(chunk).unwrap();
        missing_end.advance(budget).unwrap();
    }
    assert!(missing_end.finish().is_err());
    let mut extra = completed_builder(&chunks, budget);
    assert!(extra.push(chunks.last().unwrap()).is_err());
    assert!(extra.finish().is_err());

    let mut corrupted = chunks.clone();
    let source_index = corrupted
        .iter()
        .position(|chunk| unframe(chunk).unwrap().0 == ChunkKind::Source)
        .unwrap();
    *corrupted[source_index].last_mut().unwrap() ^= 1;
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &corrupted[..corrupted.len() - 1] {
        builder.push(chunk).unwrap();
    }
    assert!(builder.push(corrupted.last().unwrap()).is_err());
}

#[test]
fn snapshot_authority_identity() {
    let bytes = source(false, false);
    for budget in budgets() {
        let worker = worker(&bytes);
        let peer = hydrate(&worker, budget);
        assert_eq!(worker.client_id(), peer.client_id());
        assert_eq!(
            worker.authority_for_test().snapshot_identity(),
            peer.authority_for_test().snapshot_identity()
        );
        assert_eq!(
            worker.encode_state_vector_v1(),
            peer.encode_state_vector_v1()
        );
        assert_eq!(
            canonical_model(&worker.authority_for_test().materialize().unwrap()),
            canonical_model(&peer.authority_for_test().materialize().unwrap()),
        );
        assert!(!peer.authority_for_test().can_undo());
        assert!(!peer.authority_for_test().can_redo());
        assert!(!peer.authority_for_test().has_pending_updates());
        let mut simple = WorkbookModel::default();
        let mut sheet = crate::Sheet::new("Simple");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number { value: 2.0 },
                formula: None,
                style: None,
            },
        );
        simple.sheets.push(sheet);
        let simple = Workbook::from_model(simple).unwrap();
        let twin = hydrate(&simple, budget);
        assert_eq!(
            simple.encode_state_as_update_v1(),
            twin.encode_state_as_update_v1()
        );
    }
}

#[test]
fn snapshot_current_state_identity() {
    let bytes = source(false, false);
    for budget in budgets() {
        for valid in [false, true] {
            let mut worker = worker(&bytes);
            worker
                .authority_mut_for_test()
                .set_snapshot_projection_valid(valid);
            worker.model.sheets[0].set_cell(
                CellRef::new(8, 0),
                Cell {
                    value: CellValue::Number { value: -0.0 },
                    formula: None,
                    style: Some(0),
                },
            );
            worker.model.sheets[0].set_cell(
                CellRef::new(8, 1),
                Cell {
                    value: CellValue::Number {
                        value: f64::from_bits(0x7ff8_0000_0000_0042),
                    },
                    formula: Some(String::new()),
                    style: None,
                },
            );
            worker.model.styles.fonts[0].size_pt = Some(-0.0);
            worker.model_epoch = u64::MAX;
            worker.version_nonce = crate::workbook::batch::mint_nonce();
            worker.committed_changes = 42;
            worker.rand_seed = Some(0);
            worker.last_calculation.cycle_cells = vec![CellAddress {
                sheet: SheetId(1),
                cell: CellRef::parse_a1("$B$2").unwrap(),
            }];
            worker.last_calculation.limited_cells = vec![CellAddress {
                sheet: SheetId(0),
                cell: CellRef::new(8, 0),
            }];
            let mut authored = worker.model.clone();
            authored.sheets[0].set_cell(
                CellRef::new(8, 1),
                Cell {
                    value: CellValue::Number { value: 0.0 },
                    formula: Some(String::new()),
                    style: None,
                },
            );
            worker.set_authority_for_test(
                crate::authority::WorkbookAuthority::from_source_with_projection(
                    &authored,
                    None,
                    &[],
                    None,
                    &[],
                )
                .unwrap()
                .0,
            );
            worker
                .authority_mut_for_test()
                .set_snapshot_projection_valid(valid);
            let peer = hydrate(&worker, budget);
            assert_current_identity(&worker, &peer);
            assert_eq!(
                peer.authority_for_test()
                    .snapshot_projection_valid()
                    .unwrap(),
                valid
            );
            assert_eq!(worker.model.sheets[0].charts.len(), 1);
            assert_eq!(worker.model.tables.len(), 1);
            assert!(worker.model.sheets[2].iter_cells().next().is_none());
            assert_eq!(worker.preserved.shared_string_cells[0][&(0, 2)], 0);
            assert_eq!(worker.preserved.shared_string_cells[0][&(0, 3)], 1);
        }
        for context in [
            None,
            Some(CalculationOptions { now_serial: None }),
            Some(CalculationOptions {
                now_serial: Some(-0.0),
            }),
            Some(CalculationOptions {
                now_serial: Some(f64::from_bits(0x7ff8_0000_0000_0017)),
            }),
        ] {
            let worker = worker(&bytes);
            let mut encoder = WorkbookSnapshotEncoder::new(&worker, context, budget).unwrap();
            let mut chunks = Vec::new();
            while let Some(chunk) = encoder.next(&worker).unwrap() {
                chunks.push(chunk);
            }
            let (_, decoded) = completed_builder(&chunks, budget)
                .finish()
                .unwrap()
                .into_parts();
            assert_eq!(
                context.map(|options| options.now_serial.map(f64::to_bits)),
                decoded.map(|options| options.now_serial.map(f64::to_bits)),
            );
        }
    }
}

#[test]
fn snapshot_initial_save_identity() {
    let bytes = source(false, false);
    for budget in budgets() {
        for worker in [
            Workbook::open(&bytes).unwrap(),
            Workbook::open_for_read(&bytes).unwrap(),
        ] {
            let peer = hydrate(&worker, budget);
            assert!(peer.source_package_is_unmaterialized_for_test());
            assert_eq!(worker.save().unwrap(), bytes);
            assert_eq!(peer.save().unwrap(), bytes);
            assert_edited_identity(&worker, &peer);
        }
        let worker = worker(&bytes);
        let peer = hydrate(&worker, budget);
        assert_eq!(worker.save().unwrap(), peer.save().unwrap());
    }
}

#[test]
fn source_conditional_formats_and_dxfs_use_binary_snapshots_losslessly() {
    for (with_cf, with_dxf) in [(true, false), (false, true), (true, true)] {
        let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        let formats = format!(
            r#"<conditionalFormatting sqref="A1 A3:A5"><cfRule type="expression" priority="1" {}><formula>A1&gt;0</formula></cfRule><cfRule type="dataBar" priority="2"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF123456"/></dataBar></cfRule></conditionalFormatting>"#,
            if with_dxf { r#"dxfId="0""# } else { "" }
        );
        for (name, data) in &mut parts {
            if with_cf && name == "xl/worksheets/sheet1.xml" {
                *data = std::str::from_utf8(data)
                    .unwrap()
                    .replace("</worksheet>", &format!("{formats}</worksheet>"))
                    .into_bytes();
            }
            if with_dxf && name == "xl/styles.xml" {
                *data = std::str::from_utf8(data).unwrap()
                    .replace("</styleSheet>", r#"<dxfs count="2"><dxf><font><b/><color rgb="FF123456"/></font></dxf><dxf><numFmt numFmtId="14" formatCode="0%"/></dxf></dxfs></styleSheet>"#)
                    .into_bytes();
            }
        }
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        for budget in budgets() {
            for mut worker in [
                Workbook::open(&bytes).unwrap(),
                Workbook::open_for_read(&bytes).unwrap(),
                worker(&bytes),
            ] {
                let chunks = encode(&worker, budget);
                let (builder, _) = completed_builder_with_step_budget(&chunks, budget);
                let (mut peer, _) = builder.finish().unwrap().into_parts();
                assert!(peer.source_package_is_unmaterialized_for_test());
                assert_eq!(peer.model, worker.model);
                assert_eq!(
                    peer.authority_for_test().materialize().unwrap(),
                    worker.authority_for_test().materialize().unwrap()
                );
                let projected = peer.authority_for_test().materialize().unwrap();
                assert_eq!(peer.model.styles.dxfs, projected.styles.dxfs);
                for (sheet, projected) in peer.model.sheets.iter().zip(&projected.sheets) {
                    assert_eq!(sheet.conditional_formats, projected.conditional_formats);
                }
                assert_eq!(peer.save().unwrap(), worker.save().unwrap());
                for workbook in [&mut worker, &mut peer] {
                    // the edit recalculates the fixture's volatile RAND(); one seed draws alike.
                    workbook.set_rand_seed(Some(7));
                    workbook
                        .edit_cell(SheetId(0), CellRef::new(0, 0), "7", context())
                        .unwrap();
                }
                let saved = peer.save().unwrap();
                assert_eq!(saved, worker.save().unwrap());
                let restored = ooxml_opc::unzip_parts(&saved).unwrap();
                let style = |parts: &[(String, Vec<u8>)]| {
                    parts
                        .iter()
                        .find(|(name, _)| name == "xl/styles.xml")
                        .unwrap()
                        .1
                        .clone()
                };
                assert_eq!(style(&restored), style(&parts));
                if with_cf {
                    let (_, sheet) = restored
                        .iter()
                        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
                        .unwrap();
                    assert!(std::str::from_utf8(sheet).unwrap().contains(&formats));
                }
            }
        }
    }
}

#[test]
fn snapshot_rebuilt_package_identity() {
    let bytes = source(false, false);
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, data) = parts
        .iter_mut()
        .find(|(name, _)| name == "xl/worksheets/sheet1.xml")
        .unwrap();
    *data = std::str::from_utf8(data)
        .unwrap()
        .replace("SUM(Items[Qty])+Input", "SUM(A5:A6)+Input")
        .into_bytes();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    for budget in budgets() {
        let mut worker = worker(&bytes);
        let mut peer = hydrate(&worker, budget);
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert_edited_identity(&worker, &peer);
        assert!(!peer.source_package_is_unmaterialized_for_test());
        for workbook in [&mut worker, &mut peer] {
            workbook
                .edit_cell(SheetId(0), CellRef::new(0, 0), "7", context())
                .unwrap();
        }
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.recalculate_all(context()),
            peer.recalculate_all(context())
        );
        assert_edited_identity(&worker, &peer);
        worker.set_active_sheet(SheetId(0)).unwrap();
        peer.set_active_sheet(SheetId(0)).unwrap();
        assert_edited_identity(&worker, &peer);
        for workbook in [&mut worker, &mut peer] {
            workbook
                .apply_ops(
                    vec![Op::InsertRows {
                        sheet: SheetId(1),
                        at: 0,
                        count: 1,
                    }],
                    context(),
                )
                .unwrap();
        }
        assert_edited_identity(&worker, &peer);
    }
}

#[test]
fn snapshot_range_format_and_set_cell_first_edits_use_fast_paths() {
    let bytes = source(false, false);
    for budget in budgets() {
        let source = worker(&bytes);
        for kind in 0..3 {
            let mut fast = hydrate(&source, budget);
            let mut oracle = hydrate(&source, budget);
            assert!(
                fast.authority_for_test()
                    .snapshot_projection_valid()
                    .unwrap()
            );
            assert!(
                oracle
                    .authority_for_test()
                    .snapshot_projection_valid()
                    .unwrap()
            );
            let (fast_events, _fast_subscription) = observe(&fast);
            let (oracle_events, _oracle_subscription) = observe(&oracle);
            let apply = |workbook: &mut Workbook| match kind {
                0 => workbook.edit_cell(SheetId(0), CellRef::new(0, 0), "8", context()),
                1 => workbook.patch_range_style(
                    SheetId(0),
                    CellRange::parse_a1("A1:B2").unwrap(),
                    crate::StylePatch {
                        bold: Some(true),
                        fill_color: Some("#123456".into()),
                        ..crate::StylePatch::default()
                    },
                    context(),
                ),
                _ => workbook.set_range_number_format(
                    SheetId(0),
                    CellRange::parse_a1("B2").unwrap(),
                    xlsx_ops::NumberFormatMutation::Currency,
                    context(),
                ),
            };
            let cells = crate::authority::fast_set_cell_count();
            let formats = crate::authority::fast_range_format_count();
            let materializations = crate::authority::full_materializations();
            let hydrations = crate::authority::local_hydrations();
            let result = apply(&mut fast).unwrap();
            assert!(result.applied);
            assert_eq!(
                crate::authority::fast_set_cell_count() - cells,
                usize::from(kind == 0)
            );
            assert_eq!(
                crate::authority::fast_range_format_count() - formats,
                usize::from(kind != 0)
            );
            assert_eq!(crate::authority::full_materializations(), materializations);
            assert_eq!(crate::authority::local_hydrations(), hydrations);
            let expected =
                crate::authority::with_full_materialization(|| apply(&mut oracle)).unwrap();
            assert_eq!(result, expected);
            assert_events(&fast_events, &oracle_events);
            assert_eq!(fast.model(), oracle.model());
            assert_eq!(
                fast.authority_for_test().encode_state_as_update_v1(),
                oracle.authority_for_test().encode_state_as_update_v1()
            );
            assert_eq!(fast.sheet_info().unwrap(), oracle.sheet_info().unwrap());
            assert_edited_identity(&fast, &oracle);
        }
    }
}

#[test]
fn snapshot_next_edit_identity() {
    let bytes = source(false, false);
    for budget in budgets() {
        let mut worker = worker(&bytes);
        let mut peer = hydrate(&worker, budget);
        assert!(
            worker
                .authority_for_test()
                .snapshot_projection_valid()
                .unwrap()
        );
        assert!(
            peer.authority_for_test()
                .snapshot_projection_valid()
                .unwrap()
        );
        let (worker_events, _worker_subscription) = observe(&worker);
        let (peer_events, _peer_subscription) = observe(&peer);
        let before = crate::authority::fast_set_cell_count();
        assert_eq!(
            worker
                .edit_cell(SheetId(0), CellRef::new(0, 0), "8", context())
                .unwrap(),
            peer.edit_cell(SheetId(0), CellRef::new(0, 0), "8", context())
                .unwrap(),
        );
        assert_eq!(crate::authority::fast_set_cell_count() - before, 2);
        assert_events(&worker_events, &peer_events);
        assert!(peer.source_package_is_unmaterialized_for_test());
        assert_edited_identity(&worker, &peer);
        let ops = vec![
            Op::SetCell {
                sheet: SheetId(0),
                at: CellRef::new(4, 1),
                cell: CellState {
                    value: CellValue::Number { value: 12.0 },
                    formula: None,
                    style: Some(0),
                },
            },
            Op::SetCell {
                sheet: SheetId(1),
                at: CellRef::new(2, 2),
                cell: CellState {
                    value: CellValue::Number { value: 4.0 },
                    formula: Some("Data!A1+2".to_owned()),
                    style: None,
                },
            },
            Op::SetCell {
                sheet: SheetId(0),
                at: CellRef::new(5, 0),
                cell: CellState {
                    value: CellValue::Number { value: 6.0 },
                    formula: None,
                    style: None,
                },
            },
        ];
        assert_eq!(
            worker.apply_ops(ops.clone(), context()).unwrap(),
            peer.apply_ops(ops, context()).unwrap(),
        );
        assert_events(&worker_events, &peer_events);
        assert_edited_identity(&worker, &peer);
    }
}

#[test]
fn snapshot_replay_history_identity() {
    let bytes = source(false, false);
    for budget in budgets() {
        let mut worker = worker(&bytes);
        let mut peer = hydrate(&worker, budget);
        assert!(peer.preserved_undo.is_empty());
        assert!(peer.preserved_redo.is_empty());
        assert!(peer.update_observers.lock().unwrap().listeners.is_empty());
        assert_eq!(peer.update_observers.lock().unwrap().next_id, 0);
        let (worker_events, _worker_subscription) = observe(&worker);
        let (peer_events, _peer_subscription) = observe(&peer);
        assert_events(&worker_events, &peer_events);
        assert_eq!(
            worker
                .edit_cell(SheetId(0), CellRef::new(0, 0), "2", context())
                .unwrap(),
            peer.edit_cell(SheetId(0), CellRef::new(0, 0), "2", context())
                .unwrap(),
        );
        assert!(worker_events.lock().unwrap().is_empty());
        assert_eq!(
            worker
                .edit_cell(SheetId(99), CellRef::new(0, 0), "3", context())
                .unwrap_err()
                .to_string(),
            peer.edit_cell(SheetId(99), CellRef::new(0, 0), "3", context())
                .unwrap_err()
                .to_string(),
        );
        for workbook in [&mut worker, &mut peer] {
            workbook
                .edit_cell(SheetId(0), CellRef::new(0, 0), "6", context())
                .unwrap();
        }
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.undo(context()).unwrap(),
            peer.undo(context()).unwrap()
        );
        assert_events(&worker_events, &peer_events);
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.redo(context()).unwrap(),
            peer.redo(context()).unwrap()
        );
        assert_edited_identity(&worker, &peer);
        let ops = vec![Op::AddSheet {
            index: 1,
            name: "Added".to_owned(),
        }];
        assert_eq!(
            worker.apply_ops(ops.clone(), context()).unwrap(),
            peer.apply_ops(ops, context()).unwrap(),
        );
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.undo(context()).unwrap(),
            peer.undo(context()).unwrap()
        );
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.redo(context()).unwrap(),
            peer.redo(context()).unwrap()
        );
        assert_edited_identity(&worker, &peer);
        let frame = worker.model.sheets[0].charts[0].frame_id();
        assert_eq!(
            worker
                .move_chart(SheetId(0), &frame, 20.0, 10.0, context())
                .unwrap(),
            peer.move_chart(SheetId(0), &frame, 20.0, 10.0, context())
                .unwrap(),
        );
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.undo(context()).unwrap(),
            peer.undo(context()).unwrap()
        );
        assert_edited_identity(&worker, &peer);
        assert_eq!(
            worker.redo(context()).unwrap(),
            peer.redo(context()).unwrap()
        );
        assert_edited_identity(&worker, &peer);
        assert_events(&worker_events, &peer_events);
    }
}

fn proposal() -> ProposalRequest {
    ProposalRequest {
        agent_id: "test".to_owned(),
        note: Some(String::new()),
        edits: vec![ProposalEditInput {
            sheet: SheetId(0),
            cell: CellRef::new(0, 0),
            input: "6".to_owned(),
            number_format: None,
        }],
    }
}

fn request(workbook: &Workbook, sheet: usize) -> EditRequest {
    EditRequest {
        expect_version: workbook.version(),
        source: Default::default(),
        history: Default::default(),
        calculation: CalculationRequest::default(),
        steps: vec![EditStep::new(EditOperation::SetCellInputs {
            target: RangeTarget {
                sheet_id: format!("sheet:{sheet}"),
                range: RangeAddress::A1 {
                    a1: "A1".to_owned(),
                },
            },
            inputs: vec![vec!["5".to_owned()]],
        })],
    }
}

#[test]
fn snapshot_facts_behavior_identity() {
    let bytes = source(true, true);
    for budget in budgets() {
        let mut worker = worker(&bytes);
        let mut peer = hydrate(&worker, budget);
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        };
        for sheet in [SheetId(0), SheetId(1), SheetId(2)] {
            assert_eq!(
                worker.sheet_info_for(sheet).unwrap(),
                peer.sheet_info_for(sheet).unwrap()
            );
            assert_eq!(
                worker.display_list_for(sheet, &viewport).unwrap(),
                peer.display_list_for(sheet, &viewport).unwrap(),
            );
        }
        assert!(peer.source_package_is_unmaterialized_for_test());
        for sheet in [0, 1] {
            assert_eq!(
                format!(
                    "{:?}",
                    worker.validate_edits(&request(&worker, sheet)).unwrap()
                ),
                format!("{:?}", peer.validate_edits(&request(&peer, sheet)).unwrap()),
            );
        }
        let ops = vec![Op::RenameSheet {
            sheet: SheetId(0),
            name: "Renamed".to_owned(),
        }];
        assert_eq!(
            worker
                .apply_ops(ops.clone(), context())
                .unwrap_err()
                .to_string(),
            peer.apply_ops(ops, context()).unwrap_err().to_string(),
        );
        assert_eq!(
            worker.propose(proposal(), context()).unwrap(),
            peer.propose(proposal(), context()).unwrap(),
        );
        assert_eq!(
            worker.display_list_for(SheetId(0), &viewport).unwrap(),
            peer.display_list_for(SheetId(0), &viewport).unwrap(),
        );
        assert!(peer.source_package_is_unmaterialized_for_test());
        let options = XlsxExportOptions::default();
        assert_eq!(
            serde_json::to_value(worker.export_structured(&options).unwrap().unwrap().content,)
                .unwrap(),
            serde_json::to_value(peer.export_structured(&options).unwrap().unwrap().content)
                .unwrap(),
        );
        assert!(!peer.source_package_is_unmaterialized_for_test());
    }
}

fn with_legacy_facts(chunks: Vec<Vec<u8>>, version: u8) -> Vec<Vec<u8>> {
    if version == 2 {
        return chunks;
    }
    assert_eq!(version, 1);
    let mut digest = Sha256::new();
    chunks
        .into_iter()
        .map(|chunk| {
            let (kind, ordinal, payload) = unframe(&chunk).unwrap();
            let mut transport = Reader::new(payload);
            let snapshot_id = transport.var_u64().unwrap();
            let logical_ordinal = transport.var_u64().unwrap();
            let length = transport.var_usize().unwrap();
            assert_eq!(transport.var_usize().unwrap(), 0);
            let logical = transport.rest();
            assert_eq!(logical.len(), length);
            let logical = match kind {
                ChunkKind::Facts => {
                    let (_, _, payload) = unframe(logical).unwrap();
                    let mut reader = Reader::new(payload);
                    let mut record = reader.bytes().unwrap().to_vec();
                    reader.finish().unwrap();
                    match record[0] {
                        0 => {
                            assert_eq!(record[1], 2);
                            record[1] = version;
                        }
                        1 => assert!(matches!(record.pop().unwrap(), 0 | 1)),
                        _ => {}
                    }
                    let mut writer = Writer::new();
                    writer.bytes(&record);
                    frame(kind, logical_ordinal, &writer.into_bytes())
                }
                ChunkKind::End => frame(kind, logical_ordinal, &digest.clone().finalize()),
                _ => {
                    digest.update(logical);
                    return chunk;
                }
            };
            if kind != ChunkKind::End {
                digest.update(&logical);
            }
            let mut writer = Writer::new();
            writer.var_u64(snapshot_id);
            writer.var_u64(logical_ordinal);
            writer.var_usize(logical.len());
            writer.var_usize(0);
            writer.raw(&logical);
            frame(kind, ordinal, &writer.into_bytes())
        })
        .collect()
}

#[test]
fn deferred_wrapper_probe_is_per_worksheet() {
    let mut model = WorkbookModel::default();
    let mut sheet = xlsx_model::Sheet::new("Sheet1");
    for row in 0..12_000 {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Number { value: 1.0 },
                formula: None,
                style: None,
            },
        );
    }
    model
        .sheets
        .extend([sheet, xlsx_model::Sheet::new("Sheet2")]);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
        .unwrap();
    *xml = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:m="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test">
        <sheetData><row r="1"><m:AlternateContent>
        <m:Choice Requires="x"><c r="A1"><f>Sheet1!A2*2</f><v>2</v></c></m:Choice>
        <m:Fallback><c r="A1"><f>Sheet1!A2*2</f><v>2</v></c></m:Fallback>
        </m:AlternateContent><c r="B1"><v>1</v></c></row></sheetData></worksheet>"#
        .to_vec();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let original = Workbook::open(&bytes).unwrap();
    let budget = budgets()[2];
    let cached = |workbook: &Workbook, sheet| {
        workbook
            .source_package
            .as_ref()
            .unwrap()
            .sheet_alternates_cached(sheet)
    };
    let mut workbook = hydrate(&original, budget);
    assert!(!cached(&workbook, 0));
    assert!(!cached(&workbook, 1));
    assert!(
        workbook
            .edit_cell(SheetId(0), CellRef::new(0, 0), "5", context())
            .unwrap()
            .applied
    );
    assert!(cached(&workbook, 0));
    assert!(!cached(&workbook, 1));

    let wrapped_error = |error| {
        matches!(
            error,
            crate::Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(message))
                if message.contains("Sheet2") && message.contains("mc:AlternateContent")
        )
    };
    assert!(wrapped_error(
        workbook
            .edit_cell(SheetId(1), CellRef::new(0, 0), "5", context())
            .unwrap_err()
    ));
    assert!(cached(&workbook, 1));
    assert!(workbook.source_package_is_unmaterialized_for_test());

    let mut workbook = hydrate(&original, budget);
    assert!(wrapped_error(
        workbook
            .edit_cell(SheetId(0), CellRef::new(1, 0), "5", context())
            .unwrap_err()
    ));
    assert!(cached(&workbook, 1));
    assert_eq!(workbook.model(), original.model());
    assert!(workbook.source_package_is_unmaterialized_for_test());
}

fn two_sheet_wrapper_source(choice: &str, fallback: &str) -> Vec<u8> {
    let mut model = WorkbookModel::default();
    let mut sheet = xlsx_model::Sheet::new("Sheet1");
    for (row, value) in [(0, 1.0), (1, 2.0)] {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Number { value },
                ..Cell::default()
            },
        );
    }
    model
        .sheets
        .extend([sheet, xlsx_model::Sheet::new("Sheet2")]);
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
        .unwrap();
    *xml = format!(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test" mc:Ignorable="x">
        <sheetData><row r="1"><mc:AlternateContent>
        <mc:Choice Requires="x">{choice}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback>
        </mc:AlternateContent></row></sheetData></worksheet>"#
    )
    .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn assert_wrapped_sheet_refusal(error: crate::Error) {
    assert!(matches!(
        error,
        crate::Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(message))
            if message.contains("Sheet2") && message.contains("mc:AlternateContent")
    ));
}

#[test]
fn deferred_edits_refuse_a_wrapped_cache_changed_by_earlier_recalculation() {
    let cell = r#"<c r="A1"><f>Sheet1!A2*2</f><v>3</v></c>"#;
    let bytes = two_sheet_wrapper_source(cell, cell);
    let budget = budgets()[2];
    let at = CellRef::new(0, 0);
    let wrapped = SheetId(1);
    let opened = Workbook::open(&bytes).unwrap();
    let recalculated = worker(&bytes);
    for (original, explicit) in [(&recalculated, false), (&opened, true)] {
        let mut workbook = hydrate(original, budget);
        if explicit {
            assert_eq!(
                workbook.recalculate_all(context()).changed,
                vec![CellAddress {
                    sheet: wrapped,
                    cell: at,
                }]
            );
            assert!(workbook.recalculate_all(context()).changed.is_empty());
        }
        assert_eq!(
            workbook.model().value(wrapped, at),
            CellValue::Number { value: 4.0 }
        );
        assert!(
            !workbook
                .source_package
                .as_ref()
                .unwrap()
                .sheet_alternates_cached(1)
        );
        let model = workbook.model().clone();
        let version = workbook.version();
        assert_wrapped_sheet_refusal(
            workbook
                .edit_cell(SheetId(0), at, "5", context())
                .unwrap_err(),
        );
        assert_eq!(workbook.model(), &model);
        assert_eq!(workbook.version(), version);
        assert!(!workbook.can_undo());
        assert!(
            workbook
                .source_package
                .as_ref()
                .unwrap()
                .sheet_alternates_cached(1)
        );
        assert!(workbook.source_package_is_unmaterialized_for_test());
        if explicit {
            assert_wrapped_sheet_refusal(workbook.save().unwrap_err());
        }
    }
}

#[test]
fn deferred_style_edits_recheck_a_wrapped_sheet_with_an_edited_filter() {
    let bytes = two_sheet_wrapper_source(r#"<c r="A1"><v>1</v></c>"#, r#"<c r="B1"><v>2</v></c>"#);
    let original = Workbook::open(&bytes).unwrap();
    let mut workbook = hydrate(&original, budgets()[2]);
    let filter_range = CellRange::parse_a1("A1:B2").unwrap();
    assert!(
        workbook
            .apply_ops(
                vec![Op::SetAutoFilter {
                    sheet: SheetId(1),
                    range: Some(filter_range),
                }],
                context(),
            )
            .unwrap()
            .applied
    );
    assert!(
        !workbook
            .source_package
            .as_ref()
            .unwrap()
            .sheet_alternates_cached(0)
    );
    let model = workbook.model().clone();
    let version = workbook.version();
    let at = CellRef::new(0, 0);
    assert_wrapped_sheet_refusal(
        workbook
            .edit_cell(SheetId(0), at, "50%", context())
            .unwrap_err(),
    );
    assert_wrapped_sheet_refusal(
        workbook
            .patch_range_style(
                SheetId(0),
                CellRange::new(at, at),
                crate::StylePatch {
                    bold: Some(true),
                    ..crate::StylePatch::default()
                },
                context(),
            )
            .unwrap_err(),
    );
    assert_eq!(workbook.model(), &model);
    assert_eq!(workbook.version(), version);
    assert!(workbook.source_package_is_unmaterialized_for_test());
    let saved = Workbook::open(&workbook.save().unwrap()).unwrap();
    let filter = |model: &xlsx_model::Workbook| {
        model.sheets[1]
            .auto_filter
            .as_ref()
            .map(|filter| (filter.range, filter.filter_columns.clone()))
    };
    assert_eq!(filter(saved.model()), filter(&model));
}

#[test]
fn deferred_sheet_add_and_move_only_probe_changed_worksheet_content() {
    let at = CellRef::new(0, 0);
    for value in [3.0, 4.0] {
        let mut model = WorkbookModel::default();
        model.sheets.push(xlsx_model::Sheet::new("Sheet1"));
        let mut sheet = xlsx_model::Sheet::new("Sheet2");
        sheet.set_cell(
            at,
            Cell {
                value: CellValue::Number { value },
                formula: Some("2+2".into()),
                style: None,
            },
        );
        model.sheets.push(sheet);
        model.defined_names.push(crate::DefinedName {
            name: "Local".into(),
            formula: "Sheet2!$A$1".into(),
            local_sheet: Some(SheetId(1)),
            hidden: false,
        });
        let parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let original = Workbook::open(&bytes).unwrap();
        for (op, new_index) in [
            (
                Op::AddSheet {
                    index: 0,
                    name: "New".into(),
                },
                SheetId(2),
            ),
            (Op::MoveSheet { from: 1, to: 0 }, SheetId(0)),
        ] {
            let mut workbook = hydrate(&original, budgets()[2]);
            assert!(workbook.apply_ops(vec![op], context()).unwrap().applied);
            assert_eq!(
                workbook.model().defined_names[0].local_sheet,
                Some(new_index)
            );
            assert_eq!(
                workbook.model().value(new_index, at),
                CellValue::Number { value: 4.0 }
            );
            let package = workbook.source_package.as_ref().unwrap();
            assert!(!package.sheet_alternates_cached(0));
            assert_eq!(package.sheet_alternates_cached(1), value != 4.0);
            assert!(workbook.source_package_is_unmaterialized_for_test());
        }
    }
}

#[test]
#[ignore]
fn measure_first_edit_wrapper_probe() {
    use std::time::Instant;

    const ROWS: u32 = 200_000;
    let mut model = WorkbookModel::default();
    for (name, columns) in [("Sheet1", 5), ("Sheet2", 1)] {
        let mut sheet = xlsx_model::Sheet::new(name);
        for row in 0..ROWS {
            for col in 0..columns {
                sheet.set_cell(
                    CellRef::new(row, col),
                    Cell {
                        value: CellValue::Number { value: 1.0 },
                        ..Cell::default()
                    },
                );
            }
        }
        model.sheets.push(sheet);
    }
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    drop(model);
    let (_, xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
        .unwrap();
    let closing_tag = b"</sheetData>";
    let offset = xml
        .windows(closing_tag.len())
        .rposition(|bytes| bytes == closing_tag)
        .unwrap();
    let row = ROWS + 1;
    let wrapped_row = format!(
        concat!(
            r#"<row r="{row}"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test">"#,
            r#"<mc:Choice Requires="x"><c r="A{row}"><v>1</v></c></mc:Choice>"#,
            r#"<mc:Fallback><c r="A{row}"><v>1</v></c></mc:Fallback>"#,
            "</mc:AlternateContent></row>",
        ),
        row = row,
    );
    drop(xml.splice(offset..offset, wrapped_row.bytes()));
    let sheet2_xml_bytes = xml.len();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    drop(parts);

    let mut workbook = Workbook::open(&bytes).unwrap();
    workbook.defer_source_package_for_test().unwrap();
    let cached = |workbook: &Workbook, sheet| {
        workbook
            .source_package
            .as_ref()
            .unwrap()
            .sheet_alternates_cached(sheet)
    };
    let measure = |workbook: &mut Workbook, sheet, input: &str| {
        let start = Instant::now();
        let result = workbook.edit_cell(sheet, CellRef::new(0, 0), input, context());
        let elapsed = start.elapsed();
        assert!(result.unwrap().applied);
        elapsed.as_secs_f64() * 1_000.0
    };
    let first_sheet1_ms = measure(&mut workbook, SheetId(0), "2");
    assert!(cached(&workbook, 0));
    assert!(!cached(&workbook, 1));
    let first_sheet2_ms = measure(&mut workbook, SheetId(1), "2");
    assert!(cached(&workbook, 1));
    let second_sheet2_ms = measure(&mut workbook, SheetId(1), "3");
    assert!(workbook.source_package_is_unmaterialized_for_test());
    println!(
        "PROBE first_sheet1_ms={first_sheet1_ms:.3} first_sheet2_ms={first_sheet2_ms:.3} second_sheet2_ms={second_sheet2_ms:.3} sheet2_xml_bytes={sheet2_xml_bytes}"
    );
}

#[test]
fn legacy_package_facts_restore_the_deferred_alternate_content_guard() {
    let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
    let worksheet = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet3.xml")
        .unwrap();
    worksheet.1 = br#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
        xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test">
        <sheetData><row r="1"><mc:AlternateContent>
        <mc:Choice Requires="x"><c r="A1"><v>1</v></c></mc:Choice>
        <mc:Fallback><c r="A1"><v>1</v></c></mc:Fallback>
        </mc:AlternateContent><c r="B1"><v>2</v></c></row></sheetData></worksheet>"#
        .to_vec();
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    let original = Workbook::open(&bytes).unwrap();
    let budget = budgets()[2];
    for facts_version in [1, 2] {
        let chunks = with_legacy_facts(encode(&original, budget), facts_version);
        let (legacy, _) = completed_builder(&chunks, budget)
            .finish()
            .unwrap()
            .into_parts();
        let resnapshotted = hydrate(&legacy, budget);
        for mut workbook in [legacy, resnapshotted] {
            assert!(workbook.source_package_is_unmaterialized_for_test());
            let model = workbook.model().clone();
            let version = workbook.version();
            let history = workbook.history_state();
            let error = workbook
                .edit_cell(SheetId(2), CellRef::new(0, 0), "5", context())
                .unwrap_err();
            assert!(matches!(
                error,
                crate::Error::Spreadsheet(xlsx_parse::ParseError::UnsupportedEdit(message))
                    if message.contains("Empty") && message.contains("mc:AlternateContent")
            ));
            assert_eq!(workbook.model(), &model);
            assert_eq!(workbook.version(), version);
            assert_eq!(workbook.history_state(), history);
            assert!(workbook.source_package_is_unmaterialized_for_test());
            assert_eq!(workbook.save().unwrap(), bytes);
            assert!(
                workbook
                    .edit_cell(SheetId(2), CellRef::new(0, 1), "5", context())
                    .unwrap()
                    .applied
            );
            let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
            for (col, value) in [(0, 1.0), (1, 5.0)] {
                assert_eq!(
                    reopened.model().sheets[2]
                        .cell(CellRef::new(0, col))
                        .unwrap()
                        .value,
                    CellValue::Number { value }
                );
            }
        }
    }
}

#[test]
fn snapshot_calculation_lists_advance_one_address_at_a_time() {
    let bytes = source(false, false);
    let mut worker = worker(&bytes);
    let address = |sheet, cell: &str| CellAddress {
        sheet: SheetId(sheet),
        cell: CellRef::parse_a1(cell).unwrap(),
    };
    worker.last_calculation = crate::CalculationResult {
        changed: vec![address(1, "$B$2"), address(0, "C$4"), address(1, "$B$2")],
        cycle_cells: vec![address(2, "A1"), address(0, "$D5")],
        limited_cells: vec![address(0, "E6")],
        budget_exhausted: false,
        unevaluated_cells: Vec::new(),
    };
    let budget = SnapshotBudget::new(1, usize::MAX).unwrap();
    let chunks = encode(&worker, budget);
    let mut builder = WorkbookSnapshotBuilder::new();
    builder.push(&chunks[0]).unwrap();
    builder.advance(budget).unwrap();
    let mut addresses = 0;
    for chunk in &chunks[1..] {
        let kind = unframe(chunk).unwrap().0;
        builder.push(chunk).unwrap();
        builder.advance(budget).unwrap();
        if kind == ChunkKind::Header {
            addresses += 1;
            let calculation = &builder.header.as_ref().unwrap().header.last_calculation;
            assert_eq!(
                calculation.changed.len()
                    + calculation.cycle_cells.len()
                    + calculation.limited_cells.len(),
                addresses,
            );
        }
    }
    assert_eq!(addresses, 6);
    for _ in 0..100_000 {
        if builder.advance(budget).unwrap().is_ready() {
            break;
        }
    }
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_eq!(peer.last_calculation, worker.last_calculation);
}

#[test]
fn snapshot_transport_fragments_and_hydration_cap() {
    let bytes = source(false, false);
    let worker = worker(&bytes);
    let small = SnapshotBudget::new(1, 64).unwrap();
    let encoder = WorkbookSnapshotEncoder::new(&worker, None, small).unwrap();
    assert!(encoder.split_fallback_reason().is_some());
    let chunks = encode(&worker, small);
    assert!(unframe(&chunks[1]).unwrap().0 == ChunkKind::Header);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
    }
    let mut refused = false;
    for _ in 0..100_000 {
        match builder.advance(small) {
            Ok(progress) => assert!(!progress.is_ready()),
            Err(error) => {
                assert!(error.to_string().contains("advance byte budget"));
                refused = true;
                break;
            }
        }
    }
    assert!(refused);
    let large = SnapshotBudget::new(1, usize::MAX).unwrap();
    while !builder.advance(large).unwrap().is_ready() {}
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_empty_sheet_authority_finalization_drains_within_each_advance() {
    let worker = Workbook::from_model(WorkbookModel {
        sheets: (0..20_000)
            .map(|index| crate::Sheet::new(format!("S{index}")))
            .collect(),
        ..WorkbookModel::default()
    })
    .unwrap();
    let budget = SnapshotBudget::new(1, 1_048_576).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, None, budget).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    let mut drained = 0;
    while let Some(chunk) = encoder.next(&worker).unwrap() {
        builder.push(&chunk).unwrap();
        assert_step_budget(budget);
        builder.advance(budget).unwrap();
        assert_step_budget(budget);
        drained += crate::snapshot::step::drained_entries();
    }
    let mut steps = 0;
    loop {
        let ready = builder.advance(budget).unwrap().is_ready();
        let work = assert_step_budget(budget);
        let count = crate::snapshot::step::drained_entries();
        assert!(count <= work.records);
        drained += count;
        steps += 1;
        if ready {
            break;
        }
        assert!(steps < 2_000_000);
    }
    assert!(drained >= 100_000);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_fragment_declaration_allocates_only_received_bytes_and_releases_them() {
    let before = FRAGMENT_ALLOCATED_BYTES.get();
    let mut payload = Writer::new();
    payload.var_u64(1);
    payload.var_u64(0);
    payload.var_usize(64 * 1024 * 1024);
    payload.var_usize(0);
    payload.raw(&[1]);
    let mut builder = WorkbookSnapshotBuilder::new();
    builder
        .push(&frame(ChunkKind::Header, 0, &payload.into_bytes()))
        .unwrap();
    assert!(FRAGMENT_ALLOCATED_BYTES.get() - before <= 1 + FRAGMENT_BLOCK_BYTES);
    assert_eq!(builder.fragment.as_ref().unwrap().received, 1);
    drop(builder);
    assert_eq!(FRAGMENT_ALLOCATED_BYTES.get(), before);
}

#[test]
fn snapshot_fragment_assembly_copies_within_each_advance() {
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap();
    let transport = SnapshotBudget::new(1, 64).unwrap();
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let chunks = encode(&worker, transport);
    let (builder, _) = completed_builder_with_step_budget(&chunks, budget);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_large_inline_text_aggregate_uses_bounded_fallback() {
    struct Limit(usize);
    impl Drop for Limit {
        fn drop(&mut self) {
            crate::snapshot::yrs_split::WHOLE_UPDATE_LIMIT.set(self.0);
        }
    }
    let previous = crate::snapshot::yrs_split::WHOLE_UPDATE_LIMIT.replace(4_084);
    let _limit = Limit(previous);
    let mut sheet = crate::Sheet::new("Data");
    for row in 0..16 {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Text {
                    value: "x".repeat(1_024),
                },
                formula: None,
                style: None,
            },
        );
    }
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    assert!(worker.encode_state_as_update_v1().len() > logical_byte_limit());
    let transport = SnapshotBudget::new(1, 64).unwrap();
    let budget = SnapshotBudget::new(1, 65_536).unwrap();
    let chunks = encode(&worker, transport);
    let (builder, _) = completed_builder_with_step_budget(&chunks, budget);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
    assert_eq!(
        worker.encode_state_as_update_v1(),
        peer.encode_state_as_update_v1()
    );
}

#[test]
fn snapshot_short_cells_accept_a_smaller_receiver_byte_budget() {
    let mut sheet = crate::Sheet::new("Data");
    for row in 0..4_000 {
        sheet.set_cell(
            CellRef::new(row, 0),
            Cell {
                value: CellValue::Number {
                    value: f64::from(row),
                },
                formula: None,
                style: None,
            },
        );
    }
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    })
    .unwrap();
    let transport = SnapshotBudget::new(2_048, 65_536).unwrap();
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    let chunks = encode(&worker, transport);
    assert!(decoded_snapshot(&chunks).iter().any(|(kind, _, payload)| {
        *kind == ChunkKind::Yrs && payload.len() > budget.max_bytes()
    }));
    let (builder, _) = completed_builder_with_step_budgets(&chunks, transport, budget);
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_two_empty_sheets_require_a_consistent_storage_minimum() {
    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data"), crate::Sheet::new("Other")],
        ..WorkbookModel::default()
    })
    .unwrap();
    let budget = SnapshotBudget::new(1, 256).unwrap();
    assert!(size_of::<xlsx_model::Sheet>() > budget.max_bytes());
    let chunks = encode(&worker, budget);
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in &chunks {
        builder.push(chunk).unwrap();
        let failure = builder.advance(budget).unwrap_err();
        assert_eq!(
            failure.to_string(),
            "snapshot storage exceeds advance byte budget"
        );
        assert_step_budget(budget);
    }
    let larger = SnapshotBudget::new(1, 16_384).unwrap();
    loop {
        let ready = builder.advance(larger).unwrap().is_ready();
        assert_step_budget(larger);
        if ready {
            break;
        }
    }
    let (peer, _) = builder.finish().unwrap().into_parts();
    assert_current_identity(&worker, &peer);
}

#[test]
fn snapshot_rejects_duplicate_sheet_names_and_invalid_cells_before_ready() {
    let budget = SnapshotBudget::new(1, 16_384).unwrap();
    for invalid in 0..5 {
        let mut worker = Workbook::from_model(WorkbookModel {
            sheets: vec![crate::Sheet::new("Data"), crate::Sheet::new("Other")],
            ..WorkbookModel::default()
        })
        .unwrap();
        match invalid {
            0 => worker.model.sheets[1].name = "data".to_owned(),
            1 => worker.model.sheets[1].name = "Bad/Name".to_owned(),
            2 => worker.model.sheets[0].set_cell(
                CellRef::new(0, 0),
                Cell {
                    value: CellValue::Number { value: f64::NAN },
                    ..Cell::default()
                },
            ),
            3 => worker.model.sheets[0].set_cell(
                CellRef::new(xlsx_model::MAX_ROWS, 0),
                Cell {
                    value: CellValue::Bool { value: true },
                    ..Cell::default()
                },
            ),
            _ => worker.model.sheets[0].set_cell(
                CellRef::new(0, 0),
                Cell {
                    value: CellValue::Bool { value: true },
                    style: Some(u32::MAX),
                    formula: None,
                },
            ),
        }
        let chunks = encode(&worker, budget);
        let mut builder = WorkbookSnapshotBuilder::new();
        for chunk in &chunks {
            builder.push(chunk).unwrap();
            builder.advance(budget).unwrap();
        }
        assert!(builder.ended);
        let mut refused = false;
        for _ in 0..10_000 {
            match builder.advance(budget) {
                Ok(progress) => assert!(!progress.is_ready()),
                Err(_) => {
                    refused = true;
                    break;
                }
            }
        }
        assert!(refused);
        assert!(builder.finish().is_err());
    }
}

#[test]
fn snapshot_lineage_uses_cached_authority_revision_for_every_fragment() {
    use yrs::updates::decoder::Decode;
    use yrs::{Doc, Map, ReadTxn, StateVector, Transact, Update, WriteTxn};

    let worker = Workbook::from_model(WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap();
    for client in 1..=128 {
        let peer = Doc::with_client_id(client);
        {
            let mut txn = peer.transact_mut();
            txn.get_or_insert_map("snapshot-lineage").insert(
                &mut txn,
                client.to_string(),
                client as i64,
            );
        }
        let bytes = peer
            .transact()
            .encode_state_as_update_v1(&StateVector::default());
        worker
            .authority_for_test()
            .snapshot_transaction_for_test()
            .apply_update(Update::decode_v1(&bytes).unwrap())
            .unwrap();
    }
    let transport = SnapshotBudget::new(1, 64).unwrap();
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, None, transport).unwrap();
    let before = crate::authority::SNAPSHOT_VECTOR_ENCODINGS.get();
    let mut fragments = 0;
    while encoder.next(&worker).unwrap().is_some() {
        fragments += 1;
    }
    assert!(fragments > 128);
    assert_eq!(crate::authority::SNAPSHOT_VECTOR_ENCODINGS.get(), before);
    let mut encoder = WorkbookSnapshotEncoder::new(&worker, None, transport).unwrap();
    assert!(encoder.next(&worker).unwrap().is_some());
    let revision = worker.authority_for_test().snapshot_revision();
    drop(worker.authority_for_test().snapshot_transaction_for_test());
    assert_eq!(worker.authority_for_test().snapshot_revision(), revision);
    assert!(encoder.next(&worker).unwrap().is_some());
    {
        let mut txn = worker.authority_for_test().snapshot_transaction_for_test();
        txn.get_or_insert_map("snapshot-lineage")
            .insert(&mut txn, "changed", 1);
    }
    let failure = encoder.next(&worker).unwrap_err();
    assert_eq!(failure.to_string(), "snapshot workbook lineage has changed");
}

/// A1 holds a date-sized serial under builtin id 14, which the workbook
/// declares as `0.00`.
fn declared_builtin_model() -> WorkbookModel {
    let mut model = WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    model.styles.num_fmts.push((14, "0.00".into()));
    model.styles.cell_xfs.push(xlsx_model::styles::Xf {
        num_fmt_id: Some(14),
        ..xlsx_model::styles::Xf::default()
    });
    model.sheets[0].set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 45_000.0 },
            style: Some(0),
            ..Cell::default()
        },
    );
    model
}

fn a1_display(model: &WorkbookModel) -> String {
    let cell = model.sheets[0].cell(CellRef::new(0, 0)).unwrap();
    xlsx_render::display_text(&model.styles, model.date_system, cell)
}

/// what schema 6 displayed for A1: the builtin, whatever the workbook declares.
fn builtin_a1_display() -> String {
    "3/15/23".to_string()
}

#[test]
fn schema_6_snapshot_with_a_declared_builtin_restores_its_builtin_display() {
    let model = declared_builtin_model();
    let displayed = builtin_a1_display();
    assert_eq!(a1_display(&model), "45000.00");
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    for budget in budgets() {
        let (peer, _) = completed_builder(&encode(&worker, budget), budget)
            .finish()
            .unwrap()
            .into_parts();
        let (again, _) = completed_builder(&encode(&peer, budget), budget)
            .finish()
            .unwrap()
            .into_parts();
        for restored in [&peer, &again] {
            assert_eq!(a1_display(&restored.model), displayed);
        }
    }
}

#[test]
fn restored_schema_6_snapshot_stages_updates_at_its_own_schema() {
    let model = declared_builtin_model();
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    let budget = budgets()[2];
    let (peer, _) = completed_builder(&encode(&worker, budget), budget)
        .finish()
        .unwrap()
        .into_parts();
    let staged = peer
        .authority_for_test()
        .stage_updates_v1(&[yrs::Update::EMPTY_V1], None)
        .unwrap();
    assert_eq!(a1_display(&staged.model), builtin_a1_display());
}

/// A1 holds an unstyled number in a workbook that declares General as `0.00`.
fn declared_general_model() -> WorkbookModel {
    let mut model = WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    model.styles.num_fmts.push((0, "0.00".into()));
    model.sheets[0].set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: 12.0 },
            ..Cell::default()
        },
    );
    model
}

#[test]
fn peers_sharing_a_schema_6_state_accept_each_others_updates() {
    let model = declared_builtin_model();
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    let budget = budgets()[2];
    let (restored, _) = completed_builder(&encode(&worker, budget), budget)
        .finish()
        .unwrap()
        .into_parts();
    let fresh =
        crate::authority::WorkbookAuthority::from_source(&model, Some(92), &[], None).unwrap();
    let crate::authority::SnapshotAdoption::Replacement(mut adopted) =
        fresh.snapshot_replacement(&restored.authority_for_test().encode_state_as_update_v1())
    else {
        panic!("a fresh replica should adopt the shared state");
    };
    let at = CellRef::new(1, 0);
    adopted
        .apply_ops(
            &[Op::SetCell {
                sheet: SheetId(0),
                at,
                cell: CellState {
                    value: CellValue::Number { value: 7.0 },
                    ..CellState::default()
                },
            }],
            crate::authority::SyncOrigin::User,
            &xlsx_model::Stylesheet::default(),
        )
        .unwrap();
    let staged = restored
        .authority_for_test()
        .stage_updates_v1(&[&adopted.encode_state_as_update_v1()], None)
        .unwrap();
    assert_eq!(
        staged.model.sheets[0].cell(at).map(|cell| &cell.value),
        Some(&CellValue::Number { value: 7.0 })
    );
}

#[test]
fn adopting_a_schema_6_state_keeps_unstyled_cells_general() {
    let model = declared_general_model();
    let shared = crate::authority::schema_6_authority(&model, 91);
    assert_eq!(a1_display(&shared.materialize().unwrap()), "12");
    let fresh =
        crate::authority::WorkbookAuthority::from_source(&model, Some(92), &[], None).unwrap();
    let crate::authority::SnapshotAdoption::Replacement(adopted) =
        fresh.snapshot_replacement(&shared.encode_state_as_update_v1())
    else {
        panic!("a fresh replica should adopt the shared state");
    };
    assert_eq!(a1_display(&adopted.materialize().unwrap()), "12");
}

#[test]
fn builtins_applied_after_a_schema_6_restore_survive_save_and_reopen() {
    let mut model = declared_builtin_model();
    let dated = CellRef::new(0, 1);
    let captured = CellRef::new(0, 2);
    for at in [dated, captured] {
        model.sheets[0].set_cell(
            at,
            Cell {
                value: CellValue::Number { value: 45_000.0 },
                ..Cell::default()
            },
        );
    }
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    let budget = budgets()[2];
    let (mut peer, _) = completed_builder(&encode(&worker, budget), budget)
        .finish()
        .unwrap()
        .into_parts();
    peer.set_range_number_format(
        SheetId(0),
        xlsx_model::CellRange::new(dated, dated),
        xlsx_ops::NumberFormatMutation::Date,
        context(),
    )
    .unwrap();
    let builtin = xlsx_model::CellFormat {
        number_format: xlsx_model::NumberFormat::Builtin { id: 14 },
        ..xlsx_model::CellFormat::default()
    };
    peer.apply_format(
        SheetId(0),
        xlsx_model::CellRange::new(captured, captured),
        xlsx_ops::CapturedFormat {
            rows: 1,
            columns: 1,
            formats: vec![builtin],
            kept: Vec::new(),
            source_styles: Vec::new(),
            source_formats: Vec::new(),
        },
        context(),
    )
    .unwrap();
    let reopened = Workbook::open(&peer.save().unwrap()).unwrap();
    let model = reopened.model();
    for at in [dated, captured] {
        let cell = model.sheets[0].cell(at).unwrap();
        assert_eq!(
            xlsx_render::display_text(&model.styles, model.date_system, cell),
            "45000.00",
            "{at:?}"
        );
    }
}

#[test]
fn snapshots_of_a_workbook_declaring_general_restore() {
    let worker = Workbook::from_model(declared_general_model()).unwrap();
    for budget in budgets() {
        let (peer, _) = completed_builder(&encode(&worker, budget), budget)
            .finish()
            .unwrap()
            .into_parts();
        assert_eq!(a1_display(&peer.model), "12");
    }
}

const MINUS_ACCOUNTING: &str = r#"_-* #,##0_-;\-* #,##0_-;_-* "-"_-;_-@_-"#;

/// A1 holds -1234 under builtin id 41, which the workbook declares as an
/// accounting code with a minus sign.
fn declared_accounting_model() -> WorkbookModel {
    let mut model = WorkbookModel {
        sheets: vec![crate::Sheet::new("Data")],
        ..WorkbookModel::default()
    };
    model.styles.num_fmts.push((41, MINUS_ACCOUNTING.into()));
    model.styles.cell_xfs.push(xlsx_model::styles::Xf {
        num_fmt_id: Some(41),
        ..xlsx_model::styles::Xf::default()
    });
    model.sheets[0].set_cell(
        CellRef::new(0, 0),
        Cell {
            value: CellValue::Number { value: -1234.0 },
            style: Some(0),
            ..Cell::default()
        },
    );
    model
}

#[test]
fn a_new_seed_of_a_declared_builtin_id_restores_the_workbooks_own_code() {
    let worker = Workbook::from_model(declared_accounting_model()).unwrap();
    let custom = xlsx_model::NumberFormat::Custom {
        pattern: MINUS_ACCOUNTING.into(),
    };
    for budget in budgets() {
        let (peer, _) = completed_builder(&encode(&worker, budget), budget)
            .finish()
            .unwrap()
            .into_parts();
        let shown = a1_display(&peer.model);
        assert!(shown.contains('-') && !shown.contains('('), "{shown}");
        let cell = peer.model.sheets[0].cell(CellRef::new(0, 0)).unwrap();
        let format = peer.model.styles.cell_format(cell.style);
        assert_eq!(format.number_format, custom);
    }
}

#[test]
fn schema_6_snapshot_of_a_declared_accounting_id_keeps_the_builtin_parentheses() {
    let model = declared_accounting_model();
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    for budget in budgets() {
        let (peer, _) = completed_builder(&encode(&worker, budget), budget)
            .finish()
            .unwrap()
            .into_parts();
        let shown = a1_display(&peer.model);
        assert!(shown.contains('(') && !shown.contains('-'), "{shown}");
    }
}

#[test]
fn recovered_schema_6_sessions_of_a_declared_accounting_id_keep_the_builtin_parentheses() {
    let model = declared_accounting_model();
    let mut worker = Workbook::from_model(model.clone()).unwrap();
    worker.set_authority_for_test(crate::authority::schema_6_authority(&model, 91));
    let budget = budgets()[2];
    let (restored, _) = completed_builder(&encode(&worker, budget), budget)
        .finish()
        .unwrap()
        .into_parts();
    let (mut styled, _) = completed_builder(&encode(&worker, budget), budget)
        .finish()
        .unwrap()
        .into_parts();
    let unused = xlsx_model::CellFormat {
        number_format: xlsx_model::NumberFormat::Custom {
            pattern: "0.000".into(),
        },
        ..xlsx_model::CellFormat::default()
    };
    styled.model.styles.intern_cell_format(&unused).unwrap();
    for session in [restored, styled] {
        let shown = a1_display(&session.model);
        assert!(shown.contains('(') && !shown.contains('-'), "{shown}");
        let checkpoint = session.recovery_checkpoint(1, None).unwrap();
        let (recovered, ..) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
        let shown = a1_display(&recovered.model);
        assert!(shown.contains('(') && !shown.contains('-'), "{shown}");
    }
}

#[test]
fn clients_sharing_a_new_seed_of_a_declared_accounting_id_show_its_code() {
    let model = declared_accounting_model();
    let worker = Workbook::from_model(model.clone()).unwrap();
    let fresh =
        crate::authority::WorkbookAuthority::from_source(&model, Some(92), &[], None).unwrap();
    let crate::authority::SnapshotAdoption::Replacement(mut adopted) =
        fresh.snapshot_replacement(&worker.authority_for_test().encode_state_as_update_v1())
    else {
        panic!("a fresh replica should adopt the shared state");
    };
    let styles = adopted.materialize().unwrap().styles;
    let at = CellRef::new(1, 0);
    adopted
        .apply_ops(
            &[Op::SetCell {
                sheet: SheetId(0),
                at,
                cell: CellState {
                    value: CellValue::Number { value: -5678.0 },
                    style: Some(0),
                    ..CellState::default()
                },
            }],
            crate::authority::SyncOrigin::User,
            &styles,
        )
        .unwrap();
    let staged = worker
        .authority_for_test()
        .stage_updates_v1(&[&adopted.encode_state_as_update_v1()], None)
        .unwrap();
    for shared in [staged.model, adopted.materialize().unwrap()] {
        for target in [CellRef::new(0, 0), at] {
            let cell = shared.sheets[0].cell(target).unwrap();
            let shown = xlsx_render::display_text(&shared.styles, shared.date_system, cell);
            assert!(
                shown.contains('-') && !shown.contains('('),
                "{target:?}: {shown}"
            );
        }
    }
}

#[path = "invariant_tests.rs"]
mod invariants;

#[test]
fn snapshot_read_cells_reports_header_footer_without_package_rebuild() {
    let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
    let sheet = parts
        .iter_mut()
        .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
        .unwrap();
    sheet.1 = String::from_utf8(std::mem::take(&mut sheet.1))
        .unwrap()
        .replace(
            "</worksheet>",
            "<headerFooter><oddHeader>Bare header &amp;P</oddHeader></headerFooter></worksheet>",
        )
        .into_bytes();
    let worker = worker(&ooxml_opc::rezip_parts(&parts).unwrap());
    let expected = serde_json::json!({
        "differentFirst": false, "differentOddEven": false, "scaleWithDoc": true, "alignWithMargins": true,
        "odd": { "header": { "raw": "Bare header &P", "left": "", "center": "Bare header &[Page]", "right": "" }, "footer": null },
        "even": null, "first": null,
    });
    let present = serde_json::to_value(
        worker
            .read_cells(&crate::ReadRequest::default())
            .unwrap()
            .unwrap(),
    )
    .unwrap();
    for budget in budgets() {
        let peer = hydrate(&worker, budget);
        assert!(peer.source_package_is_unmaterialized_for_test());
        let rebuilds = crate::snapshot::package::rebuild_count();
        let catalog = peer
            .read_cells(&crate::ReadRequest::default())
            .unwrap()
            .unwrap();
        let cells = peer
            .read_cells(&crate::ReadRequest {
                ranges: vec![RangeTarget {
                    sheet_id: catalog.sheets[0].sheet_id.clone(),
                    range: RangeAddress::A1 {
                        a1: "A1".to_owned(),
                    },
                }],
                ..Default::default()
            })
            .unwrap()
            .unwrap();
        for read in [catalog, cells] {
            let read = serde_json::to_value(read).unwrap();
            assert_eq!(read["sheets"], present["sheets"]);
            assert_eq!(read["sheets"][0].get("headerFooter"), Some(&expected));
            assert_eq!(
                read["sheets"][1].get("headerFooter"),
                Some(&serde_json::Value::Null)
            );
            assert_eq!(crate::snapshot::package::rebuild_count(), rebuilds);
            assert!(peer.source_package_is_unmaterialized_for_test());
        }
    }
}

/// a sheet of uncomputable calls, readers through computed references, a
/// cycle through a fallback and a long tail of plain cells.
fn uncomputable_source() -> Vec<u8> {
    let mut sheet = xlsx_model::Sheet::new("Data");
    let mut put = |at: &str, formula: Option<&str>, value: CellValue| {
        sheet.set_cell(
            CellRef::parse_a1(at).unwrap(),
            Cell {
                value,
                formula: formula.map(str::to_owned),
                style: None,
            },
        );
    };
    let number = |value: f64| CellValue::Number { value };
    put("A6", Some(r#"_xlfn.WEBSERVICE("http://x")"#), number(5.0));
    put("B1", Some(r#"INDIRECT("A6")*2"#), number(99.0));
    put("C1", Some("LEN(A6)"), number(1.0));
    put(
        "D1",
        Some(r#"IFERROR(_xlfn.WEBSERVICE("http://x"),E1)"#),
        number(3.0),
    );
    put("E1", Some("D1"), number(3.0));
    for row in 10u32..400 {
        put(&format!("A{row}"), None, number(f64::from(row)));
        put(
            &format!("B{row}"),
            Some(&format!("A{row}*2")),
            number(f64::from(row * 2)),
        );
    }
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..WorkbookModel::default()
    };
    ooxml_opc::rezip_parts(&xlsx_parse::serialize_workbook(&model).unwrap()).unwrap()
}

/// a restored session re-derives its unevaluated cells in steps each
/// advance's budget bounds, and a one-record budget derives the same list as
/// an unbounded one.
#[test]
fn snapshot_rederivation_stays_within_each_advance_budget() {
    let worker = worker(&uncomputable_source());
    let listed: Vec<String> = worker
        .last_calculation
        .unevaluated_cells
        .iter()
        .map(|cell| cell.address.cell.to_a1())
        .collect();
    assert_eq!(listed, ["B1", "C1", "D1", "E1", "A6"]);
    let tiny = SnapshotBudget::new(1, 16 * 1024).unwrap();
    let mut builder = WorkbookSnapshotBuilder::new();
    for chunk in encode(&worker, tiny) {
        builder.push(&chunk).unwrap();
        builder.advance(tiny).unwrap();
    }
    let mut ready = false;
    for _ in 0..200_000 {
        xlsx_calc::engine::track_formula_evaluations();
        ready = builder.advance(tiny).unwrap().is_ready();
        assert_step_budget(tiny);
        assert!(xlsx_calc::engine::take_evaluated_formulas().len() <= 1);
        if ready {
            break;
        }
    }
    assert!(ready);
    let (bounded, _) = builder.finish().unwrap().into_parts();
    let unbounded = hydrate(
        &worker,
        SnapshotBudget::new(usize::MAX, usize::MAX).unwrap(),
    );
    assert_eq!(
        bounded.last_calculation.unevaluated_cells,
        worker.last_calculation.unevaluated_cells
    );
    assert_eq!(
        unbounded.last_calculation.unevaluated_cells,
        worker.last_calculation.unevaluated_cells
    );
}
