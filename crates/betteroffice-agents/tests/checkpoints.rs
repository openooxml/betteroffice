use betteroffice_agents::pptx::ProposeRequest;
use betteroffice_agents::xlsx::ProposeCellsRequest;
use betteroffice_agents::{
    DocxAgentDocument, PptxAgentPresentation, XlsxAgentWorkbook, attach_docx, attach_xlsx,
    open_docx, open_pptx, open_xlsx,
};
use betteroffice_docx::{ChangeTarget, Document, EditRequest, get_paragraph_text};
use betteroffice_pptx::EditCtx;
use betteroffice_xlsx::{
    CalculationOptions, Cell, CellRange, CellRef, Op, Sheet, SheetId, Workbook, WorkbookModel,
};
use serde_json::{Value, json};

const DECK: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn docx() -> Vec<u8> {
    docx_with("")
}

fn docx_with(extra: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(r#"<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        ),
        (
            "word/document.xml",
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body><w:p w14:paraId="1A000000"><w:r><w:t>First line</w:t></w:r></w:p>{extra}<w:sectPr/></w:body></w:document>"#),
        ),
    ];
    let parts = parts.map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn request(version: &str, text: &str) -> EditRequest {
    let target = json!({ "kind": "paragraph", "story": "body", "paraId": "1A000000" });
    let steps = json!([{ "op": "insertText", "target": target, "at": "end", "text": text }]);
    let request = json!({ "expectVersion": version, "source": "agent", "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

fn write(document: &mut DocxAgentDocument, text: &str) {
    let request = request(document.document().version().as_str(), text);
    let document = document.document_mut();
    document.apply_edits(&request).unwrap().unwrap();
}

fn text(document: &DocxAgentDocument) -> String {
    get_paragraph_text(document.document().paragraphs()[0])
}

#[test]
fn a_document_goes_back_and_forth_under_new_versions() {
    let mut document = open_docx(&docx()).unwrap();
    write(&mut document, " one");
    let file = document.export(None).unwrap();
    let start = document.checkpoint().unwrap();
    write(&mut document, " two");
    let (stale, changed) = (
        document.document().version(),
        document.export(None).unwrap(),
    );

    let back = document.restore(&start.id).unwrap();
    assert_eq!(text(&document), "First line one");
    assert_eq!(document.export(None).unwrap(), file);
    assert_eq!(back.version, document.document().version().to_string());
    assert_eq!(back.undo.version, stale.to_string());
    assert!(![start.version.as_str(), stale.as_str()].contains(&back.version.as_str()));
    write(&mut document, " other");
    let refused = document
        .document_mut()
        .apply_edits(&request(stale.as_str(), "!"));
    assert!(refused.unwrap().is_err());

    let forth = document.restore(&back.undo.id).unwrap();
    assert_eq!(document.export(None).unwrap(), changed);
    let gone = document.restore(&back.undo.id).unwrap_err();
    assert_eq!(gone.code, "UNKNOWN_CHECKPOINT");
    document.restore(&forth.undo.id).unwrap();
    assert_eq!(text(&document), "First line one other");
    document.restore(&start.id).unwrap();
    assert_eq!(document.export(None).unwrap(), file);
}

fn slides(deck: &PptxAgentPresentation) -> Vec<String> {
    deck.presentation().slide_ids().unwrap()
}

fn add_slide(deck: &PptxAgentPresentation) -> String {
    let context = EditCtx::local("Editor");
    let presentation = deck.presentation();
    presentation.insert_slide(&context, 0, None).unwrap();
    presentation.add_undo_barrier();
    presentation.slide_ids().unwrap().remove(0)
}

fn propose(deck: &mut PptxAgentPresentation) -> String {
    let slide = slides(deck).remove(0);
    let edits = json!([{ "type": "deleteSlide", "slideId": slide }]);
    let request = json!({ "author": "Agent", "edits": edits });
    let request: ProposeRequest = serde_json::from_value(request).unwrap();
    deck.propose(request).unwrap().id
}

#[test]
fn a_deck_goes_back_with_its_history_and_proposals() {
    let mut deck = open_pptx(DECK).unwrap();
    let opened = slides(&deck);
    let first = add_slide(&deck);
    let waiting = propose(&mut deck);
    let file = deck.export(None).unwrap();
    let start = deck.checkpoint().unwrap();
    let second = add_slide(&deck);
    let later = propose(&mut deck);
    deck.reject(&waiting).unwrap();
    let stale = deck.presentation().version();

    let back = deck.restore(&start.id).unwrap();
    assert_eq!(slides(&deck).len(), opened.len() + 1);
    assert_eq!(deck.export(None).unwrap(), file);
    let known = [start.version.clone(), stale.to_string()];
    assert!(!known.contains(&back.version));
    let proposals: Vec<_> = deck
        .list_proposals()
        .unwrap()
        .into_iter()
        .map(|p| p.id)
        .collect();
    assert_eq!(proposals, [waiting.as_str()]);
    let third = add_slide(&deck);
    assert!(third != second && third != first);
    assert_ne!(propose(&mut deck), later);

    let presentation = deck.presentation();
    assert!(presentation.undo() && presentation.undo());
    assert_eq!(slides(&deck), opened);
    assert!(presentation.redo());
    assert_eq!(slides(&deck)[0], first);

    deck.restore(&start.id).unwrap();
    deck.accept(&waiting).unwrap();
    assert_eq!(slides(&deck), opened);
}

#[test]
fn undo_after_going_back_does_not_skip_a_step() {
    let mut deck = open_pptx(DECK).unwrap();
    add_slide(&deck);
    add_slide(&deck);
    let before = slides(&deck);
    let proposal = propose(&mut deck);
    deck.accept(&proposal).unwrap();
    assert!(deck.presentation().undo());
    assert_eq!(slides(&deck), before);
    let start = deck.checkpoint().unwrap();
    deck.restore(&start.id).unwrap();
    assert!(!deck.presentation().undo());
    assert_eq!(slides(&deck), before);

    let added = add_slide(&deck);
    let again = deck.checkpoint().unwrap();
    deck.restore(&again.id).unwrap();
    assert_eq!(slides(&deck)[0], added);
    assert!(deck.presentation().undo());
    assert_eq!(slides(&deck), before);
}

fn enter(book: &mut XlsxAgentWorkbook, sheet: u32, at: &str, input: &str) {
    let cell = CellRef::parse_a1(at).unwrap();
    let book = book.workbook_mut();
    book.edit_cell(SheetId(sheet), cell, input, Default::default())
        .unwrap();
}

fn shown(book: &XlsxAgentWorkbook, at: &str) -> Value {
    let sheet = book.workbook().model().sheet(SheetId(0)).unwrap();
    let cell = sheet.cell(CellRef::parse_a1(at).unwrap());
    json!(cell.map(|cell| &cell.value))
}

fn suggest(book: &mut XlsxAgentWorkbook, input: &str) -> String {
    let edits = json!([{ "sheet": "sheet:0", "cell": "C1", "input": input }]);
    let request = json!({ "author": "Agent", "edits": edits });
    let request: ProposeCellsRequest = serde_json::from_value(request).unwrap();
    book.propose_cells(request).unwrap().id
}

#[test]
fn restore_keeps_only_the_source_runs_that_were_still_valid() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
    let mut entries = parts.iter_mut();
    let part = entries.find(|(p, _)| p == "xl/worksheets/sheet1.xml");
    let runs = "<is><r><rPr><b/></rPr><t>A</t></r><r><t>B</t></r></is>";
    part.unwrap().1 = format!(
        r#"<worksheet><sheetData><row r="1"><c r="A1" t="inlineStr">{runs}</c>
        <c r="B1" t="inlineStr">{runs}</c></row></sheetData></worksheet>"#
    )
    .into_bytes();
    let mut book = open_xlsx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    enter(&mut book, 0, "B1", "other");
    enter(&mut book, 0, "B1", "AB");
    let start = book.checkpoint().unwrap();
    enter(&mut book, 0, "A1", "other");
    book.restore(&start.id).unwrap();
    let book = book.workbook();
    let runs = |col| book.cell_text_runs(SheetId(0), CellRef::new(0, col));
    let kept = runs(0).unwrap();
    assert_eq!(kept.len(), 2);
    assert_eq!(kept[0].style.bold, Some(true));
    assert_eq!(kept[1].style.bold, None);
    assert!(runs(1).is_none());
}

#[test]
fn restore_keeps_the_last_calculation() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let mut book = attach_xlsx(Workbook::from_model(model).unwrap());
    enter(&mut book, 0, "D1", "1");
    let options = CalculationOptions {
        now_serial: Some(46000.0),
    };
    let formula = r#"=IF(TODAY()>0,D1,_xlfn.WEBSERVICE("x"))"#;
    for (col, input) in [(0, formula), (1, "=A1+1"), (3, "2")] {
        book.workbook_mut()
            .edit_cell(SheetId(0), CellRef::new(0, col), input, options)
            .unwrap();
    }
    let calculation = book.workbook().last_calculation().clone();
    assert!(!calculation.changed.is_empty());
    assert!(calculation.unevaluated_cells.is_empty());
    let start = book.checkpoint().unwrap();
    book.restore(&start.id).unwrap();
    assert_eq!(book.workbook().last_calculation(), &calculation);
}

#[test]
fn a_spill_replacing_an_equal_literal_still_clears_the_input() {
    let mut book = arrays(&["_xlfn.SEQUENCE(B1)"]);
    enter(&mut book, 0, "B1", "1");
    enter(&mut book, 0, "A2", "2");
    let start = book.checkpoint().unwrap();
    enter(&mut book, 0, "A2", "");
    enter(&mut book, 0, "B1", "2");
    let since = book.changes_since(&start.id).unwrap();
    let cleared = since.changes.iter().find(|cell| cell.a1 == "A2").unwrap();
    assert_eq!(cleared.input_before, "2");
    assert_eq!(cleared.input_after, "");
    assert_eq!(cleared.value_before, cleared.value_after);
    let filled = book.checkpoint().unwrap();
    enter(&mut book, 0, "A2", "=1+1");
    let since = book.changes_since(&filled.id).unwrap();
    let [typed] = &since.changes[..] else {
        panic!("{since:?}");
    };
    let inputs = (&*typed.input_before, &*typed.input_after);
    assert_eq!((&*typed.a1, inputs), ("A2", ("", "=1+1")));
}

#[test]
fn a_spill_over_a_cleared_array_is_no_input() {
    let mut book = arrays(&["_xlfn.SEQUENCE(B1)", "_xlfn.SEQUENCE(1)"]);
    enter(&mut book, 0, "B1", "1");
    enter(&mut book, 0, "A2", "");
    let start = book.checkpoint().unwrap();
    enter(&mut book, 0, "B1", "2");
    let since = book.changes_since(&start.id).unwrap();
    let typed: Vec<_> = since.changes.iter().map(|cell| &*cell.a1).collect();
    let filled: Vec<_> = since.recalculated.iter().map(|cell| &*cell.a1).collect();
    assert_eq!((typed, filled), (vec!["B1"], vec!["A2"]));
}

#[test]
fn a_value_typed_over_a_cleared_array_is_an_input() {
    let mut book = arrays(&["_xlfn.SEQUENCE(B1)", "_xlfn.SEQUENCE(1)"]);
    enter(&mut book, 0, "B1", "1");
    enter(&mut book, 0, "A2", "");
    let start = book.checkpoint().unwrap();
    enter(&mut book, 0, "A2", "7");
    let since = book.changes_since(&start.id).unwrap();
    let [typed] = &since.changes[..] else {
        panic!("{since:?}");
    };
    let inputs = (&*typed.input_before, &*typed.input_after);
    assert_eq!((&*typed.a1, inputs), ("A2", ("", "7")));
}

/// A workbook with array formulas in A1, A2 and so on, one cell each.
fn arrays(formulas: &[&str]) -> XlsxAgentWorkbook {
    let mut sheet = Sheet::new("Data");
    for (row, formula) in (0..).zip(formulas) {
        let at = CellRef::new(row, 0);
        let formula = Cell {
            formula: Some(formula.to_string()),
            ..Default::default()
        };
        sheet.set_cell(at, formula);
        sheet.set_array_formula(at, CellRange::new(at, at));
    }
    let model = WorkbookModel {
        sheets: vec![sheet],
        ..Default::default()
    };
    attach_xlsx(Workbook::from_model(model).unwrap())
}

#[test]
fn a_workbook_goes_back_with_its_history_and_proposals() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let bytes = Workbook::from_model(model).unwrap().save().unwrap();
    let mut book = open_xlsx(&bytes).unwrap();
    enter(&mut book, 0, "A1", "3");
    enter(&mut book, 0, "B1", "=A1*2");
    let waiting = suggest(&mut book, "=B1+1");
    let (file, before) = (book.export(None).unwrap(), shown(&book, "B1"));
    let start = book.checkpoint().unwrap();
    enter(&mut book, 0, "A1", "10");
    let later = suggest(&mut book, "9");
    let stale = book.workbook().version();

    let back = book.restore(&start.id).unwrap();
    assert_eq!(shown(&book, "B1"), before);
    assert_eq!(book.export(None).unwrap(), file);
    let known = [start.version.clone(), stale.to_string()];
    assert!(!known.contains(&back.version));
    let proposals: Vec<_> = book
        .list_proposals()
        .unwrap()
        .into_iter()
        .map(|p| p.id)
        .collect();
    assert_eq!(proposals, [waiting.as_str()]);
    assert_ne!(suggest(&mut book, "9"), later);

    let workbook = book.workbook_mut();
    assert!(workbook.undo(Default::default()).unwrap().applied);
    assert_eq!(shown(&book, "B1"), Value::Null);
    let workbook = book.workbook_mut();
    assert!(workbook.redo(Default::default()).unwrap().applied);
    assert_eq!(shown(&book, "B1"), before);

    book.restore(&back.undo.id).unwrap();
    assert_ne!(shown(&book, "B1"), before);
}

#[test]
fn shared_files_unknown_ids_and_too_many_checkpoints_are_refused() {
    let bytes = docx();
    let mut shared = attach_docx(Document::open_collaborative(&bytes, 7).unwrap());
    assert_eq!(shared.checkpoint().unwrap_err().code, "SHARED_FILE");
    let mut deck = open_pptx(DECK).unwrap();
    let start = deck.checkpoint().unwrap();
    let added = add_slide(&deck);
    deck.presentation().set_collaborative().unwrap();
    assert_eq!(deck.restore(&start.id).unwrap_err().code, "SHARED_FILE");
    assert_eq!(slides(&deck)[0], added);
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..Default::default()
    };
    let bytes = Workbook::from_model(model).unwrap().save().unwrap();
    let mut book = attach_xlsx(Workbook::open_collaborative(&bytes, 7).unwrap());
    assert_eq!(book.checkpoint().unwrap_err().code, "SHARED_FILE");

    let mut one = open_docx(&docx()).unwrap();
    let mut other = open_docx(&docx()).unwrap();
    let taken: Vec<_> = (0..16).map(|_| one.checkpoint().unwrap()).collect();
    assert_eq!(one.checkpoint().unwrap_err().code, "CHECKPOINT_LIMIT");
    other.checkpoint().unwrap();
    let foreign = other.restore(&taken[0].id).unwrap_err();
    assert_eq!(foreign.code, "UNKNOWN_CHECKPOINT");
    one.discard_checkpoint(&taken[0].id).unwrap();
    let twice = one.discard_checkpoint(&taken[0].id).unwrap_err();
    assert_eq!(twice.code, "UNKNOWN_CHECKPOINT");
    one.checkpoint().unwrap();
}

#[test]
fn rejecting_a_deleted_mark_changes_the_surviving_paragraph() {
    let joined = r#"<w:p w14:paraId="1A000001"><w:pPr><w:rPr>
        <w:del w:id="7" w:author="Editor" w:date="2025-01-02T00:00:00Z"/>
        </w:rPr></w:pPr><w:r><w:t>Hello</w:t></w:r></w:p>
        <w:p w14:paraId="1A000002"><w:r><w:t>World</w:t></w:r></w:p>"#;
    let mut doc = open_docx(&docx_with(joined)).unwrap();
    let start = doc.checkpoint().unwrap();
    doc.document_mut()
        .reject_change(&ChangeTarget::Revision("7".into()))
        .unwrap();
    let since = doc.changes_since(&start.id).unwrap();
    let change = since
        .changes
        .iter()
        .find(|c| c.reference == "1A000002")
        .unwrap();
    assert_eq!(
        change.kind,
        betteroffice_agents::docx::ProposalChangeKind::Changed
    );
    assert_eq!(change.old_text, "Hello");
    assert_eq!(change.new_text, "");
}

#[test]
fn an_unchanged_tracked_row_does_not_hide_body_changes() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
        <w:tr><w:tc><w:p/></w:tc></w:tr>
        <w:tr><w:trPr><w:ins w:id="1" w:author="Editor"/></w:trPr>
        <w:tc><w:p><w:r><w:t>Added</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/>"#;
    let mut doc = open_docx(&docx_with(table)).unwrap();
    let start = doc.checkpoint().unwrap();
    let same = doc.changes_since(&start.id).unwrap();
    assert!(same.changes.is_empty() && same.skipped.is_empty());
    write(&mut doc, " edited");
    let since = doc.changes_since(&start.id).unwrap();
    assert!(json!(since).get("skipped").is_none());
    assert_eq!(since.changes.len(), 1);
    assert_eq!(since.changes[0].reference, "1A000000");
    assert_eq!(since.changes[0].new_text, " edited");
}

#[test]
fn a_document_tells_what_changed_since_a_checkpoint() {
    let mut document = open_docx(&docx()).unwrap();
    let start = document.checkpoint().unwrap();
    assert!(
        document
            .changes_since(&start.id)
            .unwrap()
            .changes
            .is_empty()
    );
    write(&mut document, " one");
    let since = document.changes_since(&start.id).unwrap();
    let [change] = &since.changes[..] else {
        panic!("one change, not {:?}", since.changes)
    };
    assert_eq!(
        (change.reference.as_str(), change.new_text.as_str()),
        ("1A000000", " one")
    );
    assert_eq!(since.since, start.version);
    assert_eq!(since.version, document.document().version().to_string());
    let back = document.restore(&start.id).unwrap();
    assert!(
        document
            .changes_since(&start.id)
            .unwrap()
            .changes
            .is_empty()
    );
    let undone = document.changes_since(&back.undo.id).unwrap();
    assert_eq!(undone.changes[0].old_text, " one");
}

#[test]
fn a_deck_tells_what_changed_since_a_checkpoint() {
    let mut deck = open_pptx(DECK).unwrap();
    let start = deck.checkpoint().unwrap();
    assert!(deck.changes_since(&start.id).unwrap().changes.is_empty());
    let added = add_slide(&deck);
    let since = deck.changes_since(&start.id).unwrap();
    assert_eq!(since.changes[0].reference, added);
    assert_eq!(since.changes[0].slide, 1);
}

fn two_sheets() -> XlsxAgentWorkbook {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("A"), Sheet::new("B")],
        ..Default::default()
    };
    let bytes = Workbook::from_model(model).unwrap().save().unwrap();
    open_xlsx(&bytes).unwrap()
}

fn keep_b_as_a(book: &mut XlsxAgentWorkbook) {
    let rename = Op::RenameSheet {
        sheet: SheetId(0),
        name: "A".into(),
    };
    for op in [Op::RemoveSheet { index: 0 }, rename] {
        book.workbook_mut()
            .apply_ops(vec![op], Default::default())
            .unwrap();
    }
}

#[test]
fn two_source_sheets_with_the_same_name_are_not_paired() {
    let mut book = two_sheets();
    let both = book.checkpoint().unwrap();
    keep_b_as_a(&mut book);
    let second = book.checkpoint().unwrap();
    book.restore(&both.id).unwrap();
    let remove = Op::RemoveSheet { index: 1 };
    book.workbook_mut()
        .apply_ops(vec![remove], Default::default())
        .unwrap();
    let since = book.changes_since(&second.id).unwrap();
    assert_eq!(since.sheets.len(), 2);
    assert_eq!(since.sheets[0].name_before, None);
    assert_eq!(since.sheets[0].name_after.as_deref(), Some("A"));
    assert_eq!(since.sheets[1].name_before.as_deref(), Some("A"));
    assert_eq!(since.sheets[1].name_after, None);
}

#[test]
fn a_workbook_tells_what_changed_since_a_checkpoint() {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data"), Sheet::new("Old"), Sheet::new("Last")],
        ..Default::default()
    };
    let file = Workbook::from_model(model).unwrap().save().unwrap();
    let mut book = open_xlsx(&file).unwrap();
    enter(&mut book, 0, "A1", "3");
    enter(&mut book, 0, "B1", "=A1*2");
    enter(&mut book, 1, "A1", "gone");
    let start = book.checkpoint().unwrap();
    let unchanged = book.changes_since(&start.id).unwrap();
    assert!(unchanged.sheets.is_empty() && unchanged.changes.is_empty());

    enter(&mut book, 0, "A1", "10");
    enter(&mut book, 0, "C2", "new");
    let ids = book.workbook().sheet_ids();
    let structure = |book: &mut XlsxAgentWorkbook, step: Value| {
        let version = book.workbook().version().to_string();
        let request = json!({ "expectVersion": version, "source": "agent", "steps": [step] });
        let request: betteroffice_xlsx::EditRequest = serde_json::from_value(request).unwrap();
        book.workbook_mut().apply_edits(&request).unwrap().unwrap();
    };
    structure(
        &mut book,
        json!({ "op": "renameSheet", "sheetId": ids[0], "name": "Budget" }),
    );
    structure(&mut book, json!({ "op": "removeSheet", "sheetId": ids[1] }));
    let since = book.changes_since(&start.id).unwrap();
    let sheets: Vec<_> = since
        .sheets
        .iter()
        .map(|sheet| {
            (
                sheet.name_before.as_deref(),
                sheet.name_after.as_deref(),
                sheet.moved,
            )
        })
        .collect();
    assert_eq!(
        sheets,
        [
            (Some("Data"), Some("Budget"), false),
            (Some("Old"), None, false)
        ]
    );
    let written: Vec<_> = since
        .changes
        .iter()
        .map(|cell| {
            (
                cell.a1.as_str(),
                cell.input_before.as_str(),
                cell.input_after.as_str(),
            )
        })
        .collect();
    assert_eq!(written, [("A1", "3", "10"), ("C2", "", "new")]);
    assert_eq!(since.recalculated.len(), 1);
    assert_eq!(since.recalculated[0].a1, "B1");

    let start = book.checkpoint().unwrap();
    let sheet = book.workbook().sheet_ids().remove(0);
    structure(&mut book, json!({ "op": "removeSheet", "sheetId": sheet }));
    let since = book.changes_since(&start.id).unwrap();
    assert_eq!(since.sheets.len(), 1);
    assert_eq!(since.sheets[0].name_before.as_deref(), Some("Budget"));
    assert_eq!(since.changes, []);
}
