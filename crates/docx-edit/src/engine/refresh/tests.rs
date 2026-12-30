use docx_layout::types::{LayoutBlock, Run};
use serde_json::{Value, json};
use yrs::Any;

use crate::engine::{BODY_MEASUREMENT_WORK, EngineSession, lowering_pages};
use crate::seed::fixture::Package;
use crate::{
    EditCtx, FormatPolicy, MergeDirection, Position, SegmentContent, StoryRange, TableLocator,
};

const BEGIN: &str = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
    <w:r><w:instrText xml:space="preserve"> TOC \h </w:instrText></w:r>
    <w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
const END: &str = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
const MARK: &str = r#"<w:bookmarkStart w:id="0" w:name="Silver"/>
    <w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="0"/>"#;
const SMALL: &str = r#"<w:sectPr><w:pgSz w:w="6400" w:h="4800"/>
    <w:pgMar w:top="480" w:right="600" w:bottom="480" w:left="600"/></w:sectPr>"#;

fn field(value: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>
        <w:r><w:instrText xml:space="preserve"> PAGE</w:instrText></w:r>
        <w:r><w:instrText xml:space="preserve">REF Silver \h </w:instrText></w:r>
        <w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{value}</w:t></w:r>{END}"#
    )
}

fn simple(value: &str) -> String {
    format!(
        r#"<w:fldSimple w:instr=" PAGEREF Silver "><w:r><w:t>{value}</w:t></w:r></w:fldSimple>"#
    )
}

fn link(field: &str) -> String {
    format!(
        r#"<w:hyperlink w:anchor="Silver"><w:r><w:t>Chapter</w:t><w:tab/></w:r>{field}</w:hyperlink>"#
    )
}

fn toc(entry: &str) -> String {
    format!("<w:p>{BEGIN}{entry}{END}</w:p>")
}

fn shown(engine: &EngineSession, story: &str) -> String {
    let mut text = String::new();
    for segment in engine.doc().story_segments(story).unwrap() {
        match segment.content {
            SegmentContent::Text(value) => text.push_str(&value),
            SegmentContent::OtherEmbed { payload, .. } => {
                if let Some(Any::String(value)) = payload.get("displayText") {
                    text.push_str(value);
                }
            }
            SegmentContent::Pilcrow(_) => break,
        }
    }
    text
}

/// The text of a line of the body, with the text of its fields.
fn line(doc: &crate::EditingDoc, index: usize) -> String {
    let mut lines = vec![String::new()];
    for segment in doc.story_segments("body").unwrap() {
        match segment.content {
            SegmentContent::Text(value) => lines.last_mut().unwrap().push_str(&value),
            SegmentContent::OtherEmbed { payload, .. } => {
                if let Some(Any::String(value)) = payload.get("displayText") {
                    lines.last_mut().unwrap().push_str(value);
                }
            }
            SegmentContent::Pilcrow(_) => lines.push(String::new()),
        }
    }
    lines.swap_remove(index)
}

fn insert(engine: &EngineSession, story: &str, at: u32, text: &str) {
    engine
        .doc()
        .insert_text(
            &EditCtx::local("", ""),
            Position::new(story, at),
            text,
            FormatPolicy::Inherit,
        )
        .unwrap();
}

fn renumber(engine: &EngineSession, request: &str, start: u32) {
    let mut request: Value = serde_json::from_str(request).unwrap();
    for section in request["regions"]["sections"].as_array_mut().unwrap() {
        section["properties"]["pageNumbering"] = json!({"start":start,"format":"decimal"});
    }
    layout(engine, &request.to_string());
}

fn layout(engine: &EngineSession, request: &str) -> usize {
    engine
        .layout_document_with_regions_retained(request)
        .unwrap();
    engine
        .pagination
        .borrow()
        .layout
        .as_ref()
        .unwrap()
        .pages
        .len()
}

fn replica(engine: &EngineSession, client: u64) -> EngineSession {
    let doc = engine.doc();
    let copy = crate::EditingDoc::new(client);
    copy.load_state_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    copy.retain_source(crate::identity::SourcePackage::Ready(
        doc.source_index().unwrap(),
    ));
    *copy.metadata.lock().unwrap() = doc.source_metadata();
    EngineSession::from_doc(copy)
}

fn unchanged(engine: &EngineSession, expected: Value) {
    let doc = engine.doc();
    let before = doc.encode_state_as_update_v1();
    let version = doc.version();
    let epoch = engine.doc_epoch();
    let undo = doc.undo_manager();
    assert_eq!(engine.refresh_page_numbers(), expected);
    assert_eq!(doc.encode_state_as_update_v1(), before);
    assert_eq!(doc.version(), version);
    assert_eq!(engine.doc_epoch(), epoch);
    assert!(!undo.can_undo());
}

#[test]
fn restarted_sections_write_their_decimal_and_roman_labels() {
    for (start, format, expected) in [(107, "decimal", "107"), (12, "lowerRoman", "xii")] {
        let entry = toc(&link(&field("Ox")));
        let entry = if start == 107 {
            format!("<w:sdt><w:sdtPr/><w:sdtContent>{entry}</w:sdtContent></w:sdt>")
        } else {
            entry
        };
        let xml = format!(
            r#"{entry}<w:p><w:pPr><w:sectPr><w:pgNumType w:start="5"/></w:sectPr></w:pPr></w:p>
            <w:p>{MARK}</w:p><w:sectPr><w:pgNumType w:start="{start}" w:fmt="{format}"/></w:sectPr>"#
        );
        let bytes = Package::new(&xml).bytes();
        let engine = EngineSession::new(1);
        crate::seed_from_docx(engine.doc(), &bytes).unwrap();
        let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
        let package = docx_parse::parse_docx_s9_wire(&bytes, Default::default())
            .unwrap()
            .document
            .package;
        let package = serde_json::to_value(package).unwrap();
        let mut request = crate::layout_request::region_layout_request(&package, 24.0);
        request["measurement"] = crate::layout_request::measurement(&package);
        request["measurement"]["fontChains"] = json!({"calibri|0|0": [font]});
        let mut progress = engine.begin_region_layout(&request.to_string()).unwrap();
        while progress.layout_json.is_none() {
            progress = engine.resume_region_layout(1).unwrap();
        }
        let doc = engine.doc();
        assert_eq!(doc.save_docx().unwrap().bytes, bytes);
        let mut undo = doc.undo_manager();
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
        let story = if start == 107 { "body:sdt0" } else { "body" };
        assert!(engine.is_in_contents(story, &format!("{story}:p0")));
        assert_eq!(shown(&engine, story), format!("Chapter\t{expected}"));
        assert_eq!(undo.undo_depth(), 1);
        let state = doc.encode_state_as_update_v1();
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":0})
        );
        assert_eq!(state, doc.encode_state_as_update_v1());
        assert_eq!(undo.undo_depth(), 1);
        assert!(undo.undo());
        assert_eq!(doc.save_docx().unwrap().bytes, bytes);
    }
}

#[test]
fn locks_apply_to_the_entire_contents_field() {
    let begin = BEGIN.replace("begin\"", "begin\" w:fldLock=\"true\"");
    let entry = link(&field("99"));
    let xml = format!(
        "<w:p>{begin}{entry}</w:p><w:p>{entry}</w:p><w:p>{entry}{END}</w:p><w:p>{MARK}</w:p>"
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, _) = lowering_pages::laid_out(&bytes, 1);
    for id in ["body:p0", "body:p1", "body:p2"] {
        assert!(engine.is_in_contents("body", id));
        assert!(!engine.is_in_contents("other", id));
    }
    assert!(!engine.is_in_contents("body", "body:p3"));
    unchanged(&engine, json!({"ok":true,"changed":0}));
    assert_eq!(engine.doc().save_docx().unwrap().bytes, bytes);
}

#[test]
fn joining_lines_does_not_open_a_locked_contents() {
    let begin = BEGIN.replace("begin\"", "begin\" w:fldLock=\"true\"");
    let entry = link(&field("99"));
    let xml = format!(
        "<w:p><w:r><w:t>Contents</w:t></w:r></w:p><w:p>{begin}{entry}</w:p><w:p>{entry}</w:p>
        <w:p>{entry}{END}</w:p><w:p>{MARK}</w:p>"
    );
    for (joined, text) in [
        ("body:p1", "ContentsChapter\t99"),
        ("body:p2", "Chapter\t99Chapter\t99"),
        ("body:p3", "Chapter\t99Chapter\t99"),
    ] {
        let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
        engine
            .doc()
            .merge_paragraphs(&EditCtx::local("", ""), joined, MergeDirection::Backward)
            .unwrap();
        unchanged(&engine, json!({"ok":true,"changed":0,"skipped":[text]}));
    }
}

#[test]
fn a_locked_line_joined_with_one_whose_number_was_typed_over_stays() {
    for name in ["Gold", "Silver"] {
        locked_line_joined(name);
    }
}

fn locked_line_joined(name: &str) {
    let locked = BEGIN.replace("begin\"", "begin\" w:fldLock=\"true\"");
    let entry = link(&field("99"));
    let xml = format!(
        "<w:p>{BEGIN}{entry}</w:p><w:p>{entry}{END}</w:p><w:p>{locked}{}</w:p><w:p>{entry}{END}</w:p>
        <w:p>{MARK}</w:p><w:p>{}</w:p>",
        entry.replace("Silver", name),
        MARK.replace("Silver", "Gold").replace("w:id=\"0\"", "w:id=\"1\""),
    );
    let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let doc = engine.doc();
    let ctx = EditCtx::local("", "");
    let at = doc.locate(&crate::Loc::new("body", "body:p1", 8)).unwrap();
    doc.replace_range(&ctx, StoryRange::new("body", at.index, at.index + 1), "46")
        .unwrap();
    doc.merge_paragraphs(&ctx, "body:p2", MergeDirection::Backward)
        .unwrap();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1,"skipped":["Chapter\t46Chapter\t99"]})
    );
    assert_eq!(line(doc, 0), "Chapter\t1");
    assert_eq!(line(doc, 1), "Chapter\t46Chapter\t99");
}

#[test]
fn a_locked_contents_in_another_control_does_not_hold_up_an_open_one() {
    let control = |xml: &str| format!("<w:sdt><w:sdtContent>{xml}</w:sdtContent></w:sdt>");
    let file = |value: &str| {
        let locked = toc(&link(&field("99"))).replacen("begin\"", "begin\" w:fldLock=\"true\"", 1);
        let open = toc(&link(&field(value)));
        let xml = format!("{}{}<w:p>{MARK}</w:p>", control(&locked), control(&open));
        Package::new(&xml).bytes()
    };
    let (engine, _) = lowering_pages::laid_out(&file("99"), 1);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    let saved = engine.doc().save_docx().unwrap().bytes;
    assert_eq!(document_xml(&saved), document_xml(&file("1")));
}

#[test]
fn updates_every_reference_in_contents_but_locked_and_unsupported_ones() {
    let entry = field("99");
    let locked = simple("77").replace("w:instr", r#"w:fldLock="true" w:instr"#);
    let kept = |line: &str| json!({"ok":true,"changed":0,"skipped":[line]});
    let nothing = json!({"ok":true,"changed":0});
    for (contents, result, text) in [
        (
            format!("<w:p>{}</w:p>", link(&entry)),
            nothing.clone(),
            "Chapter\t99",
        ),
        (
            format!(
                "<w:p>{locked}{BEGIN}<w:r><w:tab/></w:r>{}{END}</w:p>",
                simple("98")
            ),
            json!({"ok":true,"changed":1}),
            "771",
        ),
        (
            format!(
                r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>
                <w:r><w:instrText>PAGEREF Silver</w:instrText></w:r>{END}{BEGIN}{}{END}</w:p>"#,
                simple("98")
            ),
            json!({"ok":true,"changed":1}),
            "1",
        ),
        (
            toc(&link(
                &entry.replace("begin\"", "begin\" w:fldLock=\"true\""),
            )),
            nothing,
            "Chapter\t99",
        ),
        (
            toc(&link(&entry.replace("Silver", "Missing"))),
            kept("Chapter\t99"),
            "Chapter\t99",
        ),
        (
            toc(&link(&entry.replace(r"\h", r"\p"))),
            kept("Chapter\t99"),
            "Chapter\t99",
        ),
        (
            toc(&link(&entry.replace("</w:t>", "</w:t><w:tab/>"))),
            kept("Chapter\t99\t"),
            "Chapter\t99\t",
        ),
        (
            toc(&format!("{}{}", link(&entry), link(&field("98")))),
            json!({"ok":true,"changed":2}),
            "Chapter\t1Chapter\t1",
        ),
    ] {
        let bytes = Package::new(&format!("{contents}<w:p>{MARK}</w:p>")).bytes();
        let (engine, _) = lowering_pages::laid_out(&bytes, 1);
        if result["changed"] == 0 {
            unchanged(&engine, result);
            assert_eq!(engine.doc().save_docx().unwrap().bytes, bytes);
        } else {
            assert_eq!(engine.refresh_page_numbers(), result);
        }
        assert_eq!(shown(&engine, "body"), text);
    }
}

#[test]
fn a_pasted_copy_is_updated_as_well() {
    let xml = format!("{}<w:p>{MARK}</w:p>{SMALL}", toc(&simple("99")));
    let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let doc = engine.doc();
    let segments = doc.story_segments("body").unwrap();
    let SegmentContent::OtherEmbed { kind, payload } = &segments[0].content else {
        panic!("missing field");
    };
    doc.insert_embed(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        kind,
        payload.clone().into_iter().collect(),
    )
    .unwrap();
    assert_eq!(shown(&engine, "body"), "9999");
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":2})
    );
    assert_eq!(shown(&engine, "body"), "11");
}

fn document_xml(bytes: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn second_page(entry: &str) -> (EngineSession, String) {
    let xml = format!(
        "{}<w:p><w:pPr><w:pageBreakBefore/></w:pPr>{MARK}</w:p>{SMALL}",
        toc(&link(entry))
    );
    lowering_pages::laid_out(&Package::new(&xml).bytes(), 1)
}

const NUMBER_CHANGES: [(&str, &str); 6] = [
    ("1", "21"),
    ("1", "12"),
    ("4", "1004"),
    ("21", "1"),
    ("11", "1"),
    ("12", "12"),
];

fn linked_entry(value: &str) -> Vec<u8> {
    let page = field(value).replace("<w:t>", "<w:rPr><w:b/></w:rPr><w:t>");
    let entry = link(&page);
    Package::new(&format!(
        "<w:p>{BEGIN}</w:p><w:p>{entry}</w:p><w:p>{END}</w:p><w:p>{MARK}</w:p>{SMALL}"
    ))
    .bytes()
}

#[test]
fn browser_plan_names_the_new_page_number_and_no_changed_paragraph() {
    use crate::session::{EditSessionCore, Host};

    let bytes = linked_entry("1");
    let session = EditSessionCore::new(1, Host::deterministic());
    session.open_docx(&bytes, true, None, None).unwrap();
    let engine = &session.engine;
    let _fonts = session.fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let request = lowering_pages::region_request(engine, &bytes, font);
    renumber(engine, &request.to_string(), 21);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    for recorded in [false, true] {
        let plan = session
            .paragraph_save_plan_with_local_provenance(recorded)
            .unwrap();
        let plan: Value = serde_json::from_str(&plan).unwrap();
        let number = json!({"code":"PAGEREF Silver \\h","locked":false,"from":"1","to":"21"});
        assert_eq!(plan["pageNumbers"]["paragraphs"], json!([[1, [number]]]));
        assert_eq!(plan["splicedParts"][0]["changed"], json!([]), "{plan}");
    }
}

#[test]
fn linked_page_number_plans_survive_title_edits_and_transfer() {
    use docx_parse::paragraph_patch::DonorV1;

    for (old, new) in NUMBER_CHANGES {
        let bytes = linked_entry(old);
        let (engine, request) = lowering_pages::laid_out(&bytes, 1);
        let doc = engine.doc();
        let peer = replica(&engine, 2);
        let mut undo = doc.undo_manager();
        let title = doc.locate(&crate::Loc::new("body", "body:p1", 2)).unwrap();
        insert(&peer, "body", title.index, "X");
        let start = if old == new { 9 } else { new.parse().unwrap() };
        renumber(&engine, &request, start);
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
        if old == new {
            assert!(undo.undo());
        }
        peer.doc()
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        insert(&engine, "body", title.index, "X");
        for doc in [doc, peer.doc()] {
            assert_eq!(line(doc, 1), format!("ChXapter\t{new}"));
            for plan in [
                doc.paragraph_save_plan(),
                doc.paragraph_save_plan_from_records(),
            ] {
                let part = &plan.spliced_parts[0];
                assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
                assert_eq!(part.paragraph_patches.len(), 1, "{part:?}");
                let edits = &part.paragraph_patches[0].text_edits;
                assert_eq!(edits.len(), 1 + usize::from(old != new));
                if old == new {
                    continue;
                }
                assert_eq!((edits[1].from, edits[1].to), (8, 8 + old.len() as u32));
                assert_eq!(edits[1].donor, DonorV1::At { at: 8 });
                assert_eq!(edits[1].insert.len(), 1);
                assert_eq!(edits[1].insert[0].text, new);
            }
        }
        while undo.undo() {}
        assert_eq!(doc.save_docx().unwrap().bytes, bytes);
    }
}

#[test]
fn an_updated_number_and_a_title_edit_save_as_one_patch() {
    for (old, new) in NUMBER_CHANGES {
        let bytes = linked_entry(old);
        let (engine, request) = lowering_pages::laid_out(&bytes, 1);
        let doc = engine.doc();
        let peer = replica(&engine, 2);
        let mut undo = doc.undo_manager();
        let start = if old == new { 9 } else { new.parse().unwrap() };
        renumber(&engine, &request, start);
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
        if old == new {
            assert!(undo.undo());
        }
        peer.doc()
            .apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let title = doc.locate(&crate::Loc::new("body", "body:p1", 2)).unwrap();
        insert(&engine, "body", title.index, "X");
        for (doc, title) in [(doc, "ChXapter"), (peer.doc(), "Chapter")] {
            assert_eq!(line(doc, 1), format!("{title}\t{new}"));
            if title == "Chapter" && old == new {
                assert_eq!(doc.save_docx().unwrap().bytes, bytes);
                continue;
            }
            let plan = doc.paragraph_save_plan();
            let part = &plan.spliced_parts[0];
            assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
            assert_eq!(part.paragraph_patches.len(), 1, "{part:?}");
        }
        while undo.undo() {}
        assert_eq!(doc.save_docx().unwrap().bytes, bytes);
    }
}

#[test]
fn a_missing_number_never_takes_the_last_digit_of_the_title() {
    for split in [false, true] {
        let contents = toc(&link(&field("1"))).replace("Chapter", "Chapter 1");
        let xml = format!("{contents}<w:p>{MARK}</w:p>{SMALL}");
        let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
        let ctx = EditCtx::local("", "");
        if split {
            engine
                .doc()
                .split_paragraph(&ctx, Position::new("body", 9), None)
                .unwrap();
        } else {
            engine
                .doc()
                .delete_range(&ctx, StoryRange::new("body", 10, 11))
                .unwrap();
        }
        renumber(&engine, &request, 4);
        if split {
            assert_eq!(
                engine.refresh_page_numbers(),
                json!({"ok":true,"changed":1})
            );
            assert_eq!(line(engine.doc(), 1), "\t4");
        } else {
            unchanged(
                &engine,
                json!({"ok":true,"changed":0,"skipped":["Chapter 1\t"]}),
            );
        }
        let expected = if split { "Chapter 1" } else { "Chapter 1\t" };
        assert_eq!(shown(&engine, "body"), expected);
    }
}

#[test]
fn without_the_tab_the_number_is_still_told_from_the_digits_of_the_title() {
    for (title, tab, expected) in [
        ("Chapter 1", 9, "Chapter 13"),
        ("1.</w:t><w:tab/><w:t>2024", 7, "1.\t20243"),
    ] {
        let contents = toc(&link(&field("9"))).replace("Chapter", title);
        let xml = format!("{contents}<w:p>{MARK}</w:p>{SMALL}");
        let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
        renumber(&engine, &request, 12);
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
        engine
            .doc()
            .delete_range(
                &EditCtx::local("", ""),
                StoryRange::new("body", tab, tab + 1),
            )
            .unwrap();
        renumber(&engine, &request, 3);
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
        assert_eq!(shown(&engine, "body"), expected);
    }
}

#[test]
fn a_number_typed_over_by_hand_stays_and_its_line_is_named() {
    let (engine, _) = second_page(&field("1"));
    engine
        .doc()
        .replace_range(&EditCtx::local("", ""), StoryRange::new("body", 8, 9), "46")
        .unwrap();
    unchanged(
        &engine,
        json!({"ok":true,"changed":0,"skipped":["Chapter\t46"]}),
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t46");
}

#[test]
fn a_line_is_named_when_one_of_its_two_numbers_was_typed_over() {
    let entries = format!("{}{}", link(&field("9")), link(&field("9")));
    let xml = format!("{}<w:p>{MARK}</w:p>{SMALL}", toc(&entries));
    let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let ctx = EditCtx::local("", "");
    engine
        .doc()
        .replace_range(&ctx, StoryRange::new("body", 8, 9), "46")
        .unwrap();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1,"skipped":["Chapter\t46Chapter\t9"]})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t46Chapter\t1");
}

#[test]
fn a_line_whose_number_is_not_surely_known_keeps_it_and_is_named() {
    let title = "<w:r><w:t>Chapter 12</w:t></w:r><w:r><w:tab/></w:r>";
    let parts = field("1").replace(
        "<w:r><w:t>1</w:t></w:r>",
        "<w:r><w:rPr><w:vanish/></w:rPr><w:t>1</w:t></w:r><w:r><w:t>2</w:t></w:r>",
    );
    let locked = |field: String| {
        let field = field.replace("begin\"", "begin\" w:fldLock=\"true\"");
        field.replace("<w:fldSimple", "<w:fldSimple w:fldLock=\"true\"")
    };
    let simple = |value: &str| simple(value).replace("Silver ", "Silver \\h ");
    let alone = |entry: &str| format!("<w:p>{BEGIN}</w:p><w:p>{entry}</w:p><w:p>{END}</w:p>");
    let package =
        |contents: &str| Package::new(&format!("{contents}<w:p>{MARK}</w:p>{SMALL}")).bytes();
    // The first line of the contents reads its simple field in front of the text of its own.
    let looks = simple("1").replace(
        "</w:r>",
        "</w:r><w:r><w:rPr><w:rStyle w:val=\"X\"/></w:rPr><w:t>2</w:t></w:r>",
    );
    let lines: [(&dyn Fn(&str) -> String, bool, bool); 6] = [
        (&|_| format!("{title}{parts}"), false, false),
        (&|_| format!("{title}{}{looks}", field("12")), false, false),
        (
            &|value| format!("{title}{}{}", field(value), locked(simple("9"))),
            false,
            true,
        ),
        (
            &|value| format!("{title}{}{}", locked(simple("9")), field(value)),
            true,
            true,
        ),
        (
            &|value| format!("{title}{}{}", locked(field("9")), simple(value)),
            false,
            true,
        ),
        (
            &|value| format!("{title}{}{}", field(value), locked(field("9"))),
            false,
            true,
        ),
    ];
    for (entry, first, other) in lines {
        for (contents, known) in [(toc as fn(&str) -> String, first), (alone, other)] {
            let bytes = package(&contents(&entry("9")));
            let (engine, request) = lowering_pages::laid_out(&bytes, 1);
            renumber(&engine, &request, 4);
            let doc = engine.doc();
            if known {
                assert_eq!(
                    engine.refresh_page_numbers(),
                    json!({"ok":true,"changed":1})
                );
                let saved = document_xml(&doc.save_docx().unwrap().bytes);
                assert_eq!(saved, document_xml(&package(&contents(&entry("4")))));
                continue;
            }
            let lines = [0, 1].map(|index| line(doc, index));
            let shown = lines.iter().find(|line| line.contains("Chapter 12"));
            unchanged(&engine, json!({"ok":true,"changed":0,"skipped":[shown]}));
            assert_eq!(doc.save_docx().unwrap().bytes, bytes);
        }
    }
}

#[test]
fn digits_beside_the_separator_never_change_another_reference() {
    let early = |value: &str| {
        let (first, rest) = value.split_at(1);
        let run = format!("\"separate\"/><w:t>{first}</w:t>");
        field(rest).replace("\"separate\"/>", &run)
    };
    let locked = early("98").replace("begin\"", "begin\" w:fldLock=\"true\"");
    let open = early("198");
    for entry in [
        open.clone(),
        format!("{open}{locked}"),
        format!("{locked}{open}"),
    ] {
        let title = "<w:r><w:t>Chapter</w:t><w:tab/></w:r>";
        for (entry, read) in [(link(&entry), true), (format!("{title}{entry}"), false)] {
            let xml = format!(
                "<w:p>{BEGIN}</w:p><w:p>{entry}</w:p><w:p>{END}</w:p><w:p>{MARK}</w:p>{SMALL}"
            );
            let bytes = Package::new(&xml).bytes();
            let (engine, _) = lowering_pages::laid_out(&bytes, 1);
            let doc = engine.doc();
            let shown = line(doc, 1);
            if read {
                assert_eq!(
                    engine.refresh_page_numbers(),
                    json!({"ok":true,"changed":1})
                );
                assert_eq!(line(doc, 1), shown.replace("198", "1"));
            } else {
                unchanged(&engine, json!({"ok":true,"changed":0,"skipped":[shown]}));
            }
            let saved = document_xml(&doc.save_docx().unwrap().bytes);
            assert_eq!(saved.contains(&locked), entry.contains(&locked));
            assert_eq!(saved.contains(&open), !read);
        }
    }
}

#[test]
fn a_line_is_named_when_its_heading_is_on_no_page() {
    let hidden = "<w:rPr><w:vanish/></w:rPr>";
    let heading = MARK.replace("<w:t>", &format!("{hidden}<w:t>"));
    let visible = MARK.replace("Silver", "Gold").replace("\"0\"", "\"1\"");
    let entries = [
        link(&field("9")),
        link(&field("9")).replace("Silver", "Gold"),
    ];
    let xml = format!(
        "<w:p>{BEGIN}{}</w:p><w:p>{}{END}</w:p><w:p><w:pPr>{hidden}</w:pPr>{heading}</w:p>
        <w:p>{visible}</w:p>{SMALL}",
        entries[0], entries[1]
    );
    let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1,"skipped":["Chapter\t9"]})
    );
    assert_eq!(line(engine.doc(), 0), "Chapter\t9");
    assert_eq!(line(engine.doc(), 1), "Chapter\t1");
}

#[test]
fn an_update_never_changes_the_digits_of_a_title() {
    let title = "<w:r><w:t>Chapter 1</w:t></w:r>";
    let tab = "<w:r><w:tab/></w:r>";
    let hidden = field("1").replace("<w:r><w:t>", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>");
    let suggested = |entry: &str| {
        format!(r#"<w:ins w:id="9" w:author="Ann" w:date="2026-01-02T00:00:00Z">{entry}</w:ins>"#)
    };
    let entries = [
        format!("{title}{}", simple("1")),
        format!("{title}{tab}{}", simple("1")),
        format!("{title}{}", field("1")),
        format!("{title}{tab}{}", field("1")),
        format!("{title}{tab}{hidden}"),
        link(&simple("1")).replace("Chapter", "Chapter 1"),
        link(&field("1")).replace("Chapter", "Chapter 1"),
    ];
    for (index, entry) in entries.iter().enumerate() {
        for (entry, typed) in [
            (entry.clone(), false),
            (entry.clone(), true),
            (suggested(entry), false),
            (suggested(entry), true),
        ] {
            let xml = format!("{}<w:p>{MARK}</w:p>{SMALL}", toc(&entry));
            let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
            let doc = engine.doc();
            if typed {
                let ctx = EditCtx::local("Ann", "2026-01-02T00:00:00Z").suggesting();
                let start = Position::new("body", 0);
                doc.insert_text(&ctx, start, "1", FormatPolicy::Inherit)
                    .unwrap();
            }
            let before = line(doc, 0);
            renumber(&engine, &request, 4);
            let result = engine.refresh_page_numbers();
            let after = line(doc, 0);
            let what = format!("{index} typed {typed}: {before:?} {result} {after:?} {entry}");
            assert!(after.contains("Chapter 1"), "{what}");
            if result["changed"] == 1 {
                assert_eq!(after.matches('4').count(), 1, "{what}");
                assert_eq!(after.replace('4', "1"), before, "{what}");
                assert!(result.get("skipped").is_none(), "{what}");
            } else {
                assert_eq!(
                    (&after, &result["skipped"]),
                    (&before, &json!([before])),
                    "{what}"
                );
            }
            let updates = index != 4 && !entry.starts_with("<w:ins");
            assert_eq!(result["changed"], u8::from(updates), "{what}");
            // Some of these lines only the browser's save writes.
            if let Ok(saved) = doc.save_docx() {
                let reopened = crate::EditingDoc::new(7);
                crate::seed_from_docx(&reopened, &saved.bytes).unwrap();
                assert_eq!(line(&reopened, 0), after, "{what}");
            }
        }
    }
}

#[test]
fn refresh_heals_an_undone_deletion_next_to_a_concurrent_number() {
    let (engine, request) = second_page(&field("10"));
    let peer = replica(&engine, 2);
    let mut undo = engine.doc().undo_manager();
    engine
        .doc()
        .delete_range(&EditCtx::local("", ""), StoryRange::new("body", 8, 9))
        .unwrap();
    assert!(undo.undo());
    renumber(&peer, &request, 33);
    assert_eq!(peer.refresh_page_numbers(), json!({"ok":true,"changed":1}));
    engine
        .doc()
        .apply_update_v1(&peer.doc().encode_state_as_update_v1())
        .unwrap();
    assert_eq!(shown(&engine, "body"), "Chapter\t10");
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t2");
}

#[test]
fn a_suggested_replacement_leaves_both_numbers_untouched() {
    for marked in [false, true] {
        let (engine, request) = second_page(&field("1"));
        if marked {
            assert_eq!(
                engine.refresh_page_numbers(),
                json!({"ok":true,"changed":1})
            );
            renumber(&engine, &request, 4);
        }
        let doc = engine.doc();
        doc.replace_range(
            &EditCtx::local("Ann", "2026-01-02T00:00:00Z").suggesting(),
            StoryRange::new("body", 8, 9),
            "7",
        )
        .unwrap();
        let before = doc.list_revisions().unwrap();
        assert_eq!(before.len(), 2);
        let line = if marked { "Chapter\t27" } else { "Chapter\t17" };
        unchanged(&engine, json!({"ok":true,"changed":0,"skipped":[line]}));
        assert_eq!(doc.list_revisions().unwrap(), before);
    }
}

#[test]
fn text_and_bookmarks_behind_a_number_stay_in_place() {
    let behind =
        r#"<w:r><w:t>abc</w:t></w:r><w:bookmarkEnd w:id="1"/><w:r><w:t>def</w:t></w:r></w:p>"#;
    let entry = link(&field("9"));
    let xml = format!(
        r#"<w:p><w:bookmarkStart w:id="1" w:name="Line"/>{BEGIN}{entry}{END}{behind}
        <w:p>{BEGIN}{entry}<w:bookmarkStart w:id="2" w:name="Next"/></w:p>
        <w:p>{entry}<w:bookmarkEnd w:id="2"/>{END}</w:p><w:p>{MARK}</w:p>{SMALL}"#
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, request) = lowering_pages::laid_out(&bytes, 1);
    let doc = engine.doc();
    let marks = || {
        let paragraphs = doc.paragraphs("body").unwrap().into_iter();
        paragraphs
            .map(|mut paragraph| paragraph.properties.remove("bookmarks"))
            .collect::<Vec<_>>()
    };
    let before = marks();
    assert!(before[0].is_some());
    let mut undo = doc.undo_manager();
    renumber(&engine, &request, 222);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":3})
    );
    assert_eq!(line(doc, 0), "Chapter\t222abcdef");
    assert_eq!(marks(), before);
    let plan = doc.paragraph_save_plan();
    let part = &plan.spliced_parts[0];
    assert_eq!(
        part.legacy_paragraphs.len() + part.paragraph_patches.len(),
        3,
        "{part:?}"
    );
    assert!(undo.undo());
    assert_eq!(doc.save_docx().unwrap().bytes, bytes);
}

#[test]
fn a_linked_bookmark_follows_the_heading_after_enter_at_its_start() {
    let xml = format!(
        r#"{}<w:p><w:pPr><w:pageBreakBefore/></w:pPr>
        <w:hyperlink w:anchor="Copper">{MARK}</w:hyperlink></w:p>{SMALL}"#,
        toc(&link(&field("2")))
    );
    let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let doc = engine.doc();
    let mut at = doc.paragraph_mark_position("body:p0").unwrap();
    at.index += 1;
    doc.split_paragraph(&EditCtx::local("", ""), at, None)
        .unwrap();
    assert_eq!(layout(&engine, &request), 3);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t3");
}

#[test]
fn repeated_bookmarks_use_file_order_across_paragraphs_and_cells() {
    let paragraph = format!("<w:p>{MARK}</w:p>");
    let cell = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        <w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>"#
    );
    for (first, last) in [
        (&paragraph, &paragraph),
        (&cell, &paragraph),
        (&paragraph, &cell),
    ] {
        for reverse in [false, true] {
            let other = |s: &str| s.replace("w:id=\"0\"", "w:id=\"1\"");
            let first = if reverse { other(first) } else { first.clone() };
            let last = if reverse { last.clone() } else { other(last) };
            let xml = format!(
                "{}{first}<w:p><w:pPr><w:pageBreakBefore/></w:pPr>
                <w:r><w:t>Next</w:t></w:r></w:p>{last}{SMALL}",
                toc(&link(&field("1")))
            );
            let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
            assert_eq!(
                engine.refresh_page_numbers(),
                json!({"ok":true,"changed":1})
            );
            assert_eq!(shown(&engine, "body"), "Chapter\t2");
        }
    }
}

#[test]
fn repeats_in_one_paragraph_use_the_later_offset() {
    let text = "Copper lanterns and silver skies. ".repeat(80);
    let xml = format!(
        "{}<w:p>{MARK}<w:r><w:t>{text}</w:t></w:r>{}</w:p>{SMALL}",
        toc(&link(&field("1"))),
        MARK.replace("\"0\"", "\"1\"")
    );
    let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let pages = layout(&engine, &request);
    assert!(pages > 1);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), format!("Chapter\t{pages}"));
}

#[test]
fn a_bookmark_between_paragraphs_starts_on_the_following_page() {
    let xml = format!(
        r#"{}<w:bookmarkStart w:id="0" w:name="Silver"/>
        <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Chapter</w:t></w:r>
        <w:bookmarkEnd w:id="0"/></w:p>{SMALL}"#,
        toc(&link(&field("1")))
    );
    let (engine, _) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t2");
}

#[test]
fn a_bookmark_in_a_hyperlink_moves_after_typing_and_splitting() {
    let xml = format!(
        r#"{}<w:p><w:r><w:t>Intro</w:t></w:r></w:p>
        <w:p><w:hyperlink w:anchor="Copper">{MARK}</w:hyperlink></w:p>{SMALL}"#,
        toc(&link(&field("1")))
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, request) = lowering_pages::laid_out(&bytes, 1);
    unchanged(&engine, json!({"ok":true,"changed":0}));
    let doc = engine.doc();
    let point = doc.paragraph_mark_position("body:p1").unwrap();
    let ctx = EditCtx::local("", "");
    doc.insert_text(
        &ctx,
        point.clone(),
        &" Copper lanterns and silver skies.".repeat(80),
        FormatPolicy::Inherit,
    )
    .unwrap();
    doc.split_paragraph(&ctx, point, None).unwrap();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    let pages = layout(&engine, &request);
    assert!(pages > 1);
    assert_eq!(shown(&engine, "body"), format!("Chapter\t{pages}"));
}

#[test]
fn bookmark_offset_in_a_paragraph_split_across_pages() {
    let text = "Copper lanterns and silver skies. ".repeat(80);
    let xml = format!(
        "{}<w:p><w:r><w:t>{text}</w:t></w:r>{MARK}</w:p>{SMALL}",
        toc(&link(&simple("99")))
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, request) = lowering_pages::laid_out(&bytes, 1);
    let pages = layout(&engine, &request);
    assert!(pages > 1);
    let mut undo = engine.doc().undo_manager();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), format!("Chapter\t{pages}"));
    assert!(undo.undo());
    assert_eq!(engine.doc().save_docx().unwrap().bytes, bytes);
    assert!(undo.redo());
    assert_eq!(shown(&engine, "body"), format!("Chapter\t{pages}"));

    let doc = engine.doc();
    let mut point = doc.paragraph_mark_position("body:p1").unwrap();
    point.index -= 7;
    doc.split_paragraph(&EditCtx::local("", ""), point.clone(), None)
        .unwrap();
    insert(&engine, "body", point.index, &text);
    let moved = layout(&engine, &request);
    assert!(moved > pages);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), format!("Chapter\t{moved}"));
}

#[test]
fn refuses_without_mutating_the_document() {
    let engine = EngineSession::new(1);
    unchanged(&engine, json!({"ok":false,"reason":"no-source"}));
    assert!(!engine.is_in_contents("body", "body:p0"));
    let bytes = Package::new(&format!("{}<w:p>{MARK}</w:p>", toc(&simple("9")))).bytes();
    crate::seed_from_docx(engine.doc(), &bytes).unwrap();
    unchanged(&engine, json!({"ok":false,"reason":"no-layout"}));
    engine.set_partial_document(true);
    unchanged(&engine, json!({"ok":false,"reason":"read-only"}));
}

#[test]
fn peers_and_state_only_replicas_show_the_committed_results() {
    let xml = format!(
        "<w:p>{BEGIN}{}</w:p><w:p>{}{END}</w:p><w:p>{MARK}</w:p>{SMALL}",
        link(&field("99")),
        simple("98")
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, request) = lowering_pages::laid_out(&bytes, 1);
    let peer = replica(&engine, 2);
    let vector = peer.doc().encode_state_vector_v1();
    let mut undo = engine.doc().undo_manager();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":2})
    );
    peer.doc()
        .apply_update_v1(&engine.doc().encode_diff_v1(&vector).unwrap())
        .unwrap();
    let loaded = EngineSession::new(3);
    loaded
        .doc()
        .load_state_v1(&peer.doc().encode_state_as_update_v1())
        .unwrap();
    let truth = |session: &EngineSession| {
        layout(session, &request);
        let pages = session.pagination.borrow();
        let measured = &pages.input.as_ref().unwrap().measured;
        for block in &measured[..2] {
            let LayoutBlock::Paragraph(entry) = &block.block else {
                panic!("expected an entry");
            };
            assert!(entry.runs.iter().any(|run| match run {
                Run::Text(text) => text.text == "1",
                Run::Field(field) => field.fallback.as_deref() == Some("1"),
                _ => false,
            }));
        }
        let shown = serde_json::to_value(measured).unwrap();
        let layout = serde_json::to_value(pages.layout.as_ref().unwrap()).unwrap();
        (shown, layout)
    };
    let expected = truth(&engine);
    assert_eq!(truth(&peer), expected);
    assert_eq!(truth(&loaded), expected);
    assert_eq!(shown(&peer, "body"), "Chapter\t1");
    unchanged(&peer, json!({"ok":true,"changed":0}));
    renumber(&peer, &request, 17);
    assert_eq!(peer.refresh_page_numbers(), json!({"ok":true,"changed":2}));
    assert_eq!(shown(&peer, "body"), "Chapter\t17");
    assert!(undo.undo());
    assert_eq!(engine.doc().save_docx().unwrap().bytes, bytes);
}

#[test]
fn header_comment_and_section_edits_allow_refresh() {
    let section = SMALL.replace(
        "<w:sectPr>",
        r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/>"#,
    );
    let entry = toc(&link(&field("99")));
    let header = format!(
        r#"<w:hdr {}><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>"#,
        crate::seed::fixture::NS
    );
    let bytes = Package::new(&format!("{entry}<w:p>{MARK}</w:p>{section}"))
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .bytes();
    for edit in ["header", "comment", "section"] {
        let (engine, _) = lowering_pages::laid_out(&bytes, 1);
        let doc = engine.doc();
        match edit {
            "header" => insert(&engine, "hf:rIdHeader", 0, "New "),
            "comment" => {
                let end = doc.paragraph_mark_position("body:p1").unwrap().index;
                doc.add_comment(
                    &[StoryRange::new("body", end - 3, end)],
                    "Ann",
                    "2026-01-02T00:00:00Z",
                    Any::from("comment"),
                )
                .unwrap();
            }
            _ => assert!(
                doc.set_section_margins(&EditCtx::local("", ""), "final", r#"{"marginLeft":720}"#)
                    .unwrap()
            ),
        }
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1}),
            "{edit}"
        );
        assert_eq!(shown(&engine, "body"), "Chapter\t1");
    }
}

#[test]
fn title_edits_and_typing_behind_a_number_undo_in_order() {
    let entry = link(&field("99"));
    let xml = format!("<w:p>{BEGIN}{entry}</w:p><w:p>{entry}{END}</w:p><w:p>{MARK}</w:p>{SMALL}");
    let bytes = Package::new(&xml).bytes();
    let (engine, request) = lowering_pages::laid_out(&bytes, 1);
    let mut undo = engine.doc().undo_manager();
    let lines = || [0, 1].map(|index| line(engine.doc(), index));
    insert(&engine, "body", 2, "X");
    renumber(&engine, &request, 17);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":2})
    );
    insert(&engine, "body", 10, "a");
    assert_eq!(lines(), ["ChXapter\t17a", "Chapter\t17"]);
    renumber(&engine, &request, 3);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":2})
    );
    assert_eq!(lines(), ["ChXapter\t3a", "Chapter\t3"]);
    assert!(undo.undo());
    assert_eq!(lines(), ["ChXapter\t17a", "Chapter\t17"]);
    while undo.undo() {}
    assert_eq!(engine.doc().save_docx().unwrap().bytes, bytes);
}

#[test]
fn digits_typed_in_front_of_a_number_stay_text() {
    let (engine, _) = second_page(&field("99"));
    insert(&engine, "body", 8, "99 ");
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t99 2");
}

#[test]
fn a_nested_complex_reference_uses_the_bookmark_in_a_table() {
    let xml = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
        <w:tr><w:tc><w:p>{MARK}</w:p></w:tc></w:tr></w:tbl>{SMALL}"#,
        toc(&field("99"))
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, _) = lowering_pages::laid_out(&bytes, 1);
    insert(&engine, "body:t0:r0c0", 2, "X");
    let mut undo = engine.doc().undo_manager();
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "1");
    assert!(undo.undo());
    assert_eq!(shown(&engine, "body"), "99");
    engine
        .doc()
        .delete_table(&EditCtx::local("", ""), &TableLocator::new("body", 0))
        .unwrap();
    unchanged(&engine, json!({"ok":true,"changed":0,"skipped":["99"]}));
    assert_eq!(shown(&engine, "body"), "99");
}

#[test]
fn concurrent_refreshes_choose_one_embedded_result() {
    let xml = format!("{}<w:p>{MARK}</w:p>{SMALL}", toc(&simple("99")));
    let bytes = Package::new(&xml).bytes();
    let (left, request) = lowering_pages::laid_out(&bytes, 1);
    let right = replica(&left, 2);
    renumber(&right, &request, 17);
    for engine in [&left, &right] {
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok":true,"changed":1})
        );
    }
    assert_eq!(shown(&left, "body"), "1");
    assert_eq!(shown(&right, "body"), "17");
    let a = left.doc().encode_state_as_update_v1();
    let b = right.doc().encode_state_as_update_v1();
    left.doc().apply_update_v1(&b).unwrap();
    right.doc().apply_update_v1(&a).unwrap();
    let text = shown(&left, "body");
    assert_eq!(text, shown(&right, "body"));
    assert!(matches!(text.as_str(), "1" | "17"));
}

#[test]
fn typing_after_refresh_measures_only_the_edit() {
    let filler = "<w:p><w:r><w:t>Copper lanterns and silver skies.</w:t></w:r></w:p>".repeat(180);
    let xml = format!(
        "{}{filler}<w:p>{MARK}</w:p>{SMALL}",
        toc(&link(&field("99")))
    );
    let bytes = Package::new(&xml).bytes();
    let (engine, input) = lowering_pages::laid_out(&bytes, 1);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    layout(&engine, &input);
    engine.build_display_list_frame("{}", 0).unwrap();
    let whole_body = || BODY_MEASUREMENT_WORK.with(|work| work.borrow().1);
    let before = whole_body();
    let point = engine.doc().paragraph_mark_position("body:p1").unwrap();
    for at in [point.index - 3, point.index - 2] {
        engine
            .edit_resident_text(StoryRange::new("body", at, at), Some("x"), true)
            .unwrap();
        engine.apply_and_layout("body", 1).unwrap();
    }
    assert_eq!(whole_body(), before);
}

/// Find the line width where only the longer result pushes the target onto page two.
fn boundary(short: &str, long: &str, format: &str, start: usize) -> EngineSession {
    let package = |width: usize, value: &str| {
        let contents = toc(&link(&field(value)));
        let xml = format!(
            r#"{contents}<w:p>{MARK}</w:p><w:sectPr>
            <w:pgSz w:w="{width}" w:h="1500"/>
            <w:pgMar w:top="420" w:right="600" w:bottom="420" w:left="600"/>
            <w:pgNumType w:start="{start}" w:fmt="{format}"/></w:sectPr>"#
        );
        Package::new(&xml.replace(
            "<w:p>",
            r#"<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:line="300" w:lineRule="exact" w:before="0" w:after="0"/></w:pPr>"#,
        ))
        .bytes()
    };
    let mut lo = 1400;
    let mut hi = 4000;
    while lo < hi {
        let mid = (lo + hi) / 2;
        let (engine, request) = lowering_pages::laid_out(&package(mid, short), 1);
        if layout(&engine, &request) == 1 {
            hi = mid;
        } else {
            lo = mid + 1;
        }
    }
    let (longer, request) = lowering_pages::laid_out(&package(lo, long), 1);
    assert_eq!(layout(&longer, &request), 2);
    let (engine, request) = lowering_pages::laid_out(&package(lo, short), 1);
    assert_eq!(layout(&engine, &request), 1);
    engine
}

#[test]
fn growing_a_digit_pushes_the_bookmark_and_settles() {
    let engine = boundary("9", "10", "decimal", 10);
    assert_eq!(
        engine.refresh_page_numbers(),
        json!({"ok":true,"changed":1})
    );
    assert_eq!(shown(&engine, "body"), "Chapter\t11");
    unchanged(&engine, json!({"ok":true,"changed":0}));
}

#[test]
fn alternating_roman_widths_leave_both_replicas_untouched() {
    let engine = boundary("ix", "viii", "lowerRoman", 8);
    let peer = EngineSession::new(2);
    let state = engine.doc().encode_state_as_update_v1();
    peer.doc().load_state_v1(&state).unwrap();
    let before = peer.doc().encode_state_as_update_v1();
    let _updates = engine
        .doc()
        .observe_update_v1(|_, _| panic!("published a trial"))
        .unwrap();
    unchanged(&engine, json!({"ok":false,"reason":"unsettled"}));
    assert_eq!(peer.doc().encode_state_as_update_v1(), before);
}

/// Three chapters, each on a page of its own behind the contents.
fn three_chapters(linked: bool) -> EngineSession {
    let names = [("Silver", "One"), ("Gold", "Two"), ("Iron", "Three")];
    let mut body = String::new();
    for (i, (name, title)) in names.into_iter().enumerate() {
        let mut entry = link(&field("9")).replace("Chapter", title);
        if !linked {
            entry = entry.replace(r#"<w:hyperlink w:anchor="Silver">"#, "");
            entry = entry.replace("</w:hyperlink>", "");
        }
        let begin = if i == 0 { BEGIN } else { "" };
        body.push_str(&format!("<w:p>{begin}{entry}</w:p>").replace("Silver", name));
    }
    body.push_str(&format!("<w:p>{END}</w:p>"));
    for (i, (name, _)) in names.into_iter().enumerate() {
        let mark = MARK
            .replace("Silver", name)
            .replace(r#"w:id="0""#, &format!(r#"w:id="{i}""#));
        body.push_str(&format!(
            r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p><w:p>{mark}</w:p>"#
        ));
    }
    lowering_pages::laid_out(&Package::new(&body).bytes(), 1).0
}

/// The contents lines, with the text of their fields.
fn contents(engine: &EngineSession) -> Vec<String> {
    let mut lines = vec![String::new()];
    for segment in engine.doc().story_segments("body").unwrap() {
        match segment.content {
            SegmentContent::Text(value) => lines.last_mut().unwrap().push_str(&value),
            SegmentContent::OtherEmbed { payload, .. } => {
                if let Some(Any::String(value)) = payload.get("displayText") {
                    lines.last_mut().unwrap().push_str(value);
                }
            }
            SegmentContent::Pilcrow(_) => lines.push(String::new()),
        }
    }
    lines.retain(|line| line.contains('\t'));
    lines
}

#[test]
fn a_line_never_takes_the_number_of_a_deleted_one() {
    let ctx = EditCtx::local("", "");
    let right = ["One\t2", "Two\t3", "Three\t4"];
    for linked in [true, false] {
        let engine = three_chapters(linked);
        assert_eq!(contents(&engine), ["One\t9", "Two\t9", "Three\t9"]);
        assert_eq!(
            engine.refresh_page_numbers(),
            json!({"ok": true, "changed": 3})
        );
        assert_eq!(contents(&engine), right);
    }
    for (linked, updated) in [(true, true), (true, false), (false, true), (false, false)] {
        for (from, to) in [(0, 0), (1, 1), (2, 2), (0, 1), (1, 2)] {
            for way in [
                "to the next line",
                "from the line before",
                "Backspace",
                "Delete",
            ] {
                if from == 0 && way == "from the line before" {
                    continue;
                }
                let engine = three_chapters(linked);
                if updated {
                    engine.refresh_page_numbers();
                }
                let doc = engine.doc();
                let bounds = {
                    let txn = yrs::Transact::transact(&doc.doc);
                    let story = crate::story_ref(&txn, "body").unwrap();
                    crate::op::para_bounds(&story, &txn)
                };
                let (start, end) = (bounds[from].start, bounds[to].pilcrow);
                let cut = match way {
                    "to the next line" => start..end + 1,
                    "from the line before" => start - 1..end,
                    _ => start..end,
                };
                doc.delete_range(&ctx, StoryRange::new("body", cut.start, cut.end))
                    .unwrap();
                let left = doc.paragraphs("body").unwrap();
                match way {
                    "Backspace" => doc
                        .merge_paragraphs(&ctx, &left[from + 1].para_id, MergeDirection::Backward)
                        .map(drop),
                    "Delete" => doc
                        .merge_paragraphs(&ctx, &left[from].para_id, MergeDirection::Forward)
                        .map(drop),
                    _ => Ok(()),
                }
                .unwrap();
                let before = contents(&engine);
                let result = engine.refresh_page_numbers();
                let after = contents(&engine);
                let what = format!(
                    "linked {linked} updated {updated} {from}..={to} {way}: {before:?} {result} {after:?}"
                );
                assert_eq!(before.len(), 3 - (to - from + 1), "{what}");
                let mut kept = Vec::new();
                for (old, new) in before.iter().zip(&after) {
                    if !right.contains(&new.as_str()) {
                        assert_eq!(old, new, "{what}");
                        kept.push(new.clone());
                    }
                }
                let named = result.get("skipped").cloned().unwrap_or(json!([]));
                for line in &kept {
                    assert!(named.as_array().unwrap().contains(&json!(line)), "{what}");
                }
                engine.refresh_page_numbers();
                assert_eq!(contents(&engine), after, "{what}");
            }
        }
    }
}

#[test]
fn a_line_that_only_an_earlier_update_changed_does_not_hold_up_the_next() {
    let run = "<w:r><w:t>7</w:t></w:r>";
    let tagged = format!(r#"<w:smartTag w:uri="u" w:element="e">{run}</w:smartTag>"#);
    let xml = format!(
        "<w:p>{BEGIN}</w:p><w:p>{}</w:p><w:p>{}</w:p><w:p>{END}</w:p><w:p>{MARK}</w:p>{SMALL}",
        link(&field("7").replace(run, &tagged)),
        link(&field("7"))
    );
    let (engine, request) = lowering_pages::laid_out(&Package::new(&xml).bytes(), 1);
    let doc = engine.doc();
    let refs = engine
        .contents(&doc.source_index().unwrap())
        .references(doc);
    let changes = refs
        .unwrap()
        .settle(&doc.number_copy().unwrap(), |_, current| {
            Some(vec!["1".to_owned(); current.len()])
        });
    assert_eq!(doc.write_page_numbers(&changes.unwrap()), 2);
    for (start, changed, lines) in [
        (1, 0, None),
        (21, 1, Some(json!(["Chapter\t1"]))),
        (21, 0, Some(json!(["Chapter\t1"]))),
        (1, 1, None),
    ] {
        renumber(&engine, &request, start);
        let result = engine.refresh_page_numbers();
        assert_eq!(result["changed"], changed, "{result}");
        assert_eq!(result.get("skipped"), lines.as_ref());
    }
}

#[test]
fn a_native_save_writes_the_digits_beside_other_edits() {
    let file = |value: &str, heading: &str, text: &str| {
        let entry = link(&field(value)).replace("Chapter</w:t>", r#"Chapter</w:t><w:lang/>"#);
        Package::new(&format!(
            "<w:p>{BEGIN}{entry}</w:p><w:p>{}</w:p><w:p>{entry}{END}</w:p><w:p>{}</w:p><w:p><w:r><w:t>{text}</w:t></w:r></w:p>",
            simple(value),
            MARK.replace("Chapter", heading)
        ))
        .bytes()
    };
    let edit = |engine: &EngineSession, line: usize| {
        let (mut at, mut lines) = (1, 0);
        for segment in engine.doc().story_segments("body").unwrap() {
            if lines < line {
                lines += usize::from(matches!(segment.content, SegmentContent::Pilcrow(_)));
                at += match segment.content {
                    SegmentContent::Text(text) => text.len(),
                    _ => 1,
                };
            }
        }
        insert(engine, "body", at as u32, "X");
    };
    // An update before the edits, behind them or none.
    for update in [Some(0), Some(1), None] {
        for (edited, heading, text) in [
            (&[][..], "Chapter", "Tail"),
            (&[3], "CXhapter", "Tail"),
            (&[4], "Chapter", "TXail"),
            (&[3, 4], "CXhapter", "TXail"),
        ] {
            let (engine, request) = lowering_pages::laid_out(&file("99", "Chapter", "Tail"), 1);
            for step in 0..2 {
                if update == Some(step) {
                    layout(&engine, &request);
                    assert_eq!(engine.refresh_page_numbers()["changed"], 3);
                }
                if step == 0 {
                    edited.iter().for_each(|line| edit(&engine, *line));
                }
            }
            let shown = if update.is_some() { "1" } else { "99" };
            let saved = engine.doc().save_docx().ok();
            let saved = saved.map(|saved| document_xml(&saved.bytes));
            // This save writes a letter in a bookmark only where no other text changed.
            let written = (edited.len() < 2).then(|| document_xml(&file(shown, heading, text)));
            assert_eq!(saved, written, "{update:?} {edited:?}");
        }
    }
}

#[test]
fn a_native_save_refuses_new_numbers_beside_comments() {
    use crate::seed::fixture::namespaces;

    let source = |text: &str| {
        Package::new(&format!(
            r#"<w:p><w:r><w:t>{text}</w:t></w:r></w:p>{}<w:p>{MARK}</w:p>
            <w:p><w:commentRangeStart w:id="1"/><w:r><w:t>Tail</w:t></w:r><w:commentRangeEnd w:id="1"/>
            <w:r><w:commentReference w:id="1"/></w:r></w:p>"#,
            toc(&link(&field("99")))
        ))
        .part(
            "comments.xml",
            "rIdComments",
            "comments",
            "comments",
            &format!(
                r#"<w:comments {}><w:comment w:id="1" w:author="Ann"><w:p><w:r><w:t>Remark</w:t></w:r></w:p></w:comment></w:comments>"#,
                namespaces()
            ),
        )
        .bytes()
    };
    let (engine, _) = lowering_pages::laid_out(&source("Lead"), 1);
    let doc = engine.doc();
    insert(&engine, "body", 1, "X");
    let saved = doc.save_docx().unwrap().bytes;
    assert_eq!(document_xml(&saved), document_xml(&source("LXead")));
    assert_eq!(engine.refresh_page_numbers()["changed"], 1);
    assert!(matches!(
        doc.save_docx(),
        Err(crate::save::session::SessionSaveError::Unsupported(
            crate::save::session::Unsupported::Comments
        ))
    ));
}
