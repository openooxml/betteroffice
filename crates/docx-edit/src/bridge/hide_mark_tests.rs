use docx_layout::measure_blocks::measure_block;
use docx_layout::types::{BlockExtent, LayoutBlock, TableExtent};

use super::yrs_doc_to_layout_blocks;
use crate::seed::fixture::{Package, image};
use crate::{EditingDoc, StoryRange, seed_from_docx};

const HIDE: &str = "<w:hideMark/>";
const EMPTY: &str = "<w:p/>";
const TEXT: &str = "<w:p><w:r><w:t>Text</w:t></w:r></w:p>";

thread_local! {
    pub(super) static RAW_INLINE_SCANS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

fn cell(properties: &str, blocks: &str) -> String {
    format!("<w:tc><w:tcPr>{properties}</w:tcPr>{blocks}</w:tc>")
}

fn table(row: &str, cells: &[String]) -> String {
    let grid = r#"<w:gridCol w:w="2400"/>"#.repeat(cells.len());
    let cells = cells.concat();
    format!(
        r#"<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr><w:trPr>{row}</w:trPr>{cells}</w:tr></w:tbl>"#
    )
}

fn seeded(xml: &str) -> EditingDoc {
    let doc = EditingDoc::new(75312);
    let bytes = Package::new(xml)
        .rel("rId1", "image", "media/image1.png")
        .bytes();
    seed_from_docx(&doc, &bytes).unwrap();
    doc
}

fn measure(doc: &EditingDoc) -> TableExtent {
    let mut blocks = yrs_doc_to_layout_blocks(doc, "body", &Default::default()).unwrap();
    let block = blocks
        .iter_mut()
        .find(|block| matches!(block, LayoutBlock::Table(_)))
        .unwrap();
    let BlockExtent::Table(measured) = measure_block(block, 600.0, &Default::default()).unwrap()
    else {
        unreachable!()
    };
    measured
}

fn height(row: &str, cells: &[String]) -> f64 {
    measure(&seeded(&table(row, cells))).rows[0].height
}

fn unchanged(row: &str, properties: &str, blocks: &str) {
    let geometry = |properties| {
        let doc = seeded(&table(row, &[cell(properties, blocks)]));
        serde_json::to_value(measure(&doc)).unwrap()
    };
    let shown = geometry(properties);
    let hidden = geometry(&format!("{properties}{HIDE}"));
    assert_eq!(hidden, shown, "{row} {properties} {blocks}");
}

#[test]
fn only_the_neighbour_sets_the_height_beside_a_hidden_empty_mark() {
    let line = height("", &[cell("", TEXT)]);
    assert!(line > 0.0);
    for rule in ["exact", "atLeast", "auto"] {
        for spacing in [
            r#"w:before="600" w:after="900""#,
            r#"w:beforeLines="200" w:afterLines="300""#,
        ] {
            let p = format!(
                r#"<w:p><w:pPr><w:spacing {spacing} w:line="1800" w:lineRule="{rule}"/></w:pPr></w:p>"#
            );
            assert!(height("", &[cell("", &p)]) > line);
            assert_eq!(height("", &[cell(HIDE, &p)]), 0.0);
            assert_eq!(height("", &[cell(HIDE, &p), cell("", TEXT)]), line);
        }
    }
}

#[test]
fn margins_and_row_rules_still_apply_to_hidden_marks() {
    let margins = format!(
        r#"<w:tcMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/></w:tcMar>{HIDE}"#
    );
    assert_eq!(height("", &[cell(&margins, EMPTY)]), 10.0);
    for rule in ["atLeast", "exact"] {
        let row = format!(r#"<w:trHeight w:val="120" w:hRule="{rule}"/>"#);
        assert_eq!(height(&row, &[cell(HIDE, EMPTY)]), 8.0);
    }
}

#[test]
fn absent_or_disabled_hide_mark_keeps_the_line() {
    let shown = height("", &[cell("", EMPTY)]);
    assert!(shown > 0.0);
    assert_eq!(
        height("", &[cell(r#"<w:hideMark w:val="0"/>"#, EMPTY)]),
        shown
    );
}

#[test]
fn multiple_blocks_keep_the_last_line() {
    unchanged("", "", "<w:p/><w:p/>");
    unchanged("", "", &format!("{TEXT}{EMPTY}"));
}

#[test]
fn runs_even_without_visible_text_keep_the_line() {
    for run in [
        "<w:r/>",
        "<w:r><w:t/></w:r>",
        "<w:r><w:t>Text</w:t></w:r>",
        r#"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#,
        "<w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r>",
        r#"<w:del w:id="2" w:author="Ann"><w:r><w:delText>old</w:delText></w:r></w:del>"#,
    ] {
        unchanged("", "", &format!("<w:p>{run}</w:p>"));
    }
}

#[test]
fn fields_and_drawings_keep_the_line() {
    unchanged("", "", r#"<w:p><w:fldSimple w:instr=" PAGE "/></w:p>"#);
    unchanged("", "", &format!("<w:p>{}</w:p>", image("rId1", "inline")));
}

#[test]
fn bookmarks_keep_the_line() {
    unchanged(
        "",
        "",
        r#"<w:p><w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/></w:p>"#,
    );
}

#[test]
fn a_live_comment_range_keeps_the_line() {
    let doc = seeded(&table("", &[cell(HIDE, EMPTY)]));
    assert_eq!(measure(&doc).rows[0].height, 0.0);
    doc.add_comment(
        &[StoryRange::new("body:t0:r0c0", 0, 1)],
        "Ann",
        "2026-01-02T00:00:00Z",
        yrs::Any::from("comment"),
    )
    .unwrap();
    assert_eq!(measure(&doc).rows[0].height, height("", &[cell("", EMPTY)]));
}

#[test]
fn raw_inline_stories_are_scanned_lazily_once_per_lowering() {
    RAW_INLINE_SCANS.set(0);
    height("", &[cell("", EMPTY), cell(HIDE, TEXT)]);
    assert_eq!(RAW_INLINE_SCANS.get(), 0);

    let doc = seeded(&table("", &[cell(HIDE, EMPTY), cell(HIDE, EMPTY)]));
    assert_eq!(measure(&doc).rows[0].height, 0.0);
    assert_eq!(RAW_INLINE_SCANS.get(), 1);
    doc.apply_raw_ops(
        "body:t0:r0c1",
        vec![crate::RawOp::SetRawMark {
            id: "proof".into(),
            at: 0,
            assoc: yrs::Assoc::After,
            ordinal: 0,
            xml: r#"<w:proofErr w:type="spellStart"/>"#.into(),
        }],
        &crate::EditCtx::local("", ""),
    )
    .unwrap();
    let measured = measure(&doc);
    assert_eq!(RAW_INLINE_SCANS.get(), 2);
    assert_eq!(measured.rows[0].cells[0].height, 0.0);
    assert!(measured.rows[0].cells[1].height > 0.0);
}

#[test]
fn numbering_keeps_the_line() {
    unchanged(
        "",
        "",
        r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:p>"#,
    );
}

#[test]
fn a_paragraph_border_keeps_the_line() {
    unchanged(
        "",
        "",
        r#"<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="8"/></w:pBdr></w:pPr></w:p>"#,
    );
}

#[test]
fn paragraph_shading_keeps_the_line() {
    unchanged(
        "",
        "",
        r#"<w:p><w:pPr><w:shd w:fill="FFFF00"/></w:pPr></w:p>"#,
    );
}

#[test]
fn table_property_revisions_keep_the_line() {
    let change = r#"<w:tblPrChange w:id="2" w:author="Ann"><w:tblPr><w:jc w:val="center"/></w:tblPr></w:tblPrChange>"#;
    let xml = table("", &[cell(HIDE, EMPTY)]);
    let xml = xml.replace("</w:tblPr>", &format!("{change}</w:tblPr>"));
    assert_eq!(
        measure(&seeded(&xml)).rows[0].height,
        height("", &[cell("", EMPTY)])
    );
}

#[test]
fn row_revisions_keep_the_line() {
    for change in [
        r#"<w:ins w:id="2" w:author="Ann"/>"#,
        r#"<w:del w:id="2" w:author="Ann"/>"#,
        r#"<w:trPrChange w:id="2" w:author="Ann"><w:trPr><w:cantSplit/></w:trPr></w:trPrChange>"#,
    ] {
        unchanged(change, "", EMPTY);
    }
}

#[test]
fn cell_revisions_keep_the_line() {
    for change in [
        r#"<w:cellIns w:id="2" w:author="Ann"/>"#,
        r#"<w:cellDel w:id="2" w:author="Ann"/>"#,
        r#"<w:cellMerge w:id="2" w:author="Ann" w:vMerge="rest"/>"#,
        r#"<w:tcPrChange w:id="2" w:author="Ann"><w:tcPr><w:noWrap/></w:tcPr></w:tcPrChange>"#,
    ] {
        unchanged("", change, EMPTY);
    }
}

#[test]
fn paragraph_revisions_keep_the_line() {
    for change in [
        r#"<w:rPr><w:ins w:id="2" w:author="Ann"/></w:rPr>"#,
        r#"<w:rPr><w:del w:id="2" w:author="Ann"/></w:rPr>"#,
        r#"<w:pPrChange w:id="2" w:author="Ann"><w:pPr><w:keepNext/></w:pPr></w:pPrChange>"#,
    ] {
        unchanged("", "", &format!("<w:p><w:pPr>{change}</w:pPr></w:p>"));
    }
}

#[test]
fn a_live_paragraph_mark_format_revision_keeps_the_line() {
    let paragraph = r#"<w:p w14:paraId="00001A01"/>"#;
    let doc = seeded(&table("", &[cell(HIDE, paragraph)]));
    let ctx = crate::EditCtx::local("Ann", "2026-01-02T00:00:00Z");
    let selector = crate::ParaSelector::One("00001A01".to_owned());
    let change = crate::session::args::json_to_any(&serde_json::json!([
        {"info": {"id": 2, "author": "Ann"}, "previousFormatting": {"bold": true}}
    ]))
    .unwrap();
    let defaults = std::collections::BTreeMap::from([("rPrChange".to_owned(), change)]);
    doc.set_paragraph_default_format(&ctx, &selector, Some(&defaults))
        .unwrap();
    assert_eq!(measure(&doc).rows[0].height, height("", &[cell("", EMPTY)]));
    doc.set_paragraph_default_format(&ctx, &selector, None)
        .unwrap();
    assert_eq!(measure(&doc).rows[0].height, 0.0);
}

#[test]
fn nested_tables_keep_the_line() {
    let outer = |mark| height("", &[cell("", &table("", &[cell(mark, EMPTY)]))]);
    assert_eq!(outer(HIDE), outer(""));
}

#[test]
fn only_horizontal_text_allows_hiding_the_mark() {
    for direction in ["btLr", "tbRl"] {
        unchanged(
            "",
            &format!(r#"<w:textDirection w:val="{direction}"/>"#),
            EMPTY,
        );
    }
    let horizontal = format!(r#"<w:textDirection w:val="lrTb"/>{HIDE}"#);
    assert_eq!(height("", &[cell(&horizontal, EMPTY)]), 0.0);
}

#[test]
fn a_merge_continuation_can_hide_the_mark() {
    assert_eq!(height("", &[cell("<w:vMerge/><w:hideMark/>", EMPTY)]), 0.0);
}

#[test]
fn lowering_a_hidden_mark_preserves_document_xml_and_shared_state() {
    let doc = seeded(&table("", &[cell(HIDE, EMPTY)]));
    let xml = || {
        ooxml_opc::unzip_parts(&doc.save_docx().unwrap().bytes)
            .unwrap()
            .into_iter()
            .find(|(name, _)| name == "word/document.xml")
            .unwrap()
            .1
    };
    let before = xml();
    let shared = doc.encode_state_as_update_v1();
    assert_eq!(measure(&doc).rows[0].height, 0.0);
    assert_eq!(doc.encode_state_as_update_v1(), shared);
    assert_eq!(xml(), before);
    let reopened = EditingDoc::new(75313);
    seed_from_docx(&reopened, &doc.save_docx().unwrap().bytes).unwrap();
    assert_eq!(measure(&reopened).rows[0].height, 0.0);
}
