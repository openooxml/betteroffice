use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::{EditingDoc, seed_from_docx};
use docx_layout::measure_blocks::collect_font_requirements;
use docx_layout::types::LayoutBlock;

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

/// The layout of one list item with the label `label`, the item `properties` and the run `run`.
fn blocks(label: &str, properties: &str, run: &str) -> Vec<LayoutBlock> {
    let types = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{types}.document.main+xml"/><Override PartName="/word/numbering.xml" ContentType="{types}.numbering+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="{relationships}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="numbering" Type="{relationships}/numbering" Target="numbering.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            format!(
                r#"<w:document xmlns:w="{W}"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>{properties}</w:pPr><w:r>{run}</w:r></w:p><w:sectPr/></w:body></w:document>"#
            ),
        ),
        (
            "word/numbering.xml",
            format!(
                r#"<w:numbering xmlns:w="{W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{label}"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            ),
        ),
    ];
    let bytes =
        ooxml_opc::rezip_parts(&parts.map(|(path, xml)| (path.to_owned(), xml.into_bytes())))
            .unwrap();
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &bytes).unwrap();
    yrs_doc_to_layout_blocks(&doc, "body", &RenderEnv::default()).unwrap()
}

/// The label as the file writes it, and as it is drawn where that differs.
fn label(blocks: &[LayoutBlock]) -> (&str, Option<&str>) {
    let LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
        panic!("expected a paragraph");
    };
    let attrs = paragraph.attrs.as_ref().unwrap();
    (
        attrs.list_marker.as_deref().unwrap(),
        attrs.list_marker_drawn.as_deref(),
    )
}

#[test]
fn only_a_left_to_right_paragraph_marks_the_numbers_of_its_label() {
    let latin = "<w:t>Item</w:t>";
    let hebrew = "<w:rPr><w:rtl/></w:rPr><w:t>שלום</w:t>";
    for (properties, run, drawn) in [
        ("", latin, Some("א\u{200e}1 1")),
        ("<w:bidi/>", latin, None),
        ("", hebrew, None),
    ] {
        assert_eq!(label(&blocks("א%1 1", properties, run)), ("א1 1", drawn));
    }
    let authored = "א\u{200e}%1";
    assert_eq!(label(&blocks(authored, "", latin)), ("א\u{200e}1", None));
}

#[test]
fn a_marked_label_asks_for_the_fonts_of_the_plain_one() {
    let run = "<w:t>Item</w:t>";
    let [marked, plain] = ["אבג%1", "%1אבג"].map(|text| blocks(text, "", run));
    assert!(label(&marked).1.is_some() && label(&plain).1.is_none());
    let requirements = |blocks: &[LayoutBlock]| {
        serde_json::to_string(&collect_font_requirements(blocks, "Calibri")).unwrap()
    };
    assert_eq!(requirements(&marked), requirements(&plain));
}
