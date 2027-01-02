use docx_layout::display_list::Primitive;
#[cfg(feature = "raster")]
use docx_layout::pdf::PdfPainter;
#[cfg(feature = "raster")]
use docx_layout::text_placement::{
    FontSpecCache, PlacementEvent, PreparedGlyphRun, PreparedText, place_glyph_run, place_text,
};
#[cfg(feature = "raster")]
use ooxml_pdf::{ArtifactKind, GlyphRun};
#[cfg(feature = "raster")]
use ooxml_pdf::{LinkTarget, Op};
#[cfg(feature = "raster")]
use serde_json::json;

use super::PdfOptions;
use crate::{DisplayList, Document, Error};

#[cfg(feature = "raster")]
const PT: f32 = 72.0 / 96.0;
const TEXT: &str = "Latin text";
const LINK: &str = "https://example.com/docx";
const LINES: &str = "mailto:a@example.com?body=1&#10;2";

fn document(with_header_and_link: bool, two_pages: bool) -> Document {
    let run = format!("<w:r><w:t>{TEXT}</w:t></w:r>");
    let (body, header) = if with_header_and_link {
        (
            format!(r#"<w:p><w:hyperlink r:id="link">{run}</w:hyperlink></w:p>"#),
            r#"<w:headerReference w:type="default" r:id="head"/>"#,
        )
    } else {
        (format!("<w:p>{run}</w:p>"), "")
    };
    let second = if two_pages {
        r#"<w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Second page</w:t></w:r></w:p>"#
    } else {
        ""
    };
    document_with_body(&format!("{body}{second}"), header)
}

fn document_with_body(body: &str, header: &str) -> Document {
    document_with_parts(body, header, &[])
}

pub(super) fn document_with_parts(body: &str, header: &str, extra: &[(&str, &str)]) -> Document {
    let mut parts = [
        ("[Content_Types].xml", r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned()),
        ("_rels/.rels", r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned()),
        ("word/_rels/document.xml.rels", format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{LINK}" TargetMode="External"/><Relationship Id="lines" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{LINES}" TargetMode="External"/><Relationship Id="head" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#)),
        ("word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body>{body}<w:sectPr>{header}<w:pgSz w:w="10080" w:h="12960"/><w:pgMar w:top="1080" w:right="1080" w:bottom="1080" w:left="1080" w:header="360" w:footer="360" w:gutter="0"/></w:sectPr></w:body></w:document>"#)),
        ("word/header1.xml", r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#.to_owned()),
    ];
    for &(part, _) in extra {
        let path = format!("word/{part}.xml");
        parts[0].1 = parts[0].1.replace(
            "</Types>",
            &format!(r#"<Override PartName="/{path}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{part}+xml"/></Types>"#),
        );
        parts[2].1 = parts[2].1.replace(
            "</Relationships>",
            &format!(r#"<Relationship Id="{part}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{part}" Target="{part}.xml"/></Relationships>"#),
        );
    }
    let mut parts: Vec<_> = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    for &(part, xml) in extra {
        parts.push((format!("word/{part}.xml"), xml.as_bytes().to_vec()));
    }
    let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
    open_document(&bytes)
}

fn open_document(bytes: &[u8]) -> Document {
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(bytes).unwrap();
    #[cfg(feature = "raster")]
    let mut document = document;
    #[cfg(feature = "raster")]
    document
        .register_font(
            "Calibri",
            false,
            false,
            ooxml_text::base_latin_face(false, false),
        )
        .unwrap();
    document
}

fn justified_document(spacing: &str) -> Document {
    let body = format!(
        r#"<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:rPr>
        <w:rFonts w:ascii="Noto Sans JP" w:eastAsia="Noto Sans JP" w:hAnsi="Noto Sans JP"/>
        <w:sz w:val="30"/><w:szCs w:val="30"/>{spacing}</w:rPr><w:t>{}</w:t></w:r></w:p>
        <w:p><w:r><w:t>Edit here</w:t></w:r></w:p>"#,
        "中文日本".repeat(10)
    );
    let mut document = document_with_body(&body, "");
    let bytes = include_bytes!("../../../../packages/fonts-cjk/assets/NotoSansJP-Regular.otf.zst");
    let face = betteroffice_fonts::decode(bytes, None, 64 << 20).unwrap();
    document
        .register_font("Noto Sans JP", false, false, &face)
        .unwrap();
    document
}

fn first_line_positions(list: &DisplayList) -> Vec<f64> {
    list.pages[0]
        .primitives
        .iter()
        .filter_map(|primitive| match primitive {
            Primitive::GlyphRun(run)
                if run.attrs.line_index == Some(0)
                    && run.text.chars().all(|c| "中文日本".contains(c)) =>
            {
                Some(&run.glyphs)
            }
            _ => None,
        })
        .flatten()
        .map(|glyph| glyph.x)
        .collect()
}

fn pdf_positions(document: &Document) -> Vec<f64> {
    document
        .with_pdf_display_list(&PdfOptions::default(), |list, _, _, _| {
            Ok(first_line_positions(list))
        })
        .unwrap()
}

fn saved_positions(document: &Document) -> Vec<f64> {
    document
        .with_saved_display_list(Default::default(), |list, _, _, _| {
            Ok(first_line_positions(list))
        })
        .unwrap()
}

#[test]
fn pdf_justifies_clean_body_lines_and_uses_saved_positions_after_an_edit() {
    let mut document = justified_document("");
    assert!(document.renders_from_model());
    let clean = pdf_positions(&document);
    let saved = saved_positions(&document);
    assert_eq!(clean.len(), 26);
    assert_eq!(clean[25], 580.0);
    assert_eq!(
        saved,
        (0..26).map(|i| 72.0 + 20.0 * i as f64).collect::<Vec<_>>()
    );
    document.replace_paragraph_text_at(1, "Edited").unwrap();
    assert!(!document.renders_from_model());
    assert_eq!(pdf_positions(&document), saved);
}

#[test]
fn negative_run_spacing_keeps_the_pdf_line_at_measured_positions() {
    let document = justified_document(r#"<w:spacing w:val="-3"/>"#);
    let positions = pdf_positions(&document);
    assert_eq!(positions.len(), 26);
    assert!(positions[1] - positions[0] < 20.0);
    assert_eq!(positions, saved_positions(&document));
}

#[cfg(feature = "raster")]
pub(super) fn model(document: &Document, options: &PdfOptions) -> ooxml_pdf::Document {
    document
        .with_pdf_display_list(options, |list, aliases, report, navigation| {
            document
                .pdf_model(list, options, aliases, report, navigation, false)
                .map(|(model, ..)| model)
        })
        .unwrap()
}

#[cfg(feature = "raster")]
pub(super) fn runs(ops: &[Op]) -> impl Iterator<Item = &GlyphRun> {
    ops.iter().filter_map(|op| match op {
        Op::GlyphRun(run) => Some(run),
        _ => None,
    })
}

#[cfg(feature = "raster")]
mod navigation {
    use super::*;
    use crate::PdfWarningKind;

    fn pdf(document: &Document) -> String {
        let options = PdfOptions::default().tagged(false);
        let export = document.export_pdf(&options).unwrap();
        String::from_utf8_lossy(&export.bytes).into_owned()
    }

    fn objects(pdf: &str) -> impl Iterator<Item = (&str, &str)> {
        pdf.split("\nendobj").filter_map(|part| {
            let (header, body) = part.split_once(" obj\n")?;
            Some((header.lines().last()?, body))
        })
    }

    fn object<'a>(pdf: &'a str, marker: &str) -> (&'a str, &'a str) {
        objects(pdf)
            .find(|(_, body)| body.contains(marker))
            .unwrap_or_else(|| panic!("missing {marker}"))
    }

    fn destinations(pdf: &str) -> Vec<(usize, f32)> {
        let pages: Vec<_> = objects(pdf)
            .filter(|(_, body)| body.contains("/Type /Page\n"))
            .map(|(id, _)| id)
            .collect();
        objects(pdf)
            .filter(|(_, body)| body.contains("/S /GoTo"))
            .map(|(_, action)| {
                let name = action
                    .split_once("/D (")
                    .unwrap()
                    .1
                    .split_once(')')
                    .unwrap()
                    .0;
                let marker = format!("({name}) [");
                let target = pdf.split_once(&marker).unwrap().1;
                let (page, coordinates) = target.split_once(" R /XYZ ").unwrap();
                let page = pages.iter().position(|&id| id == page).unwrap();
                let top = coordinates
                    .split_whitespace()
                    .nth(1)
                    .unwrap()
                    .parse()
                    .unwrap();
                (page, top)
            })
            .collect()
    }

    fn table(paragraph: &str) -> String {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr>
            <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>
            <w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>
            {paragraph}</w:tc></w:tr></w:tbl>"#
        )
    }

    const GO: &str = r#"<w:hyperlink w:anchor="Spot"><w:r><w:t>Go</w:t></w:r></w:hyperlink>"#;
    const MARK: &str = r#"<w:bookmarkStart w:id="1" w:name="Spot"/>"#;
    const END: &str = r#"<w:bookmarkEnd w:id="1"/>"#;
    const BREAK: &str = "<w:pageBreakBefore/>";

    #[test]
    fn split_paragraph_bookmark_uses_the_second_pages_line_top() {
        let lines = "<w:r><w:t>Line</w:t><w:br/></w:r>".repeat(29);
        let document = document_with_body(
            &format!(
                r#"<w:p><w:pPr><w:widowControl w:val="0"/>
                <w:spacing w:before="0" w:after="0" w:line="420" w:lineRule="exact"/>
                </w:pPr>{lines}{MARK}<w:r><w:t>Target</w:t></w:r>{END}</w:p><w:p>{GO}</w:p>"#
            ),
            "",
        );
        let targets = destinations(&pdf(&document));
        assert_eq!(targets.len(), 1);
        assert_eq!(targets[0].0, 1);
        assert!((targets[0].1 - 510.0).abs() < 0.1, "{targets:?}");
    }

    #[test]
    fn bookmark_behind_a_content_control_is_on_the_page_of_its_text() {
        let lines = "<w:r><w:t>Line</w:t><w:br/></w:r>".repeat(29);
        let document = document_with_body(
            &format!(
                r#"<w:p><w:pPr><w:widowControl w:val="0"/>
                <w:spacing w:before="0" w:after="0" w:line="420" w:lineRule="exact"/></w:pPr>
                <w:sdt><w:sdtContent>{lines}</w:sdtContent></w:sdt>{MARK}
                <w:r><w:t>Target</w:t></w:r>{END}</w:p><w:p>{GO}</w:p>"#
            ),
            "",
        );
        let targets = destinations(&pdf(&document));
        assert_eq!(targets.len(), 1);
        assert_eq!(targets[0].0, 1);
        assert!((targets[0].1 - 510.0).abs() < 0.1, "{targets:?}");
    }

    #[test]
    fn a_later_bookmark_beside_a_content_control_never_gives_way_to_an_earlier_one() {
        let control = "<w:sdt><w:sdtContent><w:r><w:t>2026</w:t></w:r></w:sdtContent></w:sdt>";
        let earlier = r#"<w:p><w:bookmarkStart w:id="9" w:name="Spot"/>
            <w:r><w:t>Cover</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>"#;
        let here = "<w:r><w:t>Here</w:t></w:r>";
        let text = "<w:r><w:t>Title</w:t></w:r>";
        let link = format!(r#"<w:hyperlink r:id="link">{MARK}{here}{END}</w:hyperlink>"#);
        for (later, pages) in [
            (
                format!("{MARK}<w:p><w:pPr>{BREAK}</w:pPr>{text}{control}</w:p>{END}"),
                vec![1],
            ),
            (
                format!("<w:p><w:pPr>{BREAK}</w:pPr>{control}{MARK}{here}{END}</w:p>"),
                vec![1],
            ),
            (
                format!("<w:p><w:pPr>{BREAK}</w:pPr>{link}{control}</w:p>"),
                vec![1],
            ),
            (
                format!("<w:p><w:pPr>{BREAK}</w:pPr>{control}{link}</w:p>"),
                vec![1],
            ),
        ] {
            let body = format!("{earlier}<w:p>{GO}</w:p>{later}");
            let targets = destinations(&pdf(&document_with_body(&body, "")));
            let found: Vec<_> = targets.iter().map(|&(page, _)| page).collect();
            assert_eq!(found, pages, "{later}");
        }
    }

    #[test]
    fn a_bookmark_inside_a_content_control_leads_to_the_control() {
        let link =
            format!(r#"<w:hyperlink r:id="link">{MARK}<w:r><w:t>b</w:t></w:r>{END}</w:hyperlink>"#);
        let target = |before: &str, inside: &str| {
            let body = format!(
                r#"<w:p>{GO}</w:p><w:p><w:pPr>{BREAK}</w:pPr>{before}<w:sdt><w:sdtContent>
                <w:r><w:t>a</w:t></w:r>{inside}<w:r><w:br/></w:r></w:sdtContent></w:sdt>
                <w:r><w:t>Next</w:t></w:r></w:p>"#
            );
            destinations(&pdf(&document_with_body(&body, "")))
        };
        let in_front = target(&format!("{MARK}{END}"), "");
        assert_eq!(in_front.len(), 1);
        assert_eq!(target("", &link), in_front);
    }

    #[test]
    fn a_tab_or_a_break_at_the_end_of_a_line_keeps_the_link() {
        for end in [
            "<w:r><w:t>Title</w:t><w:tab/></w:r>",
            r#"<w:r><w:br w:type="page"/></w:r>"#,
        ] {
            let body = format!("<w:p>{GO}</w:p><w:p>{MARK}{end}{END}</w:p>");
            let targets = destinations(&pdf(&document_with_body(&body, "")));
            assert_eq!(targets.len(), 1, "{end}");
        }
    }

    #[test]
    fn a_control_that_leaves_no_sure_place_costs_the_link_not_the_file() {
        let field = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let code = "<w:r><w:instrText> DATE </w:instrText></w:r>";
        let letter = "<w:r><w:t>a</w:t></w:r>";
        let empty = "<w:sdt><w:sdtContent/></w:sdt>";
        let link = |before: &str| {
            format!(
                r#"<w:hyperlink r:id="link">{before}{MARK}<w:r><w:t>X</w:t><w:br/><w:t>Y</w:t></w:r>{END}</w:hyperlink>"#
            )
        };
        let crossing = format!(
            "<w:sdt><w:sdtContent>{letter}{}{code}</w:sdtContent></w:sdt>{}{letter}{}{}",
            field("begin"),
            field("separate"),
            field("end"),
            link("")
        );
        for second in [crossing, link(&empty.repeat(2))] {
            let body = format!("<w:p>{GO}</w:p><w:p>{second}</w:p>");
            let targets = destinations(&pdf(&document_with_body(&body, "")));
            assert!(targets.is_empty(), "{targets:?}");
        }
    }

    #[test]
    fn last_source_paragraph_and_last_offset_win_in_a_cell() {
        let cell = table(
            r#"<w:p><w:pPr><w:outlineLvl w:val="0"/>
            <w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>
            <w:bookmarkStart w:id="2" w:name="Spot"/><w:r><w:t>First</w:t><w:br/></w:r>
            <w:bookmarkEnd w:id="2"/><w:bookmarkStart w:id="3" w:name="Spot"/>
            <w:r><w:t>Second</w:t></w:r><w:bookmarkEnd w:id="3"/></w:p>"#,
        );
        let document = document_with_body(
            &format!(
                r#"<w:p>{MARK}{GO}{END}</w:p><w:p><w:pPr>{BREAK}
                <w:spacing w:before="0" w:after="0" w:line="400" w:lineRule="exact"/></w:pPr>
                <w:r><w:t>Above</w:t></w:r></w:p>{cell}"#
            ),
            "",
        );
        let output = pdf(&document);
        let targets = destinations(&output);
        assert_eq!(targets.len(), 1);
        assert_eq!(targets[0].0, 1);
        assert!((targets[0].1 - 554.0).abs() < 1.0, "{targets:?}");
        assert!(output.contains("/Title (First Second)"));
    }

    #[test]
    fn bookmark_inside_a_hyperlink_survives_a_deleted_duplicate() {
        let body = format!(
            r#"<w:p>{GO}</w:p><w:p><w:pPr>{BREAK}</w:pPr>
            <w:hyperlink r:id="link">{MARK}<w:r><w:t>Here</w:t></w:r>{END}</w:hyperlink></w:p>
            <w:p><w:pPr>{BREAK}</w:pPr><w:del w:id="4" w:author="Editor">
            <w:hyperlink r:id="link"><w:bookmarkStart w:id="2" w:name="Spot"/>
            <w:r><w:delText>Deleted</w:delText></w:r><w:bookmarkEnd w:id="2"/></w:hyperlink>
            </w:del><w:r><w:t>Last</w:t></w:r></w:p>"#
        );
        let targets = destinations(&pdf(&document_with_body(&body, "")));
        assert_eq!(targets.len(), 1);
        assert_eq!(targets[0].0, 1);
    }

    #[test]
    fn contents_titles_and_page_numbers_link_to_three_different_pages() {
        let begin = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#;
        let separate = r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
        let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
        let mut body = format!(
            r#"<w:p>{begin}<w:r><w:instrText> TOC \h </w:instrText></w:r>{separate}</w:p>"#
        );
        for page in 2..=4 {
            body.push_str(&format!(
                r#"<w:p><w:hyperlink w:anchor="Part{page}"><w:r><w:t>Part</w:t><w:tab/></w:r>
                {begin}<w:r><w:instrText> PAGEREF Part{page} \h </w:instrText></w:r>
                {separate}<w:r><w:t>{page}</w:t></w:r>{end}</w:hyperlink></w:p>"#
            ));
        }
        body.push_str(&format!("<w:p>{end}</w:p>"));
        for page in 2..=4 {
            body.push_str(&format!(
                r#"<w:p><w:pPr>{BREAK}</w:pPr><w:bookmarkStart w:id="{page}" w:name="Part{page}"/>
                <w:r><w:t>Chapter</w:t></w:r><w:bookmarkEnd w:id="{page}"/></w:p>"#
            ));
        }
        let targets = destinations(&pdf(&document_with_body(&body, "")));
        let mut pages: Vec<_> = targets.iter().map(|&(page, _)| page).collect();
        // A line links in pieces: at least its title and its page number.
        for page in 1..=3 {
            assert!(pages.iter().filter(|&&to| to == page).count() >= 2);
        }
        pages.dedup();
        assert_eq!(pages, [1, 2, 3]);
    }

    #[test]
    fn only_explicit_local_field_results_link() {
        let mut body = format!("<w:p>{MARK}<w:r><w:t>Target</w:t></w:r>{END}</w:p>");
        for instruction in [
            r"REF Spot \h",
            r"PAGEREF Spot \h",
            r"NOTEREF Spot \H",
            r"HYPERLINK \l &quot;Spot&quot;",
            "REF Spot",
            "PAGEREF Spot",
            "NOTEREF Spot",
            r"HYPERLINK &quot;https://example.com/&quot; \l Spot",
        ] {
            body.push_str(&format!(
                r#"<w:p><w:fldSimple w:instr="{instruction}"><w:r><w:t>X</w:t></w:r></w:fldSimple></w:p>"#
            ));
        }
        body.push_str(&format!(
            r#"<w:p><w:fldSimple w:instr="REF Spot {} \h"><w:r><w:t>X</w:t></w:r></w:fldSimple></w:p>"#,
            " ".repeat(1100)
        ));
        let output = pdf(&document_with_body(&body, ""));
        assert_eq!(destinations(&output).len(), 5);
        assert_eq!(output.matches(" R /XYZ ").count(), 1);
    }

    #[test]
    fn a_heading_with_a_mixed_label_is_listed_with_the_label_of_the_file() {
        let body = r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>
            <w:outlineLvl w:val="0"/></w:pPr><w:r><w:t>Root</w:t></w:r></w:p>"#;
        for (label, title) in [("אב%1", "אב1 Root"), ("אב\u{200e}%1", "אב\u{200e}1 Root")] {
            let numbering = format!(
                r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>
                <w:numFmt w:val="decimal"/><w:lvlText w:val="{label}"/></w:lvl></w:abstractNum>
                <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
            );
            let document = document_with_parts(body, "", &[("numbering", &numbering)]);
            let hex: String = title
                .encode_utf16()
                .map(|unit| format!("{unit:04X}"))
                .collect();
            let output = pdf(&document).to_uppercase();
            assert!(output.contains(&format!("/TITLE <FEFF{hex}>")), "{title:?}");
        }
    }

    #[test]
    fn numbered_levels_skip_blanks_and_promote_children_on_selected_pages() {
        let numbering = r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>
            <w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>
            <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#;
        let styles = r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
            <w:style w:type="paragraph" w:styleId="Base"><w:pPr><w:outlineLvl w:val="2"/></w:pPr></w:style>
            <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Base"/></w:style></w:styles>"#;
        let num = r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>"#;
        let body = format!(
            r#"<w:p><w:pPr>{num}<w:outlineLvl w:val="0"/></w:pPr>{MARK}<w:r><w:t>Root</w:t></w:r>{END}</w:p>
            <w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:p>
            <w:p><w:pPr><w:pStyle w:val="Child"/>{BREAK}{num}</w:pPr><w:r><w:t>Deep</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Heading2"/>{num}</w:pPr><w:r><w:t>Next</w:t></w:r></w:p>
            <w:p><w:pPr><w:pStyle w:val="Heading1"/><w:outlineLvl w:val="9"/></w:pPr>{GO}{GO}</w:p>"#
        );
        let document =
            document_with_parts(&body, "", &[("numbering", numbering), ("styles", styles)]);
        let output = pdf(&document);
        let (root, _) = object(&output, "/Title (1. Root)");
        for name in ["2. Deep", "3. Next"] {
            let (_, child) = object(&output, &format!("/Title ({name})"));
            assert!(child.contains(&format!("/Parent {root} R")));
        }
        assert_eq!(output.matches("/Title (").count(), 3);
        assert!(!destinations(&output).is_empty());

        let selected = document
            .export_pdf(&PdfOptions::default().tagged(false).pages([1]))
            .unwrap();
        let subset = String::from_utf8_lossy(&selected.bytes);
        let (parent, _) = object(&subset, "/Type /Outlines");
        for name in ["2. Deep", "3. Next"] {
            let (_, child) = object(&subset, &format!("/Title ({name})"));
            assert!(child.contains(&format!("/Parent {parent} R")));
        }
        assert!(!subset.contains("/Title (1. Root)"));
        assert!(!subset.contains("/Subtype /Link"));
        let missing: Vec<_> = selected
            .warnings
            .iter()
            .filter_map(|warning| match &warning.kind {
                PdfWarningKind::DestinationMissing { name } => Some((warning.page, name.as_str())),
                _ => None,
            })
            .collect();
        assert_eq!(missing, [(Some(1), "Spot")]);
    }

    #[test]
    fn long_heading_is_trimmed_once_across_page_breaks() {
        let long = "word ".repeat(6400);
        let document = document_with_body(
            &format!(
                r#"<w:p><w:pPr><w:outlineLvl w:val="8"/></w:pPr>
                <w:r><w:t xml:space="preserve">  A  </w:t><w:br/><w:t>{long}</w:t></w:r></w:p>"#
            ),
            "",
        );
        let output = pdf(&document);
        assert_eq!(output.matches("/Title (").count(), 1);
        let title = output
            .split_once("/Title (")
            .unwrap()
            .1
            .split_once(')')
            .unwrap()
            .0;
        assert!(title.starts_with("A word word"));
        assert_eq!(title.len(), 1000);
    }

    #[test]
    fn saved_edit_and_reopened_model_agree_without_display_changes() {
        let mut document = document_with_body(
            &format!(
                r#"<w:p><w:r><w:t>Edit</w:t></w:r></w:p><w:p>{GO}</w:p>
                {MARK}<w:p><w:pPr>{BREAK}<w:outlineLvl w:val="0"/></w:pPr>
                <w:r><w:t>Title</w:t></w:r>{END}</w:p>"#
            ),
            "",
        );
        document.replace_paragraph_text_at(0, "Edited").unwrap();
        assert!(!document.renders_from_model());
        let saved = pdf(&document);
        let opened = open_document(&document.save().unwrap());
        assert!(opened.renders_from_model());
        opened
            .with_model_layout(Default::default(), |engine, chains| {
                let (list, _) = engine
                    .retained_pages_display_list(chains, &|_| true)
                    .unwrap();
                let before = serde_json::to_vec(&list).unwrap();
                let _navigation = engine.pdf_navigation(&list);
                assert_eq!(before, serde_json::to_vec(&list).unwrap());
                Ok(())
            })
            .unwrap();
        let output = pdf(&opened);
        assert!(output.contains("/Title (Title)") && saved.contains("/Title (Title)"));
        assert_eq!(destinations(&output).len(), 1);
        assert_eq!(destinations(&output), destinations(&saved));
    }
}

#[cfg(feature = "raster")]
#[test]
fn page_count_and_dimensions_match_png() {
    let document = document(false, true);
    let model = model(&document, &PdfOptions::default());
    let options = crate::RenderOptions::default();
    assert_eq!(model.pages.len(), 2);
    for (index, page) in model.pages.iter().enumerate() {
        let png = document
            .render_png(crate::PngTarget { page: index }, &options)
            .unwrap();
        let width = u32::from_be_bytes(png.bytes[16..20].try_into().unwrap());
        let height = u32::from_be_bytes(png.bytes[20..24].try_into().unwrap());
        assert_eq!(
            (page.width, page.height),
            (width as f32 * PT, height as f32 * PT)
        );
    }
    assert!(matches!(
        document.render_png(crate::PngTarget { page: 2 }, &options),
        Err(Error::Render(error)) if error == "page ordinal 2 is out of range"
    ));
}

#[cfg(feature = "raster")]
#[test]
fn latin_text_preserves_glyph_positions_and_reading_order() {
    let document = document(false, false);
    let options = PdfOptions::default();
    document
        .with_pdf_display_list(&options, |list, mut aliases, _, _| {
            let mut registry = document.fonts.lock().unwrap();
            document.prepare_display_fonts(
                &mut registry,
                list,
                0,
                Default::default(),
                false,
                &mut aliases,
            )?;
            let chains = crate::render_layout::display_font_chains(&registry.chains, aliases);
            let mut page = list.pages[0].clone();
            let mut painter = PdfPainter::new(None, None, None);
            painter
                .paint_page(&page, 0, &registry.store, &chains)
                .map_err(|error| Error::Render(error.to_string()))?;
            let (produced, _) = painter.finish();
            let produced = produced.pages.into_iter().next().unwrap();
            let mut ordered: Vec<_> = runs(&produced.ops).collect();
            ordered.sort_by_key(|run| run.reading_index);
            assert_eq!(
                ordered
                    .iter()
                    .map(|run| run.text.as_str())
                    .collect::<String>(),
                TEXT
            );
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);

            for primitive in &mut page.primitives {
                if let Primitive::GlyphRun(run) = primitive {
                    let first = &run.glyphs[0];
                    *primitive = serde_json::from_value(json!({
                    "kind": "text", "text": run.text, "color": run.color,
                    "x": first.x, "baselineY": first.y, "font": format!("{}px Calibri", run.size),
                    "width": run.glyphs.iter().map(|glyph| glyph.advance).sum::<f64>(),
                })).unwrap();
                }
            }
            assert!(
                page.primitives
                    .iter()
                    .any(|primitive| matches!(primitive, Primitive::Text(_)))
            );
            let mut painter = PdfPainter::new(None, None, None);
            painter
                .paint_page(&page, 0, &registry.store, &chains)
                .map_err(|error| Error::Render(error.to_string()))?;
            let (produced, _) = painter.finish();
            let produced = produced.pages.into_iter().next().unwrap();
            assert_positions(&page.primitives, &produced.ops, &registry.store, &chains);
            Ok(())
        })
        .unwrap();
}

#[cfg(feature = "raster")]
fn assert_positions(
    primitives: &[Primitive],
    ops: &[Op],
    fonts: &ooxml_text::FontStore,
    chains: &docx_layout::text_placement::FontChains,
) {
    let mut expected = Vec::new();
    let mut specs = FontSpecCache::default();
    for primitive in primitives {
        let mut collect = |event: PlacementEvent<'_>| {
            if let PlacementEvent::Glyph(glyph) = event {
                expected.push((glyph.id, glyph.x * PT, glyph.y * PT));
            }
            Ok(())
        };
        match primitive {
            Primitive::Text(run) => {
                let font = specs.font(&run.font).unwrap();
                let prepared = PreparedText::new(run, &font, |_| Ok(())).unwrap();
                place_text(&prepared, fonts, chains, &mut collect).unwrap();
            }
            Primitive::GlyphRun(run) => {
                let prepared = PreparedGlyphRun::new(run, |_| Ok(())).unwrap().unwrap();
                place_glyph_run(&prepared, &mut collect).unwrap();
            }
            _ => {}
        }
    }
    let actual: Vec<_> = runs(ops)
        .flat_map(|run| {
            run.glyphs.iter().map(|glyph| {
                (
                    u32::from(glyph.id),
                    run.origin.x + glyph.x,
                    run.origin.y + glyph.y,
                )
            })
        })
        .collect();
    assert_eq!(actual.len(), expected.len());
    assert!(!actual.is_empty());
    for ((id, x, y), (expected_id, expected_x, expected_y)) in actual.into_iter().zip(expected) {
        assert_eq!(id, expected_id);
        assert!((x - expected_x).abs() < 0.0001);
        assert!((y - expected_y).abs() < 0.0001);
    }
}

#[cfg(feature = "raster")]
#[test]
fn hyperlink_has_a_run_box_and_header_has_an_artifact() {
    let document = document(true, false);
    let model = model(&document, &PdfOptions::default());
    let page = &model.pages[0];
    let mut linked = String::new();
    for (index, op) in page.ops.iter().enumerate() {
        let Op::Link {
            rects,
            target: LinkTarget::Uri(uri),
        } = op
        else {
            continue;
        };
        assert_eq!(uri, LINK);
        let start = page.ops[..index]
            .iter()
            .rposition(|op| matches!(op, Op::PushState))
            .unwrap();
        for run in runs(&page.ops[start..index]) {
            linked.push_str(&run.text);
            assert!(rects.iter().any(|rect| run.glyphs.iter().all(|glyph| {
                let x = run.origin.x + glyph.x;
                let y = run.origin.y + glyph.y;
                x >= rect.x && x <= rect.x + rect.width && y >= rect.y && y <= rect.y + rect.height
            })));
        }
    }
    assert_eq!(linked, TEXT);
    let header = page
        .artifacts
        .iter()
        .filter(|artifact| artifact.kind == ArtifactKind::Header)
        .flat_map(|artifact| runs(&page.ops[artifact.ops.clone()]))
        .map(|run| run.text.as_str())
        .collect::<String>();
    assert_eq!(header, "Header text");
}

#[cfg(feature = "raster")]
#[test]
fn a_link_over_two_lines_stays_text_beside_a_working_one() {
    let link = |id: &str| {
        format!(r#"<w:p><w:hyperlink r:id="{id}"><w:r><w:t>{TEXT}</w:t></w:r></w:hyperlink></w:p>"#)
    };
    let document = document_with_body(&(link("lines") + &link("link")), "");
    let options = PdfOptions::default().tagged(false);
    let export = document.export_pdf(&options).unwrap();
    let pdf = String::from_utf8_lossy(&export.bytes);
    assert!(pdf.contains(&format!("/URI ({LINK})")));
    assert!(!pdf.contains("mailto:"));
    let rejected = |w: &&super::PdfWarning| w.kind == super::PdfWarningKind::LinkSchemeRejected;
    assert_eq!(export.warnings.iter().filter(rejected).count(), 1);
}

#[cfg(feature = "raster")]
#[test]
fn export_names_the_language_and_accepts_a_language_code() {
    for (lang, written) in [("de-CH", true), ("0409", false), ("x-none", false)] {
        let defaults = format!(
            r#"<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:lang w:val="{lang}"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>"#
        );
        let body = format!("<w:p><w:r><w:t>{TEXT}</w:t></w:r></w:p>");
        let document = document_with_parts(&body, "", &[("styles", &defaults)]);
        let options = PdfOptions::default().tagged(false);
        let export = document.export_pdf(&options).unwrap();
        let pdf = String::from_utf8_lossy(&export.bytes);
        assert_eq!(pdf.contains(&format!("/Lang ({lang})")), written, "{lang}");
        assert_eq!(pdf.contains("/Lang "), written, "{lang}");
    }
}

#[cfg(feature = "raster")]
#[test]
fn an_export_is_tagged_unless_told_not_to() {
    use ooxml_pdf::Role::{self, Cell, Heading, Link, Paragraph, Row, Table};

    let run = format!("<w:r><w:t>{TEXT}</w:t></w:r>");
    let cell = format!("<w:tc><w:p>{run}</w:p></w:tc>");
    let body = format!(
        r#"<w:p><w:pPr><w:outlineLvl w:val="0"/></w:pPr>{run}</w:p>
        <w:tbl><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>{cell}{cell}</w:tr></w:tbl>
        <w:p>{run}<w:hyperlink r:id="link">{run}</w:hyperlink></w:p>"#
    );
    let document = document_with_body(&body, "");
    let holds = |options: PdfOptions, text: &str| {
        let bytes = document.export_pdf(&options).unwrap().bytes;
        bytes.windows(text.len()).any(|at| at == text.as_bytes())
    };
    assert!(holds(PdfOptions::default(), "/ObjStm"));
    assert!(holds(PdfOptions::default().tagged(true), "/ObjStm"));
    for part in ["/ObjStm", "/StructTreeRoot", "/MarkInfo"] {
        assert!(!holds(PdfOptions::default().tagged(false), part), "{part}");
    }

    let structure = model(&document, &PdfOptions::default()).structure;
    let elements = structure.unwrap().elements;
    let count = |role: Role| elements.iter().filter(|part| part.role == role).count();
    assert_eq!([count(Heading(1)), count(Table), count(Row)], [1, 1, 1]);
    assert_eq!([count(Cell), count(Paragraph), count(Link)], [2, 3, 1]);
}

#[cfg(feature = "raster")]
#[test]
fn links_and_underlined_words_are_not_cut_into_letters() {
    let run =
        |text: &str| format!(r#"<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>{text}</w:t></w:r>"#);
    let body = format!(
        r#"<w:p><w:hyperlink r:id="link">{}</w:hyperlink></w:p><w:p>{}</w:p>"#,
        run("all about water"),
        run("underlined words")
    );
    let document = document_with_body(&body, "");
    let elements = model(&document, &PdfOptions::default())
        .structure
        .unwrap()
        .elements;
    let parts = |role: ooxml_pdf::Role| {
        let content = |kid: &&ooxml_pdf::Kid| matches!(kid, ooxml_pdf::Kid::Content { .. });
        let elements = elements.iter().filter(|element| element.role == role);
        elements
            .map(|element| element.kids.iter().filter(content).count())
            .collect::<Vec<_>>()
    };
    assert_eq!(parts(ooxml_pdf::Role::Link), [1]);
    assert_eq!(parts(ooxml_pdf::Role::Paragraph), [0, 1]);
}

#[cfg(feature = "raster")]
fn single_spaced(text: &str) -> String {
    text.split_whitespace().collect::<Vec<_>>().join(" ")
}

/// What the structure tells of an element, in its order.
#[cfg(feature = "raster")]
fn told(model: &ooxml_pdf::Document, id: ooxml_pdf::ElementId) -> String {
    use ooxml_pdf::Kid;

    let element = &model.structure.as_ref().unwrap().elements[id.0 as usize];
    if let Some(words) = &element.words {
        return words.clone();
    }
    let kids = element.kids.iter().map(|kid| match kid {
        Kid::Element(id) => told(model, *id),
        Kid::Content { page, ops } => {
            let ops = model.pages[*page as usize].ops[ops.clone()].iter();
            ops.filter_map(|op| match op {
                Op::GlyphRun(run) => Some(run.text.as_str()),
                _ => None,
            })
            .collect()
        }
        Kid::Link { .. } => String::new(),
    });
    kids.collect()
}

#[cfg(feature = "raster")]
#[test]
fn right_to_left_words_are_told_as_they_are_read_and_drawn_as_without_tags() {
    const HEBREW: &str = "שלום עולם";
    const ARABIC: &str = "مرحبا بالعالم";
    let run = |text: &str, rtl: bool, underlined: bool| {
        let line = if underlined {
            r#"<w:u w:val="single"/>"#
        } else {
            ""
        };
        let rtl = if rtl { "<w:rtl/>" } else { "" };
        format!(r#"<w:r><w:rPr>{line}{rtl}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let link = |text: &str| {
        let run = run(text, true, true);
        format!(r#"<w:hyperlink r:id="link">{run}</w:hyperlink>"#)
    };
    let bidi = "<w:pPr><w:bidi/></w:pPr>";
    let paragraphs = [
        vec![
            bidi.to_owned(),
            run(&format!("{HEBREW} ("), true, false),
            link(HEBREW),
            run(") 48 ", true, false),
            run(HEBREW, true, true),
        ],
        vec![
            run("before ", false, false),
            run(HEBREW, true, false),
            run(" after (2027) ", false, false),
            link(HEBREW),
            run(".", false, false),
        ],
        vec![
            bidi.to_owned(),
            run(&format!("{ARABIC} "), true, false),
            link(ARABIC),
        ],
    ];
    let sources = [
        format!("{HEBREW} ({HEBREW}) 48 {HEBREW}"),
        format!("before {HEBREW} after (2027) {HEBREW}."),
        format!("{ARABIC} {ARABIC}"),
    ];
    let body: String = paragraphs
        .map(|parts| format!("<w:p>{}</w:p>", parts.concat()))
        .concat();
    let document = document_with_body(&body, "");
    let tagged = model(&document, &PdfOptions::default());
    let blocks = tagged.structure.as_ref().unwrap().kids.iter();
    let blocks: Vec<_> = blocks
        .map(|&id| single_spaced(&told(&tagged, id)))
        .collect();
    assert_eq!(blocks, sources);
    let elements = tagged.structure.as_ref().unwrap().elements.iter();
    let words: Vec<_> = elements.filter_map(|part| part.words.as_deref()).collect();
    assert!(!words.iter().any(|words| words.contains("after")));

    let plain = model(&document, &PdfOptions::default().tagged(false));
    assert!(plain.structure.is_none());
    assert_eq!(tagged.pages, plain.pages);
}

#[cfg(feature = "raster")]
#[test]
fn words_are_told_with_the_breaks_tabs_and_line_ends_between_them() {
    let run = |text: &str| {
        format!(r#"<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let link = |text: &str| format!(r#"<w:hyperlink r:id="link">{}</w:hyperlink>"#, run(text));
    let long = "שלום עולם קרא ".repeat(30);
    let long = long.trim_end();
    let latin = "words that wrap ".repeat(30);
    let latin = latin.trim_end();
    let paragraph = |text: &str| format!("<w:p><w:pPr><w:bidi/></w:pPr>{text}</w:p>");
    let (line, tab) = ("<w:r><w:br/></w:r>", "<w:r><w:tab/></w:r>");
    let body = [
        paragraph(&format!(
            "{}{line}{}{tab}{}",
            run("שלום"),
            run("עולם"),
            run("קרא")
        )),
        paragraph(&format!(
            "{}{line}{}{line}<w:r><w:t>Latin</w:t></w:r>",
            run("שלום"),
            link("עולם")
        )),
        format!("<w:p><w:r><w:t>Main Street</w:t></w:r>{line}<w:r><w:t>London</w:t></w:r>{tab}<w:r><w:t>England</w:t></w:r></w:p>"),
        format!("<w:p><w:r><w:t>{latin}</w:t></w:r></w:p>"),
        paragraph(&run(long)),
        paragraph(&[run(long), link(long), run(long)].concat()),
    ]
    .concat();
    let tagged = model(&document_with_body(&body, ""), &PdfOptions::default());
    let words = tagged.structure.as_ref().unwrap().elements.iter();
    let words: Vec<_> = words.filter_map(|part| part.words.as_deref()).collect();
    let expected = ["שלום\nעולם\tקרא", "שלום", "\nעולם", "\nLatin", "\nLondon\t"];
    assert_eq!(words[..5], expected);
    assert!(!words.iter().any(|words| words.contains("wrap")));
    let blocks = tagged.structure.as_ref().unwrap().kids.iter();
    let blocks: Vec<_> = blocks
        .map(|&id| single_spaced(&told(&tagged, id)))
        .collect();
    assert_eq!(blocks[2], "Main Street London England");
    assert_eq!(blocks[3..5], [latin, long]);
    assert_eq!(blocks[5], [long; 3].concat());
}

#[cfg(feature = "raster")]
#[test]
fn a_short_number_carries_the_gap_before_its_long_paragraph() {
    let run = |text: &str, properties: &str| {
        format!(r#"<w:r><w:rPr>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let tab = "<w:r><w:tab/></w:r>";
    let long = "The seller delivers the goods. ".repeat(40);
    let trimmed = long.trim_end();
    let body = format!(
        "<w:p>{}{tab}{}{}{}</w:p><w:p>{}{tab}{}</w:p>",
        run("1.1", ""),
        run(&long, ""),
        run("All of them. ", "<w:b/>"),
        run(trimmed, ""),
        run(trimmed, ""),
        run("13", ""),
    );
    let tagged = model(&document_with_body(&body, ""), &PdfOptions::default());
    let structure = tagged.structure.as_ref().unwrap();
    let words = structure.elements.iter();
    let words: Vec<_> = words.filter_map(|part| part.words.as_deref()).collect();
    assert_eq!(words, ["1.1\t", "\t13"]);
    let blocks = structure.kids.iter();
    let blocks: Vec<_> = blocks
        .map(|&id| single_spaced(&told(&tagged, id)))
        .collect();
    let first = format!("1.1 {long}All of them. {trimmed}");
    assert_eq!(blocks, [first, format!("{trimmed} 13")]);
}

#[cfg(feature = "raster")]
#[test]
fn a_break_at_the_end_of_a_page_with_a_footnote_is_told() {
    let word = "<w:r><w:rPr><w:rtl/></w:rPr><w:t>שלום</w:t></w:r>";
    let note = r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:footnote w:id="2"><w:p><w:r><w:t>The note</w:t></w:r></w:p></w:footnote></w:footnotes>"#;
    let body = format!(
        r#"<w:p><w:pPr><w:bidi/></w:pPr>{word}<w:r><w:footnoteReference w:id="2"/></w:r>{}</w:p>"#,
        format!("<w:r><w:br/></w:r>{word}").repeat(79)
    );
    let document = document_with_parts(&body, "", &[("footnotes", note)]);
    let tagged = model(&document, &PdfOptions::default());
    assert!(tagged.pages.len() > 1);
    let blocks = &tagged.structure.as_ref().unwrap().kids;
    let blocks: Vec<_> = blocks.iter().map(|&id| told(&tagged, id)).collect();
    assert_eq!(blocks[0].split_whitespace().count(), 80, "{blocks:?}");
    assert!(blocks[1].contains("The note"), "{blocks:?}");
}

#[cfg(feature = "raster")]
#[test]
fn a_number_is_told_apart_from_the_first_word() {
    let level = |format: &str, text: &str, level: u8| {
        format!(
            r#"<w:lvl w:ilvl="{level}"><w:start w:val="1"/><w:numFmt w:val="{format}"/>
            <w:lvlText w:val="{text}"/></w:lvl>"#
        )
    };
    let numbering = format!(
        r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:abstractNum w:abstractNumId="0">{}{}</w:abstractNum>
        <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#,
        level("decimal", "%1", 0),
        level("bullet", "-", 1),
    );
    let paragraph = |level: u8, properties: &str, text: &str| {
        format!(
            r#"<w:p><w:pPr><w:numPr><w:ilvl w:val="{level}"/><w:numId w:val="1"/></w:numPr>{properties}</w:pPr>
            <w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let body = [
        paragraph(0, r#"<w:outlineLvl w:val="0"/>"#, "Introduction"),
        paragraph(1, "", "a point of its own"),
        paragraph(0, "", "שלום עולם"),
    ]
    .concat();
    let document = document_with_parts(&body, "", &[("numbering", &numbering)]);
    let tagged = model(&document, &PdfOptions::default());
    let blocks = tagged.structure.as_ref().unwrap().kids.iter();
    let blocks: Vec<_> = blocks.map(|&id| told(&tagged, id)).collect();
    assert_eq!(
        blocks,
        ["1 Introduction", "- a point of its own", "2 שלום עולם"]
    );
}

#[cfg(feature = "raster")]
#[test]
fn a_later_page_of_a_bordered_table_shows_only_its_own_rows() {
    let borders = ["top", "left", "bottom", "right", "insideH", "insideV"]
        .map(|side| format!(r#"<w:{side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>"#))
        .concat();
    let rows: String = (0..6)
        .map(|row| {
            let merge = match row {
                0 => "",
                1 => r#"<w:vMerge w:val="restart"/>"#,
                _ => "<w:vMerge/>",
            };
            format!(
                r#"<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="3000" w:hRule="exact"/></w:trPr>
                <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>{merge}</w:tcPr><w:p/></w:tc>
                <w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Row {row}</w:t></w:r></w:p></w:tc></w:tr>"#
            )
        })
        .collect();
    let body = format!(
        r#"<w:tbl><w:tblPr><w:tblBorders>{borders}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>{rows}</w:tbl><w:p/>"#
    );
    let document = document_with_body(&body, "");
    let rows = |options: &PdfOptions| {
        let elements = model(&document, options).structure.unwrap().elements;
        let rows = elements
            .iter()
            .filter(|part| part.role == ooxml_pdf::Role::Row);
        rows.map(|row| {
            let cells = row.kids.iter().map(|kid| match kid {
                ooxml_pdf::Kid::Element(id) => elements[id.0 as usize].row_span,
                kid => panic!("{kid:?}"),
            });
            cells.collect::<Vec<_>>()
        })
        .collect::<Vec<_>>()
    };
    let all = [vec![1, 1], vec![5, 1], vec![1], vec![1], vec![1], vec![1]];
    assert_eq!(rows(&PdfOptions::default()), all);
    let later = [vec![3, 1], vec![1], vec![1]];
    assert_eq!(rows(&PdfOptions::default().pages([1])), later);
}

#[cfg(feature = "raster")]
#[test]
fn export_writes_pdf_and_can_select_one_page() {
    let document = document(false, true);
    let all = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(all.bytes.starts_with(b"%PDF-"));
    let options = PdfOptions::default().tagged(false).pages([1]);
    let selected = document.export_pdf(&options).unwrap();
    assert!(selected.bytes.starts_with(b"%PDF-"));
    assert!(
        selected
            .bytes
            .windows(b"/Count 1".len())
            .any(|bytes| bytes == b"/Count 1")
    );
    document
        .with_pdf_display_list(&options, |list, _, _, _| {
            assert!(list.pages[0].unbuilt);
            assert!(!list.pages[1].unbuilt);
            Ok(())
        })
        .unwrap();
    let model = model(&document, &options);
    assert_eq!(model.pages.len(), 1);
    assert_eq!(
        runs(&model.pages[0].ops)
            .map(|run| run.text.as_str())
            .collect::<String>(),
        "Second page"
    );
}

#[cfg(feature = "raster")]
#[test]
fn non_finite_supplied_glyph_is_a_render_error() {
    let document = document(false, false);
    let mut list: DisplayList = serde_json::from_value(json!({
        "pages": [{
            "pageIndex": 0, "width": 96, "height": 96,
            "primitives": [{
                "kind": "glyphRun", "fontId": 0, "size": 12, "color": "#000000", "text": "a",
                "glyphs": [{"id": 1, "x": 1, "y": 2, "cluster": 0, "advance": 3}]
            }]
        }]
    }))
    .unwrap();
    let Primitive::GlyphRun(run) = &mut list.pages[0].primitives[0] else {
        panic!("expected glyph run")
    };
    run.glyphs[0].y = f64::INFINITY;
    assert!(matches!(
        document.pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            Default::default(),
            false,
        ),
        Err(Error::Render(message)) if message.contains("non-finite")
    ));
}

#[cfg(feature = "raster")]
pub(super) fn display_page(primitives: Vec<serde_json::Value>) -> crate::DisplayPage {
    serde_json::from_value(json!({
        "pageIndex": 0, "width": 96, "height": 96, "primitives": primitives,
    }))
    .unwrap()
}

#[cfg(feature = "raster")]
pub(super) fn inline_picture(mime: &str, bytes: &[u8]) -> String {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    format!("data:{mime};base64,{}", STANDARD.encode(bytes))
}

#[cfg(feature = "raster")]
pub(super) fn image(reference: &str, width: f32, height: f32) -> serde_json::Value {
    json!({
        "kind": "image", "relId": reference, "x": 10, "y": 10, "w": width, "h": height,
    })
}

#[test]
fn empty_page_selection_is_invalid() {
    let document = document(false, false);
    assert!(matches!(
        document.export_pdf(&PdfOptions::default().pages([])),
        Err(Error::Export(failure)) if failure.code == crate::structured::ExportFailureCode::InvalidOptions
    ));
    assert!(matches!(
        PdfOptions::default().pages([1]).validate(1),
        Err(Error::Export(failure))
            if failure.code == crate::structured::ExportFailureCode::InvalidOptions
                && failure.message == "page 1 is out of range for 1 pages"
    ));
}

#[test]
fn writer_receives_the_memory_and_output_limits() {
    let options = PdfOptions::default().max_bytes(4096).write_options();
    assert_eq!(
        options.max_memory,
        Some(docx_layout::pdf::MAX_WRITER_MEMORY)
    );
    assert_eq!(options.max_bytes, Some(4096));
}

#[cfg(all(feature = "pdf", feature = "raster"))]
#[test]
fn pdf_limits_match_docx_raster() {
    assert_eq!(
        docx_layout::pdf::MAX_DATA_URL_BYTES,
        docx_raster::MAX_DATA_URL_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_BYTES,
        docx_raster::MAX_IMAGE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_CACHE_BYTES,
        docx_raster::MAX_IMAGE_CACHE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_IMAGE_PIXELS,
        docx_raster::MAX_IMAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_GLYPHS,
        docx_raster::MAX_PAGE_GLYPHS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_IMAGE_BYTES,
        docx_raster::MAX_PAGE_IMAGE_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_IMAGE_PIXELS,
        docx_raster::MAX_PAGE_IMAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_PIXELS,
        docx_raster::MAX_PAGE_PIXELS
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_SCRATCH_BYTES_PER_PIXEL,
        docx_raster::MAX_PAGE_SCRATCH_BYTES_PER_PIXEL
    );
    assert_eq!(
        docx_layout::pdf::MIN_PAGE_SCRATCH_BYTES,
        docx_raster::MIN_PAGE_SCRATCH_BYTES
    );
    assert_eq!(
        docx_layout::pdf::PATH_SEGMENT_BYTES,
        docx_raster::PATH_SEGMENT_BYTES
    );
    assert_eq!(
        docx_layout::pdf::MAX_PAGE_SVG_WORK,
        docx_raster::MAX_PAGE_SVG_WORK
    );
}

#[cfg(feature = "raster")]
#[test]
fn metafile_placeholder_is_not_rasterized() {
    use base64::{Engine as _, engine::general_purpose::STANDARD};

    let markup = ooxml_metafile::placeholder_svg(30.0, 40.0);
    let reference = format!("data:image/svg+xml;base64,{}", STANDARD.encode(markup));
    let mut raster = super::raster::PdfPictureRaster::new();
    let raster_ref: &mut dyn docx_layout::pdf::PictureRaster = &mut raster;
    let mut painter = PdfPainter::new(None, None, Some(raster_ref)).untagged();
    painter
        .paint_page(
            &display_page(vec![image(&reference, 10.0, 10.0)]),
            0,
            &Default::default(),
            &Default::default(),
        )
        .unwrap();
    let (document, warnings) = painter.finish();
    let output = &document.pages[0];
    assert!(!output.ops.iter().any(|op| matches!(op, Op::Image { .. })));
    assert_eq!(warnings.len(), 1);
    assert_eq!(warnings[0].kind, super::PdfWarningKind::ImageUndecodable);
}

#[cfg(feature = "raster")]
fn glyph(text: &str, cluster: u32) -> serde_json::Value {
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text,
        "glyphs": [{"id": 1, "x": 1, "y": 10, "cluster": cluster, "advance": 3}],
    })
}

#[cfg(feature = "raster")]
fn glyph_word(text: &str, doc_start: i64, x: f64) -> serde_json::Value {
    let glyphs: Vec<_> = text
        .char_indices()
        .map(|(index, _)| {
            json!({"id": 1, "x": x + index as f64 * 3.0, "y": 10, "cluster": index, "advance": 3})
        })
        .collect();
    json!({
        "kind": "glyphRun", "fontId": ooxml_text::FontId::base_latin(false, false).to_u32(),
        "size": 12, "color": "#000000", "text": text, "docStart": doc_start,
        "docEnd": doc_start + text.len() as i64, "lineIndex": 0, "glyphs": glyphs,
    })
}

#[cfg(feature = "raster")]
fn agreement_text(primitives: Vec<serde_json::Value>) -> String {
    let page = display_page(primitives);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            Default::default(),
            true,
        )
        .unwrap();
    agreement[0].0.clone()
}

#[cfg(feature = "raster")]
#[test]
fn agreement_expected_text_drops_object_replacement_and_soft_hyphen() {
    let page = display_page(vec![glyph("a\u{fffc}\u{ad}b", 0)]);
    let list: DisplayList =
        serde_json::from_value(json!({"pages": [serde_json::to_value(page).unwrap()]})).unwrap();
    let document = document(false, false);
    let (_, _, agreement, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            Default::default(),
            true,
        )
        .unwrap();
    assert_eq!(agreement[0].0, "ab");
}

#[cfg(feature = "raster")]
#[test]
fn tracked_fixture_document_exports_pdf() {
    let bytes = include_bytes!("../../../ooxml-opc/tests/fixtures/betteroffice-demo.docx");
    #[cfg(feature = "fonts")]
    let document = Document::open_with_options(
        bytes,
        &crate::OpenOptions {
            font_source: crate::fonts::FontSource::Backstop,
            ..Default::default()
        },
    )
    .unwrap();
    #[cfg(not(feature = "fonts"))]
    let document = Document::open(bytes).unwrap();
    let export = document.export_pdf(&PdfOptions::default()).unwrap();
    assert!(export.bytes.starts_with(b"%PDF-"));
}

#[cfg(feature = "raster")]
#[test]
fn display_only_font_substitutions_match_the_raster_report() {
    let mut page = display_page(vec![json!({
        "kind": "text", "text": "watermark", "font": "12px Missing Example Face", "width": 60,
        "x": 1, "baselineY": 10, "color": "#000000",
    })]);
    page.watermark_primitive_count = Some(1);
    let list = DisplayList {
        contract_version: None,
        pages: vec![page],
    };
    let document = document(false, false);
    let raster = document.render_display_list_png(&list, 0).unwrap();
    assert!(!raster.substitutions.is_empty());
    let (_, warnings, ..) = document
        .pdf_model(
            &list,
            &PdfOptions::default(),
            Default::default(),
            Vec::new(),
            Default::default(),
            false,
        )
        .unwrap();
    assert!(warnings.contains(&docx_layout::pdf::warning(
        Some(0),
        super::PdfWarningKind::FontSubstituted,
    )));
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_adjacent_table_cells() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("Left", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Right", 4, 30.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "Left Right");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_cells_whose_text_touches() {
    let cell = |col| json!({"row": 0, "col": col, "rowSpan": 1, "colSpan": 1});
    let mut left = glyph_word("ID 001", 0, 1.0);
    left["cell"] = cell(0);
    let mut right = glyph_word("Row", 6, 19.0);
    right["cell"] = cell(1);
    assert_eq!(agreement_text(vec![left, right]), "ID 001Row");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_list_marker_from_paragraph_text_after_its_tab() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 20.0);
    assert_eq!(agreement_text(vec![marker, text]), "1. Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_joins_a_list_marker_without_suffix() {
    let mut marker = glyph_word("1.", 0, 1.0);
    marker["listMarker"] = json!(true);
    let text = glyph_word("Direct", 2, 7.0);
    assert_eq!(agreement_text(vec![marker, text]), "1.Direct");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_separates_a_note_reference_from_text_after_a_tab() {
    let item = glyph_word("Item", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let value = glyph_word("Value", 5, 60.0);
    assert_eq!(agreement_text(vec![item, mark, value]), "Item1 Value");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_breaks_before_a_note_mark_on_its_own_line() {
    let aside = glyph_word("aside", 0, 1.0);
    let mut mark = glyph_word("1", 5, 1.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    let mut body = glyph_word(" Note", 6, 4.0);
    for glyph in body["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(23.8);
    }
    assert_eq!(agreement_text(vec![aside, mark, body]), "aside\n1 Note");
}

#[cfg(feature = "raster")]
#[test]
fn agreement_text_keeps_note_reference_attached() {
    let note = glyph_word("note", 0, 1.0);
    let mut mark = glyph_word("1", 4, 13.0);
    mark["noteRef"] = json!({"kind": "footnote", "id": 1});
    for glyph in mark["glyphs"].as_array_mut().unwrap() {
        glyph["y"] = json!(7);
    }
    let aside = glyph_word(" and an aside", 5, 16.0);
    assert_eq!(
        agreement_text(vec![note, mark, aside]),
        "note1 and an aside"
    );
}
