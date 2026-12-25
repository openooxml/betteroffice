//! A parse that asks for the leading body blocks only keeps what the package says elsewhere.

use docx_parse::s9::parse_docx_s9_wire_parts_with_depth;
use docx_parse::{BlockContent, ParseError, ParseLimits, S9ParseOptions, S9WireEnvelope};

const WORD: &str = r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#;

fn package(body: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!("<w:document {WORD}><w:body>{body}</w:body></w:document>"),
        ),
        (
            "word/footnotes.xml",
            format!(r#"<w:footnotes {WORD}><w:footnote w:id="1"><w:p w14:paraId="00000009" w14:textId="FFFFFFFF"/></w:footnote></w:footnotes>"#),
        ),
    ]
    .map(|(path, xml)| (path.to_owned(), xml.into_bytes()));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parse(
    bytes: &[u8],
    blocks: Option<usize>,
    limits: &ParseLimits,
) -> Result<(S9WireEnvelope, Option<usize>), ParseError> {
    let leading = |_: &[_]| Some((blocks?, usize::MAX));
    parse_docx_s9_wire_parts_with_depth(bytes, S9ParseOptions::default(), limits, leading)
        .map(|(envelope, _, _, leading)| (envelope, leading.map(|(blocks, _)| blocks)))
}

const SECTION: &str = r#"<w:p w14:paraId="00000005"><w:pPr><w:sectPr><w:type w:val="oddPage"/></w:sectPr></w:pPr><w:r><w:t>ends a section</w:t></w:r></w:p>"#;

fn body() -> String {
    let plain = |id: &str| {
        format!(r#"<w:p w14:paraId="{id}" w14:textId="FFFFFFFF"><w:r><w:t>text</w:t></w:r></w:p>"#)
    };
    let cell = format!(
        "<w:tbl><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>",
        plain("00000002")
    );
    [
        plain("00000001"),
        plain("00000002"),
        plain("00000003"),
        plain("00000001"),
        cell,
        plain("00000009"),
        "<w:p><w:zzz><w:r><w:t>kept</w:t></w:r></w:zzz></w:p>".to_owned(),
        SECTION.to_owned(),
        plain("00000006"),
        r#"<w:sectPr><w:type w:val="evenPage"/></w:sectPr>"#.to_owned(),
    ]
    .concat()
}

#[test]
fn later_blocks_leave_their_warnings_ids_and_sections() {
    let bytes = package(&body());
    let limits = ParseLimits::default();
    let (whole, none) = parse(&bytes, None, &limits).unwrap();
    assert_eq!(none, None);
    let whole = whole.document;
    let warnings = whole.warnings.clone().unwrap();
    assert!(
        warnings
            .iter()
            .any(|warning| warning.contains("w:zzz chars=4"))
    );
    assert!(
        warnings
            .iter()
            .any(|warning| warning.contains("found 3 paragraphs"))
    );

    let (part, leading) = parse(&bytes, Some(2), &limits).unwrap();
    let part = part.document;
    assert_eq!(leading, Some(2));
    assert_eq!(part.warnings, whole.warnings);
    assert_eq!(part.package.footnotes, whole.package.footnotes);
    let (part, whole) = (part.package.document, whole.package.document);
    assert_eq!(part.content[..2], whole.content[..2]);
    let ends: Vec<_> = part.content[2..]
        .iter()
        .map(|block| match block {
            BlockContent::Paragraph(paragraph) => {
                assert!(paragraph.content.is_empty());
                (
                    paragraph.para_id.as_deref(),
                    paragraph.section_properties.is_some(),
                )
            }
            other => panic!("kept {other:?}"),
        })
        .collect();
    assert_eq!(ends, [(None, false), (Some("00000005"), true)]);
    let properties = |sections: Option<Vec<docx_parse::S9SectionWire>>| -> Vec<_> {
        let sections = sections.unwrap().into_iter();
        sections.map(|section| section.properties).collect()
    };
    let sections = properties(part.sections);
    assert!(!sections.is_empty() && properties(whole.sections).starts_with(&sections));
    assert_eq!(
        part.final_section_properties,
        whole.final_section_properties
    );
}

#[test]
fn a_body_without_later_blocks_or_ended_by_raw_markup_is_whole() {
    let limits = ParseLimits::default();
    for (bytes, blocks) in [
        (package(&body()), 9),
        (package(&body()), 500),
        (package(&(body() + r#"<w:bookmarkEnd w:id="4"/>"#)), 2),
        (package(&(body() + r#"<x:raw xmlns:x="urn:x"/>"#)), 2),
        (
            package(&(body() + r#"<x:raw xmlns:x="urn:x"/><w:tbl/>"#)),
            2,
        ),
        (package(""), 1),
    ] {
        let (whole, _) = parse(&bytes, None, &limits).unwrap();
        let (same, leading) = parse(&bytes, Some(blocks), &limits).unwrap();
        assert_eq!(leading, None);
        assert_eq!(same, whole);
    }
}

#[test]
fn a_body_over_the_size_is_whole() {
    let bytes = package(&"<w:p><w:r><w:t>text</w:t></w:r></w:p>".repeat(20));
    let parse = |size| {
        let leading = |_: &[_]| Some((3, size));
        parse_docx_s9_wire_parts_with_depth(
            &bytes,
            S9ParseOptions::default(),
            &ParseLimits::default(),
            leading,
        )
        .unwrap()
        .3
    };
    assert_eq!(parse(200), Some((3, 200)));
    assert_eq!(parse(199), None);
}

#[test]
fn the_leading_blocks_end_with_a_paragraph() {
    let raw = r#"<x:raw xmlns:x="urn:x"/>"#;
    let body = raw.repeat(3) + "<w:tbl/><w:p/><w:p/>";
    let (_, leading) = parse(&package(&body), Some(2), &ParseLimits::default()).unwrap();
    assert_eq!(leading, Some(5));
}

#[test]
fn a_field_open_at_the_limit_is_read_to_its_end() {
    let mark = |kind: &str| format!(r#"<w:p><w:r><w:fldChar w:fldCharType="{kind}"/></w:r></w:p>"#);
    let text = "<w:p><w:r><w:t>text</w:t></w:r></w:p>";
    let body = [
        &mark("begin"),
        &mark("separate"),
        text,
        &mark("end"),
        text,
        text,
    ]
    .map(|part| part.to_owned());
    let (_, leading) = parse(&package(&body.concat()), Some(1), &ParseLimits::default()).unwrap();
    assert_eq!(leading, Some(4));
}

#[test]
fn later_blocks_count_against_the_limits() {
    let bytes = package(&"<w:p><w:r><w:t>text</w:t></w:r></w:p>".repeat(20));
    for limits in [
        ParseLimits {
            max_paragraphs: 19,
            ..Default::default()
        },
        ParseLimits {
            max_blocks: 19,
            ..Default::default()
        },
    ] {
        let whole = parse(&bytes, None, &limits).unwrap_err();
        assert!(matches!(whole, ParseError::ResourceLimit { .. }));
        assert_eq!(parse(&bytes, Some(3), &limits).unwrap_err(), whole);
    }
}
