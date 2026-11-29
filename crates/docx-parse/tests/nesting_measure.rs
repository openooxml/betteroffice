use docx_parse::{MAX_NESTING_DEPTH, S9ParseOptions, parse_docx_s9_wire};

const DEEP: usize = MAX_NESTING_DEPTH + 1;

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:v="urn:schemas-microsoft-com:vml""#,
);

const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn sdts(depth: usize, inner: &str) -> String {
    format!(
        "{}{inner}{}",
        "<w:sdt><w:sdtPr/><w:sdtContent>".repeat(depth),
        "</w:sdtContent></w:sdt>".repeat(depth),
    )
}

fn deep_blocks() -> String {
    sdts(DEEP, "<w:p><w:r><w:t>Deep</w:t></w:r></w:p>")
}

fn package(body: &str, sect: &str, rels: &str, extra: &[(&str, Vec<u8>)]) -> Vec<u8> {
    let document = format!(
        "<w:document {NS}><w:body><w:p><w:r><w:t>Top</w:t></w:r></w:p>{body}\
         <w:sectPr>{sect}</w:sectPr></w:body></w:document>"
    );
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            concat!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
                r#"<Default Extension="rels" "#,
                r#"ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
                r#"<Default Extension="xml" ContentType="application/xml"/>"#,
                r#"<Override PartName="/word/document.xml" "#,
                r#"ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml."#,
                r#"document.main+xml"/></Types>"#,
            )
            .as_bytes()
            .to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="word/document.xml"/></Relationships>"#
            )
            .into_bytes(),
        ),
        (
            "word/_rels/document.xml.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{rels}</Relationships>"#
            )
            .into_bytes(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
    ];
    parts.extend(
        extra
            .iter()
            .map(|(path, bytes)| ((*path).to_owned(), bytes.clone())),
    );
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn opens(data: &[u8], options: S9ParseOptions) {
    let envelope = parse_docx_s9_wire(data, options);
    assert!(envelope.is_ok(), "{:?}", envelope.err());
}

fn header(body: &str) -> Vec<u8> {
    format!("<w:hdr {NS}>{body}</w:hdr>").into_bytes()
}

#[test]
fn a_chart_part_too_deep_to_read_does_not_fail_the_open() {
    let chart = format!(
        r#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">{}"#,
        "<c:x>".repeat(1300)
    );
    let data = package(
        "",
        "",
        &format!(r#"<Relationship Id="rId9" Type="{REL}/chart" Target="charts/chart1.xml"/>"#),
        &[("word/charts/chart1.xml", chart.into_bytes())],
    );
    opens(&data, S9ParseOptions::default());
}

#[test]
fn an_orphan_header_past_the_bound_does_not_fail_the_open() {
    let data = package("", "", "", &[("word/header99.xml", header(&deep_blocks()))]);
    opens(&data, S9ParseOptions::default());
}

#[test]
fn a_header_disabled_by_the_options_does_not_fail_the_open() {
    let data = package(
        "",
        r#"<w:headerReference w:type="default" r:id="rId7"/>"#,
        &format!(r#"<Relationship Id="rId7" Type="{REL}/header" Target="header1.xml"/>"#),
        &[("word/header1.xml", header(&deep_blocks()))],
    );
    opens(
        &data,
        S9ParseOptions {
            parse_headers_footers: false,
            ..S9ParseOptions::default()
        },
    );
}

#[test]
fn a_utf16_part_without_a_byte_order_mark_does_not_fail_the_open() {
    let xml = format!("<items>{}</items>", "<item>x</item>".repeat(609));
    let utf16 = xml
        .encode_utf16()
        .flat_map(u16::to_le_bytes)
        .collect::<Vec<_>>();
    let data = package("", "", "", &[("customXml/item1.xml", utf16)]);
    opens(&data, S9ParseOptions::default());
}

#[test]
fn row_and_cell_content_controls_do_not_count_as_nesting() {
    let rows = sdts(DEEP, "<w:tr><w:tc><w:p/></w:tc></w:tr>");
    let cells = format!("<w:tr>{}</w:tr>", sdts(DEEP, "<w:tc><w:p/></w:tc>"));
    for body in [rows, cells] {
        opens(
            &package(&format!("<w:tbl>{body}</w:tbl>"), "", "", &[]),
            S9ParseOptions::default(),
        );
    }
}

#[test]
fn a_fallback_beside_a_choice_is_not_counted() {
    let body = format!(
        r#"<mc:AlternateContent><mc:Choice Requires="w14"><w:p/></mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
        deep_blocks()
    );
    opens(&package(&body, "", "", &[]), S9ParseOptions::default());
}

#[test]
fn a_vml_text_box_past_the_bound_does_not_fail_the_open() {
    let body = format!(
        "<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>{}</w:txbxContent>\
         </v:textbox></v:shape></w:pict></w:r></w:p>",
        deep_blocks()
    );
    opens(&package(&body, "", "", &[]), S9ParseOptions::default());
}

#[test]
fn an_unknown_element_past_the_bound_does_not_fail_the_open() {
    let body = format!("<w:zzz>{}</w:zzz>", deep_blocks());
    opens(&package(&body, "", "", &[]), S9ParseOptions::default());
}

#[test]
fn direction_wrappers_do_not_count_as_nesting() {
    let body = format!(
        "<w:p>{}<w:r><w:t>hi</w:t></w:r>{}</w:p>",
        r#"<w:dir w:val="ltr">"#.repeat(40),
        "</w:dir>".repeat(40)
    );
    opens(&package(&body, "", "", &[]), S9ParseOptions::default());
}
