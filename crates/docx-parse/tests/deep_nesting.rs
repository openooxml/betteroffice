use docx_parse::{ParseError, ParseLimits, S9ParseOptions, parse_docx_s9_wire_with_limits};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#,
);

pub const SHAPES: [&str; 4] = ["sdt", "tbl", "txbx", "mix"];

pub fn package(shape: &str, depth: usize) -> Vec<u8> {
    let mut body = "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>".to_owned();
    for level in (0..depth).rev() {
        let wrapper = if shape == "mix" { SHAPES[level % 3] } else { shape };
        body = match wrapper {
            "sdt" => format!(r#"<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtContent>{body}</w:sdtContent></w:sdt>"#),
            "tbl" => format!(r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>{body}<w:p/></w:tc></w:tr></w:tbl>"#),
            "txbx" => format!(
                concat!(
                    r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>"#,
                    r#"<wp:docPr id="{}" name="Text Box"/><a:graphic>"#,
                    r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
                    r#"<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>"#,
                    "<w:txbxContent>{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>",
                    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
                ),
                level + 1, body,
            ),
            _ => unreachable!(),
        };
    }
    let xml = format!(
        r#"<w:document {NS}><w:body><w:p><w:r><w:t>Top</w:t></w:r></w:p>{body}<w:sectPr/></w:body></w:document>"#
    );
    ooxml_opc::rezip_parts(&[
        ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
        ("_rels/.rels".to_owned(), br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec()),
        ("word/document.xml".to_owned(), xml.into_bytes()),
    ])
    .unwrap()
}

#[test]
fn parser_accepts_the_supported_depth_and_refuses_the_next_level() {
    for shape in SHAPES {
        for (depth, limit) in [(26, 64), (27, 64), (31, 64), (64, 64), (128, 128)] {
            let limits = ParseLimits { max_nesting_depth: limit, ..ParseLimits::default() };
            let source = package(shape, depth);
            let parsed = parse_docx_s9_wire_with_limits(&source, S9ParseOptions::default(), &limits)
                .unwrap_or_else(|error| panic!("{shape} at {depth}: {error}"));
            docx_parse::nesting::with_nesting_stack(depth, move || {
                assert!(serde_json::to_string(&parsed).unwrap().contains("Hello"));
            });
        }
        for limit in [64, 128] {
            let limits = ParseLimits { max_nesting_depth: limit, ..ParseLimits::default() };
            assert!(matches!(
                parse_docx_s9_wire_with_limits(&package(shape, limit + 1), S9ParseOptions::default(), &limits),
                Err(ParseError::ResourceLimit { kind: "nestingDepth", .. })
            ), "{shape} at {}", limit + 1);
        }
    }
}
