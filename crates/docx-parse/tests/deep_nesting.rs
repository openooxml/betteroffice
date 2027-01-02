use docx_parse::{MAX_NESTING_DEPTH, ParseError, S9ParseOptions, parse_docx_s9_wire};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#,
);

pub(crate) const SHAPES: [&str; 4] = ["sdt", "tbl", "txbx", "mix"];

pub(crate) fn depths() -> impl Iterator<Item = usize> {
    [26, 27, 31, 64]
        .into_iter()
        .chain((MAX_NESTING_DEPTH > 64).then_some(MAX_NESTING_DEPTH))
}

/// Besides [`SHAPES`], `group` is a drawing group with one text box around nested tables.
pub(crate) fn package(shape: &str, depth: usize) -> Vec<u8> {
    let mut body = "<w:p><w:r><w:t>Hello</w:t></w:r></w:p>".to_owned();
    for level in (0..depth).rev() {
        let wrapper = if shape == "mix" {
            SHAPES[level % 3]
        } else if shape == "group" && level > 0 {
            "tbl"
        } else {
            shape
        };
        body = match wrapper {
            "sdt" => format!(
                concat!(
                    r#"<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr>"#,
                    "<w:sdtContent>{}</w:sdtContent></w:sdt>",
                ),
                body,
            ),
            "tbl" => format!(
                concat!(
                    r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>"#,
                    "<w:tr><w:tc>{}<w:p/></w:tc></w:tr></w:tbl>",
                ),
                body,
            ),
            "txbx" => format!(
                concat!(
                    r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="914400"/>"#,
                    r#"<wp:docPr id="{}" name="Text Box"/><a:graphic>"#,
                    "<a:graphicData ",
                    r#"uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
                    r#"<wps:wsp><wps:spPr><a:prstGeom prst="rect"/></wps:spPr><wps:txbx>"#,
                    "<w:txbxContent>{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>",
                    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
                ),
                level + 1,
                body,
            ),
            "group" => format!(
                concat!(
                    r#"<w:p><w:r><w:drawing><wp:inline><wp:extent cx="1828800" cy="914400"/>"#,
                    r#"<wp:docPr id="1" name="Group"/><a:graphic><a:graphicData "#,
                    r#"uri="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup">"#,
                    "<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>",
                    r#"<a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/>"#,
                    r#"<a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="914400"/>"#,
                    r#"</a:xfrm></wpg:grpSpPr><wps:wsp><wps:cNvPr id="2" name="Text Box"/>"#,
                    r#"<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/>"#,
                    r#"</a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>"#,
                    "{}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></wpg:wgp>",
                    "</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>",
                ),
                body,
            ),
            _ => unreachable!(),
        };
    }
    let xml = format!(
        concat!(
            "<w:document {}><w:body><w:p><w:r><w:t>Top</w:t></w:r></w:p>",
            "{}<w:sectPr/></w:body></w:document>",
        ),
        NS, body,
    );
    let types = concat!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">"#,
        r#"<Default Extension="rels" "#,
        r#"ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"#,
        r#"<Override PartName="/word/document.xml" "#,
        r#"ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml."#,
        r#"document.main+xml"/></Types>"#,
    );
    let relationships = concat!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">"#,
        r#"<Relationship Id="rId1" "#,
        r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/"#,
        r#"officeDocument" "#,
        r#"Target="word/document.xml"/></Relationships>"#,
    );
    ooxml_opc::rezip_parts(&[
        ("[Content_Types].xml".to_owned(), types.as_bytes().to_vec()),
        ("_rels/.rels".to_owned(), relationships.as_bytes().to_vec()),
        ("word/document.xml".to_owned(), xml.into_bytes()),
    ])
    .unwrap()
}

#[test]
fn parser_accepts_the_supported_depth_and_refuses_the_next_level() {
    for shape in SHAPES {
        for depth in depths() {
            let source = package(shape, depth);
            let parsed = parse_docx_s9_wire(&source, S9ParseOptions::default())
                .unwrap_or_else(|error| panic!("{shape} at {depth}: {error}"));
            docx_parse::nesting::with_nesting_stack(depth, move || {
                assert!(serde_json::to_string(&parsed).unwrap().contains("Hello"));
            });
        }
        let refused_depth = MAX_NESTING_DEPTH + 1;
        assert!(
            matches!(
                parse_docx_s9_wire(&package(shape, refused_depth), S9ParseOptions::default()),
                Err(ParseError::ResourceLimit {
                    kind: "nestingDepth",
                    ..
                })
            ),
            "{shape} at {refused_depth}",
        );
    }
}
