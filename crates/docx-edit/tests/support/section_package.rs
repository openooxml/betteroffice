const FIRST: &str = concat!(
    r#"<w:sectPr w:rsidR="00AA0003" w:rsidSect="00AA0004">"#,
    r#"<w:headerReference w:type="default" r:id="rId7"/>"#,
    r#"<w:footerReference w:type="default" r:id="rId8"/>"#,
    r#"<w:pgSz w:w="16838" w:h="11906" w:orient="landscape" w:code="9"/>"#,
    r#"<w:pgMar w:top="1000" w:bottom="1200" w:left="1300" w:right="1100"/>"#,
    r#"<w:cols w:num="2" w:space="720"/>"#,
    r#"<w:probeExtra w:val="1"/>"#,
    r#"<w:sectPrChange w:id="50" w:author="Reviewer" w:date="2026-01-01T00:00:00Z">"#,
    r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:sectPrChange>"#,
    "</w:sectPr>"
);
const LAST: &str = r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>"#;
const TAB: &str = r#"<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>"#;
const OFFICE: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn package(extra: &str, wrap: impl FnOnce(String) -> String) -> Vec<u8> {
    section_package(extra, wrap, |xml| xml)
}

fn section_package(
    extra: &str,
    wrap: impl FnOnce(String) -> String,
    document: impl FnOnce(String) -> String,
) -> Vec<u8> {
    let ns = format!(
        r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="{OFFICE}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#
    );
    let rels = "http://schemas.openxmlformats.org/package/2006/relationships";
    let word = "application/vnd.openxmlformats-officedocument.wordprocessingml";
    let before = r#"<w:p w14:paraId="1A000001"><w:r><w:t>Before</w:t></w:r></w:p>"#;
    let after = r#"<w:p w14:paraId="1A000003"><w:r><w:t>After</w:t></w:r></w:p>"#;
    let closer = wrap(format!(
        r#"<w:p w14:paraId="1A000002"><w:pPr>{FIRST}</w:pPr><w:r><w:t>Section end</w:t>{extra}</w:r></w:p>"#
    ));
    let parts = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{word}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="{word}.header+xml"/><Override PartName="/word/footer1.xml" ContentType="{word}.footer+xml"/></Types>"#
            ),
        ),
        (
            "_rels/.rels",
            format!(
                r#"<Relationships xmlns="{rels}"><Relationship Id="rId1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>"#
            ),
        ),
        (
            "word/document.xml",
            document(format!(
                r#"<w:document {ns}><w:body>{before}{closer}{after}{LAST}</w:body></w:document>"#
            )),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="{rels}"><Relationship Id="rId7" Type="{OFFICE}/header" Target="header1.xml"/><Relationship Id="rId8" Type="{OFFICE}/footer" Target="footer1.xml"/></Relationships>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(
                r#"<w:hdr {ns}><w:p w14:paraId="1A000008"><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>"#
            ),
        ),
        (
            "word/footer1.xml",
            format!(
                r#"<w:ftr {ns}><w:p w14:paraId="1A000009"><w:r><w:t>Footer</w:t></w:r></w:p></w:ftr>"#
            ),
        ),
    ];
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn part(bytes: &[u8], path: &str) -> String {
    let (_, xml) = ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == path)
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn assert_section(bytes: &[u8], expected: &str) {
    let xml = part(bytes, "word/document.xml");
    let (_, tail) = xml.split_once("1A000002").unwrap();
    let (paragraph, _) = tail.split_once("</w:p>").unwrap();
    assert!(paragraph.contains(expected), "{paragraph}");
    assert_eq!(xml.matches(expected).count(), 1);
}
