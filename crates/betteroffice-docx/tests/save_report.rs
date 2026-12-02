// `structure_dropped` is deprecated; these tests pin that it keeps its meaning.
#![allow(deprecated)]

use betteroffice_docx::{
    Document, Dropped, DroppedStructure, EditRequest, PartOutcomes, SaveOptions, SaveReport,
};
use serde_json::json;

const DECLARATION: &str = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n";
const NAMESPACES: &str = r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14""#;
const SECTION: &str = r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#;
const SMART_TAG: &str = r#"<w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Ancient</w:t></w:r></w:smartTag>"#;
const MAIN: &str = "word/document.xml";
/// An empty paragraph with mark formatting, whose text edit the crate saves as a whole write.
const EMPTY_MARKED: &str = r#"<w:p w14:paraId="0000000E" w14:textId="77777777"><w:pPr><w:rPr><w:b/></w:rPr></w:pPr></w:p>"#;

fn main_part(body: &str) -> String {
    format!("{DECLARATION}<w:document {NAMESPACES}><w:body>{body}{SECTION}</w:body></w:document>")
}

fn docx(document: &str) -> Vec<u8> {
    let parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (MAIN.to_owned(), document.as_bytes().to_vec()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn saved_main_part(package: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(package).unwrap();
    let (_, bytes) = parts
        .iter()
        .find(|(name, _)| name == MAIN)
        .expect("word/document.xml");
    String::from_utf8(bytes.clone()).unwrap()
}

fn paragraph(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}" w14:textId="77777777">{content}</w:p>"#)
}

fn run(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

fn smart_tag_paragraph() -> String {
    paragraph("0000000B", &format!("{}{SMART_TAG}", run("Near ")))
}

fn source() -> String {
    main_part(
        &[
            paragraph("0000000A", &run("Alpha.")),
            smart_tag_paragraph(),
            EMPTY_MARKED.to_owned(),
            paragraph("0000000D", &run("Delta.")),
        ]
        .concat(),
    )
}

fn open() -> Document {
    Document::open(&docx(&source())).unwrap()
}

fn report_of(document: &Document) -> SaveReport {
    let report = document.save_report().unwrap();
    assert_eq!(
        report.bytes,
        document.save().unwrap(),
        "report bytes differ from save"
    );
    report
}

fn assert_nothing_reported(report: &SaveReport) {
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    assert!(
        report.structure_dropped.is_none(),
        "{:?}",
        report.structure_dropped
    );
    assert!(!report.whole_model_write);
    assert_eq!(report.dropped, Dropped::Nothing);
}

fn assert_whole_model_write(report: &SaveReport) {
    assert!(report.whole_model_write);
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    assert!(
        report.structure_dropped.is_none(),
        "{:?}",
        report.structure_dropped
    );
}

#[test]
fn an_unedited_save_reports_nothing_kept_or_dropped() {
    let source = source();
    let package = docx(&source);
    let document = Document::open(&package).unwrap();
    let report = report_of(&document);
    assert_nothing_reported(&report);
    assert_eq!(report.bytes, package);
    assert_eq!(saved_main_part(&report.bytes), source);
}

#[test]
fn an_unedited_save_with_options_reports_the_bytes_save_with_options_writes() {
    let document = open();
    let options = SaveOptions {
        update_modified_date: true,
        modified_by: Some("Reviewer".to_owned()),
        ..SaveOptions::default()
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
}

#[test]
fn one_edited_paragraph_reports_nothing_and_keeps_the_smart_tag() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    let report = report_of(&document);
    assert_nothing_reported(&report);
    let saved = saved_main_part(&report.bytes);
    assert!(saved.contains("Delta edited."), "{saved}");
    assert!(saved.contains(&smart_tag_paragraph()), "{saved}");
}

#[test]
fn one_edited_paragraph_with_options_reports_the_bytes_save_with_options_writes() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    let options = SaveOptions {
        now: "2026-01-02T03:04:05.000Z".to_owned(),
        ..SaveOptions::default()
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
    assert_nothing_reported(&report);
}

#[test]
fn a_whole_write_without_a_save_plan_says_so() {
    let mut document = open();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    let report = report_of(&document);
    assert_whole_model_write(&report);
    assert!(saved_main_part(&report.bytes).contains(">X<"));
}

#[test]
fn a_model_edit_that_drops_a_smart_tag_does_not_report_nothing_dropped() {
    let mut document = open();
    document
        .replace_paragraph_text("0000000D", "Delta edited.")
        .unwrap();
    document.model_mut();
    let report = report_of(&document);
    let saved = saved_main_part(&report.bytes);
    assert!(saved.contains("Delta edited."), "{saved}");
    assert!(!saved.contains("<w:smartTag"), "{saved}");
    assert!(
        report.whole_model_write || report.structure_dropped.is_some(),
        "the save dropped w:smartTag and reported nothing dropped: {:?}",
        report.structure_dropped
    );
    assert!(
        report
            .dropped
            .part(MAIN)
            .and_then(|loss| loss.element("w:smartTag"))
            .is_some(),
        "{:?}",
        report.dropped
    );
}

#[test]
fn a_whole_write_with_options_reports_the_bytes_save_with_options_writes() {
    let mut document = open();
    document.replace_paragraph_text("0000000E", "X").unwrap();
    let options = SaveOptions {
        now: "2026-01-02T03:04:05.000Z".to_owned(),
        update_modified_date: true,
        modified_by: None,
    };
    let report = document.save_report_with_options(options.clone()).unwrap();
    assert_eq!(report.bytes, document.save_with_options(options).unwrap());
    assert_whole_model_write(&report);
}

/// A body whose text edit to 0000000D leaves it out of the save plan, written whole.
const STRUCTURE_DROPPED_DOCUMENT: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
    r#"<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14"><w:body>"#,
    r#"<w:p w14:paraId="0000000A" w14:textId="77777777"><w:r><w:t xml:space="preserve">Near </w:t></w:r><w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place"><w:r><w:t>Ancient</w:t></w:r></w:smartTag></w:p>"#,
    r#"<w:p w14:paraId="0000000B" w14:textId="77777777"><w:customXml w:uri="urn:pr1" w:element="tagged"><w:r><w:t>Tagged</w:t></w:r></w:customXml></w:p>"#,
    r#"<w:p w14:paraId="0000000C" w14:textId="77777777"><w:bookmarkStart w:id="1" w:name="pr1mark"/><w:r><w:t>Marked</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>"#,
    r#"<w:p w14:paraId="0000000D" w14:textId="77777777"><w:pPr><mc:AlternateContent><mc:Choice Requires="w14"><w:jc w:val="center"/></mc:Choice><mc:Fallback><w:jc w:val="left"/></mc:Fallback></mc:AlternateContent></w:pPr><w:r><w:t>aaaa</w:t></w:r></w:p>"#,
    r#"<w:p><w:r><w:br w:type="page"/></w:r></w:p>"#,
    r#"<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#,
);

#[test]
fn a_whole_write_in_the_save_plan_reports_the_structure_it_drops() {
    let mut document = Document::open(&docx(STRUCTURE_DROPPED_DOCUMENT)).unwrap();
    document.replace_paragraph_text("0000000D", "aaa").unwrap();
    let report = report_of(&document);
    assert!(
        report.kept_unchanged.is_none(),
        "{:?}",
        report.kept_unchanged
    );
    let dropped = report
        .structure_dropped
        .expect("the whole write's dropped structure is reported");
    assert_eq!(dropped.len(), 1, "{dropped:?}");
    let DroppedStructure {
        part,
        dropped: names,
        paragraphs,
    } = &dropped[0];
    assert_eq!(part, MAIN);
    assert_eq!(names, &["w:smartTag", "w:customXml"]);
    let paragraphs: Vec<(u32, &str, &str, &[String])> = paragraphs
        .iter()
        .map(|paragraph| {
            (
                paragraph.ordinal,
                paragraph.para_id.as_str(),
                paragraph.text.as_str(),
                paragraph.dropped.as_slice(),
            )
        })
        .collect();
    let smart_tag = ["w:smartTag".to_owned()];
    let custom_xml = ["w:customXml".to_owned()];
    assert_eq!(
        paragraphs,
        [
            (0, "0000000A", "Near Ancient", &smart_tag[..]),
            (1, "0000000B", "Tagged", &custom_xml[..]),
        ]
    );
    assert_eq!(report.parts.rewritten, [MAIN], "{:?}", report.parts);
    assert!(report.parts.patched.is_empty(), "{:?}", report.parts);
    let main = report.dropped.part(MAIN).expect("the main part's losses");
    let places: Vec<(u32, Option<&str>)> = main
        .places
        .iter()
        .map(|place| (place.ordinal, place.id.as_deref()))
        .collect();
    assert_eq!(places, [(0, Some("0000000A")), (1, Some("0000000B"))]);
    assert!(main.element("w:smartTag").is_some(), "{main:?}");
    assert!(main.element("w:customXml").is_some(), "{main:?}");
}

const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const MC: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const FOOTER: &str = "word/footer1.xml";
const COMMENTS: &str = "word/comments.xml";
const COMMENTS_EXTENDED: &str = "word/commentsExtended.xml";
const RICH_NAMESPACES: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"mc:Ignorable="w14 w15 wps""#
);
const TEXT_FILL: &str =
    "<w14:textFill><w14:solidFill><w14:srgbClr w14:val=\"FF0000\"/></w14:solidFill></w14:textFill>";

/// A text effect, a fallback, a comment with `commentsExtended` and a footer.
fn rich_docx() -> Vec<u8> {
    rich_docx_with(true)
}

/// [`rich_docx`], without the comment when `comments` is false.
fn rich_docx_with(comments: bool) -> Vec<u8> {
    let commented = r#"<w:p w14:paraId="1A000003" w14:textId="2B000003"><w:commentRangeStart w:id="0"/><w:r><w:t>Commented</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r></w:p>"#;
    let body = [
        format!(
            r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:r><w:rPr>{TEXT_FILL}</w:rPr><w:t>Filled</w:t></w:r></w:p>"#
        ),
        r#"<w:p w14:paraId="1A000002" w14:textId="2B000002"><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:t>Choice</w:t></mc:Choice><mc:Fallback><w:t>Fallback</w:t></mc:Fallback></mc:AlternateContent></w:r></w:p>"#.to_owned(),
        if comments { commented } else { "" }.to_owned(),
        r#"<w:p w14:paraId="1A000004" w14:textId="2B000004"><w:r><w:t>Plain paragraph</w:t></w:r></w:p>"#.to_owned(),
    ]
    .concat();
    let declaration = DECLARATION;
    let comment_types = concat!(
        r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>"#,
        r#"<Override PartName="/word/commentsExtended.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"/>"#,
    );
    let comment_relationships = concat!(
        r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>"#,
        r#"<Relationship Id="rIdCommentsEx" Type="http://schemas.microsoft.com/office/2011/relationships/commentsExtended" Target="commentsExtended.xml"/>"#,
    );
    let (comment_types, comment_relationships) = if comments {
        (comment_types, comment_relationships)
    } else {
        ("", "")
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>{comment_types}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>{comment_relationships}</Relationships>"#
            ),
        ),
        (
            MAIN,
            format!(
                r#"{declaration}<w:document {RICH_NAMESPACES}><w:body>{body}<w:sectPr><w:footerReference w:type="default" r:id="rIdFooter"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
        (
            FOOTER,
            format!(
                r#"{declaration}<w:ftr {RICH_NAMESPACES}><w:p w14:paraId="1C000001" w14:textId="2D000001"><w:r><w:rPr>{TEXT_FILL}</w:rPr><w:t>Footer</w:t></w:r></w:p></w:ftr>"#
            ),
        ),
    ];
    if comments {
        parts.push((
            COMMENTS,
            format!(
                r#"{declaration}<w:comments {RICH_NAMESPACES}><w:comment w:id="0" w:author="Ada" w:date="2025-01-01T00:00:00Z" w:initials="A"><w:p w14:paraId="1E000001" w14:textId="2F000001"><w:r><w:rPr>{TEXT_FILL}</w:rPr><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#
            ),
        ));
        parts.push((
            COMMENTS_EXTENDED,
            format!(
                r#"{declaration}<w15:commentsEx {RICH_NAMESPACES}><w15:commentEx w15:paraId="1E000001" w15:done="0"/></w15:commentsEx>"#
            ),
        ));
    }
    ooxml_opc::rezip_parts(
        &parts
            .into_iter()
            .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
            .collect::<Vec<_>>(),
    )
    .unwrap()
}

fn part_names(package: &[u8]) -> Vec<String> {
    let mut names: Vec<String> = ooxml_opc::unzip_parts(package)
        .unwrap()
        .into_iter()
        .map(|(name, _)| name)
        .collect();
    names.sort();
    names
}

/// Asserts `report` patched exactly `word/document.xml` and lost nothing.
fn assert_one_part_patched(source: &[u8], report: &SaveReport) {
    assert!(!report.whole_model_write);
    let identical: Vec<String> = part_names(source)
        .into_iter()
        .filter(|name| name != MAIN)
        .collect();
    assert_eq!(
        report.parts,
        PartOutcomes {
            identical,
            patched: vec![MAIN.to_owned()],
            ..PartOutcomes::default()
        }
    );
    assert_eq!(report.dropped, Dropped::Nothing);
}

fn loss(report: &SaveReport, part: &str, name: &str) -> (String, u32, u32) {
    let loss = report
        .dropped
        .part(part)
        .and_then(|loss| loss.element(name))
        .unwrap_or_else(|| panic!("{part} does not report {name} lost: {:#?}", report.dropped));
    (loss.namespace.clone(), loss.before, loss.after)
}

#[test]
fn an_unedited_rich_save_keeps_every_part_identical() {
    let source = rich_docx();
    let report = report_of(&Document::open(&source).unwrap());
    assert_eq!(report.bytes, source);
    assert_eq!(report.parts, PartOutcomes::identical(part_names(&source)));
    assert_eq!(report.dropped, Dropped::Nothing);
    assert!(!report.whole_model_write);
}

#[test]
fn a_whole_model_write_reports_each_part_and_what_it_lost() {
    let source = rich_docx();
    let mut document = Document::open(&source).unwrap();
    document.model_mut();
    let report = report_of(&document);

    assert!(report.whole_model_write);
    assert_eq!(report.parts.identical, ["_rels/.rels", COMMENTS]);
    assert_eq!(
        report.parts.rewritten,
        [
            "[Content_Types].xml",
            "word/_rels/document.xml.rels",
            COMMENTS_EXTENDED,
            MAIN,
            FOOTER,
        ]
    );
    assert_eq!(
        report.parts.added,
        ["word/commentsExtensible.xml", "word/commentsIds.xml"]
    );
    assert!(report.parts.patched.is_empty() && report.parts.removed.is_empty());

    let Dropped::Found { parts, unchecked } = &report.dropped else {
        panic!(
            "a whole write that lost structure reported {:?}",
            report.dropped
        );
    };
    assert!(unchecked.is_empty(), "{unchecked:?}");
    let lossy: Vec<&str> = parts.iter().map(|loss| loss.part.as_str()).collect();
    assert_eq!(lossy, [MAIN, FOOTER]);
    assert_eq!(loss(&report, MAIN, "w14:textFill"), (W14.to_owned(), 1, 0));
    assert_eq!(
        loss(&report, MAIN, "mc:AlternateContent"),
        (MC.to_owned(), 1, 0)
    );
    assert_eq!(loss(&report, MAIN, "mc:Fallback"), (MC.to_owned(), 1, 0));
    assert_eq!(
        loss(&report, FOOTER, "w14:textFill"),
        (W14.to_owned(), 1, 0)
    );
    let attribute = report
        .dropped
        .part(MAIN)
        .unwrap()
        .attribute("w14:val")
        .unwrap();
    assert_eq!((attribute.before, attribute.after), (1, 0));
    assert!(
        report.structure_dropped.is_none(),
        "the deprecated field keeps its meaning"
    );
}

#[test]
fn a_whole_model_write_that_rewrites_comments_checks_them() {
    let source = rich_docx();
    let mut document = Document::open(&source).unwrap();
    document.model_mut().body.comments.as_mut().unwrap()[0].author = "Grace".to_owned();
    let report = report_of(&document);

    assert!(report.whole_model_write);
    assert!(
        report.parts.rewritten.iter().any(|part| part == COMMENTS),
        "{:?}",
        report.parts
    );
    assert!(
        report
            .parts
            .rewritten
            .iter()
            .any(|part| part == COMMENTS_EXTENDED)
    );
    assert_eq!(
        loss(&report, COMMENTS, "w14:textFill"),
        (W14.to_owned(), 1, 0)
    );
    assert!(
        report.dropped.part(COMMENTS_EXTENDED).is_none(),
        "{:#?}",
        report.dropped
    );
}

#[test]
fn a_session_save_of_one_paragraph_patches_only_the_main_part() {
    // The native session save refuses a package with comments.
    let source = rich_docx_with(false);
    let mut document = Document::open(&source).unwrap();
    let request = json!({
        "expectVersion": document.version().as_str(),
        "steps": [{
            "op": "insertText",
            "target": { "kind": "paragraph", "story": "body", "paraId": "1A000004" },
            "at": "end",
            "text": " typed",
        }],
    });
    let request = EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap();
    assert!(document.apply_edits(&request).unwrap().unwrap().applied);
    let report = report_of(&document);
    assert_one_part_patched(&source, &report);
    assert!(saved_main_part(&report.bytes).contains("Plain paragraph typed"));
}

#[test]
fn a_logged_edit_of_one_paragraph_patches_only_the_main_part() {
    let source = rich_docx();
    let mut document = Document::open(&source).unwrap();
    document
        .replace_paragraph_text("1A000004", "Plain edited")
        .unwrap();
    let report = report_of(&document);
    assert_one_part_patched(&source, &report);
    assert!(saved_main_part(&report.bytes).contains("Plain edited"));
}
