use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{
    RevisionNumbers, SessionSaveError, SessionSaveOptions, Unsupported,
};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    ChangeTarget, EditCtx, EditingDoc, FormatPolicy, InlineFormatDelta, MergeDirection, OpError,
    Patch, Position, StoryRange, seed_from_docx,
};
use docx_parse::paragraph_patch::{LegacyParagraphV1, PatchErrorCode};
use docx_parse::serializer::write_docx_s13_parts_with_report;
use docx_parse::{S13SaveRequest, S13SourceParagraph, S13SourceParagraphs, write_docx_s13};
use ooxml_fidelity::{element_census, losses};
use serde_json::Value;
use sha2::{Digest, Sha256};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" "#,
    r#"xmlns:w16du="http://schemas.microsoft.com/office/word/2023/wordml/word16du" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
    r#"xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14 w15 w16du""#
);
const ALTERNATE: &str = r#"<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:spPr/><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice><mc:Fallback><w:pict><v:rect style="width:72pt;height:36pt"/></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#;
const UNTOUCHED: &str = r#"<w:p w14:paraId="1A000004" w14:textId="2B000004" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>Delta untouched</w:t></w:r></w:p>"#;
const SECTION: &str = r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>"#;
const TRACKED: &str = r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#;
const SPANNING_IF: &str = concat!(
    r#"<w:p w14:paraId="1A000040"><w:r><w:t xml:space="preserve">Nested </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> IF 1 = 1 </w:instrText></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000041"><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>yes</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
);
const REVIEWER: &str = "Reviewer";
const DATE: &str = "2026-01-01T00:00:00Z";
const HEADER: &str = r#"<w:p w14:paraId="1A000009"><w:r><w:t>Header text</w:t></w:r></w:p>"#;

fn body() -> String {
    [
        r#"<w:p w14:paraId="1A000001" w14:textId="2B000001"><w:pPr><w:rPr><w14:ligatures w14:val="standard"/></w:rPr></w:pPr><w:r><w:rPr><w:noProof/></w:rPr><w:t xml:space="preserve">Alpha first </w:t></w:r><w:r><w:t>paragraph</w:t></w:r></w:p>"#.to_owned(),
        format!(r#"<w:p w14:paraId="1A000002" w14:textId="2B000002"><w:r><w:t>Beta keeps a shape</w:t></w:r>{ALTERNATE}</w:p>"#),
        r#"<w:p w14:paraId="1A000003" w14:textId="2B000003"><w:r><w:rPr><w:b/><w15:collapsed/></w:rPr><w:t>Gamma bold</w:t></w:r></w:p>"#.to_owned(),
        r#"<w:p w14:paraId="1A000005" w14:textId="2B000005"><w:r><w:t>Epsilon plain</w:t></w:r></w:p>"#.to_owned(),
        UNTOUCHED.to_owned(),
    ]
    .concat()
}

fn package(body: &str) -> Vec<u8> {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}{SECTION}</w:body></w:document>"#
            ),
        ),
        (
            "word/header1.xml",
            format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr {NS}>{HEADER}</w:hdr>"#),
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

fn open(bytes: &[u8]) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
    let session = EditSessionCore::new(7, host);
    session.seed_from_docx(bytes, None).unwrap();
    session
}

fn key(session: &EditSessionCore, story: &str, prefix: &str) -> String {
    let paragraphs: Value = serde_json::from_str(&session.paragraphs(story).unwrap()).unwrap();
    paragraphs
        .as_array()
        .unwrap()
        .iter()
        .find(|paragraph| paragraph["text"].as_str().unwrap().starts_with(prefix))
        .unwrap()["paraId"]
        .as_str()
        .unwrap()
        .to_owned()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove("word/document.xml").unwrap()).unwrap()
}

fn save(session: &EditSessionCore) -> docx_edit::save::session::SessionSave {
    session.save_docx(&SessionSaveOptions::default()).unwrap()
}

fn refusal(session: &EditSessionCore) -> Unsupported {
    match session.save_docx(&SessionSaveOptions::default()) {
        Err(SessionSaveError::Unsupported(what)) => what,
        other => panic!("expected a refusal, got {other:?}"),
    }
}

#[test]
fn a_plain_save_request_still_refuses_a_text_edit_beside_a_link() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A000040"><w:hyperlink w:anchor="target">"#,
        "<w:r><w:t>Read</w:t></w:r></w:hyperlink>",
        r#"<w:r><w:t xml:space="preserve"> before Friday.</w:t></w:r></w:p>"#
    ));
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    let ctx = EditCtx::local(REVIEWER, DATE);
    doc.replace_range(&ctx, StoryRange::new("body", 12, 18), "Saturday")
        .unwrap();
    let options = SessionSaveOptions::default();
    let expected = Unsupported::Paragraph {
        family: ProjectionFamily::Fields,
        kind: "hyperlink".to_owned(),
        paragraph: 0,
    };
    let (_, kept) = doc
        .save_docx_request_with_kept_markup(&options, true)
        .unwrap()
        .unwrap();
    assert_eq!(kept, [(0, expected.clone())]);
    assert!(matches!(
        doc.save_docx_request(&options),
        Err(SessionSaveError::Unsupported(reason)) if reason == expected
    ));
}

#[test]
fn a_text_edit_beside_a_link_is_kept_once_where_a_citation_is_told() {
    let cite = |id: u32, data: &str| {
        format!(
            r#"<w:p w14:paraId="1A00004{id}"><w:fldSimple w:instr=" ADDIN EN.CITE "><w:fldData xml:space="preserve">{data}</w:fldData><w:r><w:t>(1)</w:t></w:r></w:fldSimple></w:p>"#
        )
    };
    let link = concat!(
        r#"<w:p w14:paraId="1A000043"><w:hyperlink w:anchor="target">"#,
        "<w:r><w:t>Read</w:t></w:r></w:hyperlink>",
        r#"<w:r><w:t xml:space="preserve"> before Friday.</w:t></w:r></w:p>"#
    );
    let doc = EditingDoc::new(7);
    let source = package(&[&cite(1, "QUFB"), &cite(2, "QkJC"), link].concat());
    seed_from_docx(&doc, &source).unwrap();
    let ctx = EditCtx::local(REVIEWER, DATE);
    doc.delete_range(&ctx, StoryRange::new("body", 0, 2))
        .unwrap();
    doc.replace_range(&ctx, StoryRange::new("body", 14, 20), "Saturday")
        .unwrap();
    let options = SessionSaveOptions::default();
    let (_, kept) = doc
        .save_docx_request_with_kept_markup(&options, true)
        .unwrap()
        .unwrap();
    let expected = Unsupported::Paragraph {
        family: ProjectionFamily::Fields,
        kind: "hyperlink".to_owned(),
        paragraph: 1,
    };
    // The third line of the file, the second of the text.
    assert_eq!(kept, [(2, expected)]);
}

#[test]
fn unedited_session_saves_its_source_bytes() {
    let source = package(&body());
    let saved = save(&open(&source));
    assert_eq!(saved.bytes, source);
    assert!(saved.report.changed_parts.is_empty());
    assert!(saved.report.structure_dropped.is_empty());
}

#[test]
fn typing_splices_only_the_edited_paragraph() {
    let source = package(&body());
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 8, "typed ", None, None)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    assert!(saved.report.structure_dropped.is_empty());
    let (before, after) = (parts(&source), parts(&saved.bytes));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let xml = document_xml(&saved.bytes);
    let source_xml = document_xml(&source);
    let root = |xml: &str| xml[..xml.find("<w:body>").unwrap()].to_owned();
    assert_eq!(root(&xml), root(&source_xml));
    eprintln!("{}", session.paragraphs("body").unwrap());
    assert!(xml.contains("Epsilon typed plain"));
    assert!(xml.contains(&body().replace("Epsilon plain", "Epsilon typed plain")));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn deleting_between_brackets_and_greater_than_keeps_saved_text_well_formed() {
    let source = package(
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>]]X>a > b ]] > &gt; &#93;&#93;></w:t></w:r></w:p>"#,
    );
    let session = open(&source);
    let id = key(&session, "body", "]]X");
    session
        .delete_range("body", &id, 2, &id, 3, None, None)
        .unwrap();
    let check = |bytes: &[u8]| {
        let xml = document_xml(bytes);
        assert!(
            xml.contains("<w:t>]]&gt;a > b ]] > &gt; &#93;&#93;></w:t>"),
            "{xml}"
        );
    };
    check(&save(&session).bytes);

    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    doc.prime_save_seed_states(4096, 16 * 1024 * 1024);
    doc.delete_range(
        &EditCtx::local(REVIEWER, DATE),
        docx_edit::StoryRange::new("body", 2, 3),
    )
    .unwrap();
    for seed in [None, Some("0".repeat(64))] {
        let options = SessionSaveOptions {
            seed,
            ..SessionSaveOptions::default()
        };
        check(&save_request_bytes(&doc, &source, &options));
    }
}

#[test]
fn a_line_that_took_over_a_like_citation_is_saved_with_the_data_of_that_one() {
    let cite = |long: bool, id: u32, data: &str| {
        let data = format!(r#"<w:fldData xml:space="preserve">{data}</w:fldData>"#);
        let field = if long {
            format!(
                r#"<w:r><w:fldChar w:fldCharType="begin">{data}</w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> ADDIN EN.CITE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>(1)</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
            )
        } else {
            format!(
                r#"<w:fldSimple w:instr=" ADDIN EN.CITE ">{data}<w:r><w:t>(1)</w:t></w:r></w:fldSimple>"#
            )
        };
        format!(r#"<w:p w14:paraId="1A00004{id}">{field}</w:p>"#)
    };
    // Without an undo manager the document collects what is deleted. The first range leaves the
    // words of the second line under the ID of the first one, the second its own.
    for (long, range, data) in [
        (false, (0, 2), "QkJC"),
        (true, (0, 2), "QkJC"),
        (false, (1, 3), "QUFB"),
    ] {
        let body = [cite(long, 1, "QUFB"), cite(long, 2, "QkJC")].concat();
        let doc = EditingDoc::new(7);
        seed_from_docx(&doc, &package(&format!("{body}{UNTOUCHED}"))).unwrap();
        doc.delete_range(
            &EditCtx::local(REVIEWER, DATE),
            StoryRange::new("body", range.0, range.1),
        )
        .unwrap();
        let saved = doc.save_docx().unwrap();
        let xml = document_xml(&saved.bytes);
        assert_eq!(xml.matches("(1)").count(), 1, "{xml}");
        assert!(xml.contains(UNTOUCHED), "{xml}");
        for held in ["QUFB", "QkJC"] {
            assert_eq!(xml.contains(held), data == held, "{xml}");
        }
        let dropped = &saved.report.structure_dropped;
        assert!(
            !serde_json::to_string(dropped).unwrap().contains("fldData"),
            "{dropped:?}"
        );
    }
}

#[test]
fn a_line_that_took_over_a_like_citation_is_saved_whatever_came_with_it() {
    for front in [
        "<w:r><w:tab/></w:r>",
        "<w:r><w:br/></w:r>",
        r#"<w:r><w:footnoteReference w:id="2"/></w:r>"#,
        r#"<w:r><w:sym w:font="Wingdings" w:char="F04A"/></w:r>"#,
    ] {
        let cite = |id: u32, data: &str| {
            format!(
                r#"<w:p w14:paraId="1A00004{id}">{front}<w:fldSimple w:instr=" ADDIN EN.CITE "><w:fldData xml:space="preserve">{data}</w:fldData><w:r><w:t>(1)</w:t></w:r></w:fldSimple></w:p>"#
            )
        };
        let body = [cite(1, "QUFB"), cite(2, "QkJC")].concat();
        let doc = EditingDoc::new(7);
        seed_from_docx(&doc, &package(&format!("{body}{UNTOUCHED}"))).unwrap();
        let line = doc.paragraphs("body").unwrap()[0].para_id.clone();
        let end = doc.paragraph_mark_position(&line).unwrap().index;
        let range = StoryRange::new("body", 0, end + 1);
        doc.delete_range(&EditCtx::local(REVIEWER, DATE), range)
            .unwrap();
        let saved = doc
            .save_docx()
            .unwrap_or_else(|error| panic!("{front}: {error}"));
        let xml = document_xml(&saved.bytes);
        assert_eq!(xml.matches("(1)").count(), 1, "{xml}");
        assert!(xml.contains(UNTOUCHED), "{xml}");
        assert!(xml.contains("QkJC") && !xml.contains("QUFB"), "{xml}");
    }
}

#[test]
fn structural_and_formatting_edits_keep_unknown_markup() {
    let source = package(&body());
    let session = open(&source);
    let gamma = key(&session, "body", "Gamma");
    let epsilon = key(&session, "body", "Epsilon");
    session
        .toggle_mark(
            "body",
            &epsilon,
            0,
            &epsilon,
            7,
            r#"{"type":"bold"}"#,
            None,
            None,
        )
        .unwrap();
    session
        .split_paragraph("body", &gamma, 5, None, None)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:t>Beta keeps a shape</w:t></w:r>{ALTERNATE}</w:p>"#
    )));
    assert!(xml.contains("<w15:collapsed/>"));
    assert!(xml.contains(UNTOUCHED));
    let (before, after) = (parts(&source), parts(&saved.bytes));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn refuses_to_drop_what_unusual_xml_in_an_edited_paragraph_holds() {
    let alpha = r#"<w:p w14:paraId="1A000001"><w:r><w:t>Alpha</w:t></w:r></w:p>"#;
    let whole = Unsupported::WholePart {
        part: "word/document.xml".to_owned(),
    };
    for content in [
        r#"<!-- note --><w:r kind="a"><w:t>Spot</w:t></w:r>"#,
        r#"<?note text?><w:r kind="a"><w:t>Spot</w:t></w:r>"#,
        r#"<w:r kind="a"><w:t>Sp<!-- note -->ot</w:t></w:r>"#,
        r#"<w:r kind="a"><w:t>Spot</w:t><x:mark xmlns:x="urn:x">data</x:mark></w:r>"#,
        r#"<w:r kind="a"><w:rPr><w:fitText w:val="900" w:id="1"/></w:rPr><w:t>Spot</w:t></w:r>"#,
    ] {
        let holder = format!(r#"<w:p w14:paraId="1A000002">{content}</w:p>"#);
        let source = package(&format!("{alpha}{holder}{UNTOUCHED}"));
        let session = open(&source);
        session
            .insert_text("body", "1A000001", 1, "Q", None, None)
            .unwrap();
        assert_eq!(
            document_xml(&save(&session).bytes),
            document_xml(&source).replace("Alpha", "AQlpha")
        );
        session
            .insert_text("body", "1A000002", 1, "Q", None, None)
            .unwrap();
        assert_eq!(refusal(&session), whole, "{content}");
        if !content.contains("fitText") {
            let session = open(&source);
            session
                .merge_paragraphs("body", "1A000001", None, None)
                .unwrap();
            assert_eq!(refusal(&session), whole, "merged: {content}");
        }
    }
    for (holder, written) in [
        (
            r#"<w:p w14:paraId="1A000002" kind="a"><w:r><w:t>Spot</w:t></w:r></w:p>"#,
            "<w:t>SQpot</w:t>",
        ),
        (
            r#"<w:p w14:paraId="1A000002"><w:r><w:t>Spot </w:t></w:r></w:p>"#,
            r#"<w:t xml:space="preserve">SQpot </w:t>"#,
        ),
    ] {
        let session = open(&package(&format!("{alpha}{holder}{UNTOUCHED}")));
        session
            .insert_text("body", "1A000002", 1, "Q", None, None)
            .unwrap();
        let xml = document_xml(&save(&session).bytes);
        assert!(
            xml.contains(written) && xml.contains(alpha) && xml.contains(UNTOUCHED),
            "{xml}"
        );
    }
}

#[test]
fn an_edit_keeps_what_unusual_xml_in_its_paragraph_holds() {
    for (content, typed, cut) in [
        (
            "<!-- note --><w:r><w:t>Spot</w:t></w:r><?note text?>",
            "<!-- note --><w:r><w:t>SQpot</w:t></w:r><?note text?>",
            "<!-- note --><w:r><w:t>St</w:t></w:r><?note text?>",
        ),
        (
            "<w:r><w:t>Sp<!-- note -->ot</w:t></w:r>",
            "<w:r><w:t>SQp<!-- note -->ot</w:t></w:r>",
            "<w:r><w:t>S<!-- note -->t</w:t></w:r>",
        ),
        (
            "<w:r><w:t><!-- note -->S</w:t></w:r><w:r><!-- a --><w:t>po</w:t></w:r><w:r><w:t>t</w:t></w:r>",
            "<w:r><w:t><!-- note -->SQ</w:t></w:r><w:r><!-- a --><w:t>po</w:t></w:r><w:r><w:t>t</w:t></w:r>",
            "<w:r><w:t><!-- note -->S</w:t></w:r><w:r><!-- a --><w:t></w:t></w:r><w:r><w:t>t</w:t></w:r>",
        ),
        (
            "<w:r><w:t>S</w:t></w:r><w:r><w:t><![CDATA[p & o]]></w:t></w:r>",
            "<w:r><w:t>SQ</w:t></w:r><w:r><w:t>p &amp; o</w:t></w:r>",
            r#"<w:r><w:t>S</w:t></w:r><w:r><w:t>&amp; o</w:t></w:r>"#,
        ),
        (
            r#"<w:r><w:rPr><x:mark xmlns:x="urn:x"/></w:rPr><w:t>Spot</w:t><x:mark xmlns:x="urn:x"/></w:r>"#,
            r#"<w:r><w:rPr><x:mark xmlns:x="urn:x"/></w:rPr><w:t>SQpot</w:t><x:mark xmlns:x="urn:x"/></w:r>"#,
            r#"<w:r><w:rPr><x:mark xmlns:x="urn:x"/></w:rPr><w:t>St</w:t><x:mark xmlns:x="urn:x"/></w:r>"#,
        ),
    ] {
        let source = package(&format!(
            r#"<w:p w14:paraId="1A000002">{content}</w:p>{UNTOUCHED}"#
        ));
        let session = open(&source);
        session
            .insert_text("body", "1A000002", 1, "Q", None, None)
            .unwrap();
        let expected = document_xml(&source).replace(content, typed);
        assert_eq!(document_xml(&save(&session).bytes), expected);
        let session = open(&source);
        session
            .delete_range("body", "1A000002", 1, "1A000002", 3, None, None)
            .unwrap();
        let expected = document_xml(&source).replace(content, cut);
        assert_eq!(document_xml(&save(&session).bytes), expected);
    }
}

#[test]
fn refuses_a_header_edit() {
    let session = open(&package(&body()));
    let header = session
        .story_ids()
        .into_iter()
        .find(|id| id.starts_with("hf:"))
        .unwrap();
    let paragraph = key(&session, &header, "Header");
    session
        .insert_text(&header, &paragraph, 0, "New ", None, None)
        .unwrap();
    assert_eq!(
        refusal(&session),
        Unsupported::Part {
            part: "word/header1.xml".to_owned()
        }
    );
}

#[test]
fn refuses_comments() {
    let session = open(&package(&body()));
    let alpha = key(&session, "body", "Alpha");
    let range = serde_json::json!([{
        "story": "body",
        "startPara": alpha,
        "startOffset": 0,
        "endPara": alpha,
        "endOffset": 5,
    }]);
    session
        .add_comment(
            &range.to_string(),
            "Reviewer",
            "2026-01-01T00:00:00Z",
            "\"Note\"",
        )
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::Comments);
}

#[test]
fn refuses_an_edit_inside_a_table_cell() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let session = open(&package(&format!("{}{table}", body())));
    let cell = session
        .story_ids()
        .into_iter()
        .find(|id| {
            serde_json::from_str::<Value>(&session.paragraphs(id).unwrap())
                .unwrap()
                .to_string()
                .contains("Cell text")
                && id != "body"
        })
        .unwrap();
    let paragraph = key(&session, &cell, "Cell");
    session
        .insert_text(&cell, &paragraph, 0, "New ", None, None)
        .unwrap();
    assert!(matches!(
        session.save_docx(&SessionSaveOptions::default()),
        Err(SessionSaveError::Unsupported(_))
    ));
}

const TWO_CELL_TABLE: &str = r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell one</w:t></w:r></w:p><w:p w14:paraId="1A000011"><w:r><w:t>Cell two</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;

fn body_with_table() -> String {
    body().replacen("</w:p>", &format!("</w:p>{TWO_CELL_TABLE}"), 1)
}

fn cell_story(session: &EditSessionCore) -> String {
    session
        .story_ids()
        .into_iter()
        .find(|id| id != "body" && session.paragraphs(id).unwrap().contains("Cell one"))
        .unwrap()
}

#[test]
fn removes_a_body_paragraph_beside_an_untouched_table() {
    let source = package(&body_with_table());
    let session = open(&source);
    let gamma = key(&session, "body", "Gamma");
    let epsilon = key(&session, "body", "Epsilon");
    session
        .delete_range("body", &gamma, 0, &epsilon, 0, None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(!xml.contains("Gamma bold"));
    assert!(xml.contains("Epsilon plain"));
    assert!(xml.contains(TWO_CELL_TABLE));
}

#[test]
fn saves_after_the_line_behind_a_last_table_was_edited_and_emptied() {
    let source = package(&format!(
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>Title</w:t></w:r></w:p>{TWO_CELL_TABLE}"#
    ));
    let last = |session: &EditSessionCore| {
        let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
        let last = paragraphs.as_array().unwrap().last().unwrap();
        last["paraId"].as_str().unwrap().to_owned()
    };
    let typed: fn(&EditSessionCore, &str) = |session, line| {
        session
            .insert_text("body", line, 1, "x", None, None)
            .unwrap();
        session
            .delete_range("body", line, 1, line, 2, None, None)
            .unwrap();
    };
    let entered: fn(&EditSessionCore, &str) = |session, line| {
        session
            .split_paragraph("body", line, 1, None, None)
            .unwrap();
        let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
        let next = paragraphs.as_array().unwrap().last().unwrap()["paraId"].clone();
        session
            .delete_range("body", line, 1, next.as_str().unwrap(), 0, None, None)
            .unwrap();
    };
    for edit in [typed, entered] {
        let session = open(&source);
        edit(&session, &last(&session));
        for _ in 0..2 {
            let saved = save(&session);
            let xml = document_xml(&saved.bytes);
            let (_, behind) = xml.split_once(TWO_CELL_TABLE).unwrap();
            assert!(behind.starts_with("<w:p"), "{behind}");
            assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
        }
    }
}

#[test]
fn refuses_removing_a_paragraph_inside_a_table_cell() {
    let session = open(&package(&body_with_table()));
    let cell = cell_story(&session);
    let (one, two) = (
        key(&session, &cell, "Cell one"),
        key(&session, &cell, "Cell two"),
    );
    session
        .delete_range(&cell, &one, 8, &two, 8, None, None)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::NestedParagraph);
}

#[test]
fn refuses_typing_beside_a_shape() {
    let session = open(&package(&body()));
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 4, " still", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "shape"
    ));
}

#[test]
fn typing_beside_a_field_keeps_its_field_characters() {
    let field = r#"<w:p w14:paraId="1A000020"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let source = package(&format!("{}{field}", body()));
    let session = open(&source);
    let page = key(&session, "body", "Page");
    session
        .insert_text("body", &page, 0, "On ", None, None)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains("On Page "));
    assert!(xml.contains(r#"w:dirty="true""#));
    let (before, after) = (parts(&source), parts(&saved.bytes));
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    assert_eq!(losses(&census(&before), &census(&after)), vec![]);
}

#[test]
fn typing_in_the_text_closing_an_unchanged_section_keeps_the_break() {
    for kind in ["continuous", "nextPage", "oddPage", "evenPage"] {
        let section = format!(
            r#"<w:sectPr><w:type w:val="{kind}"/><w:pgSz w:w="8160" w:h="5580"/><w:cols w:num="1"/></w:sectPr>"#
        );
        let body = format!(
            "<w:p><w:pPr>{section}</w:pPr><w:r><w:t>Silver sparrows.</w:t></w:r></w:p><w:p><w:r><w:t>Copper lanterns.</w:t></w:r></w:p>"
        );
        let source = package(&body);
        let session = open(&source);
        let id = key(&session, "body", "Silver");
        session
            .insert_text("body", &id, 2, "Amber ", None, None)
            .unwrap();
        let xml = document_xml(&save(&session).bytes);
        assert_eq!(xml.replacen("Amber ", "", 1), document_xml(&source));
        session
            .set_section_margins("final", r#"{"marginLeft":2880}"#)
            .unwrap();
        assert_eq!(refusal(&session), Unsupported::Sections);
    }
}

#[test]
fn typing_in_the_empty_paragraph_closing_a_section_keeps_its_details() {
    let section = r#"<w:sectPr w:rsidR="00AB12CD"><w:pgSz w:w="8160" w:h="5580" w:code="9"/><w:sectPrChange w:id="9" w:author="Ann"><w:sectPr/></w:sectPrChange></w:sectPr>"#;
    let source = package(&format!(
        "<w:p><w:pPr>{section}</w:pPr></w:p><w:p><w:r><w:t>Copper lanterns.</w:t></w:r></w:p>"
    ));
    let session = open(&source);
    let id = key(&session, "body", "");
    session
        .insert_text("body", &id, 0, "Amber", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert_eq!(
        xml.replacen("<w:r><w:t>Amber</w:t></w:r>", "", 1),
        document_xml(&source)
    );
}

#[test]
fn refuses_final_section_margins() {
    let session = open(&package(&body()));
    assert!(
        session
            .set_section_margins("final", r#"{"marginLeft":2880}"#)
            .unwrap()
    );
    assert_eq!(refusal(&session), Unsupported::Sections);
}

#[test]
fn refuses_part_metadata() {
    let session = open(&package(&body()));
    session
        .set_part_metadata(
            r#"{"body":{"finalSectionProperties":{"marginLeft":2880}}}"#,
            "[]",
        )
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::PackageMetadata);
}

#[test]
fn refuses_document_metadata() {
    let session = open(&package(&body()));
    session
        .set_document_property("metadata", r#"{"marginLeft":2880}"#)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::PackageMetadata);
}

#[test]
fn refuses_a_section_break() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_section_break("body", &epsilon, 3, "nextPage")
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "sectionBreak"
    ));
}

#[test]
fn refuses_a_table_property_edit() {
    let table = r#"<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p w14:paraId="1A000010"><w:r><w:t>Cell text</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let session = open(&package(&format!("{}{table}", body())));
    session
        .set_table_width(r#"{"story":"body","tableIndex":0}"#, 6000.0)
        .unwrap();
    assert_eq!(refusal(&session), Unsupported::NestedParagraph);
}

const TABBED: &str = r#"<w:p w14:paraId="1A000030"><w:r><w:t>Zeta</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>tabbed</w:t></w:r></w:p>"#;

fn refuses_an_unsourced(kind: &str, session: &EditSessionCore) {
    assert!(matches!(
        refusal(session),
        Unsupported::Paragraph { kind: ref refused, .. } if refused == kind
    ));
}

#[test]
fn refuses_a_tab_typed_into_a_paragraph_without_tabs() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 0, "A\tB", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn refuses_a_tab_typed_into_a_new_paragraph() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    let split: Value = serde_json::from_str(
        &session
            .split_paragraph("body", &epsilon, 13, None, None)
            .unwrap(),
    )
    .unwrap();
    let second = split["secondParaId"].as_str().unwrap();
    session
        .insert_text("body", second, 0, "A\tB", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn refuses_a_second_tab_beside_a_source_tab() {
    let session = open(&package(&format!("{}{TABBED}", body())));
    let zeta = key(&session, "body", "Zeta");
    session
        .insert_text("body", &zeta, 0, "\t", None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedTab", &session);
}

#[test]
fn typing_beside_a_source_tab_keeps_it() {
    let session = open(&package(&format!("{}{TABBED}", body())));
    let zeta = key(&session, "body", "Zeta");
    session
        .insert_text("body", &zeta, 0, "New ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains("<w:tab/>"));
    assert!(xml.contains("New Zeta"));
}

#[test]
fn refuses_a_new_line_break() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_line_break("body", &epsilon, 3, None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedBreak", &session);
}

const RECTANGLE: &str = r##"{"preset":"roundRect","width":1828800,"height":914400,"fill":"#4472C4","text":"Label","position":{"x":914400,"y":0},"wrap":"square"}"##;

fn insert_shape(
    session: &EditSessionCore,
    prefix: &str,
    start: u32,
    end: u32,
    shape: &str,
    author: Option<&str>,
) -> Result<String, docx_edit::session::EngineError> {
    let paragraph = key(session, "body", prefix);
    session.insert_shape(
        "body",
        &paragraph,
        start,
        &paragraph,
        end,
        shape,
        author.map(str::to_owned),
        author.map(|_| DATE.to_owned()),
    )
}

fn shapes(session: &EditSessionCore) -> usize {
    session
        .story_segments("body")
        .unwrap()
        .matches(r#""embedKind":"shape""#)
        .count()
}

#[test]
fn an_inserted_shape_saves_reopens_undoes_and_redoes() {
    let source = package(&body());
    let session = open(&source);
    session.track_undo();
    let before = session.story_segments("body").unwrap();
    let present = shapes(&session);
    insert_shape(&session, "Epsilon", 0, 7, RECTANGLE, None).unwrap();
    let after = session.story_segments("body").unwrap();
    let saved = save(&session).bytes;
    let xml = document_xml(&saved);
    let paragraph = xml.split(r#"<w:p w14:paraId="1A000005""#).nth(1).unwrap();
    let paragraph = &paragraph[..paragraph.find("</w:p><w:p").unwrap()];
    for part in [
        "<wp:anchor ",
        r#"<a:prstGeom prst="roundRect">"#,
        r#"<a:srgbClr val="4472C4"/>"#,
        "<wp:wrapSquare ",
        "Label",
        " plain",
    ] {
        assert!(paragraph.contains(part), "{part}: {paragraph}");
    }
    assert!(!paragraph.contains("Epsilon"), "{paragraph}");
    // The other shape, and everything else outside the paragraph, keeps its bytes.
    let untouched = document_xml(&source);
    let head = &untouched[..untouched.find(r#"<w:p w14:paraId="1A000005""#).unwrap()];
    assert!(xml.starts_with(head), "{xml}");
    let reopened = open(&saved);
    assert_eq!(shapes(&reopened), present + 1);
    assert_eq!(save(&reopened).bytes, saved);

    assert!(session.undo());
    assert_eq!(session.story_segments("body").unwrap(), before);
    assert_eq!(save(&session).bytes, source);
    assert!(session.redo());
    assert_eq!(session.story_segments("body").unwrap(), after);
}

#[test]
fn inserted_shapes_get_their_own_drawing_ids() {
    let session = open(&package(&body()));
    for prefix in ["Alpha", "Epsilon"] {
        insert_shape(&session, prefix, 0, 0, RECTANGLE, None).unwrap();
    }
    let xml = document_xml(&save(&session).bytes);
    let ids: Vec<_> = xml
        .split("<wp:docPr id=\"")
        .skip(1)
        .map(|rest| rest.split('"').next().unwrap())
        .collect();
    assert_eq!(ids.len(), 3);
    assert_eq!(
        ids.iter().collect::<std::collections::HashSet<_>>().len(),
        3
    );
}

#[test]
fn an_invalid_shape_is_refused_before_the_selection_goes() {
    let session = open(&package(&body()));
    let before = session.story_segments("body").unwrap();
    let error = insert_shape(
        &session,
        "Epsilon",
        0,
        7,
        r#"{"preset":"cloudy","width":1,"height":1}"#,
        None,
    )
    .unwrap_err();
    assert_eq!(
        error.to_string(),
        r#"invalid shape: unknown preset "cloudy""#
    );
    assert_eq!(session.story_segments("body").unwrap(), before);
}

#[test]
fn a_suggested_shape_saves_as_an_insertion_after_the_deleted_text() {
    let session = open(&package(&body()));
    insert_shape(&session, "Epsilon", 0, 7, RECTANGLE, Some(REVIEWER)).unwrap();
    let xml = document_xml(&save(&session).bytes);
    let deleted = xml.find("<w:delText").unwrap();
    let insertion = xml.find("<w:ins ").unwrap();
    assert!(deleted < insertion, "{xml}");
    let insertion = &xml[insertion..];
    assert!(insertion[..insertion.find("</w:ins>").unwrap()].contains("<wps:wsp "));
}

#[test]
fn a_suggested_text_box_stays_when_the_file_is_opened_and_saved_again() {
    let session = open(&package(&body()));
    let text_box = r#"{"preset":"textBox","width":914400,"height":914400,"text":"Note"}"#;
    insert_shape(&session, "Epsilon", 7, 7, text_box, Some(REVIEWER)).unwrap();
    let saved = save(&session).bytes;
    let reopened = open(&saved);
    assert_eq!(save(&reopened).bytes, saved);
    let delta = key(&reopened, "body", "Delta");
    reopened
        .insert_text("body", &delta, 0, "Typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&reopened).bytes);
    let insertion = &xml[xml.find("<w:ins ").unwrap()..];
    let insertion = &insertion[..insertion.find("</w:ins>").unwrap()];
    for part in ["<wps:txbx>", "Note"] {
        assert!(insertion.contains(part), "{part}: {xml}");
    }
}

#[test]
fn a_shape_goes_into_a_part_that_declares_no_drawing_namespace() {
    let untouched = "<w:p><w:r><w:t>Second line</w:t></w:r></w:p>";
    let source = package(&format!(
        "<w:p><w:r><w:t>First line</w:t></w:r></w:p>{untouched}"
    ));
    let parts: Vec<_> = ooxml_opc::unzip_parts(&source)
        .unwrap()
        .into_iter()
        .map(|(path, xml)| {
            let xml = String::from_utf8(xml).unwrap();
            let plain = &NS[..NS.find("xmlns:w14=").unwrap()];
            (path, xml.replace(NS, plain).into_bytes())
        })
        .collect();
    let session = open(&ooxml_opc::rezip_parts(&parts).unwrap());
    for shape in [
        RECTANGLE,
        r#"{"preset":"ellipse","width":914400,"height":914400}"#,
    ] {
        insert_shape(&session, "", 0, 0, shape, None).unwrap();
    }
    let saved = save(&session).bytes;
    let xml = document_xml(&saved);
    let root = &xml[..xml.find("<w:body>").unwrap()];
    assert!(!root.contains("xmlns:wp"), "{root}");
    assert!(xml.contains(untouched), "{xml}");
    let reopened = open(&saved);
    assert_eq!(shapes(&reopened), 2);
    assert_eq!(save(&reopened).bytes, saved);
}

#[test]
fn a_suggested_shape_over_text_is_one_revision() {
    for accept in [true, false] {
        let session = open(&package(&body()));
        let receipt = insert_shape(&session, "Epsilon", 0, 7, RECTANGLE, Some(REVIEWER)).unwrap();
        let receipt: Value = serde_json::from_str(&receipt).unwrap();
        let target = serde_json::json!({ "revisionId": receipt["revisionId"] }).to_string();
        if accept {
            session.accept_change(&target).unwrap();
        } else {
            session.reject_change(&target).unwrap();
        }
        let xml = document_xml(&save(&session).bytes);
        assert!(
            !xml.contains("<w:del ") && !xml.contains("<w:ins "),
            "{xml}"
        );
        assert_eq!(xml.contains("Epsilon"), !accept, "{xml}");
        assert_eq!(xml.contains("Label"), accept, "{xml}");
    }
}

#[test]
fn a_text_box_in_a_new_paragraph_saves() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    for at in [7, 0] {
        session
            .split_paragraph("body", &epsilon, at, None, None)
            .unwrap();
    }
    let source = document_xml(&package(&body()));
    let text_box = r#"{"preset":"textBox","width":914400,"height":914400,"text":"First"}"#;
    for prefix in ["Epsilon", " plain"] {
        insert_shape(&session, prefix, 0, 0, text_box, None).unwrap();
    }
    let xml = document_xml(&save(&session).bytes);
    assert_eq!(xml.matches("<wps:txbx>").count(), 2, "{xml}");
    let head = &source[..source.find(r#"<w:p w14:paraId="1A000005""#).unwrap()];
    assert!(xml.starts_with(head) && xml.contains(UNTOUCHED), "{xml}");
}

#[test]
fn a_shape_whose_source_cannot_be_read_back_is_refused() {
    let choice = &ALTERNATE[ALTERNATE.find("<mc:Choice").unwrap()..];
    let choice = &choice[..choice.find("<mc:Fallback>").unwrap()];
    let twice = ALTERNATE.replace(choice, &format!("{choice}{choice}"));
    let unnumbered = twice.replace(r#"id="7" name="Box""#, r#"name="Box""#);
    for shape in [twice, unnumbered] {
        let source = package(&body().replace(ALTERNATE, &shape));
        let session = open(&source);
        let beta = key(&session, "body", "Beta");
        let read = session.shape_properties_at("body", &beta, 18).unwrap();
        assert!(!read.contains(r#""id":null"#), "{read}");
        let error = session
            .set_shape_at("body", &beta, 18, r#"{"width":1828800}"#)
            .unwrap_err();
        assert_eq!(
            error.to_string(),
            "invalid shape: the file holds it in a form that cannot be changed"
        );
        assert_eq!(save(&session).bytes, source);
    }
}

#[test]
fn a_shape_without_a_number_is_found_by_the_id_it_reads() {
    let source = package(&body().replace(r#"id="7" name="Box""#, r#"name="Box""#));
    let session = open(&source);
    let beta = key(&session, "body", "Beta");
    let read = session.shape_properties_at("body", &beta, 18).unwrap();
    assert!(read.contains(r#""id":"""#), "{read}");
    assert_eq!(session.shape_properties("").unwrap(), read);
}

#[test]
fn a_shape_from_the_file_changes_after_the_edit_of_another_replica() {
    let source = package(&body());
    let session = open(&source);
    let host = Host::new(Arc::new(|| 0), Arc::new(|| 9), Arc::new(|| 0.0));
    let peer = EditSessionCore::new(9, host);
    peer.open_docx(&source, false, None, None).unwrap();
    peer.load(&session.encode_state()).unwrap();
    let beta = key(&peer, "body", "Beta");
    peer.insert_text("body", &beta, 0, "typed ", None, None)
        .unwrap();
    session.apply_update(&peer.encode_state()).unwrap();
    session.set_shape("7", r#"{"width":1828800}"#).unwrap();
    peer.apply_update(&session.encode_state()).unwrap();
    for replica in [&session, &peer] {
        let read = replica.shape_properties("7").unwrap();
        assert!(read.contains(r#""width":1828800"#), "{read}");
    }
}

#[test]
fn a_shape_from_the_file_changes_in_one_step() {
    let source = package(&body());
    let session = open(&source);
    session.track_undo();
    let read =
        || -> Value { serde_json::from_str(&session.shape_properties("7").unwrap()).unwrap() };
    let before = read();
    assert_eq!(before["width"], 914_400.0);
    assert_eq!(before["position"], Value::Null);
    session.set_shape("7", r#"{"width":914400}"#).unwrap();
    assert_eq!(save(&session).bytes, source);

    session.set_shape("7", r#"{"width":1828800}"#).unwrap();
    let after = read();
    assert_eq!(after["width"], 1_828_800.0);
    // Any edit in a paragraph with a shape from the file is left to the full write.
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { kind, .. } if kind == "shape"
    ));
    assert!(session.undo());
    assert_eq!(read(), before);
    assert_eq!(save(&session).bytes, source);
    assert!(session.redo());
    assert_eq!(read(), after);

    // A later change starts from the first one, also after typing beside the shape.
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 4, " still", None, None)
        .unwrap();
    session
        .set_shape_at("body", &beta, 24, r#"{"height":914400,"fill":"FFC000"}"#)
        .unwrap();
    let last = read();
    assert_eq!(last["width"], 1_828_800.0);
    assert_eq!(last["height"], 914_400.0);
    assert_eq!(last["fill"], "FFC000");
}

#[test]
fn a_new_shape_changes_like_any_other() {
    let session = open(&package(&body()));
    session.track_undo();
    let paragraph = key(&session, "body", "Epsilon");
    insert_shape(&session, "Epsilon", 0, 7, RECTANGLE, None).unwrap();
    session
        .set_shape_at(
            "body",
            &paragraph,
            0,
            r#"{"height":457200,"position":null,"outline":null}"#,
        )
        .unwrap();
    let read = session.shape_properties_at("body", &paragraph, 0).unwrap();
    let read: Value = serde_json::from_str(&read).unwrap();
    assert_eq!(read["id"], Value::Null);
    assert_eq!(read["height"], 457_200.0);
    assert_eq!(read["fill"], "4472C4");
    assert_eq!(read["outline"], Value::Null);
    let xml = document_xml(&save(&session).bytes);
    let paragraph = xml.split(r#"<w:p w14:paraId="1A000005""#).nth(1).unwrap();
    for part in [
        "<wp:inline ",
        r#"<wp:extent cx="1828800" cy="457200"/>"#,
        "Label",
    ] {
        assert!(paragraph.contains(part), "{part}: {paragraph}");
    }
    assert!(!paragraph.contains("<wp:anchor "), "{paragraph}");
    assert!(!paragraph.contains("<a:ln"), "{paragraph}");
}

#[test]
fn a_shape_change_that_cannot_be_kept_changes_nothing() {
    let grouped = body().replace("<v:rect ", "<v:group ").replacen(
        r#"height:36pt"/>"#,
        r#"height:36pt"><v:oval/></v:group>"#,
        1,
    );
    let source = package(&grouped);
    let session = open(&source);
    for (id, change, reason) in [
        ("7", r#"{"width":5}"#, "the older copy that Word keeps"),
        ("7", r#"{"text":"New"}"#, "unknown field `text`"),
        ("8", r#"{"width":5}"#, "no shape has the id"),
    ] {
        let error = session.set_shape(id, change).unwrap_err().to_string();
        assert!(error.starts_with("invalid shape: "), "{error}");
        assert!(error.contains(reason), "{error}");
    }
    let alpha = key(&session, "body", "Alpha");
    assert!(
        session
            .set_shape_at("body", &alpha, 0, r#"{"width":5}"#)
            .is_err()
    );
    assert_eq!(save(&session).bytes, source);
}

const FRACTION: &str = "<m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num><m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath>";
const MATH: &str = r#" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math""#;

fn declared(omml: &str) -> String {
    let end = omml.find('>').unwrap();
    format!("{}{MATH}{}", &omml[..end], &omml[end..])
}

/// The first equation of `xml` that has changes in it: as it stands, and how many there are.
fn tracked_equation(xml: &str) -> (&str, usize) {
    let equation = xml
        .split("<m:oMath ")
        .skip(1)
        .map(|rest| &rest[..rest.find("</m:oMath>").unwrap()])
        .find(|equation| equation.contains("<w:ins "))
        .unwrap();
    (equation, equation.matches("<w:ins ").count())
}

fn insert_equation(
    session: &EditSessionCore,
    para: &str,
    range: std::ops::Range<u32>,
    omml: &str,
) -> String {
    session
        .insert_equation("body", para, range.start, para, range.end, omml, None, None)
        .unwrap()
}

#[test]
fn an_inserted_equation_saves_reopens_undoes_and_redoes() {
    let source = package(&body());
    let session = open(&source);
    session.track_undo();
    let epsilon = key(&session, "body", "Epsilon");
    let before = session.story_segments("body").unwrap();
    insert_equation(&session, &epsilon, 0..7, FRACTION);
    let display = format!("<m:oMathPara>{FRACTION}</m:oMathPara>");
    session.add_undo_boundary();
    insert_equation(&session, &epsilon, 1..1, &display);

    let saved = save(&session).bytes;
    let xml = document_xml(&saved);
    let expected = format!("{}{}", declared(FRACTION), declared(&display));
    let paragraph = xml.split(r#"<w:p w14:paraId="1A000005""#).nth(1).unwrap();
    let paragraph = &paragraph[..paragraph.find("</w:p>").unwrap()];
    assert!(paragraph.contains(&expected), "{paragraph}");
    assert!(
        paragraph.ends_with(r#"<w:t xml:space="preserve"> plain</w:t></w:r>"#),
        "{paragraph}"
    );
    assert!(xml.contains(UNTOUCHED), "{xml}");

    let reopened = open(&saved);
    assert_eq!(
        reopened
            .story_segments("body")
            .unwrap()
            .matches(r#""embedKind":"math""#)
            .count(),
        2
    );
    assert_eq!(save(&reopened).bytes, saved);

    let after = session.story_segments("body").unwrap();
    assert!(session.undo());
    assert!(session.undo());
    assert_eq!(session.story_segments("body").unwrap(), before);
    assert_eq!(save(&session).bytes, source);
    assert!(session.redo());
    assert!(session.redo());
    assert_eq!(session.story_segments("body").unwrap(), after);
}

#[test]
fn an_equation_replaces_a_saved_equation_and_keeps_the_one_beside_it() {
    let kept = "<m:oMath><m:r><m:t>keep</m:t></m:r></m:oMath>";
    let source = body().replace(
        "<w:r><w:t>Epsilon plain</w:t></w:r>",
        &format!(
            "<w:r><w:t>Epsilon</w:t></w:r>{}{}",
            declared(FRACTION),
            declared(kept)
        ),
    );
    let session = open(&package(&source));
    let epsilon = key(&session, "body", "Epsilon");
    insert_equation(
        &session,
        &epsilon,
        7..8,
        "<m:oMath><m:r><m:t>new</m:t></m:r></m:oMath>",
    );
    let xml = document_xml(&save(&session).bytes);
    let new = declared("<m:oMath><m:r><m:t>new</m:t></m:r></m:oMath>");
    assert!(xml.contains(&format!("{new}{}", declared(kept))), "{xml}");
    assert!(!xml.contains("<m:f>"), "{xml}");
}

#[test]
fn an_invalid_equation_is_refused_before_the_selection_goes() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    let before = session.story_segments("body").unwrap();
    for omml in ["", "x", "<w:p/>", "<m:oMath><w:p/></m:oMath>"] {
        let error = session
            .insert_equation("body", &epsilon, 0, &epsilon, 7, omml, None, None)
            .unwrap_err();
        assert!(
            error.message.starts_with("invalid equation: "),
            "{}",
            error.message
        );
    }
    assert_eq!(session.story_segments("body").unwrap(), before);
}

#[test]
fn a_suggested_equation_saves_as_an_insertion_after_the_deleted_text() {
    let session = open(&package(&body()));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_equation(
            "body",
            &epsilon,
            0,
            &epsilon,
            7,
            FRACTION,
            Some(REVIEWER.to_owned()),
            Some(DATE.to_owned()),
        )
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    let deleted = xml.find("<w:delText").unwrap();
    // The change stands in the equation, as in Word: in the fraction and in each of its letters.
    assert!(deleted < xml.find("<m:oMath ").unwrap(), "{xml}");
    let (insertion, changes) = tracked_equation(&xml);
    assert_eq!(changes, 3, "{insertion}");
    assert_eq!(xml.matches("<w:ins ").count(), 3, "{xml}");
    let reopened = open(&save(&session).bytes);
    let listed: Value = serde_json::from_str(&reopened.list_revisions().unwrap()).unwrap();
    let authors: Vec<_> = (listed.as_array().unwrap().iter())
        .map(|change| (change["kind"].as_str(), change["author"].as_str()))
        .collect();
    assert!(
        authors.contains(&(Some("insertion"), Some(REVIEWER))),
        "{listed}"
    );
    let delta = key(&reopened, "body", "Delta");
    reopened
        .insert_text("body", &delta, 0, "X", None, None)
        .unwrap();
    assert!(document_xml(&save(&reopened).bytes).contains(insertion));
}

#[test]
fn an_equation_of_another_program_saves_without_characters_xml_forbids() {
    for mark in ["\u{1}", "&#1;", "\u{FFFE}", "&#xFFFE;"] {
        let accent = |mark: &str| {
            format!(
                r#"<m:oMath><m:acc><m:accPr><m:chr m:val="{mark}"/></m:accPr><m:e><m:r><m:t>x</m:t></m:r></m:e></m:acc></m:oMath>"#
            )
        };
        let session = open(&package(&body()));
        let payload = serde_json::json!({ "display": "inline", "ommlXml": declared(&accent(mark)), "plainText": "x" });
        let ops = serde_json::json!([{ "op": "insertEmbed", "index": 0, "kind": "math", "payload": payload }]);
        session.apply_raw_ops("body", &ops.to_string()).unwrap();
        let xml = document_xml(&save(&session).bytes);
        assert!(xml.contains(&declared(&accent(""))), "{mark:?}: {xml}");
    }
}

fn suggest_equation(session: &EditSessionCore, range: std::ops::Range<u32>) -> String {
    let epsilon = key(session, "body", "Epsilon");
    session
        .insert_equation(
            "body",
            &epsilon,
            range.start,
            &epsilon,
            range.end,
            FRACTION,
            Some(REVIEWER.to_owned()),
            Some(DATE.to_owned()),
        )
        .unwrap()
}

#[test]
fn a_suggested_equation_over_text_is_one_revision() {
    for accept in [true, false] {
        let session = open(&package(&body()));
        let receipt: Value = serde_json::from_str(&suggest_equation(&session, 0..7)).unwrap();
        let target = serde_json::json!({ "revisionId": receipt["revisionId"] }).to_string();
        if accept {
            session.accept_change(&target).unwrap();
        } else {
            session.reject_change(&target).unwrap();
        }
        let xml = document_xml(&save(&session).bytes);
        assert!(
            !xml.contains("<w:del ") && !xml.contains("<w:ins "),
            "{xml}"
        );
        assert_eq!(xml.contains("Epsilon"), !accept, "{xml}");
        assert_eq!(xml.contains("<m:f>"), accept, "{xml}");
    }
}

#[test]
fn an_equation_joins_a_saved_suggestion_in_its_paragraph() {
    let session = open(&package(&body()));
    suggest_equation(&session, 7..7);
    let saved = save(&session).bytes;
    let written = document_xml(&saved);
    let (suggested, changes) = tracked_equation(&written);
    assert_eq!(changes, 3, "{suggested}");

    let session = open(&saved);
    let epsilon = key(&session, "body", "Epsilon");
    let plain = "<m:oMath><m:r><m:t>new</m:t></m:r></m:oMath>";
    insert_equation(&session, &epsilon, 0..0, plain);
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains(suggested), "{xml}");
    assert!(xml.contains(&declared(plain)), "{xml}");

    let session = open(&saved);
    suggest_equation(&session, 3..3);
    let saved = save(&session).bytes;
    let xml = document_xml(&saved);
    assert!(xml.contains(suggested), "{xml}");
    assert_eq!(xml.matches("<m:f>").count(), 2, "{xml}");
    let ids: BTreeSet<_> = revision_ids(&saved).into_iter().collect();
    assert_eq!(ids, BTreeSet::from([("<w:ins ", 1), ("<w:ins ", 2)]));
}

#[test]
fn refuses_merging_fields_into_a_paragraph_without_them() {
    let fields = r#"<w:p w14:paraId="1A000040"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let session = open(&package(&format!("{}{fields}", body())));
    let delta = key(&session, "body", "Delta");
    session
        .merge_paragraphs("body", &delta, None, None)
        .unwrap();
    refuses_an_unsourced("unsourcedField", &session);
}

#[test]
fn typing_after_an_untouched_table_keeps_the_table() {
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{TWO_CELL_TABLE}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 9, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{TWO_CELL_TABLE}<w:p")));
    assert!(xml.contains("Epsilon typed plain"));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}

#[test]
fn refuses_typing_beside_a_shape_after_an_untouched_table() {
    let session = open(&package(&body_with_table()));
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 5, " still", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "shape"
    ));
}

#[test]
fn splitting_the_paragraph_after_a_table_keeps_the_table_before_both_halves() {
    let session = open(&package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{TWO_CELL_TABLE}"),
        1,
    )));
    let epsilon = key(&session, "body", "Epsilon");
    session
        .split_paragraph("body", &epsilon, 9, None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    let table = xml.find(TWO_CELL_TABLE).unwrap();
    let (first, second) = (xml.find("Epsilon").unwrap(), xml.find("plain").unwrap());
    assert!(table < first && first < second, "{xml}");
}

#[test]
fn typing_after_an_untouched_content_control_keeps_it() {
    let control = r#"<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr><w:sdtContent><w:p w14:paraId="1A000020"><w:r><w:t>Inside control</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{control}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 9, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{control}<w:p")));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}

#[test]
fn review_case_clear_boundary_bookmark() {
    let source = package(
        r#"<w:p><w:bookmarkStart w:id="9" w:name="mark"/><w:r><w:t>Beta</w:t></w:r><w:bookmarkEnd w:id="9"/></w:p>"#,
    );
    let session = open(&source);
    let id = key(&session, "body", "Beta");
    session
        .delete_range("body", &id, 0, &id, 4, None, None)
        .unwrap();
    let saved = save(&session);
    let xml = document_xml(&saved.bytes);
    assert!(!xml.contains("Beta"));
    assert_eq!(xml.matches("<w:bookmarkStart ").count(), 1);
    assert_eq!(xml.matches("<w:bookmarkEnd ").count(), 1);
    assert!(xml.contains(r#"w:name="mark""#));
    assert!(xml.find("<w:bookmarkStart ").unwrap() < xml.find("<w:bookmarkEnd ").unwrap());
    assert_eq!(save(&open(&saved.bytes)).bytes, saved.bytes);
}

#[test]
fn typing_inside_a_plain_paragraph_preserves_its_boundary_bookmark() {
    let run = "<w:r><w:t>Epsilon plain</w:t></w:r>";
    let start = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
    let end = r#"<w:bookmarkEnd w:id="9"/>"#;
    for collapsed in [false, true] {
        let marked = if collapsed {
            format!("{start}{end}{run}")
        } else {
            format!("{start}{run}{end}")
        };
        let source = package(&body().replace(run, &marked));
        let session = open(&source);
        let id = key(&session, "body", "Epsilon");
        session
            .insert_text("body", &id, 0, "Fresh 🟠 ", None, None)
            .unwrap();
        let xml = document_xml(&save(&session).bytes);
        assert_eq!(xml.matches("<w:bookmarkStart ").count(), 1);
        assert_eq!(xml.matches("<w:bookmarkEnd ").count(), 1);
        assert!(xml.contains(r#"w:name="mark""#));
        assert!(xml.contains(UNTOUCHED));
        let a = xml.find("<w:bookmarkStart ").unwrap();
        let b = xml.find("<w:bookmarkEnd ").unwrap();
        let text = xml.find("Fresh 🟠 ").unwrap();
        assert!(a < b && a < text);
        if collapsed {
            assert!(b < text);
        } else {
            assert!(b > xml.find("Epsilon plain").unwrap());
        }
    }
}

#[test]
fn boundary_bookmark_counts_utf16_across_runs() {
    for value in ["A😀B", "A\u{0307}B", "A\u{00a0}B", "Łódź"] {
        let marked = format!(
            r#"<w:bookmarkStart w:id="7" w:name="Range"/><w:r><w:t>{value}</w:t></w:r><w:r><w:t>Elm</w:t></w:r><w:bookmarkEnd w:id="7"/>"#
        );
        let source = package(&body().replace("<w:r><w:t>Epsilon plain</w:t></w:r>", &marked));
        let session = open(&source);
        let id = key(&session, "body", value);
        session
            .insert_text("body", &id, 1, "Oak", None, None)
            .unwrap();
        let saved = save(&session);
        assert_eq!(
            document_xml(&saved.bytes).replacen("Oak", "", 1),
            document_xml(&source)
        );
        let reopened = open(&saved.bytes);
        assert_eq!(save(&reopened).bytes, saved.bytes);
    }
}

#[test]
fn a_collapsed_leading_bookmark_is_independent_of_later_line_breaks() {
    let run = "<w:r><w:t>Epsilon plain</w:t></w:r>";
    let start = r#"<w:bookmarkStart w:id="9" w:name="mark"/><w:bookmarkEnd w:id="9"/>"#;
    let marked =
        format!("{start}<w:r><w:t>Epsilon plain</w:t><w:br/><w:t>Copper lanterns</w:t></w:r>");
    let source = package(&body().replace(run, &marked));
    let session = open(&source);
    let id = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &id, 3, "Amber ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains(start));
    assert_eq!(xml.replacen("Amber ", "", 1), document_xml(&source));
    let source = package(&format!(
        "<w:p><w:r><w:t>Beta</w:t></w:r></w:p><w:p>{marked}</w:p>"
    ));
    let session = open(&source);
    let id = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &id, 3, "Amber ", None, None)
        .unwrap();
    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
            family: ProjectionFamily::Markers,
            kind,
            ..
        })) if kind == "bookmarks"
    ));
}

#[test]
fn a_bookmark_ending_inside_the_paragraph_still_requires_projection() {
    let run = "<w:r><w:t>Epsilon plain</w:t></w:r>";
    let marked = r#"<w:bookmarkStart w:id="9" w:name="mark"/><w:r><w:t>Epsilon</w:t></w:r><w:bookmarkEnd w:id="9"/><w:r><w:t>plain</w:t></w:r>"#;
    let source = package(&body().replace(run, marked));
    let session = open(&source);
    let id = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &id, 1, "typed", None, None)
        .unwrap();
    assert!(
        matches!(refusal(&session),Unsupported::Paragraph{family:ProjectionFamily::Markers,kind,..}if kind=="bookmarks")
    );
}

#[test]
fn typing_after_a_body_level_bookmark_keeps_it() {
    let marker = r#"<w:bookmarkStart w:id="9" w:name="mark"/><w:bookmarkEnd w:id="9"/>"#;
    let source = package(&body().replacen(
        "Gamma bold</w:t></w:r></w:p>",
        &format!("Gamma bold</w:t></w:r></w:p>{marker}"),
        1,
    ));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 8, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);

    assert!(xml.contains(&format!("{marker}<w:p")));
    assert_eq!(xml.replacen("typed ", "", 1), document_xml(&source));
}

fn suggesting() -> (Option<String>, Option<String>) {
    (Some(REVIEWER.to_owned()), Some(DATE.to_owned()))
}

fn revision_ids(bytes: &[u8]) -> Vec<(&'static str, u32)> {
    let mut ids = Vec::new();
    for xml in parts(bytes).into_values() {
        let xml = String::from_utf8_lossy(&xml).into_owned();
        for tag in ["<w:ins ", "<w:del ", "<w:moveFrom ", "<w:moveTo "] {
            for (start, _) in xml.match_indices(tag) {
                let element = &xml[start..start + xml[start..].find('>').unwrap()];
                let id = element.split(r#"w:id=""#).nth(1).unwrap();
                ids.push((tag, id[..id.find('"').unwrap()].parse().unwrap()));
            }
        }
    }
    ids
}

fn assert_lossless_save(source: &[u8], saved: &[u8]) {
    assert_save_losing(source, saved, &[]);
}

fn assert_save_losing(source: &[u8], saved: &[u8], resolved: &[&str]) {
    let (before, after) = (parts(source), parts(saved));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    let lost: Vec<_> = losses(&census(&before), &census(&after))
        .into_iter()
        .filter(|loss| !resolved.contains(&loss.local.as_str()))
        .collect();
    assert_eq!(lost, vec![]);
    let ids = revision_ids(saved);
    let unique: std::collections::BTreeSet<_> = ids.iter().collect();
    assert_eq!(unique.len(), ids.len(), "{ids:?}");
}

fn tracked_session(source: &[u8]) -> (EditSessionCore, String) {
    let session = open(source);
    let zeta = key(&session, "body", "Zeta");
    (session, zeta)
}

fn change_range(paragraph: &str, start: u32, end: u32) -> String {
    serde_json::json!({
        "story": "body",
        "startPara": paragraph,
        "startOffset": start,
        "endPara": paragraph,
        "endOffset": end,
    })
    .to_string()
}

#[test]
fn writes_a_suggested_insertion() {
    let source = package(&format!("{}{TRACKED}", body()));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .insert_text("body", &epsilon, 8, "typed ", author, date)
        .unwrap();
    let saved = save(&session);

    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t xml:space="preserve">typed </w:t></w:r></w:ins>"#
    )), "{xml}");
    assert!(xml.contains(TRACKED));
    assert!(xml.contains(UNTOUCHED));
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn writes_a_suggested_deletion() {
    let source = package(&body());
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .delete_range("body", &epsilon, 0, &epsilon, 8, author, date)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:del w:id="1" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText xml:space="preserve">Epsilon </w:delText></w:r></w:del>"#
    )), "{xml}");
    assert!(xml.contains("<w:t>plain</w:t>"), "{xml}");
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn writes_a_suggested_replacement() {
    let source = package(&format!("{}{TRACKED}", body()));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    let (author, date) = suggesting();
    session
        .replace_range("body", &epsilon, 0, &epsilon, 7, "Omega", author, date)
        .unwrap();
    let saved = save(&session);

    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(&format!(
        r#"<w:del w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:delText>Epsilon</w:delText></w:r></w:del><w:ins w:id="13" w:author="{REVIEWER}" w:date="{DATE}"><w:r><w:t>Omega</w:t></w:r></w:ins>"#
    )), "{xml}");
    assert!(xml.contains(TRACKED));
    assert_lossless_save(&source, &saved.bytes);
}

#[test]
fn refuses_edits_beside_source_revisions() {
    let source = package(&format!("{}{TRACKED}", body()));
    let (session, zeta) = tracked_session(&source);
    session
        .insert_text("body", &zeta, 0, "New ", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { family: ProjectionFamily::Markers, ref kind, .. } if kind == "ins"
    ));
}

#[test]
fn accepts_and_rejects_source_revisions() {
    for (accept, tag, text_tag, marked, expected) in [
        (true, "ins", "t", "added", "Zeta added tail"),
        (false, "ins", "t", "added", "Zeta  tail"),
        (true, "del", "delText", "removed", "Zeta  tail"),
        (false, "del", "delText", "removed", "Zeta removed tail"),
    ] {
        let revision = format!(
            r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:{tag} w:id="11" w:author="Source"><w:r><w:{text_tag}>{marked}</w:{text_tag}></w:r></w:{tag}><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#,
        );
        let source = package(&format!("{}{revision}", body()));
        let (session, zeta) = tracked_session(&source);
        let target = change_range(&zeta, 5, 5 + marked.len() as u32);
        if accept {
            session.accept_change(&target).unwrap();
        } else {
            session.reject_change(&target).unwrap();
        }
        let saved = save(&session);

        let xml = document_xml(&saved.bytes);
        let paragraph = &xml[xml.find(r#"w14:paraId="1A000030""#).unwrap()..];
        let paragraph = &paragraph[..paragraph.find("</w:p>").unwrap()];
        let text: String = paragraph
            .split("<w:t")
            .skip(1)
            .map(|run| &run[run.find('>').unwrap() + 1..run.find("</w:t>").unwrap()])
            .collect();
        assert_eq!(text, expected, "{accept} {tag}: {paragraph}");
        assert!(!paragraph.contains(&format!("<w:{tag} ")), "{paragraph}");
        assert_save_losing(&source, &saved.bytes, &["ins", "del", "r", "t", "delText"]);
    }
}

#[test]
fn a_field_in_a_source_insertion_is_kept_or_refused() {
    docx_parse::xml::read_fields_in_changes(true);
    let field = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>7</w:t></w:r></w:fldSimple>"#;
    let tracked = TRACKED.replace("<w:r><w:t>added</w:t></w:r>", field);
    assert_ne!(tracked, TRACKED);
    let source = package(&format!("{}{tracked}", body()));
    let session = open(&source);
    let epsilon = key(&session, "body", "Epsilon");
    session
        .insert_text("body", &epsilon, 0, "typed ", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains(&tracked), "{xml}");

    let target = serde_json::json!({"revisionId": "11"}).to_string();
    session.accept_change(&target).unwrap();
    refuses_an_unsourced("unsourcedField", &session);
}

#[test]
fn accepts_a_negative_revision_by_its_listed_id() {
    let tracked = concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r>"#,
        r#"<w:ins w:id="-3" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
        r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000031"><w:r><w:t xml:space="preserve">Eta </w:t></w:r>"#,
        r#"<w:del w:id="-7" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>"#,
        r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#
    );
    let source = package(&format!("{}{tracked}", body()));
    let session = open(&source);
    let listed: Value = serde_json::from_str(&session.list_revisions().unwrap()).unwrap();
    let insertion = listed
        .as_array()
        .unwrap()
        .iter()
        .find(|revision| revision["kind"] == "insertion")
        .unwrap();
    assert_eq!(insertion["revisionId"], "-3");
    let target = serde_json::json!({ "revisionId": insertion["revisionId"] }).to_string();
    let receipt: Value = serde_json::from_str(&session.accept_change(&target).unwrap()).unwrap();
    assert_eq!(receipt["revisionIds"], serde_json::json!(["-3"]));

    let remaining: Value = serde_json::from_str(&session.list_revisions().unwrap()).unwrap();
    let remaining: Vec<&str> = remaining
        .as_array()
        .unwrap()
        .iter()
        .map(|revision| revision["revisionId"].as_str().unwrap())
        .collect();
    assert_eq!(remaining, ["-7"]);
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains(r#"<w:del w:id="-7""#), "{xml}");
    assert!(!xml.contains(r#"<w:ins w:id="-3""#), "{xml}");
}

#[test]
fn pinned_empty_source_deletion_native_save() {
    let tracked = concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r>"#,
        r#"<w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
        r#"<w:del w:id="12" w:author="Source"/>"#,
        r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#,
    );
    let source = package(&format!("{}{tracked}", body()));
    assert_eq!(revision_ids(&source), [("<w:ins ", 11), ("<w:del ", 12)]);
    let session = EditingDoc::new(1);
    seed_from_docx(&session, &source).unwrap();
    session.prime_save_seed_states(4096, 16 * 1024 * 1024);
    let receipt = session
        .accept_change(
            &EditCtx::local(REVIEWER, DATE),
            &ChangeTarget::Revision("11".to_owned()),
        )
        .unwrap();
    assert_eq!(receipt.revision_ids, ["11"]);

    let saved = session.save_docx().unwrap();
    let xml = document_xml(&saved.bytes);
    assert!(revision_ids(&saved.bytes).is_empty(), "{xml}");
    let paragraph = xml.split_once(r#"w14:paraId="1A000030""#).unwrap().1;
    let paragraph = paragraph.split_once("</w:p>").unwrap().0;
    let text: String = paragraph
        .split("<w:t")
        .skip(1)
        .map(|run| &run[run.find('>').unwrap() + 1..run.find("</w:t>").unwrap()])
        .collect();
    assert_eq!(text, "Zeta added tail", "{paragraph}");
    assert_save_losing(&source, &saved.bytes, &["ins", "del", "r", "t"]);
}

#[test]
fn native_save_does_not_resolve_a_stale_request_revision_id() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000002"><w:r><w:t>Second</w:t></w:r></w:p>"#,
    ));
    let session = EditingDoc::new(1);
    seed_from_docx(&session, &source).unwrap();
    session.prime_save_seed_states(4096, 16 * 1024 * 1024);
    let context = EditCtx::local(REVIEWER, DATE);
    let suggesting = context.clone().suggesting();
    let options = SessionSaveOptions::default();

    session
        .insert_text(
            &suggesting,
            Position::new("body", 6),
            "A",
            FormatPolicy::Inherit,
        )
        .unwrap();
    assert!(session.save_docx_request(&options).unwrap().is_some());

    session
        .insert_text(
            &suggesting,
            Position::new("body", 0),
            "B",
            FormatPolicy::Inherit,
        )
        .unwrap();
    let version = session.version();
    let request = session.save_docx_request(&options).unwrap().unwrap();
    let original_parts = ooxml_opc::unzip_parts(&source).unwrap();
    let (requested, _) =
        write_docx_s13_parts_with_report(request, &original_parts, Some(&source)).unwrap();
    assert_eq!(revision_ids(&requested), [("<w:ins ", 2), ("<w:ins ", 1)]);

    let saved = session.save_docx_with_options(&options).unwrap();
    assert_eq!(revision_ids(&saved.bytes), revision_ids(&requested));
    assert_eq!(session.version(), version);

    let accepted = session.accept_change(&context, &ChangeTarget::Revision("1".to_owned()));
    assert_eq!(
        accepted.unwrap_err(),
        OpError::UnknownChange("1".to_owned())
    );
}

#[test]
fn pinned_failed_package_write_keeps_request_revision_ids() {
    let source = package(r#"<w:p w14:paraId="1A000001"><w:r><w:t>First</w:t></w:r></w:p>"#);
    let session = EditingDoc::new(1);
    seed_from_docx(&session, &source).unwrap();
    session.prime_save_seed_states(4096, 16 * 1024 * 1024);
    let options = SessionSaveOptions::default();
    let saved = session.save_docx_with_options(&options).unwrap();
    assert!(revision_ids(&saved.bytes).is_empty());

    let context = EditCtx::local(REVIEWER, DATE);
    let suggestion = session
        .insert_text(
            &context.clone().suggesting(),
            Position::new("body", 0),
            "Suggested",
            FormatPolicy::Inherit,
        )
        .unwrap();
    let mut request = session.save_docx_request(&options).unwrap().unwrap();
    request.determinism.now = "invalid clock".to_owned();
    let original_parts = ooxml_opc::unzip_parts(&source).unwrap();
    assert!(write_docx_s13_parts_with_report(request, &original_parts, Some(&source)).is_err());

    let accepted = session
        .accept_change(&context, &ChangeTarget::Revision("1".to_owned()))
        .unwrap();
    assert_eq!(accepted.revision_ids, suggestion.revision_ids);
}

#[test]
fn writes_a_fresh_suggestion_after_accepting_a_source_insertion() {
    let (session, zeta) = tracked_session(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r>"#,
        r#"<w:ins w:id="1" w:author="Source"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#,
    )));
    session.accept_change(&change_range(&zeta, 5, 10)).unwrap();
    let (author, date) = suggesting();
    session
        .insert_text("body", &zeta, 0, "New ", author, date)
        .unwrap();
    let saved = save(&session);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 2)]);
    assert!(document_xml(&saved.bytes).contains("Zeta "));
}

#[test]
fn refuses_an_edit_beside_a_field_spanning_paragraphs() {
    let session = open(&package(&format!("{}{SPANNING_IF}", body())));
    let nested = key(&session, "body", "Nested");
    session
        .insert_text("body", &nested, 3, "Q9Z", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "spanningField"
    ));
}

const SELECTIVE_BODY: &str = concat!(
    r#"<w:p w14:paraId="1A000001"><w:r><w:t>Alpha</w:t></w:r></w:p>"#,
    r#"<w:p w14:paraId="1A000002"><w:r><w:t>Beta</w:t></w:r></w:p>"#,
);
const SELECTIVE_TABLE: &str = r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
const SELECTIVE_CONTROL: &str = r#"<w:sdt><w:sdtPr><w:id w:val="20"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Control</w:t></w:r></w:p></w:sdtContent></w:sdt>"#;
const SELECTIVE_DIVERGENCE: &str =
    "the live document has changes outside the selected paragraph runs";

fn select_beta(source: &[u8]) -> S13SourceParagraphs {
    S13SourceParagraphs {
        part_sha256: format!("{:x}", Sha256::digest(document_xml(source).as_bytes())),
        paragraphs: vec![S13SourceParagraph {
            path: vec![0, 1],
            block: 1,
        }],
    }
}

fn selective_save(source: &[u8]) -> SessionSaveOptions {
    SessionSaveOptions {
        source_paragraphs: Some(select_beta(source)),
        ..SessionSaveOptions::default()
    }
}

#[test]
fn selected_save_refuses_to_drop_a_range_boundary_that_default_save_keeps() {
    let start = r#"<w:permStart w:id="7" w:edGrp="everyone"/>"#;
    let end = r#"<w:permEnd w:id="7"/>"#;
    let comment = |edge: &str| format!(r#"<w:commentRange{edge} w:id="1"/>"#);
    let (beta, moon) = ("<w:r><w:t>Beta</w:t></w:r>", "<w:r><w:t>moon</w:t></w:r>");
    for (body, kept, lost) in [
        (
            format!("<w:p>{beta}{start}{moon}{end}</w:p>"),
            [start, end],
            "w:perm",
        ),
        (
            format!(
                "<w:p>{beta}{}{moon}{}</w:p>",
                comment("Start"),
                comment("End")
            ),
            [&comment("Start"), &comment("End")],
            "w:commentRange",
        ),
    ] {
        let source = package(&format!("{UNTOUCHED}{body}"));
        let session = open(&source);
        let beta = key(&session, "body", "Beta");
        session
            .insert_text("body", &beta, 2, "X", None, None)
            .unwrap();
        match session.save_docx(&selective_save(&source)) {
            Err(SessionSaveError::Write(message)) => assert!(message.contains(lost), "{message}"),
            other => panic!("expected a refusal, got {other:?}"),
        }
        let xml = document_xml(&save(&session).bytes);
        assert!(xml.contains("BeXta"));
        assert!(kept.iter().all(|marker| xml.contains(marker)), "{xml}");
    }
}

#[test]
fn review_case_select_after_closed_comment() {
    let body=SELECTIVE_BODY.replace("<w:r><w:t>Alpha</w:t></w:r>",r#"<w:commentRangeStart w:id="7"/><w:r><w:t>Alpha</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#);
    let mut expected = parts(&package(&body));
    expected.insert(
            "word/comments.xml".to_owned(),
            format!(r#"<w:comments {NS}><w:comment w:id="7" w:author="Source"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#).into_bytes(),
        );
    let types = expected.get_mut("[Content_Types].xml").unwrap();
    *types = std::str::from_utf8(types)
            .unwrap()
            .replace(
                "</Types>",
                r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#,
            )
            .into_bytes();
    let rels = expected.get_mut("word/_rels/document.xml.rels").unwrap();
    *rels = std::str::from_utf8(rels)
            .unwrap()
            .replace(
                "</Relationships>",
                r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#,
            )
            .into_bytes();
    let source = ooxml_opc::rezip_parts(&expected.clone().into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    edit_beta(&session);
    let saved = session.save_docx(&selective_save(&source)).unwrap();
    expected.insert(
        "word/document.xml".into(),
        document_xml(&source)
            .replace(">Beta</w:t>", ">Beta revised</w:t>")
            .into_bytes(),
    );
    assert_eq!(parts(&saved.bytes), expected);
}

#[test]
fn selected_save_beside_a_comment_keeps_the_rest_or_refuses() {
    let comments = |xml: &str| {
        xml.replace(
            "<w:r><w:t>Alpha</w:t></w:r>",
            r#"<w:commentRangeStart w:id="07"/><w:r><w:t>Alpha</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#,
        )
    };
    let tab = r#"<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>"#;
    for lost in ["", "<w:pgNum/>", tab] {
        let body = SELECTIVE_BODY.replace("Beta</w:t>", &format!("Beta</w:t>{lost}"));
        let mut parts = parts(&package(&comments(&body)));
        let remark = format!(
            r#"<w:comments {NS}><w:comment w:id="7" w:author="Source"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#
        );
        parts.insert("word/comments.xml".to_owned(), remark.into_bytes());
        for (part, end, entry) in [
            (
                "[Content_Types].xml",
                "</Types>",
                r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>"#,
            ),
            (
                "word/_rels/document.xml.rels",
                "</Relationships>",
                r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>"#,
            ),
        ] {
            let xml = String::from_utf8(parts[part].clone()).unwrap();
            let xml = xml.replace(end, &format!("{entry}{end}"));
            parts.insert(part.to_owned(), xml.into_bytes());
        }
        let source = ooxml_opc::rezip_parts(&parts.into_iter().collect::<Vec<_>>()).unwrap();
        let session = open(&source);
        edit_beta(&session);
        let saved = session.save_docx(&selective_save(&source));
        if lost.is_empty() {
            let expected = document_xml(&source).replace(">Beta</w:t>", ">Beta revised</w:t>");
            assert_eq!(document_xml(&saved.unwrap().bytes), expected);
            continue;
        }
        assert!(
            matches!(
                saved,
                Err(SessionSaveError::Unsupported(Unsupported::Comments))
            ),
            "{lost}: {saved:?}"
        );
    }
}

#[test]
fn selected_save_allows_a_range_boundary_in_an_unselected_paragraph() {
    let marked = r#"<w:p><w:permStart w:id="7" w:edGrp="everyone"/><w:r><w:t>Alpha</w:t></w:r><w:permEnd w:id="7"/></w:p>"#;
    let source = package(&format!("{marked}<w:p><w:r><w:t>Beta</w:t></w:r></w:p>"));
    let session = open(&source);
    let beta = key(&session, "body", "Beta");
    session
        .insert_text("body", &beta, 4, "X", None, None)
        .unwrap();
    let saved = session.save_docx(&selective_save(&source)).unwrap();
    assert_eq!(
        document_xml(&saved.bytes),
        document_xml(&source).replace("Beta", "BetaX")
    );
}

fn edit_beta(session: &EditSessionCore) {
    let beta = key(session, "body", "Beta");
    session
        .replace_range("body", &beta, 0, &beta, 4, "Beta revised", None, None)
        .unwrap();
}

fn suggest_in_beta(session: &EditSessionCore) -> String {
    let beta = key(session, "body", "Beta");
    let (author, date) = suggesting();
    let receipt = session
        .insert_text("body", &beta, 4, " revised", author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    receipt["revisionId"].as_str().unwrap().to_owned()
}

fn paragraph_mark_id(bytes: &[u8], tag: &str) -> u32 {
    let xml = document_xml(bytes);
    let limits = docx_parse::ParseLimits::default();
    let saved = docx_parse::xml::parse_xml(
        xml.as_bytes(),
        "word/document.xml",
        &mut docx_parse::xml::ParseBudget::new(&limits),
    )
    .unwrap();
    saved
        .root()
        .and_then(|root| root.child_by_full_name("w:body"))
        .and_then(|body| body.child_by_full_name("w:p"))
        .and_then(|paragraph| paragraph.child_by_full_name("w:pPr"))
        .and_then(|properties| properties.child_by_full_name("w:rPr"))
        .and_then(|run| run.child_by_full_name(tag))
        .and_then(|mark| mark.attribute(Some("w"), "id"))
        .unwrap()
        .parse()
        .unwrap()
}

fn revision_mapping(revision: &str, insertion: u32) -> BTreeMap<String, RevisionNumbers> {
    BTreeMap::from([(
        revision.to_owned(),
        RevisionNumbers {
            insertion: Some(insertion),
            deletion: None,
        },
    )])
}

#[test]
fn repro_selective_save_after_split() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    session
        .split_paragraph("body", &alpha, 2, None, None)
        .unwrap();
    edit_beta(&session);

    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Write(message))
            if message == "the live body paragraphs have moved from their source blocks"
    ));
}

#[test]
fn repro_revision_mapping_is_per_save() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let revision = suggest_in_beta(&session);
    let mapped = |insertion| SessionSaveOptions {
        revision_ids: revision_mapping(&revision, insertion),
        ..SessionSaveOptions::default()
    };
    let first = session.save_docx(&mapped(101)).unwrap();
    let second = session.save_docx(&mapped(202)).unwrap();
    let default = save(&session);

    let session = open(&source);
    let revision = suggest_in_beta(&session);
    let selective = session
        .save_docx(&SessionSaveOptions {
            revision_ids: revision_mapping(&revision, 101),
            ..selective_save(&source)
        })
        .unwrap();
    let plain = save(&session);

    assert_eq!(
        [first, second, default, selective, plain].map(|saved| revision_ids(&saved.bytes)),
        [101, 202, 1, 101, 1].map(|id| vec![("<w:ins ", id)])
    );
}

#[test]
fn seeded_save_request_preserves_saved_revision_ids() {
    let source = package(SELECTIVE_BODY);
    let session = EditingDoc::new(7);
    seed_from_docx(&session, &source).unwrap();
    let paragraphs = session.paragraphs("body").unwrap();
    let context = EditCtx::local(REVIEWER, DATE);
    let suggest = |paragraph: usize, text: &str| {
        session
            .insert_text(
                &context.clone().suggesting(),
                session
                    .paragraph_mark_position(&paragraphs[paragraph].para_id)
                    .unwrap(),
                text,
                FormatPolicy::Inherit,
            )
            .unwrap()
    };
    let save_request = |options: &SessionSaveOptions| {
        let request = session.save_docx_request(options).unwrap().unwrap();
        write_docx_s13(request, &source).unwrap()
    };
    let default = SessionSaveOptions::default();

    let beta = suggest(1, " second insertion");
    let first = revision_ids(&save_request(&default));
    assert_eq!(first, [("<w:ins ", 1)]);
    suggest(0, " first insertion");
    let second = revision_ids(&save_request(&default));
    assert_eq!(second, [("<w:ins ", 2), first[0]]);

    let seeded = save_request(&SessionSaveOptions {
        seed: Some("a".repeat(64)),
        ..SessionSaveOptions::default()
    });
    assert_eq!(revision_ids(&seeded), second);

    let accepted = session
        .accept_change(&context, &ChangeTarget::Revision(first[0].1.to_string()))
        .unwrap();
    assert_eq!(accepted.revision_ids, beta.revision_ids);
    let saved = save_request(&default);
    assert_eq!(revision_ids(&saved), [second[0]]);
    assert!(document_xml(&saved).contains("second insertion"));
}

fn save_request_bytes(
    session: &EditingDoc,
    source: &[u8],
    options: &SessionSaveOptions,
) -> Vec<u8> {
    let request = session.save_docx_request(options).unwrap().unwrap();
    write_docx_s13(request, source).unwrap()
}

fn revision_session(source: &[u8]) -> EditingDoc {
    let session = EditingDoc::new(7);
    docx_edit::seed_from_docx_with_generation(&session, source, "revision-ids").unwrap();
    session
}

fn suggest_at(session: &EditingDoc, offset: u32, text: &str) -> String {
    session
        .insert_text(
            &EditCtx::local(REVIEWER, DATE).suggesting(),
            Position::new("body", offset),
            text,
            FormatPolicy::Inherit,
        )
        .unwrap()
        .revision_ids
        .remove(0)
}

#[test]
fn request_after_native_save_resolves_the_original_insertion() {
    let source = package(SELECTIVE_BODY);
    let session = revision_session(&source);
    let options = SessionSaveOptions::default();
    let beta = suggest_at(&session, 6, "B");
    let first = revision_ids(&save_request_bytes(&session, &source, &options));
    assert_eq!(first, [("<w:ins ", 1)]);
    assert_eq!(revision_ids(&session.save_docx().unwrap().bytes), first);
    suggest_at(&session, 0, "A");
    let saved = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&saved), [("<w:ins ", 2), first[0]]);
    let accepted = session
        .accept_change(
            &EditCtx::local(REVIEWER, DATE),
            &ChangeTarget::Revision(first[0].1.to_string()),
        )
        .unwrap();
    assert_eq!(accepted.revision_ids, [beta]);
}

#[test]
fn request_after_native_save_does_not_reuse_an_undone_id() {
    let source = package(SELECTIVE_BODY);
    let session = revision_session(&source);
    let mut undo = session.undo_manager();
    let options = SessionSaveOptions::default();
    suggest_at(&session, 6, "B");
    let first = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&first), [("<w:ins ", 1)]);
    session.save_docx().unwrap();
    assert!(undo.undo());
    suggest_at(&session, 0, "A");
    let saved = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&saved), [("<w:ins ", 2)]);
    let rejected = session.reject_change(
        &EditCtx::local(REVIEWER, DATE),
        &ChangeTarget::Revision("1".to_owned()),
    );
    assert_eq!(
        rejected.unwrap_err(),
        OpError::UnknownChange("1".to_owned())
    );
}

#[test]
fn checkpoint_after_an_edit_keeps_numbers_without_enabling_resolution() {
    let source = package(SELECTIVE_BODY);
    let session = revision_session(&source);
    let mut base = Sha256::digest(session.encode_state_as_update_v1()).to_vec();
    base.extend(session.encode_state_vector_v1());
    let options = SessionSaveOptions::default();
    let beta = suggest_at(&session, 6, "B");
    let first = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&first), [("<w:ins ", 1)]);
    suggest_at(&session, 0, "A");
    let checkpoint = session.checkpoint(&base).unwrap();
    let restored = revision_session(&source);
    restored.restore_checkpoint(&checkpoint).unwrap();
    let context = EditCtx::local(REVIEWER, DATE);
    let target = ChangeTarget::Revision("1".to_owned());
    assert_eq!(
        restored.accept_change(&context, &target).unwrap_err(),
        OpError::UnknownChange("1".to_owned())
    );
    let saved = save_request_bytes(&restored, &source, &options);
    assert_eq!(revision_ids(&saved), [("<w:ins ", 2), ("<w:ins ", 1)]);
    let accepted = restored.accept_change(&context, &target).unwrap();
    assert_eq!(accepted.revision_ids, [beta]);
}

#[test]
fn native_saves_keep_numbers_across_an_earlier_insertion() {
    let session = revision_session(&package(SELECTIVE_BODY));
    suggest_at(&session, 6, "B");
    let first = session.save_docx().unwrap();
    assert_eq!(revision_ids(&first.bytes), [("<w:ins ", 1)]);
    suggest_at(&session, 0, "A");
    let saved = session.save_docx().unwrap();
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 2), ("<w:ins ", 1)]);
}

#[test]
fn opening_a_second_document_restarts_revision_numbering() {
    let session = revision_session(&package(SELECTIVE_BODY));
    suggest_at(&session, 0, "A");
    let first = session.save_docx().unwrap();
    assert_eq!(revision_ids(&first.bytes), [("<w:ins ", 1)]);

    session.delete_story("body").unwrap();
    session.delete_story("hf:rIdHeader").unwrap();
    let source = package(r#"<w:p w14:paraId="1A000003"><w:r><w:t>Second</w:t></w:r></w:p>"#);
    seed_from_docx(&session, &source).unwrap();
    suggest_at(&session, 0, "B");
    let second = session.save_docx().unwrap();
    assert_eq!(revision_ids(&second.bytes), [("<w:ins ", 1)]);
}

#[test]
fn save_request_skips_a_previous_id_reserved_by_text() {
    let source = package(SELECTIVE_BODY);
    let session = revision_session(&source);
    let options = SessionSaveOptions::default();
    suggest_at(&session, 6, "B");
    let first = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&first), [("<w:ins ", 1)]);
    suggest_at(&session, 0, r#"w:id="1""#);
    let saved = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&saved), [("<w:ins ", 2), ("<w:ins ", 3)]);
}

#[test]
fn explicit_id_displaces_the_previous_owner() {
    let source = package(SELECTIVE_BODY);
    let (session, alpha, beta) = session_with_insertions(&source);
    let first = session.save_docx().unwrap();
    assert_eq!(revision_ids(&first.bytes), [("<w:ins ", 1), ("<w:ins ", 2)]);
    let options = SessionSaveOptions {
        revision_ids: revision_mapping(&beta, 1),
        ..SessionSaveOptions::default()
    };
    let explicit = save_request_bytes(&session, &source, &options);
    assert_eq!(revision_ids(&explicit), [("<w:ins ", 3), ("<w:ins ", 1)]);
    let saved = save_request_bytes(&session, &source, &SessionSaveOptions::default());
    assert_eq!(revision_ids(&saved), [("<w:ins ", 3), ("<w:ins ", 2)]);
    let stale = session.accept_change(
        &EditCtx::local(REVIEWER, DATE),
        &ChangeTarget::Revision("1".to_owned()),
    );
    assert_eq!(stale.unwrap_err(), OpError::UnknownChange("1".to_owned()));
    let accepted = session
        .accept_change(
            &EditCtx::local(REVIEWER, DATE),
            &ChangeTarget::Revision("3".to_owned()),
        )
        .unwrap();
    assert_eq!(accepted.revision_ids, [alpha]);
}

#[test]
fn explicit_ids_are_allowed_after_a_plain_native_save() {
    let source = package(SELECTIVE_BODY);
    let (session, a, b) = session_with_insertions(&source);
    session.save_docx().unwrap();
    let explicit = session
        .save_docx_with_options(&insertion_ids(&a, 42, &b, 43))
        .unwrap();
    assert_eq!(
        revision_ids(&explicit.bytes),
        [("<w:ins ", 42), ("<w:ins ", 43)]
    );
    let saved = session.save_docx().unwrap();
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 1), ("<w:ins ", 2)]);
}

#[test]
fn default_save_numbers_both_sides_of_a_replacement_together_after_explicit_ids() {
    let session = revision_session(&package(SELECTIVE_BODY));
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let replacement = session
        .replace_range(&context, docx_edit::StoryRange::new("body", 0, 5), "Omega")
        .unwrap();
    let numbers = RevisionNumbers {
        deletion: Some(101),
        insertion: Some(102),
    };
    let explicit = session
        .save_docx_with_options(&SessionSaveOptions {
            revision_ids: BTreeMap::from([(replacement.revision_ids[0].clone(), numbers)]),
            ..SessionSaveOptions::default()
        })
        .unwrap();
    assert_eq!(
        revision_ids(&explicit.bytes),
        [("<w:ins ", 102), ("<w:del ", 101)]
    );
    let saved = session.save_docx().unwrap();
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 1), ("<w:del ", 1)]);
}

#[test]
fn replacement_keeps_its_first_id_after_mapping_only_the_insertion() {
    let session = revision_session(&package(SELECTIVE_BODY));
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let replacement = session
        .replace_range(&context, docx_edit::StoryRange::new("body", 0, 5), "Omega")
        .unwrap();
    let first = session.save_docx().unwrap();
    assert_eq!(revision_ids(&first.bytes), [("<w:ins ", 1), ("<w:del ", 1)]);
    let explicit = session
        .save_docx_with_options(&SessionSaveOptions {
            revision_ids: revision_mapping(&replacement.revision_ids[0], 1),
            ..SessionSaveOptions::default()
        })
        .unwrap();
    assert_eq!(
        revision_ids(&explicit.bytes),
        [("<w:ins ", 1), ("<w:del ", 2)]
    );
    let saved = session.save_docx().unwrap();
    assert_eq!(revision_ids(&saved.bytes), revision_ids(&first.bytes));
}

#[test]
fn default_save_skips_the_explicit_id_of_an_undone_change() {
    let session = revision_session(&package(SELECTIVE_BODY));
    let mut undo = session.undo_manager();
    let original = suggest_at(&session, 6, "Original");
    let explicit = session
        .save_docx_with_options(&SessionSaveOptions {
            revision_ids: revision_mapping(&original, 2),
            ..SessionSaveOptions::default()
        })
        .unwrap();
    assert_eq!(revision_ids(&explicit.bytes), [("<w:ins ", 2)]);
    assert!(undo.undo());
    suggest_at(&session, 6, "B");
    suggest_at(&session, 0, "A");
    let saved = session.save_docx().unwrap();
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 1), ("<w:ins ", 3)]);
}

fn session_with_insertions(source: &[u8]) -> (EditingDoc, String, String) {
    let session = EditingDoc::new(7);
    seed_from_docx(&session, source).unwrap();
    let paragraphs = session.paragraphs("body").unwrap();
    let context = EditCtx::local(REVIEWER, DATE).suggesting();
    let suggest = |paragraph: usize, text: &str| {
        session
            .insert_text(
                &context,
                session
                    .paragraph_mark_position(&paragraphs[paragraph].para_id)
                    .unwrap(),
                text,
                FormatPolicy::Inherit,
            )
            .unwrap()
            .revision_ids
            .remove(0)
    };

    let a = suggest(0, " A");
    let b = suggest(1, " B");
    (session, a, b)
}

fn insertion_ids(a: &str, a_id: u32, b: &str, b_id: u32) -> SessionSaveOptions {
    let mut revision_ids = revision_mapping(a, a_id);
    revision_ids.extend(revision_mapping(b, b_id));
    SessionSaveOptions {
        revision_ids,
        ..SessionSaveOptions::default()
    }
}

const EXPLICIT_IDS_REFUSAL: &str =
    "explicit revision ids need a session that holds no saved revision ids";

#[test]
fn explicit_ids_after_a_saved_map_are_refused_by_save_docx_request() {
    let source = package(SELECTIVE_BODY);
    let (session, a, b) = session_with_insertions(&source);
    let saved = save_request_bytes(&session, &source, &SessionSaveOptions::default());
    assert_eq!(revision_ids(&saved), [("<w:ins ", 1), ("<w:ins ", 2)]);

    assert!(matches!(
        session.save_docx_request(&insertion_ids(&a, 2, &b, 1)),
        Err(SessionSaveError::Write(message)) if message == EXPLICIT_IDS_REFUSAL
    ));
    let accepted = session
        .accept_change(
            &EditCtx::local(REVIEWER, DATE),
            &ChangeTarget::Revision("1".to_owned()),
        )
        .unwrap();
    assert_eq!(accepted.revision_ids, [a]);
}

#[test]
fn explicit_ids_after_a_saved_map_are_refused_by_save_docx_with_options() {
    let source = package(SELECTIVE_BODY);
    let (session, a, b) = session_with_insertions(&source);
    let saved = save_request_bytes(&session, &source, &SessionSaveOptions::default());
    assert_eq!(revision_ids(&saved), [("<w:ins ", 1), ("<w:ins ", 2)]);

    assert!(matches!(
        session.save_docx_with_options(&insertion_ids(&a, 2, &b, 1)),
        Err(SessionSaveError::Write(message)) if message == EXPLICIT_IDS_REFUSAL
    ));
    let accepted = session
        .accept_change(
            &EditCtx::local(REVIEWER, DATE),
            &ChangeTarget::Revision("1".to_owned()),
        )
        .unwrap();
    assert_eq!(accepted.revision_ids, [a]);
}

#[test]
fn explicit_ids_on_a_session_without_saved_ids_are_written() {
    let source = package(SELECTIVE_BODY);
    let (session, a, b) = session_with_insertions(&source);
    let saved = session
        .save_docx_with_options(&insertion_ids(&a, 2, &b, 1))
        .unwrap();

    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 2), ("<w:ins ", 1)]);
    let accepted = session.accept_change(
        &EditCtx::local(REVIEWER, DATE),
        &ChangeTarget::Revision("1".to_owned()),
    );
    assert_eq!(
        accepted.unwrap_err(),
        OpError::UnknownChange("1".to_owned())
    );
}

#[test]
fn default_save_after_explicit_ids_rebuilds_saved_revision_ids() {
    let source = package(SELECTIVE_BODY);
    for (index, word_id) in [3, 4].into_iter().enumerate() {
        let (session, a, b) = session_with_insertions(&source);
        let explicit = save_request_bytes(&session, &source, &insertion_ids(&a, 2, &b, 1));
        assert_eq!(revision_ids(&explicit), [("<w:ins ", 2), ("<w:ins ", 1)]);
        let saved = save_request_bytes(&session, &source, &SessionSaveOptions::default());
        assert_eq!(revision_ids(&saved), [("<w:ins ", 3), ("<w:ins ", 4)]);
        let accepted = session
            .accept_change(
                &EditCtx::local(REVIEWER, DATE),
                &ChangeTarget::Revision(word_id.to_string()),
            )
            .unwrap();
        assert_eq!(accepted.revision_ids, [[a, b][index].clone()]);
    }
}

#[test]
fn taking_back_a_paragraph_end_keeps_the_next_marks_revisions() {
    let paragraph = |id: u8, mark: &str, text: &str| {
        format!(
            r#"<w:p w14:paraId="1A00000{id}"><w:pPr><w:rPr>{mark}</w:rPr></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let bob = EditCtx::local("Bob", DATE).suggesting();
    for next in [
        r#"<w:ins w:id="12" w:author="Bob"/>"#,
        r#"<w:del w:id="12" w:author="Bob"/>"#,
        r#"<w:ins w:id="12" w:author="Ada"/><w:del w:id="13" w:author="Bob"/>"#,
    ] {
        let doc = EditingDoc::new(7);
        let body = [
            paragraph(1, r#"<w:ins w:id="11" w:author="Bob"/>"#, "Alpha"),
            paragraph(2, next, "Beta"),
            paragraph(3, "", "Gamma"),
        ];
        seed_from_docx(&doc, &package(&body.concat())).unwrap();
        let before = doc.paragraphs("body").unwrap();
        doc.merge_paragraphs(&bob, &before[0].para_id, MergeDirection::Forward)
            .unwrap();
        let after = doc.paragraphs("body").unwrap();
        assert_eq!(after[0].text, "AlphaBeta");
        for key in ["pPrIns", "pPrDel"] {
            assert_eq!(
                after[0].properties.get(key),
                before[1].properties.get(key),
                "{key} beside {next}"
            );
        }
    }

    let doc = EditingDoc::new(7);
    let gamma = r#"<w:p w14:paraId="1A000003"><w:r><w:t>Gamma</w:t></w:r></w:p>"#;
    seed_from_docx(&doc, &package(&format!("{SELECTIVE_BODY}{gamma}"))).unwrap();
    let split = doc
        .split_paragraph(&bob, Position::new("body", 2), None)
        .unwrap();
    let ada = EditCtx::local("Ada", DATE).suggesting();
    doc.merge_paragraphs(&ada, &split.second_para_id, MergeDirection::Forward)
        .unwrap();
    doc.merge_paragraphs(&bob, &split.second_para_id, MergeDirection::Backward)
        .unwrap();
    let xml = document_xml(&doc.save_docx().unwrap().bytes);
    let (alpha, _) = xml.split_once("</w:p>").unwrap();
    assert!(alpha.contains(r#"w:author="Ada""#), "{xml}");
    assert_eq!(xml.matches("<w:del ").count(), 1, "{xml}");
    assert!(!xml.contains("<w:ins "), "{xml}");
}

#[test]
fn explicit_id_for_a_tracked_split_is_written_on_the_paragraph_mark() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    let (author, date) = suggesting();
    let receipt = session
        .split_paragraph("body", &alpha, 2, author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let revision = receipt["revisionId"].as_str().unwrap();
    let saved = session
        .save_docx(&SessionSaveOptions {
            revision_ids: revision_mapping(revision, 41),
            ..SessionSaveOptions::default()
        })
        .unwrap();

    assert_eq!(paragraph_mark_id(&saved.bytes, "w:ins"), 41);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 41)]);
}

#[test]
fn explicit_id_for_a_tracked_join_is_written_on_the_paragraph_mark() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    let (author, date) = suggesting();
    let receipt = session
        .merge_paragraphs("body", &alpha, author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let revision = receipt["revisionId"].as_str().unwrap();
    let saved = session
        .save_docx(&SessionSaveOptions {
            revision_ids: BTreeMap::from([(
                revision.to_owned(),
                RevisionNumbers {
                    insertion: None,
                    deletion: Some(42),
                },
            )]),
            ..SessionSaveOptions::default()
        })
        .unwrap();

    assert_eq!(paragraph_mark_id(&saved.bytes, "w:del"), 42);
    assert_eq!(revision_ids(&saved.bytes), [("<w:del ", 42)]);
}

#[test]
fn mismatched_revision_kind_for_a_tracked_split_or_join_keeps_the_default_mark_id() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    let (author, date) = suggesting();
    let receipt = session
        .split_paragraph("body", &alpha, 2, author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let revision = receipt["revisionId"].as_str().unwrap();
    let saved = session
        .save_docx(&SessionSaveOptions {
            revision_ids: BTreeMap::from([(
                revision.to_owned(),
                RevisionNumbers {
                    insertion: None,
                    deletion: Some(41),
                },
            )]),
            ..SessionSaveOptions::default()
        })
        .unwrap();

    assert_eq!(paragraph_mark_id(&saved.bytes, "w:ins"), 1);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 1)]);

    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    let (author, date) = suggesting();
    let receipt = session
        .merge_paragraphs("body", &alpha, author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let revision = receipt["revisionId"].as_str().unwrap();
    let saved = session
        .save_docx(&SessionSaveOptions {
            revision_ids: BTreeMap::from([(
                revision.to_owned(),
                RevisionNumbers {
                    insertion: Some(42),
                    deletion: None,
                },
            )]),
            ..SessionSaveOptions::default()
        })
        .unwrap();

    assert_eq!(paragraph_mark_id(&saved.bytes, "w:del"), 1);
    assert_eq!(revision_ids(&saved.bytes), [("<w:del ", 1)]);
}

#[test]
fn explicit_split_id_taken_from_a_text_insertion_moves_the_insertion() {
    let source = package(&format!(
        concat!(
            r#"<w:p w14:paraId="1A000031"><w:r><w:t>First</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="1A000032"><w:r><w:t>Second</w:t></w:r></w:p>{}"#,
        ),
        TRACKED
    ));
    let session = open(&source);
    let first = key(&session, "body", "First");
    let (author, date) = suggesting();
    let receipt = session
        .split_paragraph("body", &first, 2, author.clone(), date.clone())
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let split = receipt["revisionId"].as_str().unwrap().to_owned();
    let first = receipt["firstParaId"].as_str().unwrap().to_owned();
    session
        .insert_text("body", &first, 1, "x", author, date)
        .unwrap();
    let saved = session
        .save_docx(&SessionSaveOptions {
            revision_ids: revision_mapping(&split, 13),
            ..SessionSaveOptions::default()
        })
        .unwrap();

    assert_eq!(paragraph_mark_id(&saved.bytes, "w:ins"), 13);
    assert_eq!(
        revision_ids(&saved.bytes),
        [
            ("<w:ins ", 13),
            ("<w:ins ", 14),
            ("<w:ins ", 11),
            ("<w:del ", 12)
        ]
    );
}

#[test]
fn repro_m2_m11_refuses_suggestions_in_spanning_field_continuation_and_close() {
    let continuation = SPANNING_IF.replace(
        r#"<w:p w14:paraId="1A000041"><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
        concat!(
            r#"<w:p w14:paraId="1A000042"><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:r><w:t>more</w:t></w:r></w:p><w:p w14:paraId="1A000041">"#,
        ),
    );
    let mut saved = Vec::new();
    for (field, prefix) in [(SPANNING_IF, "yes"), (continuation.as_str(), "more")] {
        let source = package(&format!("{}{field}", body()));
        for deletion in [false, true] {
            let session = open(&source);
            let id = key(&session, "body", prefix);
            let (author, date) = suggesting();
            if deletion {
                session
                    .delete_range("body", &id, 0, &id, prefix.len() as u32, author, date)
                    .unwrap();
            } else {
                session
                    .insert_text("body", &id, 1, "Q9Z", author, date)
                    .unwrap();
            }
            match session.save_docx(&SessionSaveOptions::default()) {
                Err(SessionSaveError::Unsupported(_)) => {}
                Err(other) => panic!("unexpected save failure for {prefix}: {other:?}"),
                Ok(_) => saved.push((prefix, deletion)),
            }
        }
    }
    assert!(saved.is_empty(), "unexpectedly saved {saved:?}");
}

#[test]
fn read1_n1_refuses_edit_beside_wrapper_with_nested_markup() {
    for (tag, markup) in [
        (
            "ins",
            r#"<w:bookmarkStart w:id="7" w:name="nested"/><w:bookmarkEnd w:id="7"/>"#,
        ),
        (
            "ins",
            r#"<w:del w:id="8" w:author="Nested"><w:r><w:delText>Nested</w:delText></w:r></w:del>"#,
        ),
        (
            "ins",
            r#"<w:commentRangeStart w:id="7"/><w:commentRangeEnd w:id="7"/>"#,
        ),
        (
            "ins",
            r#"<w:moveFromRangeStart w:id="7" w:name="nested"/><w:moveFromRangeEnd w:id="7"/>"#,
        ),
        (
            "del",
            r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
        ),
        (
            "moveFrom",
            r#"<w:r><w:instrText> PAGE </w:instrText></w:r>"#,
        ),
        ("moveTo", r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
        (
            "ins",
            r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
        ),
        ("ins", "<w15:collapsed/>"),
        (
            "del",
            r#"<w:r><w:delInstrText xml:space="preserve"> PAGE </w:delInstrText></w:r>"#,
        ),
    ] {
        let text_tag = if matches!(tag, "del" | "moveFrom") {
            "delText"
        } else {
            "t"
        };
        let session = open(&package(&format!(
            r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r><w:{tag} w:id="11" w:author="Source"><w:r><w:{text_tag}>Tracked</w:{text_tag}></w:r>{markup}</w:{tag}></w:p>"#
        )));
        let id = key(&session, "body", "Plain");
        session
            .insert_text("body", &id, 1, "New", None, None)
            .unwrap();
        let result = session.save_docx(&SessionSaveOptions::default());
        assert!(
            matches!(result, Err(SessionSaveError::Unsupported(_))),
            "{tag} {markup}: {result:?}"
        );
    }
}

#[test]
fn read1_n2_refuses_edits_across_nested_and_unclosed_fields() {
    let end = r#"<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let table = |paragraph: &str| {
        format!(
            "<w:tbl><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{paragraph}</w:tc></w:tr></w:tbl>"
        )
    };
    let control = |paragraph: &str| {
        format!(
            "<w:sdt><w:sdtPr><w:id w:val=\"5\"/></w:sdtPr><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>"
        )
    };
    let plain = r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r></w:p>"#;
    for space in ["", r#" xml:space="preserve""#] {
        let begin = format!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText{space}> QUOTE </w:instrText></w:r></w:p>"#
        );
        for (before, after) in [
            (table(&begin), control(end)),
            (control(&begin), table(end)),
            (begin.clone(), String::new()),
        ] {
            for split in [false, true] {
                let session = open(&package(&format!("{before}{plain}{after}")));
                let id = key(&session, "body", "Plain");
                if split {
                    session.split_paragraph("body", &id, 2, None, None).unwrap();
                } else {
                    session
                        .insert_text("body", &id, 2, "New", None, None)
                        .unwrap();
                }
                let refused = refusal(&session);
                assert!(
                    matches!(&refused, Unsupported::Paragraph { kind, .. } if kind == "spanningField"),
                    "{refused:?} for {before}{plain}{after}, split: {split}"
                );
            }
        }
    }
}

#[test]
fn read1_n2_refuses_removing_a_paragraph_with_an_unmatched_field_end() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000031"><w:r><w:t>Close</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000032"><w:r><w:t>Last</w:t></w:r></w:p>"#,
    )));
    let close = key(&session, "body", "Close");
    let last = key(&session, "body", "Last");
    session
        .delete_range("body", &close, 0, &last, 0, None, None)
        .unwrap();
    assert!(
        matches!(refusal(&session), Unsupported::Paragraph { ref kind, .. } if kind == "spanningField")
    );
}

#[test]
fn repro_mapped_revision_id_collision() {
    let source = package(&format!("{SELECTIVE_BODY}{TRACKED}"));
    let session = open(&source);
    let revision = suggest_in_beta(&session);
    let options = SessionSaveOptions {
        revision_ids: revision_mapping(&revision, 11),
        ..SessionSaveOptions::default()
    };

    assert!(matches!(
        session.save_docx(&options),
        Err(SessionSaveError::Write(message))
            if message == "mapped revision id 11 already exists in the source document"
    ));
}

#[test]
fn read1_u2_aliased_prefix_document_is_refused_whole_part() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r>"#,
        r#"<word:ins xmlns:word="http://schemas.openxmlformats.org/wordprocessingml/2006/main" w:id="11" w:author="Source">"#,
        r#"<w:r><w:t>Tracked</w:t></w:r><w:bookmarkStart w:id="7" w:name="nested"/><w:bookmarkEnd w:id="7"/>"#,
        r#"</word:ins></w:p>"#,
    )));
    let id = key(&session, "body", "PlainTracked");
    session
        .insert_text("body", &id, 1, "New", None, None)
        .unwrap();
    assert_eq!(
        refusal(&session),
        Unsupported::WholePart {
            part: "word/document.xml".to_owned()
        }
    );
}

#[test]
fn refuses_typing_beside_a_formatted_source_insertion() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r>"#,
        r#"<w:ins w:id="11" w:author="Source"><w:r w:rsidR="0000ABCD"><w:rPr><w:b/></w:rPr><w:t>Tracked</w:t></w:r></w:ins></w:p>"#,
    )));
    let id = key(&session, "body", "Plain");
    session
        .insert_text("body", &id, 1, "New", None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { family: ProjectionFamily::Markers, ref kind, .. } if kind == "ins"
    ));
}

#[test]
fn refuses_the_same_revision_id_for_both_sides_of_a_replacement() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let beta = key(&session, "body", "Beta");
    let (author, date) = suggesting();
    let receipt = session
        .replace_range("body", &beta, 0, &beta, 4, "New", author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let id = receipt["revisionId"].as_str().unwrap();
    let options = SessionSaveOptions {
        revision_ids: BTreeMap::from([(
            id.to_owned(),
            RevisionNumbers {
                insertion: Some(101),
                deletion: Some(101),
            },
        )]),
        ..selective_save(&source)
    };

    assert!(matches!(
        session.save_docx(&options),
        Err(SessionSaveError::Write(message))
            if message == "mapped revision id 101 is shared by multiple revisions"
    ));
}

#[test]
fn refuses_merging_a_plain_paragraph_with_a_source_insertion() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000031"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000032"><w:ins w:id="11" w:author="Source"><w:r><w:t>Tracked</w:t></w:r></w:ins></w:p>"#,
    )));
    let first = key(&session, "body", "First");
    session
        .merge_paragraphs("body", &first, None, None)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { family: ProjectionFamily::Markers, ref kind, .. } if kind == "ins"
    ));
}

#[test]
fn selective_save_refuses_shared_and_out_of_range_revision_ids() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let beta_revision = suggest_in_beta(&session);
    let beta = key(&session, "body", "Beta");
    let (author, date) = suggesting();
    let receipt = session
        .insert_text("body", &beta, 0, "New ", author, date)
        .unwrap();
    let receipt: Value = serde_json::from_str(&receipt).unwrap();
    let second_revision = receipt["revisionId"].as_str().unwrap();
    assert_ne!(beta_revision, second_revision);
    for (second, expected) in [
        (
            101,
            "mapped revision id 101 is shared by multiple revisions",
        ),
        (
            2_147_483_648,
            "mapped revision id 2147483648 exceeds the Word revision id range",
        ),
    ] {
        let mut revision_ids = revision_mapping(&beta_revision, 101);
        revision_ids.extend(revision_mapping(second_revision, second));
        let options = SessionSaveOptions {
            revision_ids,
            ..selective_save(&source)
        };
        assert!(matches!(
            session.save_docx(&options),
            Err(SessionSaveError::Write(message)) if message == expected
        ));
    }
}

#[test]
fn refuses_edits_to_source_paragraph_mark_revisions() {
    for (tag, expected) in [("ins", "pPrIns"), ("del", "pPrDel")] {
        let session = open(&package(&format!(
            r#"<w:p w14:paraId="1A000030"><w:pPr><w:rPr><w:{tag} w:id="11" w:author="Source"/></w:rPr></w:pPr><w:r><w:t>Plain</w:t></w:r></w:p>"#,
        )));
        let id = key(&session, "body", "Plain");
        session
            .insert_text("body", &id, 1, "New", None, None)
            .unwrap();
        assert!(matches!(
            refusal(&session),
            Unsupported::Paragraph { family: ProjectionFamily::Markers, ref kind, .. } if kind == expected
        ));
    }
}

#[test]
fn bulk_edits_refuse_a_tracked_mark_format_change_only_when_its_paragraph_is_edited() {
    const UNMARKED: usize = 1_999;
    const MARKED: &str = concat!(
        r#"<w:p w14:paraId="70000000"><w:pPr><w:rPr>"#,
        r#"<w:rPrChange w:id="6" w:author="Ann"><w:rPr><w:i/></w:rPr></w:rPrChange>"#,
        "</w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>",
    );
    let mut body: String = (1..=UNMARKED)
        .map(|id| format!(r#"<w:p w14:paraId="{id:08X}"><w:r><w:t>x</w:t></w:r></w:p>"#))
        .collect();
    body.push_str(MARKED);
    let session = open(&package(&body));
    session
        .toggle_mark(
            "body",
            "00000001",
            0,
            &format!("{UNMARKED:08X}"),
            1,
            r#"{"type":"bold"}"#,
            None,
            None,
        )
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains(MARKED));
    assert_eq!(
        xml.split("</w:p>").filter(|p| p.contains("<w:b/>")).count(),
        UNMARKED
    );

    session
        .insert_text("body", "70000000", 1, "y", None, None)
        .unwrap();
    assert_eq!(
        refusal(&session),
        Unsupported::Paragraph {
            family: ProjectionFamily::Markers,
            kind: "rPrChange".to_owned(),
            paragraph: UNMARKED,
        }
    );
}

fn assert_selective_divergence(session: &EditSessionCore, source: &[u8]) {
    let result = session.save_docx(&selective_save(source));
    assert!(
        matches!(&result, Err(SessionSaveError::Write(message)) if message == SELECTIVE_DIVERGENCE),
        "{result:?}"
    );
}

#[test]
fn selective_save_refuses_a_seed_without_raw_marks() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    assert!(session.prime_save_seed_states(u32::MAX, u32::MAX));
    edit_beta(&session);
    assert_selective_divergence(&session, &source);
}

#[test]
fn repro_selective_save_with_unsourced_blocks() {
    let source = package(SELECTIVE_BODY);
    let table = open(&source);
    let beta = key(&table, "body", "Beta");
    table
        .insert_table("body", &beta, 0, 1, 1, None, None)
        .unwrap();
    edit_beta(&table);

    let control = open(&source);
    control
        .create_story("body:sdt0", "Control text", "Normal", "left")
        .unwrap();
    control
        .apply_raw_ops(
            "body",
            r#"[{"op":"insertEmbed","index":6,"kind":"blockSdt","payload":{"story":"body:sdt0"}}]"#,
        )
        .unwrap();
    edit_beta(&control);

    assert_selective_divergence(&table, &source);
    assert_selective_divergence(&control, &source);
}

#[test]
fn selective_save_refuses_table_width_edit_before_selected_paragraph() {
    let source =
        package(&SELECTIVE_BODY.replacen("</w:p>", &format!("</w:p>{SELECTIVE_TABLE}"), 1));
    let session = open(&source);
    session
        .set_table_width(r#"{"story":"body","tableIndex":0}"#, 5000.0)
        .unwrap();
    let options = SessionSaveOptions {
        source_paragraphs: Some(S13SourceParagraphs {
            paragraphs: vec![S13SourceParagraph {
                path: vec![0, 2],
                block: 2,
            }],
            ..select_beta(&source)
        }),
        ..SessionSaveOptions::default()
    };
    let result = session.save_docx(&options);
    assert!(
        matches!(&result, Err(SessionSaveError::Write(message)) if message == SELECTIVE_DIVERGENCE),
        "{result:?}"
    );
}

const PERM_START: &str = concat!(
    "<w:permStart w:id='17' w:edGrp='everyone' w:ed='Ada' ",
    "w:colFirst='1' w:colLast='2' w:displacedByCustomXml='next'></w:permStart>"
);
const PERM_END: &str = "<w:permEnd w:id='17' w:displacedByCustomXml='prev'/>";

fn permission_body(before: &str, current: &str, after: &str) -> String {
    format!(
        "<w:p>{before}<w:r><w:t>Alpha</w:t></w:r></w:p><w:p>{current}</w:p><w:p><w:r><w:t>Gamma</w:t></w:r>{after}</w:p>"
    )
}

fn enclosing_permissions(text: &str) -> [String; 3] {
    let run = format!("<w:r><w:t>{text}</w:t></w:r>");
    [
        permission_body("", &format!("<w:pPr/>{PERM_START}{run}{PERM_END}"), ""),
        permission_body("", &format!("<w:pPr/>{PERM_START}{run}"), PERM_END),
        permission_body(PERM_START, &format!("<w:pPr/>{run}{PERM_END}"), ""),
    ]
}

#[test]
fn selective_save_keeps_permission_edges_and_untouched_paragraphs() {
    for body in enclosing_permissions("Beta") {
        let source = package(&body);
        let session = open(&source);
        let options = selective_save(&source);
        assert_eq!(session.save_docx(&options).unwrap().bytes, source);
        session
            .insert_text(
                "body",
                &key(&session, "body", "Beta"),
                0,
                "New ",
                None,
                None,
            )
            .unwrap();
        let saved = session.save_docx(&options).unwrap();
        let xml = document_xml(&saved.bytes);
        assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
        assert_eq!(xml.matches(PERM_START).count(), 1);
        assert_eq!(xml.matches(PERM_END).count(), 1);
        assert_eq!(xml, document_xml(&source).replace(">Beta<", ">New Beta<"));
        let reopened = open(&saved.bytes);
        assert_eq!(save(&reopened).bytes, saved.bytes);
    }
}

#[test]
fn selective_save_keeps_multiple_permission_ranges_and_surrounding_markup() {
    for content in [
        r#"<w:permStart w:id="7"/><w:permStart w:id="8"/><w:r><w:t>Beta</w:t></w:r><w:permEnd w:id="8"/><w:permEnd w:id="7"/>"#,
        r#"<w:permStart w:id="7"/><!--<w:r>--> <w:r><w:t>Beta</w:t></w:r><?x <y>?><w:permEnd w:id="7"/>"#,
    ] {
        let source = package(&permission_body("", content, ""));
        let session = open(&source);
        let beta = key(&session, "body", "Beta");
        session
            .insert_text("body", &beta, 0, "New ", None, None)
            .unwrap();
        let saved = session.save_docx(&selective_save(&source)).unwrap();
        assert_eq!(
            document_xml(&saved.bytes),
            document_xml(&source).replace(">Beta<", ">New Beta<")
        );
    }
}

#[test]
fn selective_save_keeps_a_permission_range_across_two_edited_paragraphs() {
    let source = package(&permission_body(
        PERM_START,
        &format!("<w:r><w:t>Beta</w:t></w:r>{PERM_END}"),
        "",
    ));
    let session = open(&source);
    let options = SessionSaveOptions {
        source_paragraphs: Some(S13SourceParagraphs {
            paragraphs: vec![
                S13SourceParagraph {
                    path: vec![0, 0],
                    block: 0,
                },
                S13SourceParagraph {
                    path: vec![0, 1],
                    block: 1,
                },
            ],
            ..select_beta(&source)
        }),
        ..SessionSaveOptions::default()
    };
    for text in ["Alpha", "Beta"] {
        let id = key(&session, "body", text);
        session
            .insert_text("body", &id, 0, "New ", None, None)
            .unwrap();
    }
    let saved = session.save_docx(&options).unwrap();
    assert_eq!(
        document_xml(&saved.bytes),
        document_xml(&source)
            .replace(">Alpha<", ">New Alpha<")
            .replace(">Beta<", ">New Beta<")
    );
}

#[derive(Debug, Default, PartialEq)]
struct PermissionParagraph {
    text: String,
    markers: Vec<(String, Option<String>, usize)>,
}

fn permission_paragraphs(xml: &str) -> Vec<PermissionParagraph> {
    use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};

    fn read(node: &XmlElement, paragraph: &mut PermissionParagraph) {
        match node.name.as_str() {
            "w:t" => paragraph.text.push_str(&node.text_content()),
            "w:permStart" | "w:permEnd" => paragraph.markers.push((
                node.name.clone(),
                node.attributes.get("w:id").cloned(),
                paragraph.text.chars().count(),
            )),
            _ => {
                for child in node.child_elements() {
                    read(child, paragraph);
                }
            }
        }
    }

    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let document = parse_xml(xml.as_bytes(), "word/document.xml", &mut budget).unwrap();
    let body = document.root().unwrap().child("w", "body").unwrap();
    body.children_named("w", "p")
        .map(|node| {
            let mut paragraph = PermissionParagraph::default();
            read(node, &mut paragraph);
            paragraph
        })
        .collect()
}

#[test]
fn selective_save_matches_default_permission_offsets_and_text() {
    enum Insertion {
        Plain,
        Tracked,
        Bold,
    }
    use Insertion::{Bold, Plain, Tracked};

    let text = "Beta moon";
    let end = text.len() as u32;
    for body in enclosing_permissions(text) {
        let source = package(&body);
        let options = selective_save(&source);
        for (delete, at, insert, style) in [
            (0, 0, "X", Plain),
            (0, 2, "X", Plain),
            (0, end, "X", Plain),
            (1, 0, "", Plain),
            (end, 0, "", Plain),
            (end, 0, "New", Plain),
            (5, end - 5, " Beta", Plain),
            (0, 0, "X", Tracked),
            (0, end, "X", Tracked),
            (0, 0, "X", Bold),
            (0, end, "X", Bold),
        ] {
            let session = open(&source);
            let id = key(&session, "body", text);
            if delete > 0 {
                session
                    .delete_range("body", &id, 0, &id, delete, None, None)
                    .unwrap();
            }
            if !insert.is_empty() {
                let (author, date) = match style {
                    Tracked => suggesting(),
                    _ => (None, None),
                };
                session
                    .insert_text("body", &id, at, insert, author, date)
                    .unwrap();
                if matches!(style, Bold) {
                    session
                        .toggle_mark(
                            "body",
                            &id,
                            at,
                            &id,
                            at + insert.len() as u32,
                            r#"{"type":"bold"}"#,
                            None,
                            None,
                        )
                        .unwrap();
                }
            }
            let selected = document_xml(&session.save_docx(&options).unwrap().bytes);
            let default = document_xml(&save(&session).bytes);
            let paragraphs = permission_paragraphs(&selected);
            assert_eq!(
                paragraphs,
                permission_paragraphs(&default),
                "{selected}\n{default}"
            );
            let mut expected = text[delete as usize..].to_owned();
            expected.insert_str(at as usize, insert);
            assert_eq!(paragraphs[1].text, expected);
            for xml in [&selected, &default] {
                assert_eq!(xml.matches(PERM_START).count(), 1);
                assert_eq!(xml.matches(PERM_END).count(), 1);
                match style {
                    Tracked => assert!(xml.contains("<w:ins "), "{xml}"),
                    Bold => assert!(xml.contains("<w:b/>"), "{xml}"),
                    Plain => {}
                }
            }
        }
    }
}

#[test]
fn selective_save_refuses_ambiguous_permissions_without_touching_the_session() {
    let start = r#"<w:permStart w:id="7"/>"#;
    let end = r#"<w:permEnd w:id="7"/>"#;
    let run = "<w:r><w:t>Beta</w:t></w:r>";
    let tail = r#"<w:r><w:t xml:space="preserve"> tail</w:t></w:r>"#;
    let tracked = format!(r#"<w:ins w:id="11" w:author="Source">{start}{run}{end}</w:ins>"#);
    let labeled = |label: &str, value: &str| {
        format!(
            r#"<w:r><w:t xml:space="preserve">{label} </w:t></w:r>{start}<w:r><w:t>{value}</w:t></w:r>{end}"#
        )
    };
    for (before, content, after) in [
        ("", format!("{run}{start}{tail}{end}"), ""),
        (
            "",
            format!(r#"<w:hyperlink w:anchor="x">{start}{run}{end}</w:hyperlink>"#),
            "",
        ),
        ("", format!("<w:permStart/>{run}{end}"), ""),
        (
            "",
            format!(r#"{start}<w:pPr><w:jc w:val="center"/></w:pPr>{run}{end}"#),
            "",
        ),
        (start, format!("{end}{run}"), ""),
        ("", format!("{run}{start}"), end),
        (
            "",
            format!(r#"<w:proofErr w:type="spellStart"/>{start}{run}{end}"#),
            "",
        ),
        (
            "",
            format!(r#"{start}{run}{end}<w:proofErr w:type="spellEnd"/>"#),
            "",
        ),
        ("", format!("{start}{run}{end}{tail}"), ""),
        ("", format!("{PERM_START}{tracked}{PERM_END}"), ""),
        ("", tracked, ""),
        ("", labeled("Please note:", "ok"), ""),
        ("", labeled("Name:", "Smith"), ""),
    ] {
        let body = permission_body(before, &content, after);
        let source = package(&body);
        let session = open(&source);
        let options = selective_save(&source);
        assert_eq!(session.save_docx(&options).unwrap().bytes, source);
        let mut text = permission_paragraphs(&document_xml(&source))[1]
            .text
            .clone();
        let id = key(&session, "body", &text);
        if content.starts_with("<w:hyperlink") {
            session
                .set_hyperlink("body", &id, 0, &id, 4, "null", None, None)
                .unwrap();
        } else if content.contains("<w:ins ") {
            session.accept_change(&change_range(&id, 0, 4)).unwrap();
        }
        let at = text.find(": ").map_or(1, |colon| colon + 3);
        session
            .insert_text("body", &id, at as u32, "x", None, None)
            .unwrap();
        text.insert(at, 'x');
        for _ in 0..2 {
            match session.save_docx(&options) {
                Err(SessionSaveError::Write(message)) => {
                    assert!(message.contains("w:perm"), "{content}: {message}");
                }
                other => panic!("expected a permission error for {content}, got {other:?}"),
            }
        }
        let xml = document_xml(&save(&session).bytes);
        assert_eq!(permission_paragraphs(&xml)[1].text, text, "{xml}");
        for marker in [start, end, "<w:permStart/>", PERM_START, PERM_END] {
            assert_eq!(
                xml.matches(marker).count(),
                body.matches(marker).count(),
                "{xml}"
            );
        }
    }
}

#[test]
fn selective_save_refuses_a_paragraph_that_holds_only_permission_markers() {
    let content = format!("{PERM_START}{PERM_END}");
    let source = package(&permission_body("", &content, ""));
    let session = open(&source);
    let options = selective_save(&source);
    assert_eq!(session.save_docx(&options).unwrap().bytes, source);
    let paragraphs: Value = serde_json::from_str(&session.paragraphs("body").unwrap()).unwrap();
    assert_eq!(paragraphs[1]["text"], "");
    let id = paragraphs[1]["paraId"].as_str().unwrap();
    session.insert_text("body", id, 0, "x", None, None).unwrap();
    for _ in 0..2 {
        match session.save_docx(&options) {
            Err(SessionSaveError::Write(message)) => {
                assert!(message.contains("w:perm"), "{message}");
            }
            other => panic!("expected a permission error, got {other:?}"),
        }
    }
    let xml = document_xml(&save(&session).bytes);
    assert_eq!(permission_paragraphs(&xml)[1].text, "x", "{xml}");
    assert_eq!(xml.matches(PERM_START).count(), 1, "{xml}");
    assert_eq!(xml.matches(PERM_END).count(), 1, "{xml}");
}

#[test]
fn enclosing_permissions_preserve_the_selected_save_policy_for_bookmarks() {
    let bookmarked = r#"<w:bookmarkStart w:id="9" w:name="mark"/><w:r><w:t>Beta</w:t></w:r><w:bookmarkEnd w:id="9"/>"#;
    for content in [bookmarked, &format!("{PERM_START}{bookmarked}{PERM_END}")] {
        let source = package(&permission_body("", content, ""));
        let session = open(&source);
        edit_beta(&session);
        assert_selective_divergence(&session, &source);

        let session = open(&source);
        let beta = key(&session, "body", "Beta");
        session
            .insert_text("body", &beta, 4, " revised", None, None)
            .unwrap();
        let result = session.save_docx(&selective_save(&source));
        assert!(
            matches!(
                &result,
                Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                    family: ProjectionFamily::Markers,
                    kind,
                    paragraph: 1,
                })) if kind == "bookmarks"
            ),
            "{result:?}"
        );
    }
}

#[test]
fn selective_save_refuses_selected_paragraph_properties() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let beta = key(&session, "body", "Beta");
    session
        .set_paragraph_attr(&beta, "alignment", r#""center""#)
        .unwrap();
    edit_beta(&session);
    assert_selective_divergence(&session, &source);
}

#[test]
fn selective_save_refuses_a_bold_tab() {
    let source =
        package(&SELECTIVE_BODY.replace("<w:t>Beta</w:t>", "<w:t>A</w:t><w:tab/><w:t>B</w:t>"));
    let session = open(&source);
    let paragraph = key(&session, "body", "A\tB");
    session
        .toggle_mark(
            "body",
            &paragraph,
            1,
            &paragraph,
            2,
            r#"{"type":"bold"}"#,
            None,
            None,
        )
        .unwrap();

    let result = session.save_docx(&selective_save(&source));
    assert!(
        matches!(
            &result,
            Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: ProjectionFamily::Fields,
                kind,
                paragraph: 1,
            })) if kind == "unsourcedTab"
        ),
        "{result:?}"
    );
}

#[test]
fn selective_save_refuses_removed_source_containers() {
    for container in [SELECTIVE_TABLE, SELECTIVE_CONTROL] {
        let source = package(&format!("{SELECTIVE_BODY}{container}"));
        let session = open(&source);
        session
            .apply_raw_ops("body", r#"[{"op":"delete","index":11,"len":1}]"#)
            .unwrap();
        edit_beta(&session);
        assert_selective_divergence(&session, &source);
    }
}

#[test]
fn selective_save_refuses_unselected_story_edits() {
    let source = package(&format!("{SELECTIVE_BODY}{SELECTIVE_TABLE}"));
    for (story, prefix) in [
        ("body", "Alpha"),
        ("hf:rIdHeader", "Header"),
        ("body:t0:r0c0", "Cell"),
    ] {
        let session = open(&source);
        let paragraph = key(&session, story, prefix);
        session
            .insert_text(story, &paragraph, 0, "New ", None, None)
            .unwrap();
        edit_beta(&session);
        assert_selective_divergence(&session, &source);
    }
}

#[test]
fn selective_save_refuses_an_unsourced_mark_in_an_unselected_paragraph() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    session
        .apply_raw_ops(
            "body",
            r#"[{"op":"setRawMark","id":"new","at":1,"assoc":"after","ordinal":0,"xml":"<w:proofErr w:type=\"spellStart\"/>"}]"#,
        )
        .unwrap();
    edit_beta(&session);
    assert_selective_divergence(&session, &source);
}

#[test]
fn selective_save_refuses_unsourced_opaque_blocks() {
    let source = package(SELECTIVE_BODY);
    for index in [0, 11] {
        let session = open(&source);
        let ops = serde_json::json!([{
            "op": "insertEmbed",
            "index": index,
            "kind": "opaque",
            "payload": {"blob": {"type": "pageBreak"}},
        }]);
        session.apply_raw_ops("body", &ops.to_string()).unwrap();
        edit_beta(&session);
        assert_selective_divergence(&session, &source);
    }

    let source = package(&format!("{SELECTIVE_BODY}{SELECTIVE_CONTROL}"));
    let session = open(&source);
    session
        .apply_raw_ops(
            "body",
            r#"[{"op":"insertEmbed","index":11,"kind":"opaque","payload":{"blob":{"type":"blockSdt"}}}]"#,
        )
        .unwrap();
    edit_beta(&session);
    assert_selective_divergence(&session, &source);
}

#[test]
fn repro_selective_save_with_section_margins() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    assert!(
        session
            .set_section_margins("final", r#"{"marginLeft":2880}"#)
            .unwrap()
    );
    edit_beta(&session);

    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Unsupported(Unsupported::Sections))
    ));
}

#[test]
fn repro_selective_save_with_package_metadata() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let metadata = r#"{"body":{"finalSectionProperties":{"marginLeft":2880}}}"#;
    assert!(session.set_part_metadata(metadata, "[]").unwrap());
    assert_eq!(session.part_metadata_json(), metadata);
    edit_beta(&session);

    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Unsupported(Unsupported::PackageMetadata))
    ));
}

#[test]
fn repro_selective_save_with_created_list() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let alpha = key(&session, "body", "Alpha");
    let attrs = session
        .ensure_list_definition("body", &alpha, "bullet")
        .unwrap();
    let attrs: BTreeMap<String, Value> = serde_json::from_str(&attrs).unwrap();
    for (name, value) in attrs {
        session
            .set_paragraph_attr(&alpha, &name, &value.to_string())
            .unwrap();
    }
    assert_ne!(session.list_definition_keys_in_use_json(), "[]");
    edit_beta(&session);

    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Unsupported(Unsupported::CreatedLists))
    ));
}

#[test]
fn repro_selective_save_with_header_comment() {
    let source = package(SELECTIVE_BODY);
    let session = open(&source);
    let header = session
        .story_ids()
        .into_iter()
        .find(|id| id.starts_with("hf:"))
        .unwrap();
    let paragraph = key(&session, &header, "Header");
    let range = serde_json::json!([{
        "story": header,
        "startPara": paragraph,
        "startOffset": 0,
        "endPara": paragraph,
        "endOffset": 6,
    }]);
    session
        .add_comment(&range.to_string(), REVIEWER, DATE, r#""Header note""#)
        .unwrap();
    edit_beta(&session);

    assert!(matches!(
        session.save_docx(&selective_save(&source)),
        Err(SessionSaveError::Unsupported(Unsupported::Comments))
    ));
}

#[test]
fn refuses_suggested_merge_over_a_source_paragraph_mark_deletion() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:pPr><w:rPr><w:del w:id="11" w:author="Source"/></w:rPr></w:pPr><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000031"><w:r><w:t>Second</w:t></w:r></w:p>"#,
    )));
    let first = key(&session, "body", "First");
    let (author, date) = suggesting();
    session
        .merge_paragraphs("body", &first, author, date)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { family: ProjectionFamily::Markers, ref kind, .. } if kind == "pPrDel"
    ));
}

#[test]
fn removes_a_whole_paragraph_with_a_nonrewritable_source_insertion() {
    let session = open(&package(concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>First</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000031"><w:ins w:id="11" w:author="Source" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>Tracked</w:t></w:r></w:ins></w:p>"#,
        r#"<w:p w14:paraId="1A000032"><w:r><w:t>Last</w:t></w:r></w:p>"#,
    )));
    let tracked = key(&session, "body", "Tracked");
    let last = key(&session, "body", "Last");
    session
        .delete_range("body", &tracked, 0, &last, 0, None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(
        !xml.contains("Tracked") && !xml.contains("<w:ins "),
        "{xml}"
    );
    assert!(xml.contains("First") && xml.contains("Last"), "{xml}");
}

#[test]
fn typing_in_the_body_ignores_an_unclosed_text_box_field() {
    let text_box = concat!(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Anchor</w:t></w:r><w:r>"#,
        r#"<w:pict><v:shape style="width:72pt;height:36pt"><v:textbox><w:txbxContent>"#,
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:p>"#,
        r#"</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>"#,
    );
    let session = open(&package(&format!(
        r#"{text_box}<w:p w14:paraId="1A000031"><w:r><w:t>Plain</w:t></w:r></w:p>"#
    )));
    let id = key(&session, "body", "Plain");
    session
        .insert_text("body", &id, 1, "New", None, None)
        .unwrap();
    let xml = document_xml(&save(&session).bytes);
    assert!(xml.contains("PNewlain") && xml.contains(text_box), "{xml}");
}

#[test]
fn suggested_insertion_saves_with_an_empty_header_part() {
    let mut source = parts(&package(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
    ));
    source.get_mut("word/header1.xml").unwrap().clear();
    let source = ooxml_opc::rezip_parts(&source.into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    let id = key(&session, "body", "Plain");
    let (author, date) = suggesting();
    session
        .insert_text("body", &id, 1, "New", author, date)
        .unwrap();
    let saved = save(&session);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 1)]);
    assert!(parts(&saved.bytes)["word/header1.xml"].is_empty());
}

#[test]
fn suggested_insertion_reserves_decoded_section_revision_ids() {
    let paragraph = r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r></w:p>"#;
    let change = |id| {
        format!(r#"<w:sectPrChange w:id="{id}" w:author="Source"><w:sectPr/></w:sectPrChange>"#)
    };
    for (changes, expected) in [
        (change("&#49;"), 2),
        (format!("{}{}", change("&#49;"), change(" 2 ")), 3),
        (change("&#x20;+&#x31;&#9;"), 2),
    ] {
        let mut source = parts(&package(paragraph));
        let xml = source.get_mut("word/document.xml").unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replacen("</w:sectPr>", &format!("{changes}</w:sectPr>"), 1)
            .into_bytes();
        let source = ooxml_opc::rezip_parts(&source.into_iter().collect::<Vec<_>>()).unwrap();
        let session = open(&source);
        let id = key(&session, "body", "Plain");
        let (author, date) = suggesting();
        session
            .insert_text("body", &id, 1, "New", author, date)
            .unwrap();
        assert_eq!(revision_ids(&save(&session).bytes), [("<w:ins ", expected)]);
    }
}

#[test]
fn suggested_insertion_reserves_utf16_header_ids_and_ignores_binary_parts() {
    let mut source = parts(&package(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
    ));
    let header = format!(
        r#"<?xml version="1.0" encoding="UTF-16"?><w:hdr {NS}><w:p><w:ins w:id="1" w:author="Source"><w:r><w:t>Header</w:t></w:r></w:ins></w:p></w:hdr>"#
    );
    let header = [0xff, 0xfe]
        .into_iter()
        .chain(header.encode_utf16().flat_map(u16::to_le_bytes))
        .collect::<Vec<_>>();
    let binary = b"\xff\xfew:id=\"99\"";
    source.insert("word/header2.xml".to_owned(), header.clone());
    source.insert("word/media/opaque.bin".to_owned(), binary.to_vec());
    let source = ooxml_opc::rezip_parts(&source.into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    let id = key(&session, "body", "Plain");
    let (author, date) = suggesting();
    session
        .insert_text("body", &id, 1, "New", author, date)
        .unwrap();
    let saved = save(&session);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 2)]);
    let saved = parts(&saved.bytes);
    assert_eq!(saved["word/header2.xml"], header);
    assert_eq!(saved["word/media/opaque.bin"].as_slice(), binary);
}

#[test]
fn native_save_skips_ids_only_the_byte_scan_sees_unlike_the_typescript_save() {
    let mut source = parts(&package(
        r#"<w:p w14:paraId="1A000030"><w:r><w:t>Plain</w:t></w:r></w:p>"#,
    ));
    source.insert(
        "word/styles.xml".to_owned(),
        format!(r#"<w:styles {NS}><!-- w:id="40" --></w:styles>"#).into_bytes(),
    );
    let source = ooxml_opc::rezip_parts(&source.into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    let id = key(&session, "body", "Plain");
    let (author, date) = suggesting();
    session
        .insert_text("body", &id, 1, "New", author, date)
        .unwrap();
    let saved = save(&session);
    assert_eq!(revision_ids(&saved.bytes), [("<w:ins ", 41)]);
}

#[test]
fn repro_m3_preserves_source_insertion_date_utc_when_typing_beside_it() {
    let source = r#"<w:p w14:paraId="1A000030"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w16du:dateUtc="2026-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins></w:p>"#;
    let (session, zeta) = tracked_session(&package(source));
    session
        .insert_text("body", &zeta, 0, "New ", None, None)
        .unwrap();

    match session.save_docx(&SessionSaveOptions::default()) {
        Ok(saved) => {
            let xml = document_xml(&saved.bytes);
            assert!(xml.contains("New Zeta "), "{xml}");
            let insertion = xml.split_once("<w:ins ").unwrap().1;
            let (attributes, _) = insertion.split_once('>').unwrap();
            assert!(
                attributes.contains(r#"w16du:dateUtc="2026-01-01T00:00:00Z""#),
                "{xml}"
            );
        }
        Err(SessionSaveError::Unsupported(_)) => {}
        Err(other) => panic!("unexpected save failure: {other:?}"),
    }
}

#[test]
fn repro_m7_reserves_bookmark_id_in_untouched_tracked_paragraph() {
    let marked = r#"<w:p w14:paraId="1A000031"><w:bookmarkStart w:id="1"/><w:r><w:t>A</w:t></w:r><w:r><w:t>B</w:t></w:r><w:ins w:id="0" w:author="S"><w:r><w:t>C</w:t></w:r></w:ins><w:bookmarkEnd w:id="1"/></w:p>"#;
    let plain = r#"<w:p w14:paraId="1A000032"><w:r><w:t>Plain</w:t></w:r></w:p>"#;
    let session = open(&package(&format!("{marked}{plain}")));
    let id = key(&session, "body", "Plain");
    let (author, date) = suggesting();
    session
        .insert_text("body", &id, 0, "New ", author, date)
        .unwrap();
    let saved = save(&session);
    let xml = document_xml(&saved.bytes);

    assert!(xml.contains(marked), "{xml}");
    let ids = revision_ids(&saved.bytes);
    let [("<w:ins ", 0), ("<w:ins ", new)] = ids[..] else {
        panic!("expected the source and suggested insertions: {ids:?}")
    };
    assert!(new > 1, "{xml}");
}

#[test]
fn repro_m12_native_save_assigns_split_and_merge_paragraph_mark_ids() {
    let source = package(&format!(
        concat!(
            r#"<w:p w14:paraId="1A000031"><w:r><w:t>First</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="1A000032"><w:r><w:t>Second</w:t></w:r></w:p>{}"#,
        ),
        TRACKED
    ));
    for (split, tag) in [(true, "w:ins"), (false, "w:del")] {
        let session = open(&source);
        let first = key(&session, "body", "First");
        let (author, date) = suggesting();
        if split {
            session
                .split_paragraph("body", &first, 2, author, date)
                .unwrap();
        } else {
            session
                .merge_paragraphs("body", &first, author, date)
                .unwrap();
        }
        let xml = document_xml(&save(&session).bytes);
        let limits = docx_parse::ParseLimits::default();
        let saved = docx_parse::xml::parse_xml(
            xml.as_bytes(),
            "word/document.xml",
            &mut docx_parse::xml::ParseBudget::new(&limits),
        )
        .unwrap();
        let paragraph_mark = saved
            .root()
            .and_then(|root| root.child_by_full_name("w:body"))
            .and_then(|body| body.child_by_full_name("w:p"))
            .and_then(|paragraph| paragraph.child_by_full_name("w:pPr"))
            .and_then(|properties| properties.child_by_full_name("w:rPr"))
            .and_then(|run| run.child_by_full_name(tag))
            .unwrap_or_else(|| panic!("missing {tag} paragraph mark: {xml}"));
        assert_eq!(paragraph_mark.attribute(Some("w"), "id"), Some("13"));
        assert_eq!(
            paragraph_mark.attribute(Some("w"), "author"),
            Some(REVIEWER)
        );
    }
}

#[test]
fn repro_m12_native_save_refuses_deleting_another_authors_insertion() {
    let (session, zeta) = tracked_session(&package(TRACKED));
    let (author, date) = suggesting();
    session
        .delete_range("body", &zeta, 5, &zeta, 10, author, date)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "ins"
    ));
}

#[test]
fn selective_save_preserves_existing_header_and_unanchored_comments() {
    for anchored in [false, true] {
        let mut expected = parts(&package(SELECTIVE_BODY));
        expected.insert(
            "word/comments.xml".to_owned(),
            format!(r#"<w:comments {NS}><w:comment w:id="7" w:author="Source"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#).into_bytes(),
        );
        let types = expected.get_mut("[Content_Types].xml").unwrap();
        *types = std::str::from_utf8(types)
            .unwrap()
            .replace(
                "</Types>",
                r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#,
            )
            .into_bytes();
        let rels = expected.get_mut("word/_rels/document.xml.rels").unwrap();
        *rels = std::str::from_utf8(rels)
            .unwrap()
            .replace(
                "</Relationships>",
                r#"<Relationship Id="rIdComments" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#,
            )
            .into_bytes();
        if anchored {
            let header = expected.get_mut("word/header1.xml").unwrap();
            *header = std::str::from_utf8(header)
                .unwrap()
                .replace(
                    "<w:r><w:t>Header text</w:t></w:r>",
                    r#"<w:commentRangeStart w:id="7"/><w:r><w:t>Header text</w:t></w:r><w:commentRangeEnd w:id="7"/><w:r><w:commentReference w:id="7"/></w:r>"#,
                )
                .into_bytes();
        }
        let source =
            ooxml_opc::rezip_parts(&expected.clone().into_iter().collect::<Vec<_>>()).unwrap();
        let session = open(&source);
        edit_beta(&session);

        let saved = session.save_docx(&selective_save(&source)).unwrap();
        expected.insert(
            "word/document.xml".to_owned(),
            document_xml(&source)
                .replace(">Beta</w:t>", ">Beta revised</w:t>")
                .into_bytes(),
        );
        assert_eq!(parts(&saved.bytes), expected);

        if anchored {
            session
                .update_comment_metadata_json("7", r#"{"author":"Revised"}"#)
                .unwrap();
            assert!(matches!(
                session.save_docx(&selective_save(&source)),
                Err(SessionSaveError::Unsupported(Unsupported::Comments))
            ));
        }
    }
}

#[test]
fn repro_unedited_save_validates_options() {
    let source = package(SELECTIVE_BODY);
    let mut wrong_digest = selective_save(&source);
    wrong_digest.source_paragraphs.as_mut().unwrap().part_sha256 = "0".repeat(64);
    let mut wrong_block = selective_save(&source);
    wrong_block.source_paragraphs.as_mut().unwrap().paragraphs[0].block = 99;
    let bad_seed = SessionSaveOptions {
        seed: Some("bad".to_owned()),
        ..selective_save(&source)
    };
    let bad_now = SessionSaveOptions {
        now: "bad".to_owned(),
        ..selective_save(&source)
    };
    let accepted: Vec<_> = [
        ("source digest", wrong_digest),
        ("source block", wrong_block),
        ("seed", bad_seed),
        ("now", bad_now),
    ]
    .into_iter()
    .filter_map(|(name, options)| open(&source).save_docx(&options).is_ok().then_some(name))
    .collect();
    assert!(
        accepted.is_empty(),
        "accepted invalid options: {accepted:?}"
    );
}

const INLINE_PICTURE: &str = concat!(
    r#"<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="9" name="Image"/>"#,
    r#"<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
    r#"<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
    r#"<pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic>"#,
    r#"</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#,
);

fn inline_picture_fixture(word: &str) -> Vec<u8> {
    picture_package(&format!("<w:r><w:t>{word}</w:t></w:r>{INLINE_PICTURE}"))
}

fn picture_package(content: &str) -> Vec<u8> {
    let source = package(&format!(r#"<w:p w14:paraId="1A000031">{content}</w:p>"#));
    let mut image_parts = parts(&source);
    for (path, closing, entry) in [
        (
            "[Content_Types].xml",
            "</Types>",
            r#"<Default Extension="png" ContentType="image/png"/>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            "</Relationships>",
            concat!(
                r#"<Relationship Id="rIdImage" Type="http://schemas.openxmlformats.org/"#,
                r#"officeDocument/2006/relationships/image" Target="media/image.png"/>"#
            ),
        ),
    ] {
        let xml = String::from_utf8(image_parts.remove(path).unwrap()).unwrap();
        image_parts.insert(
            path.to_owned(),
            xml.replace(closing, &format!("{entry}{closing}"))
                .into_bytes(),
        );
    }
    image_parts.insert(
        "word/media/image.png".to_owned(),
        b"\x89PNG\r\n\x1a\n\0\0\0\rIHDR\0\0\0\x01\0\0\0\x01\x08\x04\0\0\0\xb5\x1c\x0c\x02\0\0\0\x0bIDAT\x78\xda\x63\x64\xf8\x0f\0\x01\x05\x01\x01\x27\x18\xe3\x66\0\0\0\0IEND\xae\x42\x60\x82".to_vec(),
    );
    ooxml_opc::rezip_parts(&image_parts.into_iter().collect::<Vec<_>>()).unwrap()
}

#[test]
fn native_insert_inside_text_before_an_image_keeps_the_picture() {
    let source = inline_picture_fixture("Oryx");
    let session = open(&source);
    let id = key(&session, "body", "Oryx");
    session
        .insert_text("body", &id, 1, "Amber ", None, None)
        .unwrap();
    let saved = save(&session);
    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    assert_eq!(
        document_xml(&saved.bytes).replacen("Amber ", "", 1),
        document_xml(&source)
    );
}

#[test]
fn inserting_double_spaces_before_a_picture_preserves_the_run() {
    let source = inline_picture_fixture("Oryx");
    let session = open(&source);
    let id = key(&session, "body", "Oryx");
    session
        .insert_text("body", &id, 1, "Amber  ", None, None)
        .unwrap();
    assert_eq!(
        document_xml(&save(&session).bytes),
        document_xml(&source).replace("Oryx", "OAmber  ryx")
    );
}

#[test]
fn typing_after_a_picture_keeps_main_formatting() {
    let source = inline_picture_fixture("Oryx");
    for (prefix, at) in [("", 5), ("</w:p><w:p>", 6)] {
        let mut files = parts(&source);
        let xml = document_xml(&source)
            .replace("<w:r><w:drawing>", &format!("{prefix}<w:r><w:drawing>"))
            .replace(
                "</w:drawing></w:r>",
                "</w:drawing></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>Gold</w:t></w:r>",
            );
        files.insert("word/document.xml".to_owned(), xml.into_bytes());
        let bytes = ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap();
        for replace in [false, true] {
            let doc = EditingDoc::new(1);
            seed_from_docx(&doc, &bytes).unwrap();
            let ctx = EditCtx::local("", "");
            if replace {
                doc.replace_range(&ctx, docx_edit::StoryRange::new("body", at, at), "Amber")
                    .unwrap();
            } else {
                doc.insert_text(
                    &ctx,
                    Position::new("body", at),
                    "Amber",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            }
            let runs = doc.story_segments("body").unwrap();
            let inserted = runs
                .iter()
                .find(|r| {
                    matches!(&r.content, docx_edit::SegmentContent::Text(t) if t.contains("Amber"))
                })
                .unwrap();
            assert!(
                !inserted.attributes.contains_key("bold"),
                "at={at} replace={replace}"
            );
        }
    }
}

#[test]
fn inserting_text_after_a_picture_keeps_the_leading_space_and_image() {
    let source = inline_picture_fixture("Silver");
    let mut files = parts(&source);
    let path = "word/document.xml";
    let xml = document_xml(&source)
        .replace("<w:r><w:t>Silver</w:t></w:r>", "")
        .replace(
            "</w:drawing></w:r>",
            r#"</w:drawing></w:r><w:r><w:t xml:space="preserve"> Silver</w:t></w:r>"#,
        );
    files.insert(path.to_owned(), xml.clone().into_bytes());
    let source = ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    let id = key(&session, "body", " Silver");
    session
        .insert_text("body", &id, 1, "Amber ", None, None)
        .unwrap();
    let saved = save(&session);
    assert_eq!(saved.report.changed_parts, [path]);
    assert_eq!(
        document_xml(&saved.bytes),
        xml.replace("> Silver<", ">Amber  Silver<")
    );
    assert_eq!(
        parts(&saved.bytes)["word/media/image.png"],
        parts(&source)["word/media/image.png"]
    );
    assert_eq!(save(&open(&saved.bytes)).bytes, saved.bytes);
}

#[test]
fn repro_m12_native_save_refuses_suggested_inline_image_deletion() {
    let source = inline_picture_fixture("A");
    let session = open(&source);
    let id = key(&session, "body", "A");
    let spans: Value = serde_json::from_str(&session.paragraph_spans("body").unwrap()).unwrap();
    assert_eq!(spans[0]["length"], 2);
    let (author, date) = suggesting();
    session
        .delete_range("body", &id, 1, &id, 2, author, date)
        .unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { ref kind, .. } if kind == "image" || kind == "del"
    ));
}

const INLINE_CONTROL: &str = concat!(
    r#"<w:sdt><w:sdtPr><w:alias w:val="Silver"/><w:id w:val="9"/><w:text/></w:sdtPr>"#,
    "<w:sdtContent><w:r><w:t>Violet</w:t></w:r></w:sdtContent></w:sdt>"
);
const BINDING: &str = concat!(
    r#"<w:dataBinding w:xpath="/test" "#,
    r#"w:storeItemID="{00000000-0000-0000-0000-000000000001}"/>"#
);
const ADJACENT_TEXT: &str = "<w:r><w:t xml:space='preserve'>Oryx</w:t></w:r>";

fn inline_request(
    source: &[u8],
    atom: &str,
    edit: impl FnOnce(&EditingDoc, &EditCtx),
) -> S13SaveRequest {
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, source).unwrap();
    edit(&doc, &EditCtx::local(REVIEWER, DATE));
    let options = SessionSaveOptions::default();
    assert!(matches!(
        doc.save_docx_request(&options),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == atom
    ));

    projected_request(&doc, doc.paragraph_save_plan())
}

fn projected_request(doc: &EditingDoc, plan: docx_edit::ParagraphSavePlan) -> S13SaveRequest {
    let options = SessionSaveOptions::default();
    let projected = doc.project_document(&Default::default()).unwrap();
    let pkg = projected.document.package;
    let mut request: S13SaveRequest = serde_json::from_value(serde_json::json!({
        "determinism": {"seed": "0".repeat(64), "now": options.now},
        "document": {
            "content": pkg.document.content,
            "finalSectionProperties": pkg.document.final_section_properties
        },
        "headerEntries": pkg.header_entries.unwrap_or_default(),
        "footnotes": pkg.footnotes.unwrap_or_default(),
        "footnoteSeparators": pkg.footnote_separators.unwrap_or_default(),
        "relationshipEntries": pkg.relationship_entries,
        "options": {"updateModifiedDate": false}
    }))
    .unwrap();
    request.paragraph_ids = Some(plan.into());
    request
}

fn assert_legacy_rewrite(
    source: &[u8],
    mut request: S13SaveRequest,
    code: PatchErrorCode,
    detail: &str,
) -> String {
    let saved = document_xml(&write_docx_s13(request.clone(), source).unwrap());
    let body = request
        .paragraph_ids
        .as_mut()
        .unwrap()
        .spliced_parts
        .iter_mut()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    let expected = LegacyParagraphV1 {
        ordinal: 0,
        code,
        detail: detail.to_owned(),
        front: None,
    };
    let patches = std::mem::take(&mut body.paragraph_patches);
    let reasons = std::mem::replace(&mut body.legacy_paragraphs, vec![expected.clone()]);
    let legacy = write_docx_s13(request, source).unwrap();
    assert_eq!(saved, document_xml(&legacy));
    assert!(patches.is_empty());
    assert_eq!(reasons, [expected]);
    saved
}

fn control_package(content: &str) -> Vec<u8> {
    package(&format!(r#"<w:p w14:paraId="1A000001">{content}</w:p>"#))
}

fn body_splice(plan: &docx_edit::ParagraphSavePlan) -> &docx_edit::SplicedPart {
    plan.spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap()
}

fn assert_control_rewrite(content: &str, edit: impl FnOnce(&EditingDoc, &EditCtx)) {
    let source = control_package(content);
    let request = inline_request(&source, "sdt", edit);
    assert_legacy_rewrite(
        &source,
        request,
        PatchErrorCode::UnsupportedStructure,
        "sdt: atom sdt",
    );
}

#[test]
fn replacement_beside_control_rewrites_paragraph() {
    assert_control_rewrite(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"), |doc, ctx| {
        doc.replace_range(ctx, StoryRange::new("body", 1, 2), "X")
            .unwrap();
    });
}

#[test]
fn deletion_beside_control_rewrites_paragraph() {
    assert_control_rewrite(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"), |doc, ctx| {
        doc.delete_range(ctx, StoryRange::new("body", 1, 2))
            .unwrap();
    });
}

#[test]
fn two_insertions_beside_control_rewrite_paragraph() {
    assert_control_rewrite(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"), |doc, ctx| {
        for (at, text) in [(3, "Z"), (1, "X")] {
            doc.insert_text(ctx, Position::new("body", at), text, FormatPolicy::Inherit)
                .unwrap();
        }
    });
}

#[test]
fn bold_beside_control_rewrites_paragraph() {
    assert_control_rewrite(&format!("{INLINE_CONTROL}{ADJACENT_TEXT}"), |doc, ctx| {
        let bold = InlineFormatDelta {
            bold: Patch::Set(true),
            ..Default::default()
        };
        doc.format_range(ctx, StoryRange::new("body", 2, 3), &bold)
            .unwrap();
    });
}

fn insert_in_text(doc: &EditingDoc, ctx: &EditCtx) {
    doc.insert_text(ctx, Position::new("body", 1), "X", FormatPolicy::Inherit)
        .unwrap();
}

#[test]
fn deleting_break_beside_control_preserves_other_paragraphs() {
    let untouched =
        r#"<w:p w14:paraId="1A000002"><w:r w:rsidR="00000042"><w:t>Keep</w:t></w:r></w:p>"#;
    let source = package(&format!(
        "<w:p w14:paraId=\"1A000001\">{INLINE_CONTROL}<w:r><w:t>AB</w:t>\
         <w:br/><w:t>CD</w:t></w:r></w:p>{untouched}"
    ));
    let request = inline_request(&source, "sdt", |doc, ctx| {
        doc.delete_range(ctx, StoryRange::new("body", 3, 4))
            .unwrap();
    });
    let saved = assert_legacy_rewrite(
        &source,
        request,
        PatchErrorCode::UnsupportedStructure,
        "sdt: atom sdt",
    );
    assert!(saved.contains(untouched));
}

/// What a save writes of the lines of a body: their words, and `#` for a page break.
fn lines_with_breaks(xml: &str) -> String {
    let lines = xml.split("</w:p>").filter(|line| line.contains("<w:p "));
    let shown = lines.map(|line| {
        let parts = line
            .split('<')
            .filter_map(|part| match part.split_once('>')? {
                (tag, text) if tag == "w:t" || tag.starts_with("w:t ") => Some(text.to_owned()),
                (tag, _) if tag.starts_with("w:br ") && tag.contains("page") => {
                    Some("#".to_owned())
                }
                _ => None,
            });
        parts.collect::<String>()
    });
    shown.collect::<Vec<_>>().join("|")
}

#[test]
fn a_page_break_stays_in_its_line_when_one_is_put_behind_it() {
    let source = package(concat!(
        r#"<w:p w14:paraId="1A000001"><w:r><w:t>OK</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>"#,
        r#"<w:p w14:paraId="1A000002"><w:r><w:t>Next</w:t></w:r></w:p>"#,
    ));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    let peer = EditingDoc::new(2);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    peer.retain_source_docx(source.clone());
    for doc in [doc, peer] {
        let ctx = EditCtx::local(REVIEWER, DATE);
        doc.split_paragraph(&ctx, Position::new("body", 2), None)
            .unwrap();
        let saved = doc.save_docx().unwrap();
        assert_eq!(lines_with_breaks(&document_xml(&saved.bytes)), "OK#||Next");
    }
}

const PERMISSION_RANGE: &str = concat!(
    r#"<w:r><w:t>a</w:t></w:r><w:permStart w:id="7" w:edGrp="everyone"/>"#,
    r#"<w:r><w:t>aa</w:t></w:r><w:permEnd w:id="7"/>"#,
);

#[test]
fn repeated_text_inside_permission_range_keeps_control_refusal() {
    let content = format!("{INLINE_CONTROL}{PERMISSION_RANGE}");
    assert_control_rewrite(&content, |doc, ctx| {
        doc.insert_text(ctx, Position::new("body", 3), "a", FormatPolicy::Inherit)
            .unwrap();
    });
}

#[test]
fn insertions_across_a_permission_boundary_keep_control_refusal() {
    let content = format!("{INLINE_CONTROL}{PERMISSION_RANGE}");
    assert_control_rewrite(&content, |doc, ctx| {
        doc.insert_text(ctx, Position::new("body", 3), "a", FormatPolicy::Inherit)
            .unwrap();
        insert_in_text(doc, ctx);
        assert!(matches!(
            doc.save_docx(),
            Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == "sdt"
        ));
    });
}

#[test]
fn permission_markers_keep_picture_refusal_even_with_a_text_patch() {
    let source = picture_package(&format!(
        "{PERM_START}{ADJACENT_TEXT}{PERM_END}{INLINE_PICTURE}"
    ));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
    let plan = doc.paragraph_save_plan();
    assert_eq!(body_splice(&plan).paragraph_patches.len(), 1);
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == "image"
    ));
}

#[test]
fn cdata_end_beside_an_inline_atom_never_corrupts_text() {
    for (kind, at) in [("sdt", 1), ("image", 2)] {
        for (text, escaped) in [("A>B", false), ("A&gt;B", true)] {
            let run = format!("<w:r><w:t>{text}</w:t></w:r>");
            let source = if kind == "sdt" {
                control_package(&format!("{run}{INLINE_CONTROL}"))
            } else {
                picture_package(&format!("{INLINE_PICTURE}{run}"))
            };
            let session = open(&source);
            let id = key(&session, "body", "A");
            session
                .insert_text("body", &id, at, "]]", None, None)
                .unwrap();
            if escaped {
                let saved = save(&session);
                assert_eq!(
                    document_xml(&saved.bytes),
                    document_xml(&source).replace("A&gt;", "A]]&gt;")
                );
                key(&open(&saved.bytes), "body", "A]]>B");
            } else {
                assert!(matches!(
                    refusal(&session),
                    Unsupported::Paragraph { kind: got, .. } if got == kind
                ));
            }
        }
    }
}

#[test]
fn alternate_control_properties_prevent_patching() {
    for property in [r#"<w:lock w:val="sdtContentLocked"/>"#, BINDING] {
        let extra = format!(
            "<mc:AlternateContent><mc:Choice Requires=\"w14\">{property}</mc:Choice>\
             <mc:Fallback/></mc:AlternateContent><w:text/>"
        );
        let control = INLINE_CONTROL.replace("<w:text/>", &extra);
        assert_control_rewrite(&format!("{ADJACENT_TEXT}{control}"), insert_in_text);
    }
}

#[test]
fn two_insertions_after_picture_rewrite_paragraph() {
    let run = r#"<w:r w:rsidR="00000042"><w:t xml:space='preserve'>ABCD</w:t></w:r>"#;
    let source = picture_package(&format!("{INLINE_PICTURE}{run}"));
    let request = inline_request(&source, "image", |doc, ctx| {
        for (at, text) in [(3, "Z"), (1, "X")] {
            doc.insert_text(ctx, Position::new("body", at), text, FormatPolicy::Inherit)
                .unwrap();
        }
    });
    assert_legacy_rewrite(
        &source,
        request,
        PatchErrorCode::AmbiguousDonor,
        "ambiguous: no adjacent text donor",
    );
}

#[test]
fn another_changed_paragraph_keeps_control_refusal() {
    let source = package(&format!(
        r#"<w:p w14:paraId="1A000001">{INLINE_CONTROL}{ADJACENT_TEXT}</w:p>{UNTOUCHED}"#
    ));
    let request = inline_request(&source, "sdt", |doc, ctx| {
        doc.insert_text(ctx, Position::new("body", 6), "Z", FormatPolicy::Inherit)
            .unwrap();
        insert_in_text(doc, ctx);
    });
    let plan = request.paragraph_ids.unwrap();
    let body = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(body.changed, [0, 1]);
    assert_eq!(
        body.legacy_paragraphs,
        [LegacyParagraphV1 {
            ordinal: 0,
            code: PatchErrorCode::UnsupportedStructure,
            detail: "sdt: atom sdt".to_owned(),
            front: None,
        }]
    );
}

#[test]
fn a_header_edit_keeps_the_body_control_legacy_reason() {
    let source = control_package(&format!("{INLINE_CONTROL}<w:r><w:t>Gold</w:t></w:r>"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    let ctx = EditCtx::local(REVIEWER, DATE);
    insert_in_text(&doc, &ctx);
    doc.insert_text(
        &ctx,
        Position::new("hf:rIdHeader", 2),
        "Z",
        FormatPolicy::Inherit,
    )
    .unwrap();
    for plan in [
        doc.paragraph_save_plan(),
        doc.paragraph_save_plan_from_records(),
    ] {
        let body = body_splice(&plan);
        assert!(body.paragraph_patches.is_empty());
        assert_eq!(
            body.legacy_paragraphs,
            [LegacyParagraphV1 {
                ordinal: 0,
                code: PatchErrorCode::UnsupportedStructure,
                detail: "sdt: atom sdt".to_owned(),
                front: None,
            }]
        );
    }
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Part { part })) if part == "word/header1.xml"
    ));
}

#[test]
fn a_deleted_header_is_refused_by_name() {
    let source = control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    doc.delete_story("hf:rIdHeader").unwrap();
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Part { part })) if part == "word/header1.xml"
    ));
}

#[test]
fn a_recorded_body_insertion_preserves_the_header() {
    let source = control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    doc.insert_text(
        &EditCtx::local(REVIEWER, DATE),
        Position::new("body", 1),
        "r",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let plan = doc.paragraph_save_plan();
    assert_eq!(body_splice(&plan).legacy_paragraphs.len(), 1);
    let saved = doc.save_docx().unwrap();
    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    assert_eq!(
        document_xml(&saved.bytes),
        document_xml(&source).replace("Oryx", "Orryx")
    );
    assert_eq!(
        parts(&saved.bytes)["word/header1.xml"],
        parts(&source)["word/header1.xml"]
    );
}

#[test]
fn header_insertions_after_inline_atoms_use_legacy_reasons() {
    for (atom, code, detail) in [
        (
            INLINE_CONTROL,
            PatchErrorCode::UnsupportedStructure,
            "sdt: atom sdt",
        ),
        (
            INLINE_PICTURE,
            PatchErrorCode::AmbiguousDonor,
            "ambiguous: no adjacent text donor",
        ),
    ] {
        let mut files = parts(&picture_package(ADJACENT_TEXT));
        let header = format!(
            r#"<w:hdr {NS}><w:p w14:paraId="1A000009">{atom}{ADJACENT_TEXT}</w:p></w:hdr>"#
        );
        files.insert("word/header1.xml".to_owned(), header.into_bytes());
        files.insert(
            "word/_rels/header1.xml.rels".to_owned(),
            concat!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/"#,
                r#"2006/relationships"><Relationship Id="rIdImage" "#,
                r#"Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/"#,
                r#"image" Target="media/image.png"/></Relationships>"#
            )
            .as_bytes()
            .to_vec(),
        );
        let source = ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap();
        let doc = EditingDoc::new(1);
        seed_from_docx(&doc, &source).unwrap();
        doc.insert_text(
            &EditCtx::local(REVIEWER, DATE),
            Position::new("hf:rIdHeader", 1),
            "X",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let plan = doc.paragraph_save_plan();
        let header = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/header1.xml")
            .unwrap();
        assert!(header.paragraph_patches.is_empty());
        assert_eq!(
            header.legacy_paragraphs,
            [LegacyParagraphV1 {
                ordinal: 0,
                code,
                detail: detail.to_owned(),
                front: None,
            }]
        );
    }
}

fn assert_plain_typing(body: &str, at: u32, attr: &str) {
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &package(body)).unwrap();
    doc.insert_text(
        &EditCtx::local(REVIEWER, DATE),
        Position::new("body", at),
        "Amber",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let segments = doc.story_segments("body").unwrap();
    let has_attr = |word: &str| {
        segments
            .iter()
            .find(|segment| {
                matches!(&segment.content, docx_edit::SegmentContent::Text(t) if t.contains(word))
            })
            .unwrap()
            .attributes
            .contains_key(attr)
    };
    assert!(has_attr("Gold"));
    assert!(!has_attr("Amber"));
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { .. }))
    ));
}

const BOLD_GOLD: &str = "<w:r><w:rPr><w:b/></w:rPr><w:t>Gold</w:t></w:r>";

#[test]
fn typing_after_shape_does_not_inherit_bold() {
    assert_plain_typing(&format!("<w:p>{ALTERNATE}{BOLD_GOLD}</w:p>"), 1, "bold");
}

#[test]
fn insertion_at_text_end_before_inline_atom_keeps_the_atom() {
    for source in [
        control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}")),
        inline_picture_fixture("Oryx"),
    ] {
        let session = open(&source);
        let id = key(&session, "body", "Oryx");
        session
            .insert_text("body", &id, 4, "X", None, None)
            .unwrap();
        assert_eq!(
            document_xml(&save(&session).bytes),
            document_xml(&source).replace("Oryx", "OryxX")
        );
    }
}

#[test]
fn native_save_escapes_text_at_a_decoded_utf16_offset() {
    let source = control_package(&format!(
        "<w:r><w:t>A&#x1F600;&amp;&#65;B</w:t></w:r>{INLINE_CONTROL}"
    ));
    let session = open(&source);
    let id = key(&session, "body", "A😀&AB");
    session
        .insert_text("body", &id, 5, "'\"<>&", None, None)
        .unwrap();
    let saved = save(&session);
    assert_eq!(
        document_xml(&saved.bytes),
        document_xml(&source).replace("&#65;B", "&#65;'\"&lt;&gt;&amp;B")
    );
    key(&open(&saved.bytes), "body", "A😀&A'\"<>&B");
}

#[test]
fn native_save_refuses_special_characters_and_unpreserved_edge_spaces() {
    for (attr, at, text) in [
        ("", 1, "\t"),
        ("", 1, "\u{ad}"),
        ("", 1, "\u{2011}"),
        ("", 0, " X"),
        (r#" xml:space="default""#, 4, "X  "),
    ] {
        let run = format!("<w:r><w:t{attr}>Oryx</w:t></w:r>");
        let source = control_package(&format!("{run}{INLINE_CONTROL}"));
        let doc = EditingDoc::new(1);
        seed_from_docx(&doc, &source).unwrap();
        doc.insert_text(
            &EditCtx::local(REVIEWER, DATE),
            Position::new("body", at),
            text,
            FormatPolicy::Inherit,
        )
        .unwrap();
        assert!(matches!(
            doc.save_docx(),
            Err(SessionSaveError::Unsupported(Unsupported::Paragraph { .. }))
        ));
        assert_request_outcome(&doc, &source, text);
    }
}

#[test]
fn deleting_inserted_text_after_reopen_is_refused() {
    for source in [
        control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}")),
        inline_picture_fixture("Oryx"),
    ] {
        let session = open(&source);
        let id = key(&session, "body", "Oryx");
        session
            .insert_text("body", &id, 1, "X", None, None)
            .unwrap();
        let reopened = open(&save(&session).bytes);
        let id = key(&reopened, "body", "OXryx");
        reopened
            .delete_range("body", &id, 1, &id, 2, None, None)
            .unwrap();
        assert!(matches!(refusal(&reopened), Unsupported::Paragraph { .. }));
    }
}

#[test]
fn insertion_between_two_controls_rewrites_paragraph() {
    let second = INLINE_CONTROL.replace(r#"w:val="9""#, r#"w:val="10""#);
    let content = format!("{INLINE_CONTROL}{ADJACENT_TEXT}{second}");
    assert_control_rewrite(&content, insert_in_text);
}

#[test]
fn insertion_away_from_control_rewrites_paragraph() {
    let intervening = "<w:r><w:rPr><w:b/></w:rPr><w:t>Gold</w:t></w:r>";
    let content = format!("{ADJACENT_TEXT}{intervening}{INLINE_CONTROL}");
    assert_control_rewrite(&content, insert_in_text);
}

#[test]
fn native_insertion_before_a_bold_run_and_control_keeps_both() {
    let source = control_package(&format!("{ADJACENT_TEXT}{BOLD_GOLD}{INLINE_CONTROL}"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
    assert_inserted_parts(&doc, &source, false, "bold run before control");
}

#[test]
fn insertion_beside_control_patches_only_text() {
    let source = control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
    let saved = doc.save_docx().unwrap().bytes;
    assert_eq!(
        document_xml(&saved),
        document_xml(&source).replace("Oryx", "OXryx")
    );
}

#[test]
fn insertions_inside_and_outside_a_smart_tag_keep_the_control_refusal() {
    let source = control_package(&format!(
        "{INLINE_CONTROL}<w:r><w:t>a</w:t></w:r>\
         <w:smartTag><w:r><w:t>aa</w:t></w:r></w:smartTag>"
    ));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    let ctx = EditCtx::local(REVIEWER, DATE);
    doc.insert_text(&ctx, Position::new("body", 3), "a", FormatPolicy::Inherit)
        .unwrap();
    insert_in_text(&doc, &ctx);
    assert_eq!(doc.paragraphs("body").unwrap()[0].text, "Xaaaa");
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == "sdt"
    ));
}

fn without_header_id(source: &[u8]) -> Vec<u8> {
    let mut files = parts(source);
    let header = files.get_mut("word/header1.xml").unwrap();
    *header = std::str::from_utf8(header)
        .unwrap()
        .replace(r#" w14:paraId="1A000009""#, "")
        .into_bytes();
    ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap()
}

fn persist_header_id(doc: &EditingDoc) {
    doc.persist_paragraph_ids().unwrap();
    assert!(
        doc.paragraph_save_plan()
            .patched_parts
            .iter()
            .any(|(path, ids)| path == "word/header1.xml" && !ids.is_empty())
    );
}

#[test]
fn pending_header_id_keeps_the_control_refusal() {
    let source = control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}"));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &without_header_id(&source)).unwrap();
    insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
    persist_header_id(&doc);
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == "sdt"
    ));
}

#[test]
fn pending_peer_text_excludes_an_inline_insertion_save() {
    let other = r#"</w:p><w:p w14:paraId="1A000002"><w:r><w:t>Other</w:t></w:r>"#;
    for (kind, source) in [
        (
            "image",
            picture_package(&format!("{ADJACENT_TEXT}{INLINE_PICTURE}{other}")),
        ),
        (
            "sdt",
            control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}{other}")),
        ),
    ] {
        let doc = EditingDoc::new(1);
        seed_from_docx(&doc, &source).unwrap();
        insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
        assert!(!doc.holds_pending_update());
        doc.save_docx().unwrap();

        let peer = EditingDoc::new(7005);
        peer.apply_update_v1(&doc.encode_state_as_update_v1())
            .unwrap();
        let before = peer.encode_state_vector_v1();
        let first = peer.paragraphs("body").unwrap()[0].para_id.clone();
        let other_at = peer.paragraph_mark_position(&first).unwrap().index + 1;
        let ctx = EditCtx::local(REVIEWER, DATE);
        peer.insert_text(
            &ctx,
            Position::new("body", other_at),
            "one ",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let first_diff = peer.encode_diff_v1(&before).unwrap();
        let known = peer.encode_state_vector_v1();
        peer.insert_text(
            &ctx,
            Position::new("body", other_at + 4),
            "two ",
            FormatPolicy::Inherit,
        )
        .unwrap();
        doc.apply_update_v1(&peer.encode_diff_v1(&known).unwrap())
            .unwrap();
        assert!(doc.holds_pending_update());
        assert_eq!(doc.paragraphs("body").unwrap()[1].text, "Other");
        let expected = Unsupported::Paragraph {
            family: ProjectionFamily::Fields,
            kind: kind.to_owned(),
            paragraph: 0,
        };
        let error = doc.save_docx().unwrap_err();
        assert!(
            matches!(&error, SessionSaveError::Unsupported(actual) if *actual == expected),
            "{error:?}"
        );

        doc.apply_update_v1(&first_diff).unwrap();
        assert!(!doc.holds_pending_update());
        assert_eq!(doc.paragraphs("body").unwrap()[1].text, "one two Other");
        let error = doc.save_docx().unwrap_err();
        assert!(
            matches!(&error, SessionSaveError::Unsupported(actual) if *actual == expected),
            "{error:?}"
        );
    }
}

#[test]
fn a_loaded_insertion_saves_the_authors_bytes() {
    let other = r#"</w:p><w:p w14:paraId="1A000002"><w:r><w:t>Other</w:t></w:r>"#;
    for source in [
        picture_package(&format!("{ADJACENT_TEXT}{INLINE_PICTURE}{other}")),
        control_package(&format!("{ADJACENT_TEXT}{INLINE_CONTROL}{other}")),
    ] {
        let author = open(&source);
        let id = key(&author, "body", "Oryx");
        author.insert_text("body", &id, 1, "X", None, None).unwrap();
        let saved = save(&author);
        assert!(document_xml(&saved.bytes).contains("OXryx"));

        let state = author.encode_state();
        let metadata = author.encode_peer_metadata().unwrap();
        let sidecar = author.encode_edit_provenance_for_transfer(&state, None);
        let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
        let loaded = EditSessionCore::new(8, host);
        loaded
            .bootstrap_peer_with_provenance(&state, &metadata, Some(source.clone()), &sidecar)
            .unwrap();
        let loaded_saved = save(&loaded);
        assert_eq!(loaded_saved.bytes, saved.bytes);
        assert!(document_xml(&loaded_saved.bytes).contains("OXryx"));
    }
}

fn with_footnote(source: &[u8]) -> Vec<u8> {
    let mut files = parts(source);
    for (path, closing, entry) in [
        (
            "[Content_Types].xml",
            "</Types>",
            concat!(
                r#"<Override PartName="/word/footnotes.xml" ContentType="application/"#,
                r#"vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>"#
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            "</Relationships>",
            concat!(
                r#"<Relationship Id="rIdNote" Type="http://schemas.openxmlformats.org/"#,
                r#"officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>"#
            ),
        ),
    ] {
        let xml = files.get_mut(path).unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replace(closing, &format!("{entry}{closing}"))
            .into_bytes();
    }
    let notes = format!(
        "<w:footnotes {NS}><w:footnote w:type=\"separator\" w:id=\"-1\">\
         <w:p><w:r><w:separator/></w:r></w:p></w:footnote>\
         <w:footnote w:id=\"2\"><w:p><w:r><w:t>Note text</w:t></w:r></w:p>\
         </w:footnote></w:footnotes>"
    );
    files.insert("word/footnotes.xml".to_owned(), notes.into_bytes());
    ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap()
}

fn separator_request(doc: &EditingDoc, mut plan: docx_edit::ParagraphSavePlan) -> S13SaveRequest {
    plan.patched_parts
        .retain(|(path, _)| path != "word/footnotes.xml");
    plan.spliced_parts
        .retain(|part| part.part != "word/footnotes.xml");
    let mut request = projected_request(doc, plan);
    request.footnote_separators[0].content = serde_json::from_value(serde_json::json!([{
        "type": "paragraph",
        "content": [{"type": "run", "content": [{"type": "text", "text": "Edited separator"}]}]
    }]))
    .unwrap();
    request
}

#[test]
fn footnote_separator_edit_keeps_the_body_control_legacy_rewrite() {
    let source = with_footnote(&control_package(&format!(
        "{ADJACENT_TEXT}{INLINE_CONTROL}"
    )));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
    let request = separator_request(&doc, doc.paragraph_save_plan());
    let saved = write_docx_s13(request.clone(), &source).unwrap();
    assert!(
        std::str::from_utf8(&parts(&saved)["word/footnotes.xml"])
            .unwrap()
            .contains("Edited separator")
    );
    assert_legacy_rewrite(
        &source,
        request,
        PatchErrorCode::UnsupportedStructure,
        "sdt: atom sdt",
    );
}

#[test]
fn changed_footnote_separator_keeps_the_control_refusal() {
    let source = with_footnote(&control_package(&format!(
        "{ADJACENT_TEXT}{INLINE_CONTROL}"
    )));
    let mut files = parts(&source);
    let notes = files.get_mut("word/footnotes.xml").unwrap();
    *notes = std::str::from_utf8(notes)
        .unwrap()
        .replace("<w:separator/>", "<w:t>Edited separator</w:t>")
        .into_bytes();
    let changed = ooxml_opc::rezip_parts(&files.into_iter().collect::<Vec<_>>()).unwrap();
    let session = open(&source);
    let id = key(&session, "body", "Oryx");
    session
        .insert_text("body", &id, 1, "X", None, None)
        .unwrap();
    let state = open(&changed).note_separators_state().unwrap();
    assert!(!state.is_empty());
    session.load_note_separators(&state).unwrap();
    assert!(matches!(
        refusal(&session),
        Unsupported::Paragraph { kind, .. } if kind == "sdt"
    ));
}

#[test]
fn bookmark_and_permission_boundaries_preserve_the_original_refusal() {
    for (start, end) in [
        (PERM_START, PERM_END),
        (
            r#"<w:bookmarkStart w:id="7" w:name="Range"/>"#,
            r#"<w:bookmarkEnd w:id="7"/>"#,
        ),
    ] {
        let source = control_package(&format!("{INLINE_CONTROL}{start}{ADJACENT_TEXT}{end}"));
        let doc = EditingDoc::new(1);
        seed_from_docx(&doc, &source).unwrap();
        insert_in_text(&doc, &EditCtx::local(REVIEWER, DATE));
        assert!(doc.save_docx_request(&Default::default()).is_err());
        assert_request_outcome(&doc, &source, start);
    }
}

fn assert_request_outcome(doc: &EditingDoc, source: &[u8], case: &str) {
    let expected = doc.save_docx_request(&SessionSaveOptions::default());
    match (expected, doc.save_docx()) {
        (Err(SessionSaveError::Unsupported(expected)), Err(SessionSaveError::Unsupported(got))) => {
            assert_eq!(got, expected, "{case}");
        }
        (Ok(None), Ok(saved)) => assert_eq!(saved.bytes, source, "{case}"),
        (Ok(Some(request)), Ok(saved)) => {
            let bytes = write_docx_s13(request, source).unwrap();
            assert_eq!(saved.bytes, bytes, "{case}");
        }
        (expected, got) => panic!("{case}: expected {expected:?}, got {got:?}"),
    }
}

fn assert_inserted_parts(doc: &EditingDoc, source: &[u8], leading: bool, case: &str) {
    let saved = doc
        .save_docx()
        .unwrap_or_else(|error| panic!("{case}: {error}"));
    let mut expected = parts(source);
    let text = if leading { "XOryx" } else { "OXryx" };
    expected.insert(
        "word/document.xml".to_owned(),
        document_xml(source).replacen("Oryx", text, 1).into_bytes(),
    );
    assert_eq!(parts(&saved.bytes), expected, "{case}");
    let reopened = EditingDoc::new(2);
    seed_from_docx(&reopened, &saved.bytes).unwrap();
    assert_eq!(
        reopened.paragraphs("body").unwrap()[0].text,
        doc.paragraphs("body").unwrap()[0].text,
        "{case}"
    );
}

#[test]
fn native_insertions_by_anchor_and_session_edits() {
    let right = "<w:r><w:t>Tail</w:t></w:r>";
    let mut anchors = Vec::new();
    for (name, atom) in [("picture", INLINE_PICTURE), ("plain", INLINE_CONTROL)] {
        for (position, content) in [
            ("leading", format!("{atom}{ADJACENT_TEXT}")),
            ("middle", format!("{ADJACENT_TEXT}{atom}{right}")),
            ("trailing", format!("{ADJACENT_TEXT}{atom}")),
        ] {
            let source = if name == "picture" {
                picture_package(&content)
            } else {
                control_package(&content)
            };
            let leading = position == "leading";
            anchors.push((format!("{position} {name}"), source, true, leading));
        }
    }
    let bound = format!("{BINDING}<w:text/>");
    for (name, props) in [
        ("rich", "<w:richText/>"),
        ("date", "<w:date/>"),
        ("dropdown", "<w:dropDownList/>"),
        ("checkbox", "<w14:checkbox/>"),
        ("nested", "<w:text/>"),
        ("locked", r#"<w:lock w:val="sdtContentLocked"/><w:text/>"#),
        ("bound", bound.as_str()),
        ("end properties", "<w:text/>"),
    ] {
        let mut control = INLINE_CONTROL.replace("<w:text/>", props);
        if name == "nested" {
            let inner = INLINE_CONTROL.replace(r#"w:val="9""#, r#"w:val="10""#);
            control = control.replace("<w:r><w:t>Violet</w:t></w:r>", &inner);
        }
        if name == "end properties" {
            control = control.replace("<w:sdtContent>", "<w:sdtEndPr/><w:sdtContent>");
        }
        let source = control_package(&format!("{ADJACENT_TEXT}{control}"));
        anchors.push((name.to_owned(), source, false, false));
    }
    let ctx = EditCtx::local(REVIEWER, DATE);
    for (anchor, bytes, eligible, leading) in anchors {
        for change in [
            "single",
            "contiguous",
            "apart",
            "header",
            "paragraph id",
            "comment",
            "note",
            "run formatting",
            "paragraph formatting",
            "undo",
            "redo",
            "peer",
        ] {
            let case = format!("{anchor} / {change}");
            let source = match change {
                "paragraph id" => without_header_id(&bytes),
                "note" => with_footnote(&bytes),
                _ => bytes.clone(),
            };
            let doc = EditingDoc::new(1);
            seed_from_docx(&doc, &source).unwrap();
            let mut undo = doc.undo_manager();
            insert_in_text(&doc, &ctx);
            let insert = |story, at| {
                doc.insert_text(&ctx, Position::new(story, at), "Z", FormatPolicy::Inherit)
                    .unwrap();
            };
            match change {
                "single" if eligible => {
                    assert_inserted_parts(&doc, &source, leading, &case);
                    continue;
                }
                "single" => {}
                "contiguous" => insert("body", 2),
                "apart" => insert("body", 4),
                "header" => insert("hf:rIdHeader", 2),
                "paragraph id" => persist_header_id(&doc),
                "comment" => {
                    doc.add_comment(
                        &[StoryRange::new("body", 1, 2)],
                        REVIEWER,
                        DATE,
                        yrs::Any::from("Note"),
                    )
                    .unwrap();
                }
                "note" => insert("fn:2", 1),
                "run formatting" => {
                    let bold = InlineFormatDelta {
                        bold: Patch::Set(true),
                        ..Default::default()
                    };
                    doc.format_range(&ctx, StoryRange::new("body", 2, 3), &bold)
                        .unwrap();
                }
                "paragraph formatting" => {
                    let delta = docx_edit::ParaAttrDelta {
                        alignment: Patch::Set("center".to_owned()),
                        ..Default::default()
                    };
                    let range = docx_edit::ParaSelector::Range(StoryRange::new("body", 1, 2));
                    doc.set_paragraph_attrs(&ctx, &range, &delta).unwrap();
                }
                "undo" => assert!(undo.undo(), "{case}"),
                "redo" => assert!(undo.undo() && undo.redo(), "{case}"),
                "peer" => {
                    let peer = EditingDoc::new(2);
                    peer.apply_update_v1(&doc.encode_state_as_update_v1())
                        .unwrap();
                    peer.retain_source_docx(source.clone());
                    assert_request_outcome(&peer, &source, &case);
                    continue;
                }
                _ => unreachable!(),
            }
            assert_request_outcome(&doc, &source, &case);
        }
    }
}

#[test]
fn insertion_after_a_supplementary_symbol_uses_utf16_offsets() {
    let source = control_package(&format!(
        r#"<w:r><w:sym w:char="1F600"/></w:r>{ADJACENT_TEXT}{INLINE_CONTROL}"#
    ));
    let doc = EditingDoc::new(1);
    seed_from_docx(&doc, &source).unwrap();
    doc.insert_text(
        &EditCtx::local(REVIEWER, DATE),
        Position::new("body", 3),
        "X",
        FormatPolicy::Inherit,
    )
    .unwrap();
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. })) if kind == "sdt"
    ));
}

#[test]
fn plan_refuses_insertion_and_replacement_beside_an_inline_control_but_save_allows_insertion() {
    fn assert_plan_refuses_sdt(session: &EditSessionCore) {
        let plan: Value = serde_json::from_str(&session.paragraph_save_plan().unwrap()).unwrap();
        let body = plan["splicedParts"]
            .as_array()
            .unwrap()
            .iter()
            .find(|part| part["part"] == "word/document.xml")
            .unwrap();
        assert_eq!(body["changed"], serde_json::json!([0]));
        assert_eq!(body["paragraphPatches"], serde_json::json!([]));
        let [reason]: [LegacyParagraphV1; 1] =
            serde_json::from_value(body["legacyParagraphs"].clone()).unwrap();
        assert_eq!(reason.ordinal, 0);
        assert_eq!(reason.code, PatchErrorCode::UnsupportedStructure);
        assert!(reason.detail.starts_with("sdt:"));
    }

    let control = concat!(
        r#"<w:sdt><w:sdtPr><w:id w:val="9"/><w:text/></w:sdtPr>"#,
        "<w:sdtContent><w:r><w:t>Violet</w:t></w:r></w:sdtContent></w:sdt>"
    );
    let source = control_package(&format!("{ADJACENT_TEXT}{control}"));
    let insertion = open(&source);
    let id = key(&insertion, "body", "Oryx");
    insertion
        .insert_text("body", &id, 1, "XYZ", None, None)
        .unwrap();
    assert_plan_refuses_sdt(&insertion);
    let saved = save(&insertion);
    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    let xml = document_xml(&saved.bytes);
    assert!(xml.contains(control));
    assert!(xml.contains(">OXYZryx<"));
    assert_eq!(xml.replacen("XYZ", "", 1), document_xml(&source));

    let replacement = open(&source);
    let id = key(&replacement, "body", "Oryx");
    replacement
        .replace_range("body", &id, 1, &id, 2, "XYZ", None, None)
        .unwrap();
    assert_plan_refuses_sdt(&replacement);
    assert!(matches!(
        refusal(&replacement),
        Unsupported::Paragraph { kind, .. } if kind == "sdt"
    ));
}

#[test]
fn inserting_beside_an_inline_text_control_keeps_its_source_bytes() {
    let control = INLINE_CONTROL;
    let right = r#"<w:r><w:t xml:space="preserve"> lanterns.</w:t></w:r>"#;
    for (left, prefix, expect) in [
        ("", " lanterns.", ">Amber  lanterns.<"),
        (
            r#"<w:r><w:t xml:space="preserve">Copper </w:t></w:r>"#,
            "Copper",
            ">CAmber opper <",
        ),
    ] {
        let source = package(&format!("<w:p>{left}{control}{right}</w:p>"));
        let session = open(&source);
        let id = key(&session, "body", prefix);
        session
            .insert_text("body", &id, 1, "Amber ", None, None)
            .unwrap();
        let saved = save(&session);
        assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
        let xml = document_xml(&saved.bytes);
        assert!(xml.contains(control) && xml.contains(expect));
        assert_eq!(xml.replacen("Amber ", "", 1), document_xml(&source));
        assert_eq!(save(&open(&saved.bytes)).bytes, saved.bytes);
    }
}

#[test]
fn inserting_beside_a_nested_or_locked_control_does_not_replace_it() {
    for (extra, content) in [
        (BINDING, "<w:r><w:t>Violet</w:t></w:r>"),
        (
            r#"<w:lock w:val="sdtContentLocked"/>"#,
            "<w:r><w:t>Violet</w:t></w:r>",
        ),
        ("", INLINE_CONTROL),
    ] {
        let source = package(&format!(
            "<w:p><w:r><w:t>Copper</w:t></w:r><w:sdt><w:sdtPr><w:id w:val=\"9\"/>\
             {extra}<w:text/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt></w:p>"
        ));
        let session = open(&source);
        let id = key(&session, "body", "Copper");
        assert_eq!(save(&session).bytes, source);
        session
            .insert_text("body", &id, 1, "Amber ", None, None)
            .unwrap();
        assert!(matches!(
            refusal(&session),
            Unsupported::Paragraph { ref kind, .. } if kind == "sdt"
        ));
    }
}
