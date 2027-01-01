use std::collections::BTreeMap;

use betteroffice_docx::{
    ChangeTarget, Document, EditFailureCode, EditRequest, Error, InlineNode, OpError,
    ParagraphContent, SaveOptions, SessionSaveError, Unsupported, get_paragraph_text,
};
use ooxml_fidelity::{element_census, losses};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14""#
);
const ID: &str = "1A000010";
const AUTHOR: &str = "Agent";
const DATE: &str = "2026-01-01T00:00:00Z";

const READ: &str = r#"<w:p w14:paraId="1A000010" w14:textId="2B000010"><w:r><w:t xml:space="preserve">Read the </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>draft</w:t></w:r><w:r><w:t xml:space="preserve"> at </w:t></w:r><w:hyperlink r:id="rIdLink" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the site</w:t></w:r></w:hyperlink><w:bookmarkStart w:id="1" w:name="b1"/><w:bookmarkEnd w:id="1"/><w:r><w:t xml:space="preserve"> before Friday.</w:t></w:r></w:p>"#;
const READ_TEXT: &str = "Read the draft at the site before Friday.";
const OTHER: &str =
    r#"<w:p w14:paraId="1A000099" w14:textId="2B000099"><w:r><w:t>Untouched</w:t></w:r></w:p>"#;
const BOLD_ONLY: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Read the </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>draft</w:t></w:r><w:r><w:t xml:space="preserve"> before Friday.</w:t></w:r></w:p>"#;

const RUNS: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Alpha </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>beta</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> gamma</w:t></w:r></w:p>"#;
const BOLD_FIRST: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">Alpha </w:t></w:r><w:r><w:t>beta</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve"> gamma</w:t></w:r></w:p>"#;
const LINK: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rIdLink" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the site</w:t></w:r></w:hyperlink><w:r><w:t xml:space="preserve"> now</w:t></w:r></w:p>"#;
const MARKED: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">One </w:t></w:r><w:bookmarkStart w:id="2" w:name="b2"/><w:r><w:t>two three</w:t></w:r><w:bookmarkEnd w:id="2"/><w:r><w:t xml:space="preserve"> four</w:t></w:r></w:p>"#;
const FIELD: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Page </w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r><w:r><w:t xml:space="preserve"> of ten</w:t></w:r></w:p>"#;
const FIELD_TEXT: &str = "Page \u{fffc} of ten";
const CONTROL: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Name: </w:t></w:r><w:sdt><w:sdtPr><w:alias w:val="Name"/><w:tag w:val="name"/><w:id w:val="42"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Jane Doe</w:t></w:r></w:sdtContent></w:sdt><w:r><w:t xml:space="preserve"> signed</w:t></w:r></w:p>"#;
const REVISED: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Zeta </w:t></w:r><w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins><w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del><w:r><w:t xml:space="preserve"> tail</w:t></w:r></w:p>"#;
const COMMENTED: &str = r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Note </w:t></w:r><w:commentRangeStart w:id="0"/><w:r><w:t>commented words</w:t></w:r><w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r><w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p>"#;

fn package_with(body: &str) -> Vec<u8> {
    let mut parts = vec![
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#.to_owned(),
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.com" TargetMode="External"/></Relationships>"#.to_owned(),
        ),
        (
            "word/document.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {NS}><w:body>{body}{OTHER}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"#
            ),
        ),
    ];
    parts.push((
        "docProps/core.xml",
        r#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"></cp:coreProperties>"#.to_owned(),
    ));
    if body.contains("commentRangeStart") {
        parts[0].1 = parts[0].1.replace(
            "</Types>",
            r#"<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#,
        );
        parts[2].1 = parts[2].1.replace(
            "</Relationships>",
            r#"<Relationship Id="rIdCom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/></Relationships>"#,
        );
        parts.push((
            "word/comments.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments {NS}><w:comment w:id="0" w:author="Rev" w:date="2025-01-01T00:00:00Z" w:initials="R"><w:p w14:paraId="1A0000C0"><w:r><w:t>Check this</w:t></w:r></w:p></w:comment></w:comments>"#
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

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

fn document_xml(bytes: &[u8]) -> String {
    String::from_utf8(parts(bytes).remove("word/document.xml").unwrap()).unwrap()
}

fn paragraph_xml(bytes: &[u8]) -> String {
    let xml = document_xml(bytes);
    let start = xml.find("<w:p ").unwrap();
    let end = xml.find("</w:p>").unwrap() + "</w:p>".len();
    xml[start..end].to_owned()
}

fn with_suggest(mut step: Value, suggest: bool) -> Value {
    if suggest {
        step["suggest"] = json!({ "author": AUTHOR, "date": DATE });
    }
    step
}

fn search(needle: &str, text: &str, suggest: bool) -> Value {
    with_suggest(
        json!({
            "op": "replaceText",
            "target": {
                "kind": "search",
                "text": needle,
                "within": { "kind": "paragraph", "story": "body", "paraId": ID },
                "view": "accepted",
            },
            "text": text,
        }),
        suggest,
    )
}

fn range(start: u32, end: u32, text: &str, suggest: bool) -> Value {
    with_suggest(
        json!({
            "op": "replaceText",
            "target": {
                "kind": "range",
                "story": "body",
                "start": { "paraId": ID, "offset": start },
                "end": { "paraId": ID, "offset": end },
                "view": "accepted",
            },
            "text": text,
        }),
        suggest,
    )
}

fn request(document: &Document, step: Value) -> EditRequest {
    batch(document, &[step])
}

fn batch(document: &Document, steps: &[Value]) -> EditRequest {
    let request = json!({ "expectVersion": document.version().as_str(), "steps": steps });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

#[derive(Debug)]
enum Refusal {
    Step(EditFailureCode, String),
    Save(Unsupported),
}

fn edited(body: &str, step: Value) -> Result<(Document, Vec<u8>), Refusal> {
    let source = package_with(body);
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let batch = request(&document, step);
    let refusal = match document.apply_edits(&batch) {
        Ok(Ok(applied)) => {
            assert!(applied.applied);
            let saved = document.save().unwrap();
            return Ok((document, saved));
        }
        Ok(Err(refusal)) => Refusal::Step(refusal.failure.code, refusal.failure.message),
        Err(Error::SessionSave(SessionSaveError::Unsupported(what))) => Refusal::Save(what),
        Err(error) => panic!("{error}"),
    };
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
    Err(refusal)
}

fn refused(body: &str, step: Value) -> Refusal {
    match edited(body, step) {
        Err(refusal) => refusal,
        Ok(_) => panic!("the edit was applied"),
    }
}

fn saved_paragraph(body: &str, step: Value) -> String {
    let (_, saved) = edited(body, step).unwrap();
    paragraph_xml(&saved)
}

fn assert_save_refusal(refusal: Refusal, kind: &str) {
    match refusal {
        Refusal::Save(Unsupported::Paragraph {
            kind: found,
            paragraph: 0,
            ..
        }) => assert_eq!(found, kind),
        other => panic!("{other:?}"),
    }
}

fn assert_step_refusal(refusal: Refusal, code: EditFailureCode, message: &str) {
    match refusal {
        Refusal::Step(found, text) => {
            assert_eq!(found, code, "{text}");
            assert!(text.contains(message), "{text}");
        }
        other => panic!("{other:?}"),
    }
}

fn assert_untouched_kept(source: &[u8], saved: &[u8]) {
    let (before, after) = (parts(source), parts(saved));
    for (name, bytes) in &before {
        if name != "word/document.xml" {
            assert_eq!(after.get(name), Some(bytes), "{name}");
        }
    }
    let census = |parts: &BTreeMap<String, Vec<u8>>| {
        element_census(&parts.clone().into_iter().collect::<Vec<_>>()).unwrap()
    };
    let lost = losses(&census(&before), &census(&after));
    assert!(lost.is_empty(), "{lost:?}");
}

#[test]
fn replace_paragraph_text_refuses_mixed_paragraphs() {
    for body in [
        READ,
        RUNS,
        MARKED,
        FIELD,
        CONTROL,
        REVISED,
        COMMENTED,
        r#"<w:p w14:paraId="1A000010"><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>"#,
    ] {
        let source = package_with(body);
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        for refused in [
            document.replace_paragraph_text(ID, "x"),
            document.replace_paragraph_text_at(0, "x"),
        ] {
            let error = refused.unwrap_err();
            assert!(matches!(error, Error::UnsupportedParagraphEdit(_)));
            assert!(error.to_string().contains("apply_edits"), "{error}");
        }
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);
    }
}

#[test]
fn whole_paragraph_replacement_still_refuses_after_a_range_edit() {
    for (body, step) in [
        (READ, range(27, 40, "by Thursday", false)),
        (LINK, range(4, 12, "docs", false)),
        (MARKED, range(5, 10, "X", false)),
    ] {
        let (mut document, saved) = edited(body, step).unwrap();
        let version = document.version();
        for result in [
            document.replace_paragraph_text(ID, "x"),
            document.replace_paragraph_text_at(0, "x"),
        ] {
            assert!(matches!(result, Err(Error::UnsupportedParagraphEdit(_))));
        }
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), saved);
        document
            .replace_paragraph_text("1A000099", "Edited")
            .unwrap();
        assert_eq!(
            paragraph_xml(&document.save().unwrap()),
            paragraph_xml(&saved)
        );
    }
}

#[test]
fn replacing_text_after_a_link_and_a_bookmark_keeps_them() {
    let source = package_with(READ);
    let start = READ_TEXT.find("before Friday").unwrap() as u32;
    let by_range = range(
        start,
        start + "before Friday".len() as u32,
        "by Thursday",
        false,
    );
    let mut outputs = Vec::new();
    for step in [search("before Friday", "by Thursday", false), by_range] {
        let (document, saved) = edited(READ, step).unwrap();
        assert_eq!(
            document_xml(&saved),
            document_xml(&source).replace(" before Friday.", " by Thursday."),
        );
        assert_untouched_kept(&source, &saved);
        let paragraph = paragraph_xml(&saved);
        for kept in [
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>draft</w:t></w:r>"#,
            r#"<w:hyperlink r:id="rIdLink" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>the site</w:t></w:r></w:hyperlink>"#,
            r#"<w:bookmarkStart w:id="1" w:name="b1"/><w:bookmarkEnd w:id="1"/>"#,
        ] {
            assert!(paragraph.contains(kept), "{paragraph}");
        }
        let report = document.save_report().unwrap();
        assert!(!report.whole_model_write);
        assert!(report.structure_dropped.is_none());
        assert_eq!(report.bytes, saved);
        let reopened = Document::open(&saved).unwrap();
        assert_eq!(
            get_paragraph_text(reopened.paragraphs()[0]),
            "Read the draft at the site by Thursday."
        );
        outputs.push(saved);
    }
    assert_eq!(outputs[0], outputs[1]);
}

#[test]
fn replacing_text_that_spans_the_link_and_the_bookmark_is_refused() {
    for suggest in [false, true] {
        let refusal = refused(READ, search("draft at the site", "X", suggest));
        let Refusal::Save(Unsupported::Paragraph {
            kind, paragraph: 0, ..
        }) = &refusal
        else {
            panic!("{refusal:?}");
        };
        assert!(kind == "bookmarks" || kind == "hyperlink", "{refusal:?}");
    }
}

#[test]
fn suggesting_mode_deletes_the_old_runs_and_inserts_the_new_text_once() {
    let source = package_with(BOLD_ONLY);
    let mut suggested = Document::open(&source).unwrap();
    let batch = request(&suggested, search("before Friday", "by Thursday", true));
    let applied = suggested.apply_edits(&batch).unwrap().unwrap();
    let revision = applied.receipts[0].revision_ids[0].clone();
    assert_eq!(applied.receipts[0].revision_ids.len(), 1);
    let saved = suggested.save().unwrap();
    assert_eq!(
        paragraph_xml(&saved),
        concat!(
            r#"<w:p w14:paraId="1A000010"><w:r><w:t xml:space="preserve">Read the </w:t></w:r>"#,
            r#"<w:r><w:rPr><w:b/></w:rPr><w:t>draft</w:t></w:r>"#,
            r#"<w:r><w:t xml:space="preserve"> </w:t></w:r>"#,
            r#"<w:del w:id="1" w:author="Agent" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>before Friday</w:delText></w:r></w:del>"#,
            r#"<w:ins w:id="1" w:author="Agent" w:date="2026-01-01T00:00:00Z"><w:r><w:t>by Thursday</w:t></w:r></w:ins>"#,
            r#"<w:r><w:t>.</w:t></w:r></w:p>"#,
        )
    );
    assert_untouched_kept(&source, &saved);

    let receipt = suggested
        .accept_change(&ChangeTarget::Revision(revision.clone()))
        .unwrap();
    assert_eq!(receipt.revision_ids, [revision]);
    let (_, direct) = edited(BOLD_ONLY, search("before Friday", "by Thursday", false)).unwrap();
    let accepted = suggested.save().unwrap();
    for saved in [&accepted, &direct] {
        let document = Document::open(saved).unwrap();
        assert_eq!(
            get_paragraph_text(document.paragraphs()[0]),
            "Read the draft by Thursday."
        );
        let paragraph = paragraph_xml(saved);
        assert!(paragraph.contains("<w:b/></w:rPr><w:t>draft</w:t>"));
        assert!(!paragraph.contains("<w:ins") && !paragraph.contains("<w:del"));
    }
}

#[test]
fn suggesting_in_a_paragraph_with_a_link_or_bookmark_is_refused_not_dropped() {
    for step in [
        search("before Friday", "by Thursday", true),
        search("draft at the site", "X", true),
    ] {
        let refusal = refused(READ, step);
        assert!(
            matches!(
                &refusal,
                Refusal::Save(Unsupported::Paragraph { paragraph: 0, .. })
            ),
            "{refusal:?}"
        );
    }
}

#[test]
fn new_text_takes_the_formatting_of_the_first_run_the_range_covers() {
    for (body, formatting) in [(RUNS, ""), (BOLD_FIRST, "<w:rPr><w:b/></w:rPr>")] {
        let direct = saved_paragraph(body, search("ha beta ga", "X", false));
        assert!(
            direct.starts_with(&format!(
                r#"<w:p w14:paraId="1A000010"><w:r>{formatting}<w:t xml:space="preserve">AlpX</w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t xml:space="preserve">mma</w:t></w:r></w:p>"#
            )),
            "{direct}"
        );

        let suggested = saved_paragraph(body, search("ha beta ga", "X", true));
        let inserted = format!(
            r#"<w:ins w:id="1" w:author="Agent" w:date="2026-01-01T00:00:00Z"><w:r>{formatting}<w:t>X</w:t></w:r></w:ins>"#
        );
        assert!(suggested.contains(&inserted), "{suggested}");
        assert_eq!(suggested.matches("<w:ins ").count(), 1, "{suggested}");
        assert_eq!(suggested.matches("<w:del ").count(), 1, "{suggested}");
        let deleted =
            &suggested[suggested.find("<w:del ").unwrap()..suggested.find("</w:del>").unwrap()];
        for old in ["ha ", "beta", " ga"] {
            assert!(deleted.contains(old), "{deleted}");
        }
        assert!(
            deleted.contains("<w:i/>"),
            "each old run keeps its own formatting: {deleted}"
        );
        assert!(deleted.contains("<w:b/>"), "{deleted}");
    }
}

#[test]
fn text_inside_a_link_is_replaced_in_place_and_a_range_that_enters_it_is_refused() {
    let whole = saved_paragraph(LINK, search("the site", "docs", false));
    assert!(
        whole.contains(r#"<w:hyperlink r:id="rIdLink" w:history="1"><w:r><w:rPr><w:rStyle w:val="Hyperlink"/></w:rPr><w:t>docs</w:t></w:r></w:hyperlink>"#),
        "{whole}"
    );
    let part = saved_paragraph(LINK, search("e sit", "docs", false));
    assert!(
        part.contains(r#"<w:hyperlink r:id="rIdLink" w:history="1">"#) && part.contains("thdocse"),
        "{part}"
    );
    assert_save_refusal(
        refused(LINK, search("See the", "Visit", false)),
        "hyperlink",
    );
    for needle in ["the site", "e sit", "See the"] {
        assert_save_refusal(refused(LINK, search(needle, "docs", true)), "hyperlink");
    }
}

#[test]
fn text_inside_a_bookmark_keeps_it_and_a_range_that_meets_its_boundary_is_refused() {
    let paragraph = saved_paragraph(MARKED, search("wo th", "X", false));
    assert!(
        paragraph.contains(r#"<w:bookmarkStart w:id="2" w:name="b2"/><w:r><w:t>tXree</w:t></w:r><w:bookmarkEnd w:id="2"/>"#),
        "{paragraph}"
    );
    for needle in ["ee fo", "two three", "e two"] {
        assert_save_refusal(refused(MARKED, search(needle, "X", false)), "bookmarks");
    }
    for needle in ["wo th", "ee fo", "two three"] {
        assert_save_refusal(refused(MARKED, search(needle, "X", true)), "bookmarks");
    }
}

fn check_saved(document: &Document, saved: &[u8], expected: &str) {
    assert_eq!(document_xml(saved), document_xml(&package_with(expected)));
    let reopened = Document::open(saved).unwrap();
    assert_eq!(
        document.paragraphs()[0].content,
        reopened.paragraphs()[0].content
    );
}

#[test]
fn replacements_just_inside_and_outside_link_and_bookmark_edges() {
    for (offset, old, new) in [
        (3, "See ", "SeeX"),
        (4, "the site", "Xhe site"),
        (11, "the site", "the sitX"),
        (12, " now", "Xnow"),
    ] {
        let (document, saved) = edited(LINK, range(offset, offset + 1, "X", false)).unwrap();
        check_saved(&document, &saved, &LINK.replace(old, new));
    }
    for offset in [3, 4, 12, 13] {
        assert_save_refusal(
            refused(MARKED, range(offset, offset + 1, "X", false)),
            "bookmarks",
        );
    }
}

#[test]
fn insertions_between_wrappers_are_refused() {
    for (body, end, kind) in [(LINK, 12, "hyperlink"), (MARKED, 13, "bookmarks")] {
        for offset in [4, end] {
            let mut step = range(offset, offset, "X", false);
            step["op"] = json!("insertText");
            step["at"] = json!("start");
            assert_save_refusal(refused(body, step), kind);
        }
    }
}

#[test]
fn an_internal_target_and_repeated_relationships_keep_their_own_labels() {
    let internal = LINK.replace(
        r#"r:id="rIdLink""#,
        r#"w:anchor="topic" w:tgtFrame="_self" w:tooltip="Read" w:docLocation="here""#,
    );
    let repeated = LINK.replace(
        "</w:p>",
        r#"<w:hyperlink r:id="rIdLink"><w:r><w:t>again</w:t></w:r></w:hyperlink></w:p>"#,
    );
    for body in [internal, repeated] {
        let (document, saved) = edited(&body, search("site", "page", false)).unwrap();
        check_saved(&document, &saved, &body.replace("site", "page"));
    }
}

#[test]
fn a_paragraph_with_places_the_session_cannot_tell_apart_is_refused() {
    let run = |look: &str, text: &str| {
        format!(r#"<w:r><w:rPr>{look}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let link = |frame: &str, inner: String| {
        format!(r#"<w:hyperlink r:id="rIdLink"{frame}>{inner}</w:hyperlink>"#)
    };
    let paragraph = |inner: String| format!(r#"<w:p w14:paraId="{ID}">{inner}</w:p>"#);
    let (see, part) = (run("", "See Part "), run("", "A1."));
    let bookmark =
        format!(r#"<w:bookmarkStart w:id="7" w:name="b"/>{part}<w:bookmarkEnd w:id="7"/>"#);
    let border = r#"<w:bdr w:val="single" w:sz="8" w:space="0" w:color="auto"/>"#;
    let framed = |frame: &str| link("", see.clone()) + &link(frame, part.clone());
    let two_steps = |body: &str| {
        let source = package_with(body);
        let mut document = Document::open(&source).unwrap();
        let mut insert = range(4, 4, "Part A1, ", false);
        insert["op"] = json!("insertText");
        insert["at"] = json!("start");
        let edit = batch(&document, &[insert, range(10, 11, "2", false)]);
        let written = document.apply_edits(&edit).is_ok_and(|done| done.is_ok());
        let saved = document.save().unwrap();
        assert!(written || saved == source);
        written.then(|| paragraph_xml(&saved))
    };
    for body in [
        framed(r#" w:tgtFrame="_blank""#),
        framed(r#" w:anchor="x""#),
        link("", see.clone() + &bookmark),
        link("", see.clone() + &run(border, "A1.")),
    ] {
        let body = paragraph(body);
        assert_eq!(two_steps(&body), None, "{body}");
        assert_save_refusal(refused(&body, search("See", "Look", false)), "hyperlink");
    }
    let text = |xml: &str| -> String { glyphs(xml).0.iter().map(|glyph| glyph.0).collect() };
    for body in [
        framed(""),
        link("", see.clone() + &run("<w:noProof/>", "A1.")),
        link("", see.clone() + &run(r#"<w:lang w:val="de-DE"/>"#, "A1.")),
        link("", run(border, "See Part ") + &run(border, "A1.")),
        link("", see.clone()) + &format!(r#"<w:hyperlink w:anchor="x">{part}</w:hyperlink>"#),
    ] {
        let body = paragraph(body);
        let one_step = saved_paragraph(&body, search("See", "Look", false));
        assert_eq!(text(&one_step), "Look Part A1.", "{body}");
        if let Some(written) = two_steps(&body) {
            assert_eq!(text(&written), "See Part A1, Part A2.", "{body}");
        }
    }
}

#[test]
fn text_in_a_link_escapes_xml_and_preserves_spaces_and_surrogate_pairs() {
    let (document, saved) = edited(LINK, search("the site", " 😀 & < ", false)).unwrap();
    let expected = LINK.replace(
        "<w:t>the site</w:t>",
        r#"<w:t xml:space="preserve"> 😀 &amp; &lt; </w:t>"#,
    );
    check_saved(&document, &saved, &expected);
    assert_eq!(
        get_paragraph_text(document.paragraphs()[0]),
        "See  😀 & <  now"
    );
    let field = FIELD.replace("Page ", "😀 Page ");
    assert_step_refusal(
        refused(&field, range(8, 9, "X", false)),
        EditFailureCode::Unsupported,
        "includes a field at offset 8",
    );
}

#[test]
fn an_unpatchable_symbol_keeps_the_original_refusal() {
    assert_save_refusal(
        refused(LINK, search("e sit", "\u{f000}", false)),
        "hyperlink",
    );
}

#[test]
fn a_link_does_not_exempt_another_deferral_in_the_same_paragraph() {
    let control = &CONTROL[CONTROL.find("<w:sdt>").unwrap()..];
    let body = LINK.replace("</w:p>", control);
    assert_save_refusal(refused(&body, search("now", "later", false)), "hyperlink");
}

#[test]
fn the_whole_text_of_a_link_can_be_deleted_beside_a_bookmark_too() {
    let step = json!({ "op": "deleteText", "target": range(4, 12, "", false)["target"] });
    let marked = LINK.replace(
        "</w:p>",
        r#"<w:bookmarkStart w:id="7" w:name="tail"/><w:bookmarkEnd w:id="7"/></w:p>"#,
    );
    for body in [LINK, &marked] {
        let paragraph = saved_paragraph(body, step.clone());
        assert_eq!(deviation(body, &paragraph, 4, 12, ""), None);
        assert_eq!(paragraph.contains("bookmark"), body == marked);
    }
}

#[test]
fn successive_edits_and_checkpoint_restore_keep_the_link_and_bookmark() {
    let (mut document, first) = edited(READ, search("Friday", "Monday", false)).unwrap();
    let checkpoint = document.fork();
    let next = request(&document, search("sit", "pag", false));
    assert!(document.validate_edits(&next).unwrap().unwrap().would_apply);
    assert_eq!(document.save().unwrap(), first);
    document.apply_edits(&next).unwrap().unwrap();
    let expected = READ.replace("Friday", "Monday").replace("site", "page");
    check_saved(&document, &document.save().unwrap(), &expected);
    let mut other = search("Untouched", "Changed", false);
    other["target"]["within"]["paraId"] = json!("1A000099");
    document
        .apply_edits(&request(&document, other))
        .unwrap()
        .unwrap();
    let saved = document.save().unwrap();
    assert_eq!(paragraph_xml(&saved), expected);
    assert!(document_xml(&saved).contains(">Changed<"));
    let undo = document.fork();
    document.replace_state(&checkpoint);
    assert_eq!(document.save().unwrap(), first);
    document.replace_state(&undo);
    assert_eq!(document.save().unwrap(), saved);
    assert_eq!(
        get_paragraph_text(document.paragraphs()[0]),
        "Read the draft at the page before Monday."
    );
}

#[test]
fn changing_the_text_back_restores_the_paragraph() {
    let (mut document, _) = edited(LINK, search("now", "later", false)).unwrap();
    let back = request(&document, search("later", "now", false));
    document.apply_edits(&back).unwrap().unwrap();
    check_saved(&document, &document.save().unwrap(), LINK);
}

#[test]
fn emptying_a_link_after_an_edit_beside_it_is_the_same_as_before_it() {
    let empty = json!({"op": "deleteText", "target": range(4, 12, "", false)["target"]});
    let (_, alone) = edited(LINK, empty.clone()).unwrap();
    let (mut document, _) = edited(LINK, search("now", "later", false)).unwrap();
    document
        .apply_edits(&request(&document, empty))
        .unwrap()
        .unwrap();
    let first = paragraph_xml(&alone).replace("now", "later");
    let last = paragraph_xml(&document.save().unwrap());
    assert_eq!(glyphs(&last).0, glyphs(&first).0);
}

#[test]
fn a_batch_reads_back_each_patched_paragraph() {
    let second = MARKED.replace(ID, "1A000011");
    let body = format!("{LINK}{second}");
    let mut document = Document::open(&package_with(&body)).unwrap();
    let mut inside = search("wo th", "X", false);
    inside["target"]["within"]["paraId"] = json!("1A000011");
    let edit = batch(&document, &[search("site", "page", false), inside]);
    document.apply_edits(&edit).unwrap().unwrap();
    let saved = document.save().unwrap();
    let expected = body.replace("site", "page").replace("wo th", "X");
    check_saved(&document, &saved, &expected);
    let reopened = Document::open(&saved).unwrap();
    assert_eq!(
        document.paragraphs()[1].content,
        reopened.paragraphs()[1].content
    );
}

#[test]
fn a_tracked_change_elsewhere_in_a_paragraph_with_a_link_is_refused_as_before() {
    let author = r#"w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z""#;
    let inserted = format!("<w:ins {author}><w:r><w:t>added</w:t></w:r></w:ins>");
    let deleted = format!("<w:del {author}><w:r><w:delText>gone</w:delText></w:r></w:del>");
    for change in [inserted, deleted] {
        for body in [
            LINK.replace("</w:p>", &format!("{change}</w:p>")),
            LINK.replacen("<w:r>", &format!("{change}<w:r>"), 1),
            LINK.replacen("</w:hyperlink>", &format!("{change}</w:hyperlink>"), 1),
        ] {
            let refusal = refused(&body, search("site", "page", false));
            let of_paragraph = matches!(
                refusal,
                Refusal::Save(Unsupported::Paragraph { paragraph: 0, .. })
            );
            assert!(of_paragraph, "{refusal:?} {body}");
        }
    }
}

/// Deleting the neighbour of a written paragraph could take one end of the range along.
#[test]
fn a_document_with_a_permission_range_keeps_both_its_ends() {
    let start = r#"<w:permStart w:id="7" w:edGrp="everyone"/>"#;
    let opened = LINK.replacen("<w:r>", &format!("{start}<w:r>"), 1);
    let neighbour = |start: &str| {
        format!(
            r#"<w:p w14:paraId="1A000011">{start}<w:r><w:t>d</w:t></w:r><w:permEnd w:id="7"/></w:p>"#
        )
    };
    for body in [
        format!("{opened}{}", neighbour("")),
        format!("{LINK}{}", neighbour(start)),
    ] {
        assert_save_refusal(refused(&body, search("site", "page", false)), "hyperlink");
    }
}

#[test]
fn a_refused_second_paragraph_rolls_back_the_batch() {
    let second = MARKED.replace(ID, "1A000011");
    let source = package_with(&format!("{LINK}{second}"));
    let mut document = Document::open(&source).unwrap();
    let version = document.version();
    let mut bad = search("two three", "X", false);
    bad["target"]["within"]["paraId"] = json!("1A000011");
    let edit = batch(&document, &[search("site", "page", false), bad]);
    for result in [
        document.validate_edits(&edit).map(|_| ()),
        document.apply_edits(&edit).map(|_| ()),
    ] {
        assert!(matches!(
            result,
            Err(Error::SessionSave(SessionSaveError::Unsupported(
                Unsupported::Paragraph { kind, .. }
            ))) if kind == "hyperlink" || kind == "bookmarks"
        ));
    }
    assert_eq!(document.version(), version);
    assert_eq!(document.save().unwrap(), source);
}

#[test]
fn stamping_a_save_preserves_the_patched_xml() {
    let (document, saved) = edited(READ, search("Friday", "Monday", false)).unwrap();
    let stamped = document
        .save_with_options(SaveOptions {
            now: "2026-03-01T10:00:00.000Z".into(),
            update_modified_date: true,
            modified_by: Some("Editor".into()),
        })
        .unwrap();
    check_saved(&document, &stamped, &READ.replace("Friday", "Monday"));
    assert_eq!(document_xml(&saved), document_xml(&stamped));
    let core = String::from_utf8(parts(&stamped).remove("docProps/core.xml").unwrap()).unwrap();
    assert!(core.contains("2026-03-01T10:00:00.000Z"));
    assert!(core.contains("<cp:lastModifiedBy>Editor</cp:lastModifiedBy>"));
}

#[test]
fn a_remote_text_edit_adopts_the_written_hyperlink() {
    let source = package_with(LINK);
    let mut sender = Document::open_collaborative(&source, 7).unwrap();
    let mut peer = Document::open_collaborative(&source, 8).unwrap();
    let edit = request(&sender, search("site", "page", false));
    sender.apply_edits(&edit).unwrap().unwrap();
    let update = sender
        .encode_diff_v1(&peer.encode_state_vector_v1().unwrap())
        .unwrap();
    assert!(peer.apply_update_v1(&update).unwrap());
    check_saved(&peer, &peer.save().unwrap(), &LINK.replace("site", "page"));
}

#[test]
fn resolving_a_suggestion_elsewhere_keeps_the_edited_link() {
    let (document, saved) = edited(READ, search("Friday", "Monday", false)).unwrap();
    for accept in [false, true] {
        let mut copy = document.fork();
        let mut step = search("Untouched", "Updated", true);
        step["target"]["within"]["paraId"] = json!("1A000099");
        let applied = copy.apply_edits(&request(&copy, step)).unwrap().unwrap();
        let target = ChangeTarget::Revision(applied.receipts[0].revision_ids[0].clone());
        if accept {
            copy.accept_change(&target).unwrap();
        } else {
            copy.reject_change(&target).unwrap();
        }
        assert_eq!(paragraph_xml(&copy.save().unwrap()), paragraph_xml(&saved));
        assert_eq!(
            copy.paragraphs()[0].content,
            document.paragraphs()[0].content
        );
    }
}

#[cfg(feature = "raster")]
#[test]
fn render_layout_links_the_edited_label() {
    use betteroffice_docx::Primitive;

    let (document, _) = edited(LINK, search("the site", "docs", false)).unwrap();
    let list = document
        .with_render_layout::<_, _, Error>(
            |layout| Ok(layout.display(&|_| true)),
            |list, _| Ok(list),
        )
        .unwrap();
    let mut label = String::new();
    for primitive in list.pages.iter().flat_map(|page| &page.primitives) {
        let (attrs, text) = match primitive {
            Primitive::Text(run) => (&run.attrs, &run.text),
            Primitive::GlyphRun(run) => (&run.attrs, &run.text),
            _ => continue,
        };
        if attrs.href.as_deref() == Some("https://example.com") {
            label.push_str(text);
        }
    }
    assert_eq!(label, "docs");
}

#[test]
fn a_range_across_a_field_is_refused_and_one_beside_it_is_written() {
    for suggest in [false, true] {
        for (start, end) in [(2, 8), (5, 6)] {
            let refusal = refused(FIELD, range(start, end, "X", suggest));
            assert_step_refusal(
                refusal,
                EditFailureCode::Unsupported,
                "includes a field at offset 5",
            );
        }
    }
    let end = FIELD_TEXT.encode_utf16().count() as u32;
    let paragraph = saved_paragraph(FIELD, range(7, end, "of nine", false));
    assert!(
        paragraph.contains(r#"<w:fldChar w:fldCharType="separate"/>"#),
        "{paragraph}"
    );
    assert!(paragraph.contains(r#"<w:instrText xml:space="preserve"> PAGE </w:instrText>"#));
    assert!(paragraph.ends_with(r#"<w:t xml:space="preserve"> of nine</w:t></w:r></w:p>"#));

    let paragraph = saved_paragraph(FIELD, range(7, end, "of nine", true));
    assert!(
        paragraph.contains("<w:delText>of ten</w:delText>"),
        "{paragraph}"
    );
    assert!(paragraph.contains("<w:t>of nine</w:t>"), "{paragraph}");
}

#[test]
fn a_range_into_a_content_control_is_refused_naming_it() {
    for suggest in [false, true] {
        let refusal = refused(CONTROL, range(4, 10, "X", suggest));
        assert_step_refusal(
            refusal,
            EditFailureCode::Unsupported,
            "includes a content control at offset 6",
        );
        let refusal = refused(CONTROL, search("Doe", "Roe", suggest));
        assert_step_refusal(refusal, EditFailureCode::MissingTarget, "was not found");
        assert_save_refusal(
            refused(CONTROL, search("signed", "approved", suggest)),
            "sdt",
        );
    }
}

#[test]
fn a_range_that_overlaps_another_authors_tracked_change_is_refused() {
    for suggest in [false, true] {
        let across = refused(REVISED, range(3, 12, "X", suggest));
        assert_step_refusal(
            across,
            EditFailureCode::TrackedRevisionConflict,
            "bridges hidden tracked content",
        );
        let inside = refused(REVISED, range(6, 9, "X", suggest));
        assert_step_refusal(
            inside,
            EditFailureCode::TrackedRevisionConflict,
            "overlaps a tracked change",
        );
    }
    for suggest in [false, true] {
        assert_save_refusal(refused(REVISED, search("tail", "end", suggest)), "ins");
    }
}

#[test]
fn text_beside_a_comment_range_is_refused_because_the_save_cannot_write_comments() {
    for suggest in [false, true] {
        for needle in ["ed wor", "after"] {
            let refusal = refused(COMMENTED, search(needle, "X", suggest));
            assert!(
                matches!(refusal, Refusal::Save(Unsupported::Comments)),
                "{refusal:?}"
            );
        }
    }
}

fn model_saved_paragraph(document: &mut Document) -> String {
    document.model_mut();
    let report = document.save_report().unwrap();
    assert!(report.whole_model_write);
    paragraph_xml(&report.bytes)
}

#[test]
fn the_model_keeps_links_and_bookmarks_of_a_patched_paragraph() {
    for (body, needle, with, kept) in [
        (
            LINK,
            "the site",
            "docs",
            r#"<w:hyperlink r:id="rIdLink" w:history="1">"#,
        ),
        (
            READ,
            "before Friday",
            "by Thursday",
            r#"<w:bookmarkStart w:id="1" w:name="b1"/><w:bookmarkEnd w:id="1"/>"#,
        ),
        (
            MARKED,
            "wo th",
            "X",
            r#"<w:bookmarkStart w:id="2" w:name="b2"/>"#,
        ),
    ] {
        let (mut document, saved) = edited(body, search(needle, with, false)).unwrap();
        let from_session = paragraph_xml(&saved);
        assert!(from_session.contains(kept), "{from_session}");

        let structured = document
            .export_structured(&betteroffice_docx::ExportOptions::new(
                betteroffice_docx::RevisionView::Accepted,
            ))
            .unwrap();
        let json = serde_json::to_string(&structured).unwrap();
        let content = &document.paragraphs()[0].content;
        let linked = content
            .iter()
            .any(|item| matches!(item, ParagraphContent::Inline(InlineNode::Hyperlink(_))));
        let marked = content
            .iter()
            .any(|item| matches!(item, ParagraphContent::Inline(InlineNode::BookmarkStart(_))));
        assert_eq!(linked, body != MARKED);
        assert_eq!(marked, body != LINK);
        assert_eq!(json.contains("example.com"), body != MARKED, "{json}");
        let from_model = model_saved_paragraph(&mut document);
        for part in [kept, with] {
            assert!(from_model.contains(part), "{from_model}");
        }
        if body == READ {
            assert!(
                from_model.contains(r#"<w:hyperlink r:id="rIdLink" w:history="1">"#),
                "{from_model}"
            );
        }
    }
}

/// A character with its run properties and the link around it.
type Glyph = (char, String, Option<String>);

/// The characters of a paragraph's XML, and its link and bookmark tags with their offsets.
fn glyphs(xml: &str) -> (Vec<Glyph>, Vec<(String, usize)>) {
    let (mut text, mut marks) = (Vec::new(), Vec::new());
    let (mut properties, mut link) = (String::new(), None);
    let mut rest = &xml[xml.find('>').unwrap() + 1..];
    while let Some(tag) = rest.strip_prefix('<') {
        let end = tag.find('>').unwrap();
        let (tag, after) = (&tag[..end], &tag[end + 1..]);
        rest = after;
        match tag.split([' ', '/']).find(|name| !name.is_empty()).unwrap() {
            "w:r" if !tag.starts_with('/') => properties.clear(),
            "w:rPr" if !tag.starts_with('/') && !tag.ends_with('/') => {
                let (inner, after) = rest.split_once("</w:rPr>").unwrap();
                properties = inner.to_owned();
                rest = after;
            }
            "w:t" if !tag.starts_with('/') && !tag.ends_with('/') => {
                let (inner, after) = rest.split_once("</w:t>").unwrap();
                let shown = inner.replace("&lt;", "<").replace("&amp;", "&");
                assert!(shown.trim() == shown || tag.contains("preserve"), "{xml}");
                text.extend(shown.chars().map(|c| (c, properties.clone(), link.clone())));
                rest = after;
            }
            "w:hyperlink" => {
                link = (!tag.starts_with('/')).then(|| tag.to_owned());
                marks.push((tag.to_owned(), text.len()));
            }
            "w:bookmarkStart" | "w:bookmarkEnd" => marks.push((tag.to_owned(), text.len())),
            _ => {}
        }
    }
    (text, marks)
}

/// What differs when `after` should be `before` with only `start..end` replaced. A link may go
/// with its whole text and the bookmarks inside, or later when it has none.
fn deviation(before: &str, after: &str, start: usize, end: usize, text: &str) -> Option<String> {
    let ((old, mut old_marks), (new, new_marks)) = (glyphs(before), glyphs(after));
    let typed = text.chars().count();
    let tell = |what: &str| {
        Some(format!(
            "{what}: {start}..{end} {text:?}\n{before}\n{after}"
        ))
    };
    if new.len() != old.len() - (end - start) + typed {
        return tell("length");
    }
    if new[..start] != old[..start] || new[start + typed..] != old[end..] {
        return tell("other text");
    }
    for (glyph, typed) in new[start..].iter().zip(text.chars()) {
        if glyph.0 != typed || (start < end && glyph.2 != old[start].2) {
            return tell("new text");
        }
    }
    if new_marks.len() < old_marks.len() {
        let mut open = None;
        let covered: Vec<_> = (old_marks.iter().enumerate())
            .filter_map(|(index, (tag, at))| match tag.as_str() {
                "/w:hyperlink" => open.take().map(|(from, opened)| (from, index, opened, *at)),
                tag if tag.starts_with("w:hyperlink") => {
                    open = Some((index, *at));
                    None
                }
                _ => None,
            })
            .filter(|(.., from, to)| from == to || (start <= *from && *to <= end))
            .flat_map(|(from, to, ..)| from..=to)
            .collect();
        let mut index = 0..;
        old_marks.retain(|_| !covered.contains(&index.next().unwrap()));
    }
    let placed = |at: usize, now: usize| {
        (at <= start && now == at) || (at >= end && now == at + typed - (end - start))
    };
    let kept = old_marks.len() == new_marks.len()
        && (old_marks.iter().zip(&new_marks))
            .all(|((tag, at), (new_tag, now))| tag == new_tag && placed(*at, *now));
    if kept { None } else { tell("marks") }
}

#[test]
fn every_range_edit_is_saved_exactly_or_refused_unchanged() {
    let run = |text: &str| format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#);
    let bold = |text: &str| format!("<w:r><w:rPr><w:b/></w:rPr><w:t>{text}</w:t></w:r>");
    let link = |inner: &str| format!(r#"<w:hyperlink r:id="rIdLink">{inner}</w:hyperlink>"#);
    let anchor = |inner: &str| format!(r#"<w:hyperlink w:anchor="b">{inner}</w:hyperlink>"#);
    let mark = |id: u32, inner: &str| {
        format!(
            r#"<w:bookmarkStart w:id="{id}" w:name="b{id}"/>{inner}<w:bookmarkEnd w:id="{id}"/>"#
        )
    };
    let shapes = [
        [run("ab "), link(&bold("cd")), run(" e")].concat(),
        [link(&run("abc")), run("de")].concat(),
        [run("ab"), link(&(bold("cd") + &run("ef")))].concat(),
        [run("a"), link(&run("bc")), link(&run("de")), run("f")].concat(),
        [run("a"), link(&run("bcd")), anchor(&run("ef")), bold("g")].concat(),
        [run("ab"), mark(1, &run("cde")), run("fg")].concat(),
        [run("ab"), mark(1, ""), bold("cd"), run("ef")].concat(),
        [run("a"), mark(1, &link(&run("bcd"))), run("ef")].concat(),
        [
            run("a"),
            mark(1, &(run("b") + &link(&run("cde")))),
            run("f"),
        ]
        .concat(),
    ];
    let (mut saves, mut refusals, mut later) = (0, 0, 0);
    let mut wrong = Vec::new();
    for shape in shapes {
        let body = format!(r#"<w:p w14:paraId="{ID}">{shape}</w:p>"#);
        let step = |start: usize, end: usize, text: &str| {
            let mut step = range(start as u32, end as u32, text, false);
            if text.is_empty() {
                step = json!({ "op": "deleteText", "target": step["target"] });
            } else if start == end {
                step["op"] = json!("insertText");
                step["at"] = json!("start");
            }
            step
        };
        let length = glyphs(&body).0.len();
        for start in 0..=length {
            for end in start..=length {
                for text in ["", "X&"] {
                    if start == end && text.is_empty() {
                        continue;
                    }
                    let Ok((mut document, saved)) = edited(&body, step(start, end, text)) else {
                        refusals += 1;
                        continue;
                    };
                    saves += 1;
                    let first = paragraph_xml(&saved);
                    wrong.extend(deviation(&body, &first, start, end, text));
                    let mut links = glyphs(&first).1;
                    let marked = !links.is_empty();
                    links.retain(|(tag, _)| tag.contains("w:hyperlink"));
                    if marked && links.chunks(2).all(|link| link[0].1 < link[1].1) {
                        let reopened = Document::open(&saved).unwrap();
                        if document.paragraphs()[0].content != reopened.paragraphs()[0].content {
                            wrong.push(format!("model: {start}..{end} {text:?}\n{body}\n{first}"));
                        }
                    }
                    let now = glyphs(&first).0.len();
                    if now == 0 {
                        continue;
                    }
                    let at = (start * 7 + end * 3 + 1) % now;
                    let next = request(&document, step(at, at + 1, "yz"));
                    let version = document.version();
                    match document.apply_edits(&next) {
                        Ok(Ok(_)) => {
                            later += 1;
                            let second = paragraph_xml(&document.save().unwrap());
                            wrong.extend(deviation(&first, &second, at, at + 1, "yz"));
                        }
                        _ => {
                            assert_eq!(document.version(), version);
                            assert_eq!(document.save().unwrap(), saved);
                        }
                    }
                }
            }
        }
    }
    assert!(wrong.is_empty(), "{}\n{}", wrong.len(), wrong.join("\n"));
    assert!(saves > 200 && refusals > 200 && later > 150);
}

#[test]
fn a_paragraph_in_locked_contents_is_refused_at_the_call_and_a_field_in_them_is_not() {
    const FIELD_ID: &str = "1A000020";
    let control = |properties: &str, content: &str| {
        format!(
            "<w:sdt><w:sdtPr>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"
        )
    };
    let line = |id: &str, text: &str| {
        format!(r#"<w:p w14:paraId="{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
    };
    let inside = line(ID, "Locked") + &control("", &line(FIELD_ID, "Field"));
    for lock in ["contentLocked", "sdtContentLocked"] {
        let source = package_with(&control(&format!(r#"<w:lock w:val="{lock}"/>"#), &inside));
        let mut document = Document::open(&source).unwrap();
        let refused = document.replace_paragraph_text(ID, "Changed");
        assert!(
            matches!(refused, Err(Error::Operation(OpError::LockedSdt))),
            "{lock}: {refused:?}"
        );
        document.replace_paragraph_text("1A000099", "Free").unwrap();
        let saved = document_xml(&document.save().unwrap());
        assert!(saved.contains("Locked") && saved.contains("Free"));
        assert!(!saved.contains("Changed"));
        document.replace_paragraph_text(FIELD_ID, "Filled").unwrap();
    }
}
