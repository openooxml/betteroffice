use std::collections::BTreeMap;

use betteroffice_docx::{
    ChangeTarget, Document, EditFailureCode, EditRequest, Error, ParagraphEditReason,
    SessionSaveError, Unsupported, get_paragraph_text,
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
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned(),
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

/// Replaces the one match of `needle` in the paragraph.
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

/// Replaces UTF-16 units `start..end` of the paragraph's accepted-view text.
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
    let request = json!({ "expectVersion": document.version().as_str(), "steps": [step] });
    EditRequest::from_json(&request.to_string())
        .unwrap()
        .unwrap()
}

#[derive(Debug)]
enum Refusal {
    /// The batch policy refused the step.
    Step(EditFailureCode, String),
    /// The native save cannot write the edited paragraph.
    Save(Unsupported),
}

/// Applies `step` to the paragraph of `body` and returns the document and its saved bytes, or the
/// refusal after checking that the refused edit changed nothing.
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
fn replace_paragraph_text_refuses_a_mixed_paragraph_and_points_at_range_edits() {
    for (body, reason) in [
        (READ, ParagraphEditReason::Hyperlink),
        (RUNS, ParagraphEditReason::MixedRuns),
        (MARKED, ParagraphEditReason::Bookmark),
        (FIELD, ParagraphEditReason::Field),
        (CONTROL, ParagraphEditReason::ContentControl),
        (REVISED, ParagraphEditReason::TrackedChange),
        (COMMENTED, ParagraphEditReason::Comment),
        (
            r#"<w:p w14:paraId="1A000010"><w:r><w:t>a</w:t><w:tab/><w:t>b</w:t></w:r></w:p>"#,
            ParagraphEditReason::NonTextRun,
        ),
    ] {
        let source = package_with(body);
        let mut document = Document::open(&source).unwrap();
        let version = document.version();
        for refused in [
            document.replace_paragraph_text(ID, "x"),
            document.replace_paragraph_text_at(0, "x"),
        ] {
            let Err(Error::MixedParagraphEdit {
                paragraph,
                reason: found,
            }) = &refused
            else {
                panic!("{refused:?}");
            };
            assert_eq!(*found, reason);
            assert!(!paragraph.is_empty());
            let message = refused.unwrap_err().to_string();
            assert!(message.contains("apply_edits"), "{message}");
            assert!(message.contains("ReplaceText"), "{message}");
            assert!(message.contains("Range or Search"), "{message}");
        }
        assert_eq!(document.version(), version);
        assert_eq!(document.save().unwrap(), source);
    }
}

#[test]
fn a_session_paragraph_that_is_not_plain_is_refused_with_its_reason() {
    let source = package_with(READ);
    let mut document = Document::open(&source).unwrap();
    let batch = request(&document, search("before Friday", "by Thursday", false));
    document.apply_edits(&batch).unwrap().unwrap();
    let refused = document.replace_paragraph_text(ID, "x");
    assert!(
        matches!(
            refused,
            Err(Error::MixedParagraphEdit {
                reason: ParagraphEditReason::Hyperlink,
                ..
            })
        ),
        "{refused:?}"
    );
    document
        .replace_paragraph_text("1A000099", "Edited")
        .unwrap();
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
    let source = package_with(REVISED);
    for (suggest, expected) in [
        (false, r#"<w:t xml:space="preserve"> end</w:t>"#),
        (true, "<w:delText>tail</w:delText>"),
    ] {
        let (_, saved) = edited(REVISED, search("tail", "end", suggest)).unwrap();
        let paragraph = paragraph_xml(&saved);
        assert!(paragraph.contains(expected), "{paragraph}");
        for kept in [
            r#"<w:ins w:id="11" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:t>added</w:t></w:r></w:ins>"#,
            r#"<w:del w:id="12" w:author="Source" w:date="2025-01-01T00:00:00Z"><w:r><w:delText>removed</w:delText></w:r></w:del>"#,
        ] {
            assert!(paragraph.contains(kept), "{paragraph}");
        }
        assert_untouched_kept(&source, &saved);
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

/// The XML of the first paragraph once `document` saves from its model alone.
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
        let linked = |paragraph: &betteroffice_docx::Paragraph| {
            paragraph.content.iter().any(|content| {
                matches!(
                    content,
                    betteroffice_docx::ParagraphContent::Inline(
                        betteroffice_docx::InlineNode::Hyperlink(_)
                    )
                )
            })
        };
        let marked = |paragraph: &betteroffice_docx::Paragraph| {
            paragraph.content.iter().any(|content| {
                matches!(
                    content,
                    betteroffice_docx::ParagraphContent::Inline(
                        betteroffice_docx::InlineNode::BookmarkStart(_)
                    )
                )
            })
        };
        assert_eq!(linked(document.paragraphs()[0]), body != MARKED);
        assert_eq!(marked(document.paragraphs()[0]), body != LINK);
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
