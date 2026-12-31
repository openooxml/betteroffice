use std::panic::{AssertUnwindSafe, catch_unwind};
use std::sync::Arc;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{
    RevisionNumbers, SessionSaveError, SessionSaveOptions, Unsupported,
};
use docx_edit::session::{EditSessionCore, EngineResult, Host};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, seed_from_docx};
use docx_parse::xml::{ParseBudget, ParseLimits, XmlElement, parse_xml};
use serde::Deserialize;
use serde_json::{Value, json};
use sha2::{Digest, Sha256};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use fixture::{NS, Package, para, run};

include!("support/bookmark_insert.rs");

const START: &str = r#"<w:bookmarkStart w:id="9" w:name="mark"/>"#;
const END: &str = r#"<w:bookmarkEnd w:id="9"/>"#;
const SECOND: &str = r#"<w:bookmarkStart w:id="10" w:name="other"/>"#;
const STOP: &str = r#"<w:bookmarkEnd w:id="10"/>"#;

fn package(content: &str, next: &str) -> Package {
    Package::new(
        &[
            para("1A000001", &run("Before")),
            para("1A000002", content),
            para("1A000003", next),
        ]
        .concat(),
    )
}

fn shapes() -> [(&'static str, Package); 16] {
    let single = |content: &str| package(content, &run("After"));
    let whole = |content: &str| single(&format!("{START}{content}{END}"));
    let text = run("Sample");
    let (a, b, c) = (run("Sa"), run("mp"), run("le"));
    let unicode = [run("A😀"), run("e\u{301}xy"), run("🟠B")].concat();
    let link = format!(r#"{a}<w:hyperlink w:anchor="_top">{b}</w:hyperlink>{c}"#);
    let field = format!(
        r#"{a}<w:fldSimple w:instr=" PAGE ">{}</w:fldSimple>{c}"#,
        run("1")
    );
    let tracked = format!(r#"{a}<w:ins w:id="11" w:author="Source">{b}</w:ins>{c}"#);
    let comment = single(&format!(
        r#"<w:commentRangeStart w:id="3"/>{START}{text}{END}<w:commentRangeEnd w:id="3"/><w:r><w:commentReference w:id="3"/></w:r>"#
    ))
    .part(
        "comments.xml",
        "rIdComments",
        "comments",
        "comments",
        &format!(
            r#"<w:comments {NS}><w:comment w:id="3" w:author="Source"><w:p>{}</w:p></w:comment></w:comments>"#,
            run("Note")
        ),
    );
    [
        ("whole", whole(&text)),
        ("collapsed_start", single(&format!("{START}{END}{text}"))),
        ("collapsed_end", single(&format!("{text}{START}{END}"))),
        (
            "collapsed_both",
            single(&format!("{START}{END}{text}{SECOND}{STOP}")),
        ),
        (
            "zero_width_start",
            single(&format!("{START}{}{END}{text}", run(""))),
        ),
        (
            "cross_paragraph",
            package(
                &format!("{START}{text}"),
                &format!("{}{END}{}", run("Af"), run("ter")),
            ),
        ),
        ("nested", whole(&format!("{a}{SECOND}{b}{STOP}{c}"))),
        (
            "overlapping",
            single(&format!("{START}{a}{SECOND}{b}{END}{c}{STOP}")),
        ),
        ("comment", comment),
        ("field", whole(&field)),
        ("hyperlink", whole(&link)),
        ("tracked", whole(&tracked)),
        ("unicode", whole(&unicode)),
        ("control_plain", single(&text)),
        ("control_unicode", single(&unicode)),
        ("control_hyperlink", single(&link)),
    ]
}

fn session(client: u64) -> EditSessionCore {
    let host = Host::new(Arc::new(|| 0), Arc::new(move || client), Arc::new(|| 0.0));
    EditSessionCore::new(client, host)
}

fn open(bytes: &[u8]) -> EngineResult<EditSessionCore> {
    let session = session(7);
    session.seed_from_docx(bytes, None)?;
    Ok(session)
}

fn save(session: &EditSessionCore) -> Result<Vec<u8>, SessionSaveError> {
    session
        .save_docx(&SessionSaveOptions::default())
        .map(|saved| saved.bytes)
}

fn document_xml(bytes: &[u8]) -> Result<Vec<u8>, String> {
    ooxml_opc::unzip_parts(bytes)?
        .into_iter()
        .find_map(|(path, xml)| (path == "word/document.xml").then_some(xml))
        .ok_or_else(|| "missing-document".to_owned())
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
enum Edit {
    None,
    InsertStart,
    InsertEnd,
    InsertMiddle,
    ReplaceAll,
    DeleteAll,
    EnterStart,
    EnterMiddle,
    EnterEnd,
    JoinPrevious,
    JoinNext,
}

const EDITS: [Edit; 11] = [
    Edit::None,
    Edit::InsertStart,
    Edit::InsertEnd,
    Edit::InsertMiddle,
    Edit::ReplaceAll,
    Edit::DeleteAll,
    Edit::EnterStart,
    Edit::EnterMiddle,
    Edit::EnterEnd,
    Edit::JoinPrevious,
    Edit::JoinNext,
];
const REQUIRED_BOOKMARK_SAVES: &[&str] = &[
    "collapsed_start/DeleteAll",
    "collapsed_start/InsertMiddle",
    "collapsed_start/InsertStart",
    "whole/DeleteAll",
    "whole/InsertMiddle",
    "whole/InsertStart",
];

fn expected_change(shape: &str, edit: Edit) -> (String, String, usize) {
    let text = match edit {
        Edit::DeleteAll => "",
        Edit::InsertStart => "New 😀Sample",
        Edit::InsertMiddle => "SamNew 😀ple",
        _ => unreachable!(),
    };
    let end = if shape == "collapsed_start" {
        0
    } else {
        text.encode_utf16().count()
    };
    (run("Sample"), run(text), end)
}

#[derive(Deserialize)]
#[serde(rename_all = "camelCase")]
struct Span {
    para_id: String,
    length: u32,
}

type TestResult<T> = Result<T, Box<dyn std::error::Error>>;

fn apply(session: &EditSessionCore, edit: Edit) -> TestResult<()> {
    let spans: Vec<Span> = serde_json::from_str(&session.paragraph_spans("body")?)?;
    let [previous, target, _, ..] = spans.as_slice() else {
        return Err("missing-paragraph".into());
    };
    let id = &target.para_id;
    let end = target.length;
    let insert = |at| session.insert_text("body", id, at, "New 😀", None, None);
    let enter = |at| session.split_paragraph("body", id, at, None, None);
    match edit {
        Edit::None => return Ok(()),
        Edit::InsertStart => insert(0),
        Edit::InsertEnd => insert(end),
        Edit::InsertMiddle => insert(end / 2),
        Edit::ReplaceAll => session.replace_range("body", id, 0, id, end, "New", None, None),
        Edit::DeleteAll => session.delete_range("body", id, 0, id, end, None, None),
        Edit::EnterStart => enter(0),
        Edit::EnterMiddle => enter(end / 2),
        Edit::EnterEnd => enter(end),
        Edit::JoinPrevious => session.merge_paragraphs("body", &previous.para_id, None, None),
        Edit::JoinNext => session.merge_paragraphs("body", id, None, None),
    }?;
    Ok(())
}

#[derive(Deserialize)]
struct Paragraph {
    text: String,
    properties: Properties,
}

#[derive(Deserialize)]
struct Properties {
    #[serde(default)]
    bookmarks: Vec<Marker>,
}

#[derive(Deserialize)]
#[serde(tag = "kind", rename_all = "lowercase")]
enum Marker {
    Start { id: f64, name: String, offset: f64 },
    End { id: f64, offset: f64 },
}

fn summary(session: &EditSessionCore) -> TestResult<(String, Vec<String>)> {
    let paragraphs: Vec<Paragraph> = serde_json::from_str(&session.paragraphs("body")?)?;
    let mut texts = Vec::new();
    let mut starts = Vec::new();
    let mut ends = Vec::new();
    for (p, paragraph) in paragraphs.into_iter().enumerate() {
        texts.push(paragraph.text);
        for marker in paragraph.properties.bookmarks {
            match marker {
                Marker::Start { id, name, offset } => starts.push((id, name, p, offset)),
                Marker::End { id, offset } => ends.push((id, p, offset)),
            }
        }
    }
    let mut ranges = Vec::new();
    for (id, name, p, start) in starts {
        let Some(index) = ends.iter().position(|&(other, _, _)| other == id) else {
            ranges.push(format!("{name}#{id}:p{p}:{start}-?"));
            continue;
        };
        let (_, q, end) = ends.remove(index);
        ranges.push(format!("{name}#{id}:p{p}:{start}-p{q}:{end}"));
    }
    for (id, p, end) in ends {
        ranges.push(format!("#{id}:?-p{p}:{end}"));
    }
    let bookmarks = if ranges.is_empty() {
        "-".to_owned()
    } else {
        ranges.join(",")
    };
    Ok((bookmarks, texts))
}

fn short(message: &str) -> String {
    message
        .chars()
        .take(64)
        .map(|c| if c.is_whitespace() { '_' } else { c })
        .collect()
}

fn reason(error: SessionSaveError) -> String {
    short(&match error {
        SessionSaveError::Unsupported(Unsupported::Paragraph { family, kind, .. }) => {
            format!("Paragraph/{family:?}/{kind}")
        }
        SessionSaveError::Unsupported(Unsupported::Story { family, kind }) => {
            format!("Story/{family:?}/{kind}")
        }
        SessionSaveError::Unsupported(other) => format!("{other:?}"),
        other => format!("{other:?}"),
    })
}

#[test]
fn boundary_bookmark_matrix() {
    let mut failures = Vec::new();
    for (shape, fixture) in shapes() {
        let source = fixture.bytes();
        for edit in EDITS {
            let case = format!("{shape}/{edit:?}");
            let mut stored = "-".to_owned();
            let mut saved = "-".to_owned();
            let mut hash = "-".to_owned();
            let bookmarked = REQUIRED_BOOKMARK_SAVES.contains(&case.as_str());
            let required = edit == Edit::None
                || matches!(shape, "control_plain" | "control_unicode")
                || (edit == Edit::EnterEnd && shape != "comment")
                || bookmarked;
            let result = catch_unwind(AssertUnwindSafe(|| -> Result<String, String> {
                let session = open(&source).map_err(|e| short(&format!("open-failed:{e}")))?;
                apply(&session, edit).map_err(|e| short(&format!("edit-failed:{e}")))?;
                let (bookmarks, texts) =
                    summary(&session).map_err(|e| short(&format!("summary-failed:{e}")))?;
                stored = bookmarks;
                let bytes = match save(&session) {
                    Ok(_) if !required && !shape.starts_with("control_") => {
                        return Err("expected refusal".to_owned());
                    }
                    Ok(bytes) => bytes,
                    Err(e) if required => return Err(format!("refused:{}", reason(e))),
                    Err(e) => {
                        assert_matrix_refusal(shape, edit, &e);
                        return Ok(format!("refused:{}", reason(e)));
                    }
                };
                let xml = document_xml(&bytes)?;
                hash = format!("{:x}", Sha256::digest(&xml));
                if edit == Edit::None && bytes != source {
                    return Err("unedited package changed".to_owned());
                }
                if bookmarked {
                    let (before, after, end) = expected_change(shape, edit);
                    let original = String::from_utf8(document_xml(&source)?)
                        .map_err(|error| error.to_string())?;
                    if xml != original.replacen(&before, &after, 1).as_bytes() {
                        return Err("unexpected document bytes".to_owned());
                    }
                    if stored != format!("mark#9:p1:0-p1:{end}") {
                        return Err(format!("unexpected bookmark {stored}"));
                    }
                }
                let reopened =
                    open(&bytes).map_err(|e| short(&format!("open-failed:reopen/{e}")))?;
                let (bookmarks, reopened_texts) =
                    summary(&reopened).map_err(|e| short(&format!("summary-failed:reopen/{e}")))?;
                saved = bookmarks;
                if texts != reopened_texts {
                    failures.push(format!(
                        "{case} texts={texts:?} reopened={reopened_texts:?}"
                    ));
                }
                if saved != stored {
                    failures.push(format!("{case} stored={stored} saved={saved}"));
                }
                match save(&reopened) {
                    Ok(round_trip) if round_trip == bytes => {}
                    Ok(_) => failures.push(format!("{case} round trip changed bytes")),
                    Err(e) => failures.push(format!("{case} round trip refused:{}", reason(e))),
                }
                Ok("saved".to_owned())
            }))
            .unwrap_or_else(|_| Err("panic".to_owned()));
            let status = result.unwrap_or_else(|error| {
                failures.push(format!("{case} {error}"));
                error
            });
            println!("MATRIX {case} {status} stored={stored} saved={saved} {hash}");
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

fn assert_matrix_refusal(shape: &str, edit: Edit, error: &SessionSaveError) {
    let SessionSaveError::Unsupported(actual) = error else {
        panic!("unexpected save error {error:?}");
    };
    if shape == "comment" {
        assert_eq!(*actual, Unsupported::Comments);
        return;
    }
    let paragraph = match (shape, edit) {
        (_, Edit::JoinPrevious) => 0,
        ("collapsed_start" | "collapsed_both" | "zero_width_start", Edit::EnterStart) => 1,
        (_, Edit::EnterStart) | ("collapsed_end", Edit::EnterMiddle) => 2,
        _ => 1,
    };
    let (family, kind) = match (shape, edit) {
        ("field", Edit::JoinPrevious | Edit::EnterStart) => {
            (ProjectionFamily::Fields, "unsourcedField")
        }
        (_, Edit::DeleteAll | Edit::ReplaceAll) => (ProjectionFamily::Markers, "bookmarks"),
        ("hyperlink" | "control_hyperlink", _) => (ProjectionFamily::Fields, "hyperlink"),
        ("tracked", _) => (ProjectionFamily::Markers, "ins"),
        _ => (ProjectionFamily::Markers, "bookmarks"),
    };
    assert_eq!(
        *actual,
        Unsupported::Paragraph {
            family,
            kind: kind.to_owned(),
            paragraph,
        }
    );
}

#[test]
fn boundary_bookmark_peer_saves_identical_bytes() -> TestResult<()> {
    let source = package(&format!("{START}{}{END}", run("Sample")), &run("After")).bytes();
    let origin = open(&source)?;
    apply(&origin, Edit::InsertStart)?;
    let peer = session(17);
    peer.bootstrap_peer(
        &origin.encode_state(),
        &origin.encode_peer_metadata()?,
        Some(source),
    )?;
    assert_eq!(save(&origin)?, save(&peer)?);
    Ok(())
}

#[test]
fn concurrent_bookmark_prepends_are_lossless_or_refused() -> TestResult<()> {
    let source = package(&format!("{START}{}{END}", run("Sample")), &run("After")).bytes();
    let left = open(&source)?;
    let right = session(17);
    right.bootstrap_peer(
        &left.encode_state(),
        &left.encode_peer_metadata()?,
        Some(source.clone()),
    )?;
    left.insert_text("body", "1A000002", 0, "X", None, None)?;
    right.insert_text("body", "1A000002", 0, "Y", None, None)?;
    let x = left.encode_diff(&right.encode_state_vector())?;
    let y = right.encode_diff(&left.encode_state_vector())?;
    left.apply_update(&y)?;
    right.apply_update(&x)?;
    let merged = summary(&left)?;
    assert_eq!(summary(&right)?, merged);
    let text = &merged.1[1];
    assert!(matches!(text.as_str(), "XYSample" | "YXSample"));
    for doc in [&left, &right] {
        match save(doc) {
            Ok(bytes) => {
                assert_only_text_changed(&source, &bytes, "Sample", text)?;
                assert_eq!(summary(&open(&bytes)?)?, merged);
            }
            Err(error) => assert_paragraph_error(&error, ProjectionFamily::Markers, "bookmarks"),
        }
    }
    Ok(())
}

#[test]
fn deleting_enclosed_text_across_a_permission_range_is_refused() -> TestResult<()> {
    let content = format!(
        r#"{START}{}<w:permStart w:id="4" w:edGrp="everyone"/>{}<w:permEnd w:id="4"/>{}{END}"#,
        run("Sa"),
        run("mp"),
        run("le")
    );
    let session = open(&package(&content, &run("After")).bytes())?;
    apply(&session, Edit::DeleteAll)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn formatting_an_enclosing_bookmark_is_refused_with_or_without_typing() -> TestResult<()> {
    let source = package(&format!("{START}{}{END}", run("Sample")), &run("After")).bytes();
    let session = open(&source)?;
    session.set_paragraph_attr("1A000002", "alignment", r#""center""#)?;
    assert_bookmark_refusal(&session);
    apply(&session, Edit::InsertMiddle)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn renaming_a_bookmark_during_a_text_patch_is_refused() -> TestResult<()> {
    let source = package(&format!("{START}{}{END}", run("Sample")), &run("After")).bytes();
    let markers = concat!(
        r#"[{"kind":"start","name":"renamed","id":9,"offset":0},"#,
        r#"{"kind":"end","id":9,"offset":12}]"#,
    );
    let session = open(&source)?;
    apply(&session, Edit::InsertStart)?;
    session.set_paragraph_attr("1A000002", "bookmarks", markers)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn retyping_after_saving_a_deletion_is_refused_before_and_after_reopen() -> TestResult<()> {
    let content = format!("{START}{END}{}", run("Beta"));
    let session = open(&package(&content, &run("After")).bytes())?;
    session.delete_range("body", "1A000002", 0, "1A000002", 4, None, None)?;
    let saved = save(&session)?;
    let reopened = open(&saved)?;
    for doc in [&session, &reopened] {
        doc.insert_text("body", "1A000002", 0, "XBeta", None, None)?;
        assert_bookmark_refusal(doc);
    }
    Ok(())
}

#[test]
fn plain_text_without_bookmarks_keeps_the_ordinary_save_bytes() -> TestResult<()> {
    let source = package(&run("Sample"), &run("After")).bytes();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source)?;
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-01T00:00:00Z"),
        Position::new("body", 10),
        "New 😀",
        FormatPolicy::Inherit,
    )?;
    let mut request = doc
        .save_docx_request(&SessionSaveOptions::default())?
        .unwrap();
    request.paragraph_ids = Some(doc.paragraph_save_plan().into());
    let ordinary = docx_parse::write_docx_s13(request, &source)?;
    let saved = doc.save_docx()?.bytes;
    assert_eq!(saved, ordinary);
    let expected = package(&run("SamNew 😀ple"), &run("After")).bytes();
    assert_eq!(document_xml(&saved)?, document_xml(&expected)?);
    Ok(())
}

#[test]
fn a_second_disjoint_insert_is_refused_after_saving_an_enclosing_bookmark() -> TestResult<()> {
    let marked = |text| package(&format!("{START}{}{END}", run(text)), &run("After")).bytes();
    let session = open(&marked("Sample"))?;
    apply(&session, Edit::InsertStart)?;
    let first = save(&session)?;
    assert_eq!(
        document_xml(&first)?,
        document_xml(&marked("New 😀Sample"))?
    );
    session.insert_text("body", "1A000002", 9, "!", None, None)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

fn prepend(fixture: Package, text: &str) -> TestResult<EditSessionCore> {
    let session = open(&fixture.bytes())?;
    if has_forbidden_xml_char(text) {
        let peer = EditingDoc::new(8);
        peer.apply_update_v1(&session.encode_state())?;
        let at = peer.locate(&docx_edit::Loc::new("body", "1A000002", 0))?;
        insert(&peer, at.index, text);
        session.apply_update(&peer.encode_diff_v1(&session.encode_state_vector())?)?;
    } else {
        session.insert_text("body", "1A000002", 0, text, None, None)?;
    }
    Ok(session)
}

fn saved_paragraph(bytes: &[u8], index: usize) -> TestResult<XmlElement> {
    let xml = document_xml(bytes)?;
    let limits = ParseLimits::default();
    let mut budget = ParseBudget::new(&limits);
    let document = parse_xml(&xml, "word/document.xml", &mut budget)?;
    let body = document.root().unwrap().child("w", "body").unwrap();
    Ok(body.children_named("w", "p").nth(index).unwrap().clone())
}

fn assert_paragraph_refusal(session: &EditSessionCore, family: ProjectionFamily, kind: &str) {
    let error = save(session).expect_err("expected a paragraph refusal");
    assert_paragraph_error(&error, family, kind);
}

fn assert_paragraph_error(error: &SessionSaveError, family: ProjectionFamily, kind: &str) {
    assert!(
        matches!(
            error,
            SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: actual,
                kind: reason,
                paragraph: 1,
            }) if *actual == family && reason == kind
        ),
        "{error:?}"
    );
}

fn assert_bookmark_refusal(session: &EditSessionCore) {
    assert_paragraph_refusal(session, ProjectionFamily::Markers, "bookmarks");
}

fn assert_first_bookmark_refusal(error: SessionSaveError) {
    assert!(
        matches!(
            &error,
            SessionSaveError::Unsupported(Unsupported::Paragraph {
                family: ProjectionFamily::Markers,
                kind,
                paragraph: 0,
            }) if kind == "bookmarks"
        ),
        "{error:?}"
    );
}

fn assert_only_text_changed(
    baseline: &[u8],
    saved: &[u8],
    before: &str,
    after: &str,
) -> TestResult<()> {
    let mut expected = ooxml_opc::unzip_parts(baseline)?;
    let (_, body) = expected
        .iter_mut()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    let xml = std::str::from_utf8(body)?;
    let target = format!(">{before}</w:t>");
    assert_eq!(xml.matches(&target).count(), 1);
    *body = xml
        .replace(&target, &format!(">{after}</w:t>"))
        .into_bytes();
    assert_eq!(ooxml_opc::unzip_parts(saved)?, expected);
    Ok(())
}

fn prepend_x(doc: &EditingDoc) -> TestResult<()> {
    doc.insert_text(
        &EditCtx::local("Editor", "2026-01-01T00:00:00Z"),
        Position::new("body", 0),
        "X",
        FormatPolicy::Inherit,
    )?;
    Ok(())
}

fn bookmarked_doc_with_core() -> TestResult<EditingDoc> {
    let mut parts = Package::new(&para("1A000001", &format!("{START}{BETA}{END}"))).parts();
    parts.push((
        "docProps/core.xml".to_owned(),
        br#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:lastModifiedBy xml:space="preserve"> Original </cp:lastModifiedBy></cp:coreProperties>"#.to_vec(),
    ));
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &ooxml_opc::rezip_parts(&parts)?)?;
    Ok(doc)
}

#[test]
fn prepending_keeps_the_persisted_bookmarked_paragraph_id() -> TestResult<()> {
    let source = Package::new(&format!("<w:p>{START}{BETA}{END}</w:p>")).bytes();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source)?;
    let ids = doc.persist_paragraph_ids().unwrap();
    let id = &ids.assignments[0].ooxml_para_id;
    prepend_x(&doc)?;
    let saved = doc.save_docx()?.bytes;
    let paragraph = saved_paragraph(&saved, 0)?;
    assert_eq!(paragraph.attributes.get("w14:paraId"), Some(id));
    let expected = Package::new(&para(id, &format!("{START}{BETA}{END}"))).bytes();
    assert_only_text_changed(&expected, &saved, "Beta", "XBeta")
}

#[test]
fn persisting_another_paragraph_id_keeps_the_bookmark_refusal() -> TestResult<()> {
    let body = format!("<w:p>{START}{BETA}{END}</w:p><w:p>{BETA}</w:p>");
    let source = Package::new(&body).bytes();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source)?;
    assert_eq!(doc.persist_paragraph_ids().unwrap().assignments.len(), 2);
    prepend_x(&doc)?;
    assert_first_bookmark_refusal(doc.save_docx().unwrap_err());
    Ok(())
}

#[test]
fn revision_id_validation_precedes_the_bookmark_refusal() -> TestResult<()> {
    let doc = bookmarked_doc_with_core()?;
    prepend_x(&doc)?;
    let mut options = SessionSaveOptions::default();
    let numbers = RevisionNumbers {
        insertion: Some(101),
        deletion: None,
    };
    options.revision_ids.insert("first".to_owned(), numbers);
    assert_first_bookmark_refusal(doc.save_docx_with_options(&options).unwrap_err());
    options.revision_ids.insert("second".to_owned(), numbers);
    assert!(matches!(
        doc.save_docx_with_options(&options),
        Err(SessionSaveError::Write(message))
            if message == "mapped revision id 101 is shared by multiple revisions"
    ));
    Ok(())
}

#[test]
fn stamping_a_bookmark_with_preserved_last_modified_by_is_refused() -> TestResult<()> {
    let doc = bookmarked_doc_with_core()?;
    prepend_x(&doc)?;
    for author in ["Ada", "A\u{1}B"] {
        let options = SessionSaveOptions {
            modified_by: Some(author.to_owned()),
            ..Default::default()
        };
        assert_first_bookmark_refusal(doc.save_docx_with_options(&options).unwrap_err());
    }
    let options = SessionSaveOptions {
        update_modified_date: true,
        ..Default::default()
    };
    assert_first_bookmark_refusal(doc.save_docx_with_options(&options).unwrap_err());
    Ok(())
}

fn header_parts(id: &str) -> Vec<(String, Vec<u8>)> {
    let header_text = para("10000002", &run("Header"));
    let header = format!(r#"<w:hdr {NS}>{header_text}</w:hdr>"#);
    let body = format!(
        r#"{}<w:sectPr><w:headerReference r:id="{id}" w:type="default"/></w:sectPr>"#,
        para("10000001", &format!("{START}{}{END}", run("Body")))
    );
    Package::new(&body)
        .part("header1.xml", id, "header", "header", &header)
        .parts()
}

fn assert_header_preserved(parts: &[(String, Vec<u8>)]) -> TestResult<()> {
    let source = ooxml_opc::rezip_parts(parts)?;
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source)?;
    prepend_x(&doc)?;
    let saved = doc.save_docx()?;
    assert_eq!(saved.report.changed_parts, ["word/document.xml"]);
    assert!(saved.report.kept_unchanged.is_empty());
    assert!(saved.report.kept_paragraphs.is_empty());
    assert!(saved.report.structure_dropped.is_empty());
    assert_only_text_changed(&source, &saved.bytes, "Body", "XBody")
}

#[test]
fn bookmark_save_preserves_single_quoted_header_attributes() -> TestResult<()> {
    assert_header_preserved(&header_parts("rId0"))?;
    for (part, attr) in [
        ("word/_rels/document.xml.rels", r#"Id="rId0""#),
        ("[Content_Types].xml", r#"PartName="/word/header1.xml""#),
    ] {
        let mut parts = header_parts("rId0");
        let (_, bytes) = parts.iter_mut().find(|(path, _)| path == part).unwrap();
        let xml = std::str::from_utf8(bytes)?;
        assert_eq!(xml.matches(attr).count(), 1);
        *bytes = xml.replace(attr, &attr.replace('"', "'")).into_bytes();
        assert_header_preserved(&parts)?;
    }
    Ok(())
}

#[test]
fn bookmark_save_preserves_a_non_ascii_header_relationship_id() -> TestResult<()> {
    assert_header_preserved(&header_parts("rIdé"))
}

#[test]
fn native_bookmark_save_rejects_explicit_ids_beside_saved_ids() -> TestResult<()> {
    let doc = bookmarked_doc_with_core()?;
    let stamp = SessionSaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..Default::default()
    };
    assert!(doc.save_docx_request(&stamp)?.is_some());
    prepend_x(&doc)?;
    let mut options = SessionSaveOptions::default();
    options.revision_ids.insert(
        "revision".to_owned(),
        RevisionNumbers {
            insertion: Some(101),
            deletion: None,
        },
    );
    assert!(matches!(
        doc.save_docx_with_options(&options),
        Err(SessionSaveError::Write(message))
            if message == "explicit revision ids need a session that holds no saved revision ids"
    ));
    Ok(())
}

#[test]
fn header_edits_precede_bookmark_admission() -> TestResult<()> {
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &ooxml_opc::rezip_parts(&header_parts("rId0"))?)?;
    prepend_x(&doc)?;
    let at = doc.paragraph_mark_position("10000002")?;
    doc.insert_text(&EditCtx::local("", ""), at, "Y", FormatPolicy::Inherit)?;
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Part { part })) if part == "word/header1.xml"
    ));
    Ok(())
}

#[test]
fn native_bookmark_save_preserves_the_explicit_revision_id_refusal() -> TestResult<()> {
    let doc = bookmarked_doc_with_core()?;
    let baseline = doc.save_docx()?.bytes;
    let stamp = SessionSaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..Default::default()
    };
    assert!(doc.save_docx_request(&stamp)?.is_some());
    prepend_x(&doc)?;
    let saved = doc.save_docx()?.bytes;
    assert_only_text_changed(&baseline, &saved, "Beta", "XBeta")?;
    let mut explicit = SessionSaveOptions::default();
    explicit.revision_ids.insert(
        "revision".to_owned(),
        RevisionNumbers {
            insertion: Some(101),
            deletion: None,
        },
    );
    assert!(matches!(
        doc.save_docx_request(&explicit),
        Err(SessionSaveError::Write(message))
            if message == "explicit revision ids need a session that holds no saved revision ids"
    ));
    Ok(())
}

fn join_next(next: &str) -> TestResult<EditSessionCore> {
    let fixture = package(&format!("{START}{END}{}", run("Sample")), next);
    let session = open(&fixture.bytes())?;
    apply(&session, Edit::JoinNext)?;
    Ok(session)
}

const PTAB_RUN: &str = r#"<w:r><w:t>A</w:t><w:ptab w:alignment="right" w:relativeTo="margin" w:leader="none"/><w:t>B</w:t></w:r>"#;

#[test]
fn joining_plain_text_into_a_paragraph_with_a_collapsed_bookmark_is_refused() -> TestResult<()> {
    assert_bookmark_refusal(&join_next(&run("After"))?);
    Ok(())
}

#[test]
fn joining_a_paragraph_with_a_bookmark_inside_a_hyperlink_is_refused() -> TestResult<()> {
    let next = format!(
        r#"{}<w:hyperlink w:anchor="_top">{SECOND}{STOP}</w:hyperlink>"#,
        run("After")
    );
    assert_bookmark_refusal(&join_next(&next)?);
    Ok(())
}

#[test]
fn joining_a_paragraph_with_a_positioned_tab_is_refused() -> TestResult<()> {
    assert_bookmark_refusal(&join_next(PTAB_RUN)?);
    Ok(())
}

#[test]
fn prepending_before_a_bookmark_inside_an_empty_hyperlink_is_refused() -> TestResult<()> {
    let content = format!(
        r#"{START}{END}{}<w:hyperlink w:anchor="_top">{SECOND}{STOP}</w:hyperlink>"#,
        run("Sample")
    );
    assert_bookmark_refusal(&prepend(package(&content, &run("After")), "X")?);
    Ok(())
}

#[test]
fn prepending_before_bookmarked_hyperlink_text_is_refused() -> TestResult<()> {
    let content = format!(
        r#"{START}{END}{}<w:hyperlink w:anchor="_top">{SECOND}{}{STOP}</w:hyperlink>"#,
        run("Sample"),
        run("Link")
    );
    let session = prepend(package(&content, &run("After")), "X")?;
    assert_paragraph_refusal(&session, ProjectionFamily::Fields, "hyperlink");
    Ok(())
}

#[test]
fn prepending_to_a_bookmarked_positioned_tab_is_refused() -> TestResult<()> {
    let fixture = package(&format!("{START}{PTAB_RUN}{END}"), &run("After"));
    assert_bookmark_refusal(&prepend(fixture, "X")?);
    Ok(())
}

#[test]
fn prepending_to_a_bookmarked_run_keeps_its_border_or_refuses() -> TestResult<()> {
    let bordered = r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="8"/></w:rPr><w:t>Beta</w:t></w:r>"#;
    let fixture = package(&format!("{START}{bordered}{END}"), &run("After"));
    let source = fixture.bytes();
    match save(&prepend(fixture, "X")?) {
        Ok(bytes) => assert_eq!(
            document_xml(&bytes)?,
            String::from_utf8(document_xml(&source)?)?
                .replace("Beta", "XBeta")
                .as_bytes()
        ),
        Err(error) => assert_paragraph_error(&error, ProjectionFamily::Markers, "bookmarks"),
    }
    Ok(())
}

#[test]
fn prepending_to_bookmarked_text_keeps_second_run_shading_or_refuses() -> TestResult<()> {
    let shaded = r#"<w:r><w:rPr><w:shd w:val="solid" w:color="FF0000"/></w:rPr><w:t>B</w:t></w:r>"#;
    let content = format!("{START}{}{shaded}{END}", run("A"));
    let session = prepend(package(&content, &run("After")), "X")?;
    match save(&session) {
        Ok(bytes) => {
            let expected = package(&format!("{START}{}{shaded}{END}", run("XA")), &run("After"));
            assert_eq!(document_xml(&bytes)?, document_xml(&expected.bytes())?);
            let paragraph = saved_paragraph(&bytes, 1)?;
            let shaded_run = paragraph
                .children_named("w", "r")
                .find(|run| run.text_content().contains('B'))
                .expect("missing run containing B");
            assert!(
                shaded_run
                    .child("w", "rPr")
                    .and_then(|props| props.child("w", "shd"))
                    .is_some()
            );
        }
        Err(error) => assert_paragraph_error(&error, ProjectionFamily::Markers, "bookmarks"),
    }
    Ok(())
}

#[test]
fn editing_bookmarked_and_following_bordered_text_is_refused() -> TestResult<()> {
    let next = r#"<w:r><w:rPr><w:bdr w:val="single" w:sz="8"/></w:rPr><w:t>Next</w:t></w:r>"#;
    let fixture = package(&format!("{START}{}{END}", run("Beta")), next);
    let session = prepend(fixture, "X")?;
    session.insert_text("body", "1A000003", 2, "Y", None, None)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn bookmarked_paragraph_alignment_never_writes_forbidden_controls() -> TestResult<()> {
    let fixture = package(&format!("{START}{}{END}", run("Beta")), &run("After"));
    let session = open(&fixture.bytes())?;
    session.set_paragraph_attrs(
        "body",
        "1A000002",
        0,
        "1A000002",
        4,
        r#"{"alignment":"A\u0001B"}"#,
        None,
        None,
    )?;
    session.insert_text("body", "1A000002", 0, "X", None, None)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn prepending_to_a_centered_bookmark_keeps_first_line_indent_or_refuses() -> TestResult<()> {
    let content = format!(
        r#"<w:pPr><w:jc w:val="center"/></w:pPr>{START}{}{END}"#,
        run("Beta")
    );
    let session = open(&package(&content, &run("After")).bytes())?;
    session.set_paragraph_attrs(
        "body",
        "1A000002",
        0,
        "1A000002",
        4,
        r#"{"indentFirstLine":360}"#,
        None,
        None,
    )?;
    session.insert_text("body", "1A000002", 0, "X", None, None)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn splitting_at_a_collapsed_bookmark_never_writes_inserted_controls() -> TestResult<()> {
    let content = format!("{START}{END}{}", run("Sample"));
    let session = open(&Package::new(&para("1A000002", &content)).bytes())?;
    session.split_paragraph("body", "1A000002", 0, None, None)?;
    let spans: Vec<Span> = serde_json::from_str(&session.paragraph_spans("body")?)?;
    session.insert_text("body", &spans[1].para_id, 0, "\u{1}", None, None)?;
    assert_first_bookmark_refusal(save(&session).unwrap_err());
    Ok(())
}

#[test]
fn prepending_to_a_bookmark_displaced_by_custom_xml_is_refused() -> TestResult<()> {
    let content = format!(
        r#"<w:bookmarkStart w:id="9" w:name="mark" w:displacedByCustomXml="next"/>{}<w:bookmarkEnd w:id="9" w:displacedByCustomXml="prev"/>"#,
        run("Beta")
    );
    assert_bookmark_refusal(&prepend(package(&content, &run("After")), "X")?);
    Ok(())
}

#[test]
fn prepending_to_a_bookmark_with_a_zero_padded_id_is_refused() -> TestResult<()> {
    let content = format!(
        r#"<w:bookmarkStart w:id="007" w:name="mark"/>{}<w:bookmarkEnd w:id="007"/>"#,
        run("Beta")
    );
    assert_bookmark_refusal(&prepend(package(&content, &run("After")), "X")?);
    Ok(())
}

#[test]
fn prepending_to_a_bookmark_with_an_out_of_range_id_is_refused() -> TestResult<()> {
    let content = format!(
        r#"<w:bookmarkStart w:id="2147483648" w:name="mark"/>{}<w:bookmarkEnd w:id="2147483648"/>"#,
        run("Beta")
    );
    let next = format!(
        r#"<w:bookmarkStart w:id="1" w:name="other"/>{}<w:bookmarkEnd w:id="1"/>"#,
        run("Gamma")
    );
    assert_bookmark_refusal(&prepend(package(&content, &next), "X")?);
    Ok(())
}

#[test]
fn a_forbidden_control_character_in_the_inserted_font_family_is_refused() -> TestResult<()> {
    let fixture = package(&format!("{START}{}{END}", run("Beta")), &run("After"));
    let session = prepend(fixture, "X")?;
    session.toggle_mark(
        "body",
        "1A000002",
        0,
        "1A000002",
        1,
        r#"{"type":"fontFamily","value":"A\u0001B"}"#,
        None,
        None,
    )?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn prepending_a_forbidden_control_character_to_bookmarked_text_is_refused() -> TestResult<()> {
    let fixture = package(&format!("{START}{}{END}", run("Beta")), &run("After"));
    assert_bookmark_refusal(&prepend(fixture, "\u{1}")?);
    Ok(())
}

#[test]
fn saving_plain_text_with_a_forbidden_control_character_is_refused() -> TestResult<()> {
    let session = prepend(package(&run("Beta"), &run("After")), "\u{1}")?;
    let error = save(&session).expect_err("expected invalid XML text to be refused");
    assert!(
        matches!(&error, SessionSaveError::Write(message)
            if message.contains("invalid inserted XML scalar")),
        "{error:?}"
    );
    Ok(())
}

const BETA: &str = "<w:r><w:t>Beta</w:t></w:r>";
const RSID: &str = r#"<w:r w:rsidR="00001234"><w:t>Beta</w:t></w:r>"#;

fn check_insert(content: &str, at: u32, insert: &str, expected: Option<&str>) -> TestResult<()> {
    let source = package(content, &run("After")).bytes();
    let session = open(&source)?;
    session.insert_text("body", "1A000002", at, insert, None, None)?;
    if let Some(expected) = expected {
        let saved = save(&session)?;
        let before = String::from_utf8(document_xml(&source)?)?;
        assert_eq!(
            document_xml(&saved)?,
            before.replacen(content, expected, 1).as_bytes()
        );
        let reopened = open(&saved)?;
        assert_eq!(summary(&reopened)?, summary(&session)?);
        assert_eq!(save(&reopened)?, saved);
    } else {
        assert_bookmark_refusal(&session);
    }
    Ok(())
}

#[test]
fn two_closing_brackets_prepended_to_greater_than_beta() -> TestResult<()> {
    let source = format!("{START}<w:r><w:t>>Beta</w:t></w:r>{END}");
    check_insert(
        &source,
        0,
        "]]",
        Some(&source.replace(">Beta", "]]&gt;Beta")),
    )
}

#[test]
fn cdata_terminators_in_source_and_inserted_text_are_escaped() -> TestResult<()> {
    let source = format!("{START}{END}<w:r><w:t>]]&gt;Beta</w:t></w:r>");
    check_insert(
        &source,
        3,
        "]]>",
        Some(&source.replace("Beta", "]]&gt;Beta")),
    )?;
    check_insert(
        &source,
        4,
        "]]>",
        Some(&source.replace("Beta", "B]]&gt;eta")),
    )
}

#[test]
fn ptab_middle_insert() -> TestResult<()> {
    let positioned = r#"<w:r><w:t>Beta</w:t><w:ptab w:alignment="right" w:relativeTo="margin" w:leader="none"/></w:r>"#;
    check_insert(&format!("{START}{positioned}{END}"), 2, "X", None)
}

#[test]
fn rsidr_prepend() -> TestResult<()> {
    let source = format!("{START}{RSID}{END}");
    check_insert(&source, 0, "X", Some(&source.replace("Beta", "XBeta")))
}

#[test]
fn collapsed_with_br_clear_and_rsidr_insert_at_2() -> TestResult<()> {
    let run = r#"<w:r w:rsidR="00001234"><w:t>A</w:t><w:br w:clear="none"/><w:t>B</w:t></w:r>"#;
    check_insert(&format!("{START}{END}{run}"), 2, "X", None)
}

#[test]
fn two_distinct_starts_at_zero() -> TestResult<()> {
    check_insert(&format!("{START}{SECOND}{BETA}{STOP}{END}"), 0, "X", None)?;
    let fixture = package(
        &format!("{START}{SECOND}{BETA}"),
        &format!("{}{STOP}{END}", run("After")),
    );
    assert_bookmark_refusal(&prepend(fixture, "X")?);
    Ok(())
}

#[test]
fn repeated_text_does_not_disguise_an_end_insert() -> TestResult<()> {
    check_insert(&format!("{START}{END}{BETA}"), 4, "Beta", None)
}

#[test]
fn text_attributes_survive_a_middle_insert() -> TestResult<()> {
    let source = format!(
        r#"{START}<w:r w:rsidR="00001234"><w:rPr/><w:t bofx:note="a>b">Beta</w:t></w:r>{END}"#
    );
    check_insert(
        &source,
        2,
        "<&",
        Some(&source.replace("Beta", "Be&lt;&amp;ta")),
    )
}

#[test]
fn leading_space_prepend_without_preserve() -> TestResult<()> {
    check_insert(&format!("{START}{BETA}{END}"), 0, " X", None)
}

#[test]
fn leading_space_prepend_with_preserve() -> TestResult<()> {
    let source = format!("{START}{}{END}", run("Beta"));
    check_insert(&source, 0, " X", Some(&source.replace("Beta", " XBeta")))
}

#[test]
fn set_bookmarks_empty_then_prepend() -> TestResult<()> {
    let source = package(&format!("{START}{BETA}{END}"), &run("After")).bytes();
    let session = open(&source)?;
    session.set_paragraph_attr("1A000002", "bookmarks", "[]")?;
    session.insert_text("body", "1A000002", 0, "X", None, None)?;
    let saved = save(&session)?;
    let (bookmarks, texts) = summary(&open(&saved)?)?;
    assert_eq!(bookmarks, "-");
    assert_eq!(texts[1], "XBeta");
    Ok(())
}

#[test]
fn insert_paragraphs_after_an_untouched_bookmarked_paragraph() -> TestResult<()> {
    let content = format!("{START}{BETA}{END}");
    let session = open(&package(&content, &run("After")).bytes())?;
    let batch = json!({
        "expectVersion": session.version(),
        "steps": [{
            "op": "insertParagraphs",
            "target": {"story": "body", "paraId": "1A000002"},
            "at": "end",
            "paragraphs": [{"text": "Inserted"}]
        }]
    });
    let outcome: Value = serde_json::from_str(&session.apply_edits_json(&batch.to_string())?)?;
    assert_eq!(outcome["applied"], true, "{outcome}");
    let saved = save(&session)?;
    assert!(String::from_utf8(document_xml(&saved)?)?.contains(&para("1A000002", &content)));
    let reopened = summary(&open(&saved)?)?;
    assert_eq!(reopened, summary(&session)?);
    assert_eq!(reopened.1[2], "Inserted");
    Ok(())
}

#[test]
fn replacing_or_retyping_the_entire_source_is_not_an_insert() -> TestResult<()> {
    let source = package(&format!("{START}{END}{BETA}"), &run("After")).bytes();
    for retype in [false, true] {
        let session = open(&source)?;
        let id = "1A000002";
        if retype {
            session.delete_range("body", id, 0, id, 4, None, None)?;
            session.insert_text("body", id, 0, "XBeta", None, None)?;
        } else {
            session.replace_range("body", id, 0, id, 4, "XBeta", None, None)?;
        }
        assert_bookmark_refusal(&session);
    }
    Ok(())
}

#[test]
fn a_second_edited_paragraph_excludes_bookmark_admission() -> TestResult<()> {
    let fixture = package(&format!("{START}{BETA}{END}"), &run("After"));
    let session = prepend(fixture, "X")?;
    session.insert_text("body", "1A000003", 2, "Y", None, None)?;
    assert_bookmark_refusal(&session);
    Ok(())
}

#[test]
fn direct_save_preserves_the_source_around_the_edited_text_or_refuses() -> TestResult<()> {
    for runs in [
        BETA.to_owned(),
        RSID.to_owned(),
        run("Beta"),
        "<w:r><w:t>>Beta</w:t></w:r>".to_owned(),
        "<w:r><w:t>]]&gt;Beta</w:t></w:r>".to_owned(),
        format!("{SECOND}{BETA}{STOP}"),
        format!("{BETA}<w:r><w:t>Elm</w:t></w:r>"),
        PTAB_RUN.to_owned(),
        "<w:r><w:t>Be</w:t><w:br/><w:t>ta</w:t></w:r>".to_owned(),
        r#"<w:r w:rsidR="00001234"><w:t>A</w:t><w:br w:clear="none"/><w:t>B</w:t></w:r>"#
            .to_owned(),
    ] {
        for collapsed in [false, true] {
            let content = if collapsed {
                format!("{START}{END}{runs}")
            } else {
                format!("{START}{runs}{END}")
            };
            let source = package(&content, &run("After")).bytes();
            let original = String::from_utf8(document_xml(&source)?)?;
            let spans: Vec<Span> = serde_json::from_str(&open(&source)?.paragraph_spans("body")?)?;
            let end = spans[1].length;
            for (at, text) in [
                (0, "X"),
                (2, "X"),
                (1, "Oak"),
                (end, "X"),
                (0, " X"),
                (0, "]]"),
                (0, "]]>"),
                (0, ""),
            ] {
                let session = open(&source)?;
                let id = "1A000002";
                if text.is_empty() {
                    session.delete_range("body", id, 0, id, end, None, None)?;
                } else {
                    session.insert_text("body", id, at, text, None, None)?;
                }
                let saved = match save(&session) {
                    Ok(bytes) => bytes,
                    Err(error) => {
                        assert_paragraph_error(&error, ProjectionFamily::Markers, "bookmarks");
                        continue;
                    }
                };
                assert_ne!(at, end);
                assert!(!runs.contains("w:ptab") && !runs.contains("w:clear"));
                assert!(!runs.contains(SECOND));
                let reopened = summary(&open(&saved)?)?;
                assert_eq!(reopened, summary(&session)?);
                let offset = if collapsed {
                    0
                } else {
                    reopened.1[1].encode_utf16().count()
                };
                assert_eq!(reopened.0, format!("mark#9:p1:0-p1:{offset}"));
                let first = runs.split_once("</w:t>").unwrap().0;
                let start = first.find("<w:t").unwrap();
                let start = start + first[start..].find('>').unwrap() + 1;
                let tail = if runs.contains("w:br") {
                    "ta"
                } else if runs.contains("Elm") {
                    "Elm"
                } else {
                    ""
                };
                let replacement = reopened.1[1].strip_suffix(tail).unwrap();
                let mut expected = runs.clone();
                expected.replace_range(
                    start..first.len(),
                    &docx_parse::serializer::escape_xml(replacement),
                );
                assert_eq!(
                    document_xml(&saved)?,
                    original.replacen(&runs, &expected, 1).as_bytes(),
                    "{content} {at} {text:?}"
                );
            }
        }
    }
    Ok(())
}
