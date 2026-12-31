use std::cell::Cell;
use std::rc::Rc;
use std::sync::Arc;
use std::sync::atomic::{AtomicU64, Ordering};

use docx_edit::save::session::{SessionSaveError, Unsupported};
use docx_edit::{
    AtomKind, ChangeTarget, DocumentVersion, EditApplication, EditCtx, EditFailureCode, EditGuard,
    EditHistory, EditOperation, EditRefusal, EditRequest, EditSource, EditStep, EditSuggestion,
    EditTarget, EditTextView, EditingDoc, FindTextRequest, FormatPolicy, ParaAttrDelta,
    ParaSelector, ParagraphIdOrigin, ParagraphIdentity, ParagraphInput, ParagraphOrigin,
    ParagraphRef, ParagraphTarget, Position, RawOp, ReadParagraphsRequest, ReadStoriesRequest,
    SearchScope, SegmentContent, StoryRange, StorySegment, StorySelection, StoryText,
    StyleResolver, TargetEdge, TextPosition, TextRange, TextRun, TextTarget, UndoCaptureMode,
    UndoSession, seed_from_docx,
};
use yrs::{Any, Map, MapPrelim, ReadTxn, Text, TextRef, Transact};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" "#,
    r#"xmlns:bofx="urn:fidelity""#
);

const STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="120"/></w:pPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="60"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:pPr><w:ind w:left="720"/><w:jc w:val="center"/></w:pPr><w:rPr><w:i/><w:caps/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListNumber"><w:name w:val="List Number"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr></w:style><w:style w:type="paragraph" w:styleId="ListChild"><w:name w:val="List Child"/><w:basedOn w:val="ListNumber"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ListGrandchild"><w:name w:val="List Grandchild"/><w:basedOn w:val="ListChild"/></w:style><w:style w:type="paragraph" w:styleId="QuoteChild"><w:name w:val="Quote Child"/><w:basedOn w:val="Quote"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="character" w:styleId="Strong"><w:name w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style>"#;

const DATE: &str = "2026-09-24T12:00:00Z";

fn docx(body: &str) -> Vec<u8> {
    with_comment(body, "<w:p><w:r><w:t>Remark</w:t></w:r></w:p>")
}

/// A package whose one comment holds `comment`, retained outside every story.
fn with_comment(body: &str, comment: &str) -> Vec<u8> {
    let content_types = r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/><Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/></Types>"#;
    let root_rels = r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#;
    let rel = |id: &str, kind: &str, target: &str| {
        format!(
            r#"<Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{target}"/>"#
        )
    };
    let document_rels = format!(
        r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}{}{}{}{}</Relationships>"#,
        rel("rIdStyles", "styles", "styles.xml"),
        rel("rIdHeader", "header", "header1.xml"),
        rel("rIdNotes", "footnotes", "footnotes.xml"),
        rel("rIdComments", "comments", "comments.xml"),
        rel("rIdImage", "image", "media/one.png"),
    );
    let document = format!(
        r#"<w:document {NS}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>"#
    );
    let header = format!(
        r#"<w:hdr {NS}><w:p w14:paraId="0000E001"><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#
    );
    let notes = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="1"><w:p><w:r><w:t>Note text</w:t></w:r></w:p></w:footnote></w:footnotes>"#
    );
    let comments = format!(
        r#"<w:comments {NS}><w:comment w:id="9" w:author="Ann" w:date="{DATE}">{comment}</w:comment></w:comments>"#
    );
    let styles = format!(r#"<w:styles {NS}>{STYLES}</w:styles>"#);
    ooxml_opc::rezip_parts(&[
        (
            "[Content_Types].xml".to_owned(),
            content_types.as_bytes().to_vec(),
        ),
        ("_rels/.rels".to_owned(), root_rels.as_bytes().to_vec()),
        (
            "word/_rels/document.xml.rels".to_owned(),
            document_rels.into_bytes(),
        ),
        ("word/document.xml".to_owned(), document.into_bytes()),
        ("word/styles.xml".to_owned(), styles.into_bytes()),
        ("word/header1.xml".to_owned(), header.into_bytes()),
        ("word/footnotes.xml".to_owned(), notes.into_bytes()),
        ("word/comments.xml".to_owned(), comments.into_bytes()),
        ("word/media/one.png".to_owned(), vec![137, 80, 78, 71]),
    ])
    .unwrap()
}

fn p(id: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}">{content}</w:p>"#)
}

fn styled(id: &str, style: &str, content: &str) -> String {
    format!(r#"<w:p w14:paraId="{id}"><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{content}</w:p>"#)
}

fn r(text: &str) -> String {
    format!(r#"<w:r><w:t xml:space="preserve">{text}</w:t></w:r>"#)
}

const BREAK: &str = "<w:r><w:br/></w:r>";
const PAGE_BREAK: &str = r#"<w:br w:type="page"/>"#;
const IMAGE: &str = r#"<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="one"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
const INLINE_CONTROL: &str = r#"<w:sdt><w:sdtPr><w:tag w:val="inline"/></w:sdtPr><w:sdtContent><w:r><w:t>ctl</w:t></w:r></w:sdtContent></w:sdt>"#;
const NOTE_REFERENCE: &str = r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#;
const RAW: &str = r#"<bofx:block bofx:value="opaque"/>"#;
const TAB: &str = "<w:r><w:tab/></w:r>";

fn open(body: &str) -> EditingDoc {
    open_package(&docx(body))
}

fn open_package(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(7001);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

const RESTYLE_STYLES: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="22"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:rPr><w:b/><w:color w:val="2F5496"/><w:sz w:val="56"/></w:rPr></w:style><w:style w:type="character" w:styleId="Large"><w:name w:val="Large"/><w:rPr><w:sz w:val="56"/></w:rPr></w:style>"#;

fn open_restyle(body: &str) -> (EditingDoc, StyleResolver) {
    let mut parts = ooxml_opc::unzip_parts(&docx(body)).unwrap();
    let xml = format!(r#"<w:styles {NS}>{RESTYLE_STYLES}</w:styles>"#).into_bytes();
    let styles_part = parts
        .iter_mut()
        .find(|(name, _)| name == "word/styles.xml")
        .unwrap();
    styles_part.1 = xml;
    let styles = StyleResolver::from_parts(&parts).unwrap();
    (
        open_package(&ooxml_opc::rezip_parts(&parts).unwrap()),
        styles,
    )
}

#[test]
fn restyle_empty_heading_rebases_the_pilcrow_and_typed_runs() {
    for deleted in [false, true] {
        let mut body = styled("00000001", "Heading1", &r("Title"));
        if deleted {
            body.push_str(&styled("00000002", "Normal", &r("Body one")));
            body.push_str(&styled("00000003", "Normal", &r("Body two")));
        }
        let (doc, styles) = open_restyle(&body);
        let ctx = EditCtx::local("", "");
        if deleted {
            doc.delete_range(
                &ctx,
                StoryRange::new("body", 5, doc.story_len("body").unwrap() - 1),
            )
            .unwrap();
            assert_eq!(accepted(&doc), ["Title"]);
        }
        doc.split_paragraph(&ctx, Position::new("body", 5), None)
            .unwrap();
        let at = if deleted {
            6
        } else {
            doc.split_paragraph(&ctx, Position::new("body", 6), None)
                .unwrap();
            7
        };
        let id = doc
            .paragraphs("body")
            .unwrap()
            .last()
            .unwrap()
            .para_id
            .clone();
        let selector = ParaSelector::One(id.clone());
        let previous = properties(&doc, &id);
        let undo = UndoSession::new();
        undo.track(&doc);
        doc.restyle_paragraphs(&ctx, &selector, "Normal", &styles)
            .unwrap();
        let current = properties(&doc, &id);
        assert_eq!(current.get("pStyle"), Some(&Any::from("Normal")));
        let Some(Any::Map(defaults)) = current.get("defaultTextFormatting") else {
            panic!("missing paragraph defaults");
        };
        assert_eq!(number(defaults.get("fontSize")), Some(22.0));
        assert!(!defaults.contains_key("bold"));
        assert!(!defaults.contains_key("color"));
        assert!(undo.undo());
        assert_eq!(properties(&doc, &id), previous);
        assert!(!undo.can_undo());
        assert!(undo.redo());
        assert_eq!(properties(&doc, &id), current);
        doc.insert_text(
            &ctx,
            Position::new("body", at),
            "body",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let attrs = marks(&doc, "body", "body");
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing run size");
        };
        assert_eq!(number(size.get("size")), Some(22.0));
        assert!(!active(&attrs, "bold"));
        assert!(!active(&attrs, "textColor"));
    }
}

#[test]
fn restyle_suggestion_preserves_run_and_pilcrow_formatting() {
    let (doc, styles) = open_restyle(&styled(
        "00000001",
        "Heading1",
        r#"<w:r><w:rPr><w:i/></w:rPr><w:t>Title</w:t></w:r>"#,
    ));
    let previous_attrs = marks(&doc, "body", "Title");
    let previous_props = properties(&doc, "00000001");
    let ctx = EditCtx::local("Ann", DATE).suggesting();
    let receipt = doc
        .restyle_paragraphs(
            &ctx,
            &ParaSelector::One("00000001".to_owned()),
            "Normal",
            &styles,
        )
        .unwrap();
    assert_eq!(receipt.revision_ids.len(), 1);
    let attrs = marks(&doc, "body", "Title");
    assert_eq!(attrs, previous_attrs);
    assert!(active(&attrs, "italic"));
    let props = properties(&doc, "00000001");
    assert_eq!(props.get("pStyle"), Some(&Any::from("Normal")));
    assert!(matches!(
        previous_props.get("defaultTextFormatting"),
        Some(Any::Map(_))
    ));
    assert_eq!(
        props.get("defaultTextFormatting"),
        previous_props.get("defaultTextFormatting")
    );
    let Some(Any::Array(changes)) = props.get("pPrChange") else {
        panic!("missing paragraph property revision");
    };
    let Any::Map(change) = &changes[0] else {
        panic!("invalid paragraph property revision");
    };
    for (key, style) in [
        ("previousFormatting", "Heading1"),
        ("currentFormatting", "Normal"),
    ] {
        let Any::Map(formatting) = &change[key] else {
            panic!("missing revision formatting");
        };
        assert_eq!(formatting.get("pStyle"), Some(&Any::from(style)));
    }
    doc.reject_change(
        &EditCtx::local("", ""),
        &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
    )
    .unwrap();
    assert_eq!(marks(&doc, "body", "Title"), previous_attrs);
    assert_eq!(properties(&doc, "00000001"), previous_props);
}

#[test]
fn restyle_pilcrow_preserves_character_style_size() {
    let (doc, styles) = open_restyle(&p(
        "00000001",
        concat!(
            r#"<w:pPr><w:pStyle w:val="Heading1"/>"#,
            r#"<w:rPr><w:rStyle w:val="Large"/></w:rPr></w:pPr>"#,
            "<w:r><w:t>Title</w:t></w:r>",
        ),
    ));
    doc.restyle_paragraphs(
        &EditCtx::local("", ""),
        &ParaSelector::One("00000001".to_owned()),
        "Normal",
        &styles,
    )
    .unwrap();
    let props = properties(&doc, "00000001");
    let Some(Any::Map(defaults)) = props.get("defaultTextFormatting") else {
        panic!("missing paragraph defaults");
    };
    assert_eq!(defaults.get("styleId"), Some(&Any::from("Large")));
    assert_eq!(number(defaults.get("fontSize")), Some(56.0));
    assert!(!defaults.contains_key("bold"));
    assert!(!defaults.contains_key("color"));
}

#[test]
fn restyle_many_paragraphs_rebases_runs_and_preserves_direct_italic() {
    let (doc, styles) = open_restyle(
        &[
            styled("00000001", "Heading1", &r("First")),
            styled("00000002", "Normal", &r("Body")),
            styled(
                "00000003",
                "Heading1",
                r#"<w:r><w:rPr><w:i/></w:rPr><w:t>Last</w:t></w:r>"#,
            ),
        ]
        .concat(),
    );
    let body_attrs = marks(&doc, "body", "Body");
    doc.restyle_paragraphs(
        &EditCtx::local("", ""),
        &ParaSelector::Many(
            ["00000003", "00000002", "00000001"]
                .map(str::to_owned)
                .to_vec(),
        ),
        "Normal",
        &styles,
    )
    .unwrap();
    for text in ["First", "Last"] {
        let attrs = marks(&doc, "body", text);
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing run size");
        };
        assert_eq!(number(size.get("size")), Some(22.0));
        assert!(!active(&attrs, "bold"));
        assert!(!active(&attrs, "textColor"));
    }
    assert!(active(&marks(&doc, "body", "Last"), "italic"));
    assert_eq!(marks(&doc, "body", "Body"), body_attrs);
}

#[test]
fn restyle_rebases_note_reference_marks_and_keeps_direct_formatting() {
    let (doc, styles) = open_restyle(&styled(
        "00000001",
        "Heading1",
        &[
            r("Title"),
            r#"<w:r><w:rPr><w:i/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#.to_owned(),
        ]
        .concat(),
    ));
    let before = embed_marks(&doc, "noteRef");
    assert!(active(&before, "bold"));
    doc.restyle_paragraphs(
        &EditCtx::local("", ""),
        &ParaSelector::One("00000001".to_owned()),
        "Normal",
        &styles,
    )
    .unwrap();
    let attrs = embed_marks(&doc, "noteRef");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing reference size");
    };
    assert_eq!(number(size.get("size")), Some(22.0));
    assert!(!active(&attrs, "bold"));
    assert!(!active(&attrs, "textColor"));
    assert!(active(&attrs, "italic"));
    assert_eq!(attrs.get("footnoteRef"), before.get("footnoteRef"));
}

fn basic_body() -> String {
    format!(
        "{}{}{}{}",
        p("00000001", &r("Alpha beta gamma")),
        p(
            "00000002",
            &format!("{}{BREAK}{}", r("Line one"), r("target words"))
        ),
        styled("00000003", "Heading1", &r("Title")),
        p("00000004", &r("Delta")),
    )
}

fn basic() -> EditingDoc {
    open(&basic_body())
}

fn para(story: &str, id: &str) -> ParagraphTarget {
    ParagraphTarget {
        story: story.to_owned(),
        para_id: id.to_owned(),
    }
}

fn body(id: &str) -> ParagraphTarget {
    para("body", id)
}

fn search(text: &str, id: &str) -> TextTarget {
    TextTarget::Search {
        text: text.to_owned(),
        within: SearchScope::Paragraph(body(id)),
        view: EditTextView::Accepted,
    }
}

fn range(id: &str, start: u32, end: u32, view: EditTextView) -> TextTarget {
    TextTarget::Range(TextRange {
        story: "body".to_owned(),
        start: TextPosition {
            para_id: id.to_owned(),
            offset: start,
        },
        end: TextPosition {
            para_id: id.to_owned(),
            offset: end,
        },
        view,
    })
}

fn step(operation: EditOperation) -> EditStep {
    EditStep::new(operation)
}

fn replace(target: TextTarget, text: &str) -> EditStep {
    step(EditOperation::ReplaceText {
        runs: None,
        target,
        text: text.to_owned(),
    })
}

fn insert(target: TextTarget, at: TargetEdge, text: &str) -> EditStep {
    step(EditOperation::InsertText {
        runs: None,
        target,
        at,
        text: text.to_owned(),
    })
}

fn delete(target: TextTarget) -> EditStep {
    step(EditOperation::DeleteText { target })
}

fn new_paragraph(text: &str, style: Option<&str>) -> ParagraphInput {
    ParagraphInput {
        runs: None,
        text: text.to_owned(),
        style_id: style.map(str::to_owned),
    }
}

fn insert_paragraphs(id: &str, at: TargetEdge, paragraphs: Vec<ParagraphInput>) -> EditStep {
    step(EditOperation::InsertParagraphs {
        target: body(id),
        at,
        paragraphs,
    })
}

fn delete_paragraphs(first: &str, last: &str) -> EditStep {
    step(EditOperation::DeleteParagraphs {
        story: "body".to_owned(),
        first_para_id: first.to_owned(),
        last_para_id: last.to_owned(),
    })
}

fn set_style(id: &str, style: &str) -> EditStep {
    step(EditOperation::SetParagraphStyle {
        target: body(id),
        style_id: style.to_owned(),
    })
}

fn page_break_after(target: ParagraphTarget) -> EditStep {
    step(EditOperation::InsertPageBreakAfter { target })
}

fn suggested(mut step: EditStep, author: &str) -> EditStep {
    step.suggest = Some(EditSuggestion {
        author: author.to_owned(),
        date: DATE.to_owned(),
    });
    step
}

fn guarded(mut step: EditStep, text: &str) -> EditStep {
    step.expect = Some(EditGuard {
        text: text.to_owned(),
    });
    step
}

fn request(doc: &EditingDoc, steps: Vec<EditStep>) -> EditRequest {
    EditRequest {
        expect_version: doc.version(),
        source: EditSource::Host,
        history: EditHistory::Separate,
        steps,
    }
}

fn apply_request(doc: &EditingDoc, undo: &UndoSession, request: &EditRequest) -> EditApplication {
    doc.apply_edits(request, undo)
        .unwrap()
        .unwrap_or_else(|refusal| panic!("batch refused: {refusal:?}"))
}

fn apply(doc: &EditingDoc, undo: &UndoSession, steps: Vec<EditStep>) -> EditApplication {
    apply_request(doc, undo, &request(doc, steps))
}

fn refuse(doc: &EditingDoc, undo: &UndoSession, steps: Vec<EditStep>) -> EditRefusal {
    match doc.apply_edits(&request(doc, steps), undo).unwrap() {
        Ok(applied) => panic!("batch applied: {applied:?}"),
        Err(refusal) => refusal,
    }
}

fn code(doc: &EditingDoc, steps: Vec<EditStep>) -> EditFailureCode {
    refuse(doc, &UndoSession::new(), steps).failure.code
}

fn texts(doc: &EditingDoc, story: &str, view: EditTextView) -> Vec<String> {
    doc.read_paragraphs(&ReadParagraphsRequest {
        story: Some(story.to_owned()),
        para_ids: None,
        view,
    })
    .unwrap()
    .paragraphs
    .into_iter()
    .map(|paragraph| paragraph.text)
    .collect()
}

fn accepted(doc: &EditingDoc) -> Vec<String> {
    texts(doc, "body", EditTextView::Accepted)
}

fn para_ids(doc: &EditingDoc) -> Vec<String> {
    doc.paragraphs("body")
        .unwrap()
        .into_iter()
        .map(|paragraph| paragraph.para_id)
        .collect()
}

fn properties(doc: &EditingDoc, id: &str) -> std::collections::BTreeMap<String, Any> {
    doc.paragraphs("body")
        .unwrap()
        .into_iter()
        .find(|paragraph| paragraph.para_id == id)
        .unwrap()
        .properties
}

/// Formatting attributes of the text segment containing `marker`.
fn marks(doc: &EditingDoc, story: &str, marker: &str) -> std::collections::BTreeMap<String, Any> {
    doc.story_segments(story)
        .unwrap()
        .into_iter()
        .find_map(|segment| match segment.content {
            SegmentContent::Text(text) if text.contains(marker) => Some(segment.attributes),
            _ => None,
        })
        .unwrap_or_else(|| panic!("no text segment holds {marker:?}"))
}

/// Formatting attributes of the first `kind` embed in the body.
fn embed_marks(doc: &EditingDoc, kind: &str) -> std::collections::BTreeMap<String, Any> {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .find_map(|segment| match segment.content {
            SegmentContent::OtherEmbed { kind: found, .. } if found == kind => {
                Some(segment.attributes)
            }
            _ => None,
        })
        .unwrap_or_else(|| panic!("no {kind:?} embed"))
}

fn number(value: Option<&Any>) -> Option<f64> {
    match value? {
        Any::Number(value) => Some(*value),
        Any::BigInt(value) => Some(*value as f64),
        _ => None,
    }
}

fn active(map: &std::collections::BTreeMap<String, Any>, key: &str) -> bool {
    map.get(key).is_some_and(|value| *value != Any::Null)
}

/// Counts committed update events on `doc`.
fn notifications(doc: &EditingDoc) -> (Rc<Cell<u32>>, yrs::Subscription) {
    let count = Rc::new(Cell::new(0));
    let observed = Rc::clone(&count);
    let subscription = doc
        .yrs_doc()
        .observe_update_v1(move |_, _| observed.set(observed.get() + 1))
        .unwrap();
    (count, subscription)
}

/// An undo session whose clock only moves when the test advances it.
fn stepped_undo() -> (UndoSession, Arc<AtomicU64>) {
    let now = Arc::new(AtomicU64::new(1_000));
    let clock = Arc::clone(&now);
    (
        UndoSession::with_clock(Arc::new(move || clock.load(Ordering::Relaxed))),
        now,
    )
}

fn type_text(doc: &EditingDoc, undo: &UndoSession, id: &str, text: &str) {
    undo.track(doc);
    let position = doc.paragraph_mark_position(id).unwrap();
    doc.insert_text(
        &EditCtx::local("", ""),
        position,
        text,
        FormatPolicy::Inherit,
    )
    .unwrap();
}

/// The next id a document mints, observed through a throwaway story.
fn next_minted_id(doc: &EditingDoc, story: &str) -> String {
    doc.create_story(story, "", "Normal", "left").unwrap()
}

/// Inserts a body paragraph keyed `key`, bypassing the duplicate repair every editing path runs.
fn duplicate_key(doc: &EditingDoc, key: &str) {
    let mut txn = doc.yrs_doc().transact_mut();
    let body: TextRef = txn
        .get_map("stories")
        .and_then(|stories| stories.get(&txn, "body"))
        .unwrap()
        .cast()
        .unwrap();
    let pilcrow = body.insert_embed(&mut txn, 0, MapPrelim::default());
    pilcrow.insert(&mut txn, "_kind", "pilcrow");
    pilcrow.insert(&mut txn, "paraId", key);
}

#[test]
fn reads_project_atoms_views_and_versions() {
    let doc = open(&format!(
        "{}{}",
        p(
            "00000001",
            &format!(
                "{}{BREAK}{}{IMAGE}{INLINE_CONTROL}{NOTE_REFERENCE}{TAB}{}",
                r("Line one"),
                r("two"),
                r("end")
            )
        ),
        p(
            "00000002",
            &format!(
                r#"{}<w:ins w:id="1" w:author="Ann" w:date="{DATE}">{}</w:ins><w:del w:id="2" w:author="Ann" w:date="{DATE}"><w:r><w:delText>gone</w:delText></w:r></w:del>{}"#,
                r("keep "),
                r("added"),
                r(" end")
            )
        ),
    ));
    let read = doc
        .read_paragraphs(&ReadParagraphsRequest {
            story: None,
            para_ids: Some(vec!["00000001".to_owned()]),
            view: EditTextView::Accepted,
        })
        .unwrap();
    assert_eq!(read.version, doc.version());
    let paragraph = &read.paragraphs[0];
    assert_eq!(
        paragraph.text,
        "Line one\u{FFFC}two\u{FFFC}\u{FFFC}\u{FFFC}\tend"
    );
    assert_eq!(
        paragraph
            .atoms
            .iter()
            .map(|atom| (atom.offset, atom.kind))
            .collect::<Vec<_>>(),
        [
            (8, AtomKind::LineBreak),
            (12, AtomKind::Image),
            (13, AtomKind::ContentControl),
            (14, AtomKind::NoteReference),
        ]
    );
    assert_eq!(
        texts(&doc, "body", EditTextView::Accepted)[1],
        "keep added end"
    );
    assert_eq!(
        texts(&doc, "body", EditTextView::Original)[1],
        "keep gone end"
    );
    assert_eq!(
        texts(&doc, "hf:rIdHeader", EditTextView::Accepted),
        ["Header text"]
    );
    let missing = doc
        .read_paragraphs(&ReadParagraphsRequest {
            story: None,
            para_ids: Some(vec!["nope".to_owned()]),
            view: EditTextView::Accepted,
        })
        .unwrap_err();
    assert_eq!(missing.failure.code, EditFailureCode::MissingTarget);
    assert_eq!(missing.version, doc.version());
}

#[test]
fn find_text_counts_overlapping_matches_and_truncates() {
    let doc = open(&p("00000001", &r("aaaa")));
    let find = |limit| {
        doc.find_text(&FindTextRequest {
            text: "aa".to_owned(),
            within: SearchScope::Story {
                story: "body".to_owned(),
            },
            view: EditTextView::Accepted,
            limit,
        })
        .unwrap()
    };
    let all = find(None);
    assert_eq!(
        all.matches
            .iter()
            .map(|found| found.range.start.offset)
            .collect::<Vec<_>>(),
        [0, 1, 2]
    );
    assert!(!all.truncated);
    let limited = find(Some(2));
    assert_eq!(limited.matches.len(), 2);
    assert!(limited.truncated);
    assert_eq!(
        code(&doc, vec![replace(search("aa", "00000001"), "b")]),
        EditFailureCode::AmbiguousTarget
    );
}

#[test]
fn legacy_offset_bug_cases_resolve_after_every_atom_kind() {
    for atom in [BREAK, IMAGE, INLINE_CONTROL, NOTE_REFERENCE] {
        let doc = open(&p(
            "00000001",
            &format!("{}{atom}{}", r("lead "), r("target tail")),
        ));
        let undo = UndoSession::new();
        let applied = apply(
            &doc,
            &undo,
            vec![replace(search("target", "00000001"), "chosen")],
        );
        assert_eq!(accepted(&doc)[0], "lead \u{FFFC}chosen tail", "{atom}");
        let range = applied.receipts[0].range.clone().unwrap();
        assert_eq!((range.start.offset, range.end.offset), (6, 12), "{atom}");
        let span = doc
            .resolve_text_span(&search("tail", "00000001"))
            .unwrap()
            .unwrap();
        assert_eq!(span.end - span.start, 4, "{atom}");
        let loc = doc.loc_range_of(&span).unwrap();
        assert_eq!((loc.start.offset, loc.end.offset), (13, 17), "{atom}");
        let segments: String = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::Text(text) => Some(text),
                _ => None,
            })
            .collect();
        assert_eq!(segments, "lead chosen tail", "{atom}");
    }
}

#[test]
fn two_step_batches_commit_both_or_nothing() {
    let doc = basic();
    let control = basic();
    let undo = UndoSession::new();
    let before = doc.encode_state_as_update_v1();
    let version = doc.version();
    let (events, _subscription) = notifications(&doc);
    let refusal = refuse(
        &doc,
        &undo,
        vec![
            replace(search("beta", "00000001"), "BETA"),
            replace(search("missing", "00000004"), "x"),
        ],
    );
    assert_eq!(refusal.failure.code, EditFailureCode::MissingTarget);
    assert_eq!(refusal.failure.step_index, Some(1));
    assert_eq!(refusal.version, version);
    assert_eq!(doc.version(), version);
    assert_eq!(doc.encode_state_as_update_v1(), before);
    assert_eq!(events.get(), 0);
    assert!(!undo.can_undo());
    assert_eq!(
        next_minted_id(&doc, "probe"),
        next_minted_id(&control, "probe")
    );

    let doc = basic();
    let base = doc.version();
    let (events, _subscription) = notifications(&doc);
    let applied = apply(
        &doc,
        &undo,
        vec![
            replace(search("beta", "00000001"), "BETA"),
            replace(search("Delta", "00000004"), "Epsilon"),
        ],
    );
    assert!(applied.applied);
    assert_eq!(applied.base_version, base);
    assert_eq!(events.get(), 1);
    assert_eq!(applied.version, doc.version());
    assert_ne!(applied.version, applied.base_version);
    assert_eq!(applied.changed_stories, ["body"]);
    assert_eq!(accepted(&doc)[0], "Alpha BETA gamma");
    assert_eq!(accepted(&doc)[3], "Epsilon");
    assert!(undo.undo());
    assert_eq!(accepted(&doc)[0], "Alpha beta gamma");
    assert_eq!(accepted(&doc)[3], "Delta");
}

#[test]
fn every_committed_change_and_reopen_invalidates_versions() {
    let doc = basic();
    let undo = UndoSession::new();
    let initial = doc.version();
    undo.track(&doc);
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
        .unwrap();
    let after_delete = doc.version();
    assert_ne!(after_delete, initial);
    assert!(undo.undo());
    assert_ne!(doc.version(), after_delete);
    let after_undo = doc.version();
    assert!(undo.redo());
    assert_ne!(doc.version(), after_undo);

    let peer = EditingDoc::new(7002);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    let before_remote = doc.version();
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "remote ",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    assert_ne!(doc.version(), before_remote);
    let stale = request(&doc, vec![replace(search("remote", "00000001"), "x")]);
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "again ",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    let refusal = doc.apply_edits(&stale, &undo).unwrap().unwrap_err();
    assert_eq!(refusal.failure.code, EditFailureCode::StaleVersion);

    let first = basic();
    let reopened = basic();
    assert_ne!(first.version(), reopened.version());
    let from_first = request(&first, vec![replace(search("beta", "00000001"), "x")]);
    assert_eq!(
        reopened
            .apply_edits(&from_first, &UndoSession::new())
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::StaleVersion
    );
    let version = DocumentVersion::from(reopened.version().to_string());
    assert_eq!(version, reopened.version());
}

#[test]
fn no_op_batches_create_no_history_notification_or_version() {
    let doc = basic();
    let undo = UndoSession::new();
    type_text(&doc, &undo, "00000004", "!");
    assert!(undo.undo());
    assert!(undo.can_redo());
    let version = doc.version();
    let (events, _subscription) = notifications(&doc);
    for steps in [
        vec![],
        vec![insert(search("beta", "00000001"), TargetEdge::End, "")],
        vec![delete(range("00000001", 3, 3, EditTextView::Accepted))],
        vec![replace(search("beta", "00000001"), "beta")],
        vec![set_style("00000003", "Heading1")],
        vec![insert_paragraphs("00000001", TargetEdge::End, vec![])],
    ] {
        let applied = apply(&doc, &undo, steps);
        assert!(!applied.applied);
        assert_eq!(applied.version, version);
        assert!(applied.changed_stories.is_empty());
        assert!(applied.receipts.iter().all(|receipt| !receipt.changed));
    }
    assert_eq!(events.get(), 0);
    assert_eq!(doc.version(), version);
    assert!(undo.can_redo());
    assert!(!undo.can_undo());
}

#[test]
fn a_no_op_step_still_checks_version_targets_and_guards() {
    let doc = basic();
    let undo = UndoSession::new();
    let mut stale = request(&doc, vec![replace(search("beta", "00000001"), "beta")]);
    stale.expect_version = DocumentVersion::from("0-0");
    assert_eq!(
        doc.apply_edits(&stale, &undo)
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::StaleVersion
    );
    assert_eq!(
        code(
            &doc,
            vec![replace(search("nothing", "00000001"), "nothing")]
        ),
        EditFailureCode::MissingTarget
    );
    assert_eq!(
        code(
            &doc,
            vec![guarded(replace(search("beta", "00000001"), "beta"), "BETA")]
        ),
        EditFailureCode::ContentMismatch
    );
}

#[test]
fn one_undo_step_between_typing_in_both_capture_modes() {
    for mode in [UndoCaptureMode::Auto, UndoCaptureMode::Manual] {
        let doc = basic();
        let (undo, now) = stepped_undo();
        undo.set_capture_mode(mode);
        type_text(&doc, &undo, "00000001", "a");
        now.fetch_add(10, Ordering::Relaxed);
        apply(
            &doc,
            &undo,
            vec![
                replace(search("Delta", "00000004"), "Omega"),
                step(EditOperation::ReplaceText {
                    runs: None,
                    target: TextTarget::Paragraph(para("hf:rIdHeader", "0000E001")),
                    text: "New header".to_owned(),
                }),
            ],
        );
        now.fetch_add(10, Ordering::Relaxed);
        type_text(&doc, &undo, "00000001", "b");
        assert!(undo.undo(), "{mode:?}");
        assert_eq!(accepted(&doc)[0], "Alpha beta gammaa", "{mode:?}");
        assert_eq!(accepted(&doc)[3], "Omega", "{mode:?}");
        assert!(undo.undo(), "{mode:?}");
        assert_eq!(accepted(&doc)[3], "Delta", "{mode:?}");
        assert_eq!(
            texts(&doc, "hf:rIdHeader", EditTextView::Accepted),
            ["Header text"],
            "{mode:?}"
        );
        assert_eq!(undo.changed_stories(), ["body", "hf:rIdHeader"], "{mode:?}");
        assert_eq!(accepted(&doc)[0], "Alpha beta gammaa", "{mode:?}");
        assert!(undo.undo(), "{mode:?}");
        assert_eq!(accepted(&doc)[0], "Alpha beta gamma", "{mode:?}");
        assert!(!undo.undo(), "{mode:?}");
    }
}

#[test]
fn history_and_source_are_independent() {
    let doc = basic();
    let undo = UndoSession::new();
    let mut agent = request(&doc, vec![replace(search("beta", "00000001"), "BETA")]);
    agent.source = EditSource::Agent;
    let applied = apply_request(&doc, &undo, &agent);
    assert_eq!(applied.source, EditSource::Agent);
    assert!(undo.can_undo());
    assert!(undo.undo());
    assert!(undo.can_redo());

    let mut untracked = request(&doc, vec![replace(search("Delta", "00000004"), "Omega")]);
    untracked.history = EditHistory::None;
    let applied = apply_request(&doc, &undo, &untracked);
    assert_eq!(applied.source, EditSource::Host);
    assert!(undo.can_redo());
    assert!(!undo.can_undo());
    assert!(undo.redo());
    assert_eq!(accepted(&doc)[0], "Alpha BETA gamma");
    assert_eq!(accepted(&doc)[3], "Omega");

    let fresh = basic();
    let history = UndoSession::new();
    let mut none = request(&fresh, vec![replace(search("beta", "00000001"), "x")]);
    none.history = EditHistory::None;
    apply_request(&fresh, &history, &none);
    history.track(&fresh);
    assert!(!history.can_undo());
    let foreign = basic();
    assert!(
        foreign
            .apply_edits(
                &request(&foreign, vec![replace(search("beta", "00000001"), "y")]),
                &history
            )
            .is_err()
    );
}

#[test]
fn targets_fail_as_typed_data() {
    let doc = open(&format!(
        "{}{}",
        p("000000DD", &r("first")),
        p("00000003", &r("plain text"))
    ));
    duplicate_key(&doc, "000000DD");
    assert_eq!(
        code(&doc, vec![replace(search("x", "missing"), "y")]),
        EditFailureCode::MissingTarget
    );
    assert_eq!(
        code(
            &doc,
            vec![replace(TextTarget::Paragraph(body("000000DD")), "y")]
        ),
        EditFailureCode::AmbiguousTarget
    );
    let refusal = refuse(
        &doc,
        &UndoSession::new(),
        vec![guarded(
            replace(search("plain", "00000003"), "PLAIN"),
            "plan",
        )],
    );
    assert_eq!(refusal.failure.code, EditFailureCode::ContentMismatch);
    assert_eq!(refusal.failure.step_index, Some(0));
    apply(
        &doc,
        &UndoSession::new(),
        vec![guarded(
            replace(search("plain", "00000003"), "PLAIN"),
            "plain",
        )],
    );
    for target in [
        range("00000003", 4, 2, EditTextView::Accepted),
        range("00000003", 0, 99, EditTextView::Accepted),
    ] {
        assert_eq!(
            code(&doc, vec![delete(target)]),
            EditFailureCode::InvalidStep
        );
    }
    assert_eq!(
        code(&doc, vec![replace(search("", "00000003"), "y")]),
        EditFailureCode::InvalidStep
    );
    assert_eq!(
        code(
            &doc,
            vec![insert(search("PLAIN", "00000003"), TargetEdge::End, "a\nb")]
        ),
        EditFailureCode::InvalidStep
    );
    let cross = TextTarget::Range(TextRange {
        story: "body".to_owned(),
        start: TextPosition {
            para_id: "000000DD".to_owned(),
            offset: 0,
        },
        end: TextPosition {
            para_id: "00000003".to_owned(),
            offset: 1,
        },
        view: EditTextView::Accepted,
    });
    assert_eq!(
        code(&doc, vec![delete(cross)]),
        EditFailureCode::Unsupported
    );
}

#[test]
fn every_step_targets_the_pre_batch_state() {
    let doc = basic();
    let undo = UndoSession::new();
    let applied = apply(
        &doc,
        &undo,
        vec![
            replace(range("00000001", 11, 16, EditTextView::Accepted), "GAMMA!"),
            replace(range("00000001", 0, 5, EditTextView::Accepted), "A"),
            replace(range("00000001", 5, 6, EditTextView::Accepted), "_"),
            insert(search("Delta", "00000004"), TargetEdge::Start, ">"),
        ],
    );
    assert_eq!(accepted(&doc)[0], "A_beta GAMMA!");
    assert_eq!(accepted(&doc)[3], ">Delta");
    let offsets: Vec<(u32, u32)> = applied
        .receipts
        .iter()
        .map(|receipt| {
            let range = receipt.range.as_ref().unwrap();
            (range.start.offset, range.end.offset)
        })
        .collect();
    assert_eq!(offsets, [(7, 13), (0, 1), (1, 2), (0, 1)]);
    assert!(
        applied
            .receipts
            .iter()
            .all(|receipt| receipt.range.as_ref().unwrap().view == EditTextView::Accepted)
    );
}

#[test]
fn suggested_replacement_receipts_follow_retained_text_and_other_steps() {
    for reverse in [false, true] {
        let doc = basic();
        let undo = UndoSession::new();
        let mut steps = vec![
            suggested(replace(search("gamma", "00000001"), "GAMMA!"), "Ann"),
            replace(search("Alpha", "00000001"), "A"),
            suggested(
                replace(range("00000001", 5, 6, EditTextView::Accepted), "_"),
                "Ann",
            ),
            suggested(replace(search("beta", "00000001"), "BETA"), "Ann"),
        ];
        let mut expected = vec![(7, 13), (0, 1), (1, 2), (2, 6)];
        if reverse {
            steps.reverse();
            expected.reverse();
        }
        let applied = apply(&doc, &undo, steps);
        assert_eq!(accepted(&doc)[0], "A_BETA GAMMA!");
        assert_eq!(
            doc.paragraphs("body").unwrap()[0].text,
            "A _betaBETA gammaGAMMA!"
        );
        let offsets: Vec<(u32, u32)> = applied
            .receipts
            .iter()
            .map(|receipt| {
                let range = receipt.range.as_ref().unwrap();
                assert_eq!(range.view, EditTextView::Accepted);
                assert_eq!(range.story, "body");
                assert_eq!(range.start.para_id, "00000001");
                assert_eq!(range.end.para_id, "00000001");
                (range.start.offset, range.end.offset)
            })
            .collect();
        assert_eq!(offsets, expected);
    }
}

#[test]
fn conflicting_effects_are_refused() {
    let doc = basic();
    let accepted_range = |start, end| range("00000001", start, end, EditTextView::Accepted);
    let cases = [
        vec![
            replace(accepted_range(0, 6), "x"),
            replace(accepted_range(5, 10), "y"),
        ],
        vec![
            insert(accepted_range(5, 5), TargetEdge::Start, "x"),
            insert(accepted_range(5, 5), TargetEdge::End, "y"),
        ],
        vec![
            replace(accepted_range(0, 5), "x"),
            insert(accepted_range(5, 5), TargetEdge::Start, "y"),
        ],
        vec![
            set_style("00000001", "Quote"),
            replace(accepted_range(0, 5), "x"),
        ],
        vec![
            insert_paragraphs("00000001", TargetEdge::End, vec![new_paragraph("a", None)]),
            insert_paragraphs(
                "00000002",
                TargetEdge::Start,
                vec![new_paragraph("b", None)],
            ),
        ],
        vec![
            delete_paragraphs("00000003", "00000004"),
            replace(search("Delta", "00000004"), "x"),
        ],
        vec![
            delete_paragraphs("00000003", "00000003"),
            insert_paragraphs("00000003", TargetEdge::End, vec![new_paragraph("a", None)]),
        ],
        vec![
            set_style("00000003", "Quote"),
            set_style("00000003", "Normal"),
        ],
    ];
    for steps in cases {
        let refusal = refuse(&doc, &UndoSession::new(), steps);
        assert_eq!(refusal.failure.code, EditFailureCode::OverlappingSteps);
        assert_eq!(refusal.failure.step_index, Some(1));
        assert_eq!(refusal.failure.conflicting_step_index, Some(0));
    }
    apply(
        &basic(),
        &UndoSession::new(),
        vec![
            set_style("00000001", "Quote"),
            insert_paragraphs("00000001", TargetEdge::End, vec![new_paragraph("a", None)]),
            replace(search("target", "00000002"), "x"),
        ],
    );
}

#[test]
fn locks_follow_actual_control_ownership() {
    let doc = open(&format!(
        r#"{}<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/><w:tag w:val="locked"/></w:sdtPr><w:sdtContent>{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}</w:sdtContent></w:sdt><w:sdt><w:sdtPr><w:lock w:val="sdtLocked"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        p("00000001", &r("outside")),
        p("0000A001", &r("locked text")),
        p("0000C001", &r("cell text")),
        p("0000A002", &r("after table")),
        p("0000B001", &r("removal lock only")),
        p("00000009", &r("tail")),
    ));
    let locked = |story: &str, id: &str| replace(TextTarget::Paragraph(para(story, id)), "changed");
    assert_eq!(
        code(&doc, vec![locked("body:sdt0", "0000A001")]),
        EditFailureCode::LockedTarget
    );
    assert_eq!(
        code(&doc, vec![locked("body:sdt0:t0:r0c0", "0000C001")]),
        EditFailureCode::LockedTarget
    );
    let undo = UndoSession::new();
    apply(&doc, &undo, vec![locked("body:sdt1", "0000B001")]);
    assert_eq!(
        texts(&doc, "body:sdt1", EditTextView::Accepted),
        ["changed"]
    );
    assert_eq!(
        texts(&doc, "body:sdt0", EditTextView::Accepted),
        ["locked text", "after table"]
    );
}

#[test]
fn stories_several_containers_reference_refuse_edits() {
    let doc = open(&format!(
        r#"{}<w:sdt><w:sdtPr><w:lock w:val="contentLocked"/></w:sdtPr><w:sdtContent>{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}</w:sdtContent></w:sdt><w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        p("00000001", &r("outside")),
        p("0000A001", &r("locked text")),
        p("0000C001", &r("cell text")),
        p("0000A002", &r("after table")),
        p("0000B001", &r("open")),
        p("00000009", &r("tail")),
    ));
    let edit = |story: &str, id: &str| replace(TextTarget::Paragraph(para(story, id)), "changed");
    apply(
        &doc,
        &UndoSession::new(),
        vec![edit("body:sdt1", "0000B001")],
    );
    doc.apply_raw_ops(
        "body",
        vec![RawOp::SetEmbedAttr {
            index: 9,
            key: "story".to_owned(),
            value: Any::from("body:sdt0"),
        }],
        &EditCtx::local("", ""),
    )
    .unwrap();
    for step in [
        edit("body:sdt0", "0000A001"),
        edit("body:sdt0:t0:r0c0", "0000C001"),
    ] {
        assert_eq!(code(&doc, vec![step]), EditFailureCode::Unsupported);
    }
    let read = doc.read_paragraphs(&ReadParagraphsRequest {
        story: Some("body:sdt0".to_owned()),
        para_ids: None,
        view: EditTextView::Accepted,
    });
    assert_eq!(read.unwrap_err().failure.code, EditFailureCode::Unsupported);
    apply(&doc, &UndoSession::new(), vec![edit("body", "00000001")]);
}

#[test]
fn existing_revisions_conflict_only_where_touched() {
    let doc = open(&format!(
        "{}{}",
        p(
            "00000001",
            &format!(
                r#"{}<w:ins w:id="1" w:author="Ann" w:date="{DATE}">{}</w:ins>{}<w:del w:id="2" w:author="Ann" w:date="{DATE}"><w:r><w:delText>gone</w:delText></w:r></w:del>{}"#,
                r("keep "),
                r("added"),
                r(" mid "),
                r(" end")
            )
        ),
        p("00000002", &r("clean")),
    ));
    assert_eq!(accepted(&doc)[0], "keep added mid  end");
    for steps in [
        vec![replace(search("added", "00000001"), "x")],
        vec![delete(range("00000001", 13, 16, EditTextView::Accepted))],
        vec![insert(
            range("00000001", 15, 15, EditTextView::Accepted),
            TargetEdge::Start,
            "x",
        )],
        vec![replace(
            search("gone", "00000001").in_view(EditTextView::Original),
            "x",
        )],
        vec![set_style("00000001", "Quote")],
        vec![delete_paragraphs("00000001", "00000001")],
    ] {
        assert_eq!(code(&doc, steps), EditFailureCode::TrackedRevisionConflict);
    }
    let undo = UndoSession::new();
    apply(
        &doc,
        &undo,
        vec![
            replace(search("mid", "00000001"), "MID"),
            replace(search("clean", "00000002"), "CLEAN"),
        ],
    );
    assert_eq!(accepted(&doc), ["keep added MID  end", "CLEAN"]);
}

trait InView {
    fn in_view(self, view: EditTextView) -> Self;
}

impl InView for TextTarget {
    fn in_view(self, view: EditTextView) -> Self {
        match self {
            TextTarget::Search { text, within, .. } => TextTarget::Search { text, within, view },
            other => other,
        }
    }
}

#[test]
fn read_stories_reports_each_story_and_refuses_a_stale_version() {
    let doc = open(&format!(
        r#"{}<w:p w14:paraId="00000002"><w:pPr><w:rPr><w:ins w:id="3" w:author="Ann" w:date="{DATE}"/></w:rPr></w:pPr>{}</w:p><w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}"#,
        p("00000001", &r("before")),
        r("split here"),
        p("0000C001", &r("cell")),
        p("00000003", &r("after")),
    ));
    let read = |stories: Option<Vec<&str>>, expect_version: Option<DocumentVersion>| {
        doc.read_stories(&ReadStoriesRequest {
            stories: stories
                .map(|ids| StorySelection::Listed(ids.into_iter().map(str::to_owned).collect())),
            by_root: false,
            view: EditTextView::Accepted,
            expect_version,
        })
    };
    let summary = |stories: Vec<StoryText>| -> Vec<(String, Result<Vec<String>, EditFailureCode>)> {
        stories
            .into_iter()
            .map(|story| match story {
                StoryText::Read { story, paragraphs } => (
                    story,
                    Ok(paragraphs
                        .into_iter()
                        .map(|paragraph| paragraph.text)
                        .collect()),
                ),
                StoryText::Refused { story, failure } => (story, Err(failure.code)),
            })
            .collect()
    };
    let all = summary(read(None, None).unwrap().stories);
    let ids: Vec<&String> = all.iter().map(|(story, _)| story).collect();
    assert!(ids.is_sorted());
    assert!(all.contains(&(
        "body".to_owned(),
        Ok(vec![
            "before".to_owned(),
            "split here".to_owned(),
            "after".to_owned()
        ])
    )));
    assert!(all.contains(&("body:t0:r0c0".to_owned(), Ok(vec!["cell".to_owned()]))));

    let chosen = read(
        Some(vec!["missing", "body:t0:r0c0", "tableCell", "missing"]),
        None,
    )
    .unwrap();
    assert!(!chosen.truncated);
    assert_eq!(
        summary(chosen.stories),
        [
            ("missing".to_owned(), Err(EditFailureCode::MissingTarget)),
            ("body:t0:r0c0".to_owned(), Ok(vec!["cell".to_owned()])),
        ]
    );
    assert!(read(Some(vec!["body:t0:r0c0"]), Some(chosen.version.clone())).is_ok());
    let stale = read(
        Some(vec!["body:t0:r0c0"]),
        Some(DocumentVersion::from("stale".to_owned())),
    )
    .unwrap_err();
    assert_eq!(stale.failure.code, EditFailureCode::StaleVersion);
    assert_eq!(stale.version, chosen.version);
}

#[test]
fn paragraph_mark_revisions_project_reads_and_refuse_writes_of_affected_paragraphs() {
    let doc = open(&format!(
        r#"{}<w:p w14:paraId="00000002"><w:pPr><w:rPr><w:ins w:id="3" w:author="Ann" w:date="{DATE}"/></w:rPr></w:pPr>{}</w:p>{}"#,
        p("00000001", &r("before")),
        r("split here"),
        p("00000003", &r("after split")),
    ));
    let read = |ids: Option<Vec<&str>>| {
        doc.read_paragraphs(&ReadParagraphsRequest {
            story: None,
            para_ids: ids.map(|ids| ids.into_iter().map(str::to_owned).collect()),
            view: EditTextView::Accepted,
        })
        .map(|read| read.paragraphs.len())
        .map_err(|refusal| refusal.failure.code)
    };
    assert_eq!(read(None), Ok(3));
    assert_eq!(read(Some(vec!["00000001"])), Ok(1));
    assert_eq!(
        code(&doc, vec![replace(search("after", "00000003"), "x")]),
        EditFailureCode::TrackedRevisionConflict
    );
    apply(
        &doc,
        &UndoSession::new(),
        vec![replace(search("before", "00000001"), "BEFORE")],
    );
}

#[test]
fn offsets_are_unicode_scalar_boundaries() {
    let doc = open(&p("00000001", &r("a😀be\u{0301}x")));
    assert_eq!(
        code(
            &doc,
            vec![delete(range("00000001", 2, 3, EditTextView::Accepted))]
        ),
        EditFailureCode::InvalidStep
    );
    let undo = UndoSession::new();
    apply(
        &doc,
        &undo,
        vec![insert(
            range("00000001", 5, 5, EditTextView::Accepted),
            TargetEdge::Start,
            "|",
        )],
    );
    assert_eq!(accepted(&doc)[0], "a😀be|\u{0301}x");
}

#[test]
fn inline_atoms_cannot_be_replaced_but_text_around_them_can() {
    let doc = open(&p(
        "00000001",
        &format!("{}{IMAGE}{}", r("left"), r("right")),
    ));
    assert_eq!(
        code(
            &doc,
            vec![delete(range("00000001", 3, 6, EditTextView::Accepted))]
        ),
        EditFailureCode::Unsupported
    );
    apply(
        &doc,
        &UndoSession::new(),
        vec![
            replace(range("00000001", 0, 4, EditTextView::Accepted), "L"),
            replace(range("00000001", 5, 10, EditTextView::Accepted), "R"),
        ],
    );
    assert_eq!(accepted(&doc)[0], "L\u{FFFC}R");
}

#[test]
fn inserted_paragraphs_keep_existing_identities_and_use_style_defaults() {
    let doc = basic();
    let before = para_ids(&doc);
    let anchor = properties(&doc, "00000003");
    let applied = apply(
        &doc,
        &UndoSession::new(),
        vec![
            insert_paragraphs(
                "00000003",
                TargetEdge::End,
                vec![
                    new_paragraph("Same style", None),
                    new_paragraph("Quoted", Some("Quote")),
                ],
            ),
            insert_paragraphs(
                "00000001",
                TargetEdge::Start,
                vec![new_paragraph("First", None)],
            ),
        ],
    );
    assert_eq!(
        accepted(&doc),
        [
            "First",
            "Alpha beta gamma",
            "Line one\u{FFFC}target words",
            "Title",
            "Same style",
            "Quoted",
            "Delta"
        ]
    );
    let after = para_ids(&doc);
    assert!(before.iter().all(|id| after.contains(id)));
    assert_eq!(properties(&doc, "00000003"), anchor);
    let created = &applied.receipts[0].new_paragraphs;
    assert_eq!(created.len(), 2);
    let range = applied.receipts[0].range.as_ref().unwrap();
    assert_eq!(range.start.para_id, created[0].para_id);
    assert_eq!(range.end.para_id, created[1].para_id);
    assert_eq!(range.end.offset, 6);
    let same = properties(&doc, &created[0].para_id);
    assert_eq!(same.get("pStyle"), Some(&Any::from("Heading1")));
    assert_eq!(same.get("keepNext"), Some(&Any::Bool(true)));
    assert!(!same.contains_key("bookmarks"));
    let quoted = properties(&doc, &created[1].para_id);
    assert_eq!(quoted.get("pStyle"), Some(&Any::from("Quote")));
    assert_eq!(quoted.get("alignment"), Some(&Any::from("center")));
    assert!(active(&marks(&doc, "body", "Same style"), "bold"));
    assert!(active(&marks(&doc, "body", "Quoted"), "italic"));
    assert!(!active(&marks(&doc, "body", "Quoted"), "bold"));
    let minted = doc
        .split_paragraph(&EditCtx::local("", ""), Position::new("body", 1), None)
        .unwrap();
    assert!(
        !created
            .iter()
            .any(|target| target.para_id == minted.second_para_id)
    );
}

#[test]
fn replacing_single_paragraph_cells_keeps_seeded_keys_and_undo_restores_the_plan() {
    let bytes = docx(concat!(
        r#"<w:p w14:paraId="00000001"/><w:tbl><w:tblGrid>"#,
        r#"<w:gridCol w:w="1000"/><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/>"#,
        r#"</w:tblGrid><w:tr w:rsidR='00112233'><w:tc><w:p/></w:tc>"#,
        r#"<w:tc><w:p w14:paraId="00000003"/></w:tc>"#,
        r#"<w:tc><w:p><w:r><w:t>Last</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#,
        r#"<w:p w14:paraId="00000005"/>"#,
    ));
    let doc = open_package(&bytes);
    let before = doc.paragraph_save_plan();
    for columns in [&[0u32][..], &[1], &[2], &[0, 2]] {
        let undo = UndoSession::new();
        let mut insert = Vec::new();
        let mut delete = Vec::new();
        for &column in columns {
            let story = format!("body:t0:r0c{column}");
            let key = doc.paragraphs(&story).unwrap()[0].para_id.clone();
            insert.push(step(EditOperation::InsertParagraphs {
                target: para(&story, &key),
                at: TargetEdge::Start,
                paragraphs: vec![new_paragraph("First", None), new_paragraph("Next", None)],
            }));
            delete.push(step(EditOperation::DeleteParagraphs {
                story,
                first_para_id: key.clone(),
                last_para_id: key,
            }));
        }
        let added = apply(&doc, &undo, insert);
        let inserted = doc.paragraph_save_plan();
        apply(&doc, &undo, delete);
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .expect("cell replacements must splice the body");
        let expected: Vec<_> = columns
            .iter()
            .zip(added.receipts)
            .map(|(column, receipt)| (column + 1, receipt.new_paragraphs[0].para_id.clone()))
            .collect();
        assert_eq!(part.paragraphs.len(), 5 - columns.len());
        assert_eq!(
            part.removed,
            expected.iter().map(|p| p.0).collect::<Vec<_>>()
        );
        for (ordinal, key) in &expected {
            assert!(
                part.paragraphs
                    .iter()
                    .all(|(i, k)| i != ordinal && k != key)
            );
        }
        assert_eq!(
            part.inserted,
            expected
                .iter()
                .map(|p| docx_edit::SpliceAnchor::After(p.0))
                .collect::<Vec<_>>()
        );
        let writer = docx_parse::serializer::S13ParagraphIds::from(plan);
        let wire = serde_json::to_value(writer).unwrap();
        let body = wire["splicedParts"]
            .as_array()
            .unwrap()
            .iter()
            .find(|part| part["part"] == "word/document.xml")
            .unwrap();
        assert_eq!(body["replaced"], serde_json::json!(expected));
        let [_, (_, saved)] = save_numbered_insertion(&doc, &bytes, columns.len());
        let (_, xml) = ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(part, _)| part == "word/document.xml")
            .unwrap();
        let xml = String::from_utf8(xml).unwrap();
        assert!(xml.contains("<w:tr w:rsidR='00112233'>"));
        assert_eq!(xml.matches(">First</w:t>").count(), columns.len());
        assert_eq!(xml.matches(">Next</w:t>").count(), columns.len());
        assert!(undo.undo());
        assert_eq!(doc.paragraph_save_plan(), inserted);
        assert!(undo.undo());
        assert_eq!(doc.paragraph_save_plan(), before);
    }
}

const ANSWER_CELL: &str = "body:t0:r0c0";

fn replace_answer(input: ParagraphInput) -> (EditingDoc, Vec<u8>, ParaSelector) {
    let bytes = docx(concat!(
        r#"<w:p w14:paraId="00000001"><w:bookmarkStart w:id="7" w:name="target"/>"#,
        r#"<w:r><w:t>Form</w:t></w:r><w:bookmarkEnd w:id="7"/></w:p>"#,
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>"#,
        r#"<w:tr w:rsidR='00112233'><w:tc><w:p w14:paraId="00000002"/></w:tc></w:tr></w:tbl>"#,
        r#"<w:p w14:paraId="00000003"/>"#,
    ));
    let doc = open_package(&bytes);
    let undo = UndoSession::new();
    let key = doc.paragraphs(ANSWER_CELL).unwrap()[0].para_id.clone();
    let added = apply(
        &doc,
        &undo,
        vec![step(EditOperation::InsertParagraphs {
            target: para(ANSWER_CELL, &key),
            at: TargetEdge::End,
            paragraphs: vec![input],
        })],
    );
    apply(
        &doc,
        &undo,
        vec![step(EditOperation::DeleteParagraphs {
            story: ANSWER_CELL.into(),
            first_para_id: key.clone(),
            last_para_id: key,
        })],
    );
    let id = added.receipts[0].new_paragraphs[0].para_id.clone();
    (doc, bytes, ParaSelector::One(id))
}

fn assert_saved_answer(doc: &EditingDoc, bytes: &[u8], expected: &str) {
    let [_, (_, saved)] = save_numbered_insertion(doc, bytes, 0);
    let (_, xml) = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(part, _)| part == "word/document.xml")
        .unwrap();
    let xml = String::from_utf8(xml).unwrap();
    let (_, cell) = xml.split_once("<w:tr w:rsidR='00112233'><w:tc>").unwrap();
    let (answer, _) = cell.split_once("</w:tc>").unwrap();
    assert!(answer.contains(">Answer</w:t>"), "{answer}");
    assert!(answer.contains(expected), "{expected} in {answer}");
}

#[test]
fn cell_replacement_splices_plain_run_formatting() {
    use serde_json::json;
    for (marks, expected) in [
        (json!({"bold": true}), "<w:b/>"),
        (json!({"italic": true}), "<w:i/>"),
        (json!({"underline": true}), r#"<w:u w:val="single"/>"#),
        (json!({"color": "123456"}), r#"<w:color w:val="123456"/>"#),
        (
            json!({"color": {"themeColor": "accent1"}}),
            r#"w:themeColor="accent1""#,
        ),
        (
            json!({"highlight": "yellow"}),
            r#"<w:highlight w:val="yellow"/>"#,
        ),
        (
            json!({"fontFamily": "Arial"}),
            r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>"#,
        ),
        (
            json!({"fontSizePt": 14}),
            r#"<w:sz w:val="28"/><w:szCs w:val="28"/>"#,
        ),
    ] {
        let (doc, bytes, _) = replace_answer(ParagraphInput {
            runs: Some(vec![TextRun {
                text: "Answer".into(),
                marks: Some(marks.as_object().unwrap().clone()),
            }]),
            ..new_paragraph("", None)
        });
        assert_saved_answer(&doc, &bytes, expected);
    }
}

#[test]
fn cell_replacement_splices_plain_paragraph_formatting() {
    use docx_edit::Patch::Set;
    let first_line = |hanging| ParaAttrDelta {
        indent_first_line: Set(240.0),
        other: [
            ("hangingIndent".into(), Some(Any::Bool(hanging))),
            ("_originalFormatting".into(), None),
        ]
        .into(),
        ..Default::default()
    };
    for (delta, expected) in [
        (ParaAttrDelta::default(), r#"<w:pStyle w:val="Normal"/>"#),
        (
            ParaAttrDelta {
                alignment: Set("center".into()),
                ..Default::default()
            },
            r#"<w:jc w:val="center"/>"#,
        ),
        (
            ParaAttrDelta {
                line_spacing: Set(300.0),
                line_spacing_rule: Set("exact".into()),
                ..Default::default()
            },
            r#"w:line="300" w:lineRule="exact""#,
        ),
        (
            ParaAttrDelta {
                space_before: Set(180.0),
                ..Default::default()
            },
            r#"w:before="180" w:beforeLines="0" w:beforeAutospacing="0""#,
        ),
        (
            ParaAttrDelta {
                space_after: Set(240.0),
                ..Default::default()
            },
            r#"w:after="240" w:afterLines="0" w:afterAutospacing="0""#,
        ),
        (
            ParaAttrDelta {
                indent_left: Set(360.0),
                indent_right: Set(720.0),
                ..Default::default()
            },
            r#"w:left="360" w:right="720""#,
        ),
        (first_line(false), r#"w:firstLine="240""#),
        (first_line(true), r#"w:hanging="240""#),
    ] {
        let (doc, bytes, selector) = replace_answer(new_paragraph("Answer", Some("Normal")));
        doc.set_paragraph_attrs(&EditCtx::local("", ""), &selector, &delta)
            .unwrap();
        assert_saved_answer(&doc, &bytes, expected);
    }
}

#[test]
fn cell_replacement_splices_the_formatting_new_paragraphs_inherit() {
    use serde_json::json;
    let ctx = EditCtx::local("", "");
    let fonts = json!({"ascii":"Arial", "hAnsi":"Arial", "eastAsia":"Batang", "cs":"David",
        "eastAsiaTheme":"minorEastAsia", "csTheme":"minorBidi"});
    let language = json!({"latin":"en-US", "eastAsia":"ja-JP", "bidi":"ar-SA"});
    for (key, value, expected) in [
        (
            "widowControl",
            json!(false),
            "<w:widowControl w:val=\"0\"/>",
        ),
        ("snapToGrid", json!(false), ">Answer</w:t>"),
        (
            "defaultTextFormatting",
            json!({"fontFamily":fonts, "fontSize":28, "fontSizeCs":28, "language":language}),
            ">Answer</w:t>",
        ),
    ] {
        let (doc, bytes, selector) = replace_answer(new_paragraph("Answer", None));
        let mut delta = ParaAttrDelta::default();
        let value = Any::from_json(&value.to_string()).unwrap();
        delta.other.insert(key.into(), Some(value));
        doc.set_paragraph_attrs(&ctx, &selector, &delta).unwrap();
        assert_saved_answer(&doc, &bytes, expected);
    }
    for (key, value, expected) in [
        ("fontFamily", fonts, "w:eastAsiaTheme=\"minorEastAsia\""),
        ("fontSize", json!({"size":28}), "<w:sz w:val=\"28\"/>"),
    ] {
        let (doc, bytes, _) = replace_answer(new_paragraph("Answer", None));
        let mut delta = docx_edit::InlineFormatDelta::default();
        let value = Any::from_json(&value.to_string()).unwrap();
        delta.other.insert(key.into(), Some(value));
        doc.format_range(&ctx, StoryRange::new(ANSWER_CELL, 0, 6), &delta)
            .unwrap();
        assert_saved_answer(&doc, &bytes, expected);
    }
}

#[test]
fn cell_replacement_accepts_tabs_and_only_plain_breaks() {
    let (doc, _, _) = replace_answer(new_paragraph("A\tB", None));
    let ctx = EditCtx::local("", "");
    doc.insert_hard_break(&ctx, Position::new(ANSWER_CELL, 1))
        .unwrap();
    doc.insert_embed(&ctx, Position::new(ANSWER_CELL, 0), "tab", vec![])
        .unwrap();
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.replaced.len(), 1);
    for (kind, payload) in [
        ("break", vec![("type".into(), Any::from("page"))]),
        ("tab", vec![("extra".into(), Any::Bool(true))]),
        ("unknown", vec![]),
    ] {
        let (doc, _, _) = replace_answer(new_paragraph("Answer", None));
        doc.insert_embed(&ctx, Position::new(ANSWER_CELL, 0), kind, payload)
            .unwrap();
        assert_no_body_splice(&doc);
    }
}

fn assert_no_body_splice(doc: &EditingDoc) {
    let plan = doc.paragraph_save_plan();
    let body = "word/document.xml";
    assert!(plan.spliced_parts.iter().all(|p| p.part != body));
    assert!(plan.section_spliced_parts.iter().all(|p| p.part != body));
}

#[test]
fn cell_replacements_reject_ranges_unknown_keys_and_malformed_formatting() {
    use serde_json::json;
    let ctx = EditCtx::local("", "");
    let start = |id| json!({"kind":"start", "id":id, "name":"new", "offset":0});
    let end = |id| json!({"kind":"end", "id":id, "offset":6});
    for (key, value) in [
        ("bookmarks", json!([start(8), end(8)])),
        ("bookmarks", json!([start(8)])),
        ("bookmarks", json!([start(7), end(7)])),
        ("unknown", json!(true)),
        ("numPr", json!({"numId":1, "ilvl":0})),
        ("alignment", json!({"value":"center"})),
        ("spaceBefore", json!("180")),
        ("hangingIndent", json!(240)),
        ("widowControl", json!("off")),
        ("defaultTextFormatting", json!({"unknown":true})),
        ("defaultTextFormatting", json!({"fontSize":"28"})),
        (
            "defaultTextFormatting",
            json!({"fontFamily":{"ascii":"Arial"}}),
        ),
        ("_originalFormatting", json!({"bookmarks":[start(8)]})),
        ("_originalFormatting", json!({"spaceAfter":360})),
        ("_originalFormatting", json!([])),
    ] {
        let (doc, _, selector) = replace_answer(new_paragraph("Answer", None));
        let mut delta = ParaAttrDelta::default();
        let value = Any::from_json(&value.to_string()).unwrap();
        delta.other.insert(key.into(), Some(value));
        doc.set_paragraph_attrs(&ctx, &selector, &delta).unwrap();
        assert_no_body_splice(&doc);
    }
    let range = || StoryRange::new(ANSWER_CELL, 0, 6);
    for (key, value) in [
        ("unknown", json!(true)),
        ("bold", json!("yes")),
        ("underline", json!({"style":"single", "extra":true})),
        ("fontFamily", json!({"ascii":"Arial"})),
        (
            "fontFamily",
            json!({"ascii":"Arial", "hAnsi":"Arial", "hint":"eastAsia"}),
        ),
        ("fontSize", json!({"size":"28", "sizeCs":28})),
        ("fontSize", json!({"size":28, "sizeCs":"28"})),
        ("fontSize", json!({"sizeCs":28})),
        ("highlight", json!({"color":false})),
        ("textColor", json!({"rgb":"123456", "themeColor":"accent1"})),
    ] {
        let (doc, _, _) = replace_answer(new_paragraph("Answer", None));
        let mut delta = docx_edit::InlineFormatDelta::default();
        let value = Any::from_json(&value.to_string()).unwrap();
        delta.other.insert(key.into(), Some(value));
        doc.format_range(&ctx, range(), &delta).unwrap();
        assert_no_body_splice(&doc);
    }
    let (doc, _, _) = replace_answer(new_paragraph("Answer", None));
    let link = Any::from_json(r##"{"href":"#target"}"##).unwrap();
    doc.set_hyperlink(&ctx, range(), Some(link)).unwrap();
    assert_no_body_splice(&doc);
}

#[test]
fn cell_replacements_splice_only_when_they_are_the_only_body_changes() {
    #[derive(Debug)]
    enum Change {
        Cells(&'static [&'static str], usize),
        Text,
        Section(&'static str),
        Insert,
        Delete,
        Transfer,
        PersistIds,
        InferredSpan,
    }
    use Change::*;

    const FIRST: &str = "body:t0:r0c0";
    let table = concat!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="1000"/><w:gridCol w:w="1000"/></w:tblGrid>"#,
        "<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"
    );
    let middle = p(
        "00000001",
        r#"<w:pPr><w:sectPr><w:pgSz w:w="11000" w:h="15840"/></w:sectPr></w:pPr>"#,
    );
    let text = p("00000002", &r("Text"));
    let notes = p("00000003", &r("Notes"));
    let end = p("00000004", &r("End"));
    for change in [
        Cells(&[FIRST], 1),
        Cells(&[FIRST, "body:t0:r0c1"], 1),
        Cells(&[FIRST, "body:t1:r0c0"], 1),
        Cells(&[FIRST], 3),
        Text,
        Section("00000001"),
        Section("final"),
        Insert,
        Delete,
        Transfer,
        PersistIds,
        InferredSpan,
    ] {
        let last = if matches!(change, InferredSpan) {
            table.replacen("<w:tc><w:p/></w:tc>", "", 1)
        } else {
            table.to_owned()
        };
        let doc = open(&format!("{middle}{text}{table}{notes}{end}{last}<w:p/>"));
        let undo = UndoSession::new();
        let (stories, count) = match change {
            Cells(stories, count) => (stories, count),
            Transfer => (&["body:t1:r0c0"][..], 1),
            _ => (&[FIRST][..], 1),
        };
        for &story in stories {
            let key = doc.paragraphs(story).unwrap()[0].para_id.clone();
            apply(
                &doc,
                &undo,
                vec![step(EditOperation::InsertParagraphs {
                    target: para(story, &key),
                    at: TargetEdge::End,
                    paragraphs: vec![new_paragraph("Answer", None); count],
                })],
            );
            apply(
                &doc,
                &undo,
                vec![step(EditOperation::DeleteParagraphs {
                    story: story.into(),
                    first_para_id: key.clone(),
                    last_para_id: key,
                })],
            );
        }
        let extra = match change {
            Cells(..) | InferredSpan => None,
            Text => Some(insert(
                TextTarget::Paragraph(body("00000002")),
                TargetEdge::End,
                "!",
            )),
            Section(section) => Some(step(EditOperation::SetSectionProperties {
                section: section.into(),
                properties: serde_json::json!({"pageWidth": 12000}),
            })),
            Insert => Some(insert_paragraphs(
                "00000002",
                TargetEdge::End,
                vec![new_paragraph("Added", None)],
            )),
            Delete => Some(delete_paragraphs("00000002", "00000002")),
            Transfer => Some(delete_paragraphs("00000003", "00000003")),
            PersistIds => {
                assert!(!doc.persist_paragraph_ids().unwrap().assignments.is_empty());
                None
            }
        };
        if let Some(extra) = extra {
            apply(&doc, &undo, vec![extra]);
        }
        let plan = doc.paragraph_save_plan_from_records();
        let body = "word/document.xml";
        let splice = plan.spliced_parts.iter().find(|part| part.part == body);
        assert!(plan.section_spliced_parts.iter().all(|p| p.part != body));
        assert_eq!(splice.is_some(), matches!(change, Cells(..)), "{change:?}");
        if let Some(part) = splice {
            assert_eq!(part.replaced.len(), stories.len());
            assert_eq!(part.inserted.len(), stories.len() * (count - 1));
            let replaced: Vec<_> = part.replaced.iter().map(|entry| entry.0).collect();
            assert_eq!(part.removed, replaced);
            assert!(part.changed.is_empty());
            assert!(!plan.assignments.iter().any(|entry| entry.0 == body));
        }
    }
}

#[test]
fn cell_replacement_requires_an_unambiguous_table_and_story() {
    let table = concat!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="1000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:p w14:paraId="00000003"/></w:tc></w:tr></w:tbl>"#,
    );
    let check = |doc: EditingDoc, story: &str, part: &str| {
        let undo = UndoSession::new();
        let key = doc.paragraphs(story).unwrap()[0].para_id.clone();
        apply(
            &doc,
            &undo,
            vec![step(EditOperation::InsertParagraphs {
                target: para(story, &key),
                at: TargetEdge::End,
                paragraphs: vec![new_paragraph("Answer", None)],
            })],
        );
        apply(
            &doc,
            &undo,
            vec![step(EditOperation::DeleteParagraphs {
                story: story.to_owned(),
                first_para_id: key.clone(),
                last_para_id: key,
            })],
        );
        let plan = doc.paragraph_save_plan();
        assert!(plan.spliced_parts.iter().all(|p| p.part != part));
        assert!(plan.section_spliced_parts.iter().all(|p| p.part != part));
    };
    for (xml, story) in [
        (
            table.replace("<w:tc>", "<w:tc><w:tcPr><w:gridSpan w:val='2'/></w:tcPr>"),
            "body:t0:r0c0",
        ),
        (
            table.replace("<w:tr>", "<w:tr><w:trPr><w:gridAfter w:val='1'/></w:trPr>"),
            "body:t0:r0c0",
        ),
        (
            format!("<w:sdt><w:sdtPr/><w:sdtContent>{table}</w:sdtContent></w:sdt>"),
            "body:sdt0:t0:r0c0",
        ),
        (
            format!("<w:tbl><w:tr><w:tc>{table}<w:p/></w:tc></w:tr></w:tbl>"),
            "body:t0:r0c0:t0:r0c0",
        ),
        (format!("<!--keep-->{table}"), "body:t0:r0c0"),
    ] {
        check(open(&xml), story, "word/document.xml");
    }
    let mut parts = ooxml_opc::unzip_parts(&docx(&p("00000001", NOTE_REFERENCE))).unwrap();
    let notes = parts
        .iter_mut()
        .find(|(path, _)| path == "word/footnotes.xml")
        .unwrap();
    notes.1 = format!(
        r#"<w:footnotes {NS}><w:footnote w:id="1">{table}</w:footnote><w:footnote w:id="2"><w:p/></w:footnote></w:footnotes>"#
    )
    .into_bytes();
    check(
        open_package(&ooxml_opc::rezip_parts(&parts).unwrap()),
        "fn:1:t0:r0c0",
        "word/footnotes.xml",
    );
}

#[test]
fn deleted_paragraphs_donate_nothing_to_their_neighbours() {
    let doc = basic();
    let survivor = properties(&doc, "00000004");
    let applied = apply(
        &doc,
        &UndoSession::new(),
        vec![delete_paragraphs("00000002", "00000003")],
    );
    assert_eq!(accepted(&doc), ["Alpha beta gamma", "Delta"]);
    assert_eq!(properties(&doc, "00000004"), survivor);
    assert_eq!(
        applied.receipts[0]
            .removed_paragraphs
            .iter()
            .map(|target| target.para_id.as_str())
            .collect::<Vec<_>>(),
        ["00000002", "00000003"]
    );
    let range = applied.receipts[0].range.as_ref().unwrap();
    assert_eq!(
        (range.start.para_id.as_str(), range.start.offset),
        ("00000004", 0)
    );
    let tail = basic();
    apply(
        &tail,
        &UndoSession::new(),
        vec![delete_paragraphs("00000003", "00000004")],
    );
    assert_eq!(
        accepted(&tail),
        ["Alpha beta gamma", "Line one\u{FFFC}target words"]
    );
}

#[test]
fn structural_deletions_refuse_unsafe_spans() {
    let doc = open(&format!(
        r#"{}{}{RAW}{}{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>{}{}{}{}{}"#,
        p("00000001", &r("one")),
        p("00000002", &r("two")),
        p("00000003", &r("three")),
        p("00000004", &r("four")),
        p("0000C001", &r("cell")),
        p("00000005", &r("five")),
        r#"<w:p w14:paraId="00000006"><w:pPr><w:sectPr/></w:pPr><w:r><w:t>section</w:t></w:r></w:p>"#,
        p(
            "00000007",
            &format!(r#"<w:bookmarkStart w:id="5" w:name="mark"/>{}"#, r("seven"))
        ),
        p(
            "00000008",
            &format!(r#"{}<w:bookmarkEnd w:id="5"/>"#, r("eight"))
        ),
        p(
            "00000009",
            &format!(
                r#"<w:commentRangeStart w:id="9"/>{}<w:commentRangeEnd w:id="9"/><w:r><w:commentReference w:id="9"/></w:r>"#,
                r("commented")
            )
        ),
    ));
    for (first, last) in [
        ("00000002", "00000003"),
        ("00000004", "00000005"),
        ("00000006", "00000006"),
        ("00000007", "00000007"),
        ("00000009", "00000009"),
        ("00000001", "00000009"),
    ] {
        assert_eq!(
            code(&doc, vec![delete_paragraphs(first, last)]),
            EditFailureCode::Unsupported,
            "{first}..{last}"
        );
    }
    assert_eq!(
        code(
            &doc,
            vec![insert_paragraphs(
                "00000002",
                TargetEdge::End,
                vec![new_paragraph("x", None)]
            )]
        ),
        EditFailureCode::Unsupported
    );
    assert_eq!(
        code(
            &doc,
            vec![insert_paragraphs(
                "00000003",
                TargetEdge::Start,
                vec![new_paragraph("x", None)]
            )]
        ),
        EditFailureCode::Unsupported
    );
    assert_eq!(
        code(&doc, vec![delete_paragraphs("00000003", "00000001")]),
        EditFailureCode::InvalidStep
    );
    let undo = UndoSession::new();
    apply(&doc, &undo, vec![delete_paragraphs("00000007", "00000008")]);
    apply(&doc, &undo, vec![delete_paragraphs("00000001", "00000001")]);
    assert_eq!(accepted(&doc)[0], "two");
    let only = open(&p("00000001", &r("only")));
    assert_eq!(
        code(&only, vec![delete_paragraphs("00000001", "00000001")]),
        EditFailureCode::Unsupported
    );
}

#[test]
fn a_style_without_numbering_leaves_a_created_list_in_place() {
    let doc = open(&format!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:ind w:left="720"/></w:pPr>{}</w:p>{}"#,
        r("With properties"),
        p("00000002", &r("Without properties")),
    ));
    let undo = UndoSession::new();
    let kind = docx_edit::ListKind::Bullet;
    let list_def = docx_edit::LIST_DEF;
    for id in ["00000001", "00000002"] {
        let attrs = doc
            .ensure_list_definition(&EditCtx::local("", ""), "body", id, kind)
            .unwrap();
        for (key, value) in attrs {
            doc.set_paragraph_attr(id, key, value).unwrap();
        }
        let listed = properties(&doc, id);
        assert!(listed.contains_key(list_def), "{id}");
        apply(&doc, &undo, vec![set_style(id, "Quote")]);
        let styled = properties(&doc, id);
        assert_eq!(styled.get("pStyle"), Some(&Any::from("Quote")), "{id}");
        assert_eq!(styled.get("numPr"), listed.get("numPr"), "{id}");
        assert_eq!(styled.get(list_def), listed.get(list_def), "{id}");
    }
}

#[test]
fn paragraph_styles_apply_their_full_effect_in_rust() {
    let doc = open(&format!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Heading1"/><w:ind w:left="1440"/></w:pPr>{}<w:r><w:rPr><w:u w:val="single"/></w:rPr><w:t>underlined</w:t></w:r></w:p>{}"#,
        r("Heading "),
        p("00000002", &r("plain")),
    ));
    let undo = UndoSession::new();
    apply(&doc, &undo, vec![set_style("00000001", "Quote")]);
    let quoted = properties(&doc, "00000001");
    assert_eq!(quoted.get("pStyle"), Some(&Any::from("Quote")));
    assert_eq!(number(quoted.get("indentLeft")), Some(720.0));
    assert_eq!(quoted.get("alignment"), Some(&Any::from("center")));
    assert!(!quoted.contains_key("keepNext"));
    let Some(Any::Map(original)) = quoted.get("_originalFormatting") else {
        panic!("seeded paragraphs keep their source formatting record");
    };
    assert_eq!(original.get("styleId"), Some(&Any::from("Quote")));
    assert!(!original.contains_key("indentLeft"));
    let heading = marks(&doc, "body", "Heading");
    assert!(!active(&heading, "bold"));
    assert!(!active(&heading, "fontSize"));
    assert!(active(&heading, "italic"));
    assert!(active(&heading, "allCaps"));
    assert!(!active(&marks(&doc, "body", "underlined"), "underline"));
    assert!(undo.undo());
    assert_eq!(
        properties(&doc, "00000001").get("pStyle"),
        Some(&Any::from("Heading1"))
    );

    assert_eq!(
        code(&doc, vec![set_style("00000002", "Missing")]),
        EditFailureCode::InvalidStep
    );
    assert_eq!(
        code(&doc, vec![set_style("00000002", "Strong")]),
        EditFailureCode::InvalidStep
    );
    assert_eq!(
        code(&doc, vec![suggested(set_style("00000002", "Quote"), "Ann")]),
        EditFailureCode::Unsupported
    );
    for style in ["ListNumber", "ListChild", "ListGrandchild"] {
        let refusal = refuse(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000002", style)],
        )
        .failure;
        assert_eq!(refusal.code, EditFailureCode::Unsupported);
        assert_eq!(
            refusal.message,
            format!(
                "style {style:?} defines list numbering; set_paragraph_style cannot apply a numbered style yet"
            )
        );
        let refusal = refuse(
            &doc,
            &UndoSession::new(),
            vec![insert_paragraphs(
                "00000002",
                TargetEdge::End,
                vec![new_paragraph("x", Some(style))],
            )],
        )
        .failure;
        assert_eq!(refusal.code, EditFailureCode::Unsupported);
        assert_eq!(
            refusal.message,
            format!(
                "style {style:?} defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"
            )
        );
    }
    let applied = apply(
        &doc,
        &undo,
        vec![
            set_style("00000002", "QuoteChild"),
            insert_paragraphs(
                "00000002",
                TargetEdge::End,
                vec![new_paragraph("inherited", Some("QuoteChild"))],
            ),
        ],
    );
    assert_eq!(accepted(&doc)[1..3], ["plain", "inherited"]);
    for id in ["00000002", &applied.receipts[1].new_paragraphs[0].para_id] {
        let inherited = properties(&doc, id);
        assert_eq!(inherited.get("pStyle"), Some(&Any::from("QuoteChild")));
        assert_eq!(inherited.get("alignment"), Some(&Any::from("center")));
        assert!(!inherited.contains_key("numPr"));
    }
}

#[test]
fn paragraph_styles_without_a_numbering_id_apply_like_plain_styles() {
    let body = format!(
        "{}{}",
        p("00000001", &r("plain")),
        styled("00000002", "ListNumber", &r("listed"))
    );
    let mut parts = ooxml_opc::unzip_parts(&docx(&body)).unwrap();
    let styles = format!(
        r#"<w:styles {NS}>{STYLES}<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr><w:jc w:val="center"/></w:pPr><w:rPr><w:color w:val="5A5A5A"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Unnumbered"><w:name w:val="Unnumbered"/><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>"#
    );
    parts
        .iter_mut()
        .find(|(name, _)| name == "word/styles.xml")
        .unwrap()
        .1 = styles.into_bytes();
    let doc = open_package(&ooxml_opc::rezip_parts(&parts).unwrap());
    let undo = UndoSession::new();

    apply(&doc, &undo, vec![set_style("00000001", "Subtitle")]);
    let subtitle = properties(&doc, "00000001");
    assert_eq!(subtitle.get("pStyle"), Some(&Any::from("Subtitle")));
    assert_eq!(subtitle.get("alignment"), Some(&Any::from("center")));
    assert!(!subtitle.contains_key("numPr"));
    assert!(!subtitle.contains_key("numPrFromStyle"));

    apply(&doc, &undo, vec![set_style("00000002", "Unnumbered")]);
    let cleared = properties(&doc, "00000002");
    assert_eq!(cleared.get("pStyle"), Some(&Any::from("Unnumbered")));
    assert!(!cleared.contains_key("numPr"));

    let applied = apply(
        &doc,
        &undo,
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("sub", Some("Subtitle"))],
        )],
    );
    let inserted = properties(&doc, &applied.receipts[0].new_paragraphs[0].para_id);
    assert_eq!(inserted.get("pStyle"), Some(&Any::from("Subtitle")));
    assert!(!inserted.contains_key("numPr"));

    assert_eq!(
        code(&doc, vec![set_style("00000001", "ListNumber")]),
        EditFailureCode::Unsupported
    );
}

fn numbered_style_package(body: &str, extra_styles: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&docx(body)).unwrap();
    for (name, from, to) in [
        (
            "[Content_Types].xml",
            "</Types>",
            r#"<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/></Types>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            "</Relationships>",
            r#"<Relationship Id="rIdNumbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/></Relationships>"#,
        ),
        (
            "word/styles.xml",
            "</w:styles>",
            &format!("{extra_styles}</w:styles>"),
        ),
    ] {
        let part = parts.iter_mut().find(|(part, _)| part == name).unwrap();
        part.1 = String::from_utf8(part.1.clone())
            .unwrap()
            .replace(from, to)
            .into_bytes();
    }
    parts.push((
        "word/numbering.xml".to_owned(),
        format!(
            r#"<w:numbering {NS}>
                <w:abstractNum w:abstractNumId="3">
                    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr></w:lvl>
                    <w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2)"/><w:pPr><w:ind w:left="2880" w:hanging="720"/></w:pPr></w:lvl>
                </w:abstractNum>
                <w:abstractNum w:abstractNumId="4">
                    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF0B7;"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr><w:rPr><w:rFonts w:ascii="Symbol"/></w:rPr></w:lvl>
                </w:abstractNum>
                <w:abstractNum w:abstractNumId="5">
                    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="1440" w:firstLine="320"/></w:pPr></w:lvl>
                </w:abstractNum>
                <w:num w:numId="1"><w:abstractNumId w:val="3"/></w:num>
                <w:num w:numId="2"><w:abstractNumId w:val="4"/></w:num>
                <w:num w:numId="3"><w:abstractNumId w:val="5"/></w:num>
                <w:num w:numId="4"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="7"/></w:lvlOverride></w:num>
            </w:numbering>"#
        )
        .into_bytes(),
    ));
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn paragraph_segments_without_id(doc: &EditingDoc, para_id: &str) -> Vec<StorySegment> {
    let mut segments = doc.paragraph_segments("body", para_id).unwrap().unwrap();
    for segment in &mut segments {
        if let SegmentContent::Pilcrow(mark) = &mut segment.content {
            mark.para_id.clear();
        }
    }
    segments
}

#[test]
fn inserted_numbered_styles_match_seeded_and_reopened_marks() {
    let mut styles = r#"
        <w:style w:type="paragraph" w:styleId="Bullet"><w:pPr><w:numPr><w:numId w:val="2"/></w:numPr></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="LevelOne"><w:basedOn w:val="ListNumber"/><w:pPr><w:numPr><w:ilvl w:val="1"/></w:numPr></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="FirstLine"><w:pPr><w:numPr><w:numId w:val="3"/></w:numPr></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Override"><w:pPr><w:numPr><w:numId w:val="4"/></w:numPr><w:ind w:left="540" w:hanging="240"/><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="StyledRun"><w:basedOn w:val="ListChild"/><w:rPr><w:i/><w:sz w:val="24"/><w:lang w:val="en-US"/></w:rPr></w:style>
        <w:docDefaults><w:pPrDefault><w:pPr><w:numPr/></w:pPr></w:pPrDefault></w:docDefaults>
    "#
    .to_owned();
    let formatting = [
        (
            "Borders",
            r#"<w:pBdr><w:bottom w:val="single" w:sz="6" w:color="4472C4"/></w:pBdr>"#,
        ),
        (
            "Shading",
            r#"<w:shd w:val="clear" w:color="auto" w:fill="DDEBF7"/>"#,
        ),
        (
            "Tabs",
            r#"<w:tabs><w:tab w:val="right" w:pos="1440"/></w:tabs>"#,
        ),
        ("KeepNext", "<w:keepNext/>"),
        ("KeepLines", "<w:keepLines/>"),
        ("ContextualSpacing", "<w:contextualSpacing/>"),
        ("OutlineLevel", r#"<w:outlineLvl w:val="2"/>"#),
        (
            "MarkProperties",
            r#"<w:rPr><w:i/><w:sz w:val="24"/></w:rPr>"#,
        ),
        ("Spacing", r#"<w:spacing w:before="120" w:after="180"/>"#),
        (
            "SpacingLines",
            r#"<w:spacing w:beforeLines="120" w:afterLines="180"/>"#,
        ),
        (
            "Autospacing",
            r#"<w:spacing w:beforeAutospacing="1" w:afterAutospacing="1"/>"#,
        ),
        ("SnapToGrid", r#"<w:snapToGrid w:val="0"/>"#),
        ("SuppressAutoHyphens", "<w:suppressAutoHyphens/>"),
        ("SuppressLineNumbers", "<w:suppressLineNumbers/>"),
        (
            "IndentChars",
            r#"<w:ind w:leftChars="120" w:rightChars="240" w:firstLineChars="30"/>"#,
        ),
        ("HangingChars", r#"<w:ind w:hangingChars="40"/>"#),
    ];
    for (style, ppr) in &formatting {
        styles.push_str(&format!(
            r#"<w:style w:type="paragraph" w:styleId="{style}"><w:basedOn w:val="ListNumber"/><w:pPr>{ppr}</w:pPr></w:style>"#
        ));
    }
    let head = p("00000001", &r("head"));
    let tail = p("00000002", &r("tail"));
    let bytes = numbered_style_package(&format!("{head}{tail}"), &styles);
    let segments = |doc: &EditingDoc| {
        let paragraph = doc.paragraphs("body").unwrap().remove(1);
        assert_eq!(paragraph.text, "entry");
        paragraph_segments_without_id(doc, &paragraph.para_id)
    };
    for (style, list_format) in [
        ("Bullet", "bullet"),
        ("ListNumber", "decimal"),
        ("LevelOne", "lowerLetter"),
        ("ListChild", "decimal"),
        ("FirstLine", "decimal"),
        ("Override", "decimal"),
        ("StyledRun", "decimal"),
    ]
    .into_iter()
    .chain(formatting.map(|(style, _)| (style, "decimal")))
    {
        let doc = open_package(&bytes);
        let authored = styled("00000003", style, &r("entry"));
        let seeded = open_package(&numbered_style_package(
            &format!("{head}{authored}{tail}"),
            &styles,
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("entry", Some(style))],
            )],
        );
        let inserted = segments(&doc);
        assert_eq!(inserted, segments(&seeded), "{style}: seed");
        assert_eq!(
            doc.paragraphs("body").unwrap()[1]
                .properties
                .get("listNumFmt"),
            Some(&Any::from(list_format)),
            "{style}",
        );
        for (path, saved) in save_numbered_insertion(&doc, &bytes, 1) {
            let parts = ooxml_opc::unzip_parts(&saved).unwrap();
            let (_, xml) = parts
                .iter()
                .find(|(part, _)| part == "word/document.xml")
                .unwrap();
            let limits = docx_parse::ParseLimits::default();
            let xml = docx_parse::parse_xml(
                xml,
                "word/document.xml",
                &mut docx_parse::ParseBudget::new(&limits),
            )
            .unwrap();
            let ppr = xml
                .root()
                .unwrap()
                .child("w", "body")
                .unwrap()
                .children_named("w", "p")
                .nth(1)
                .unwrap()
                .child("w", "pPr")
                .unwrap();
            assert_eq!(
                ppr.child("w", "pStyle")
                    .unwrap()
                    .attribute(Some("w"), "val"),
                Some(style),
            );
            for key in [
                "numPr",
                "ind",
                "jc",
                "pageBreakBefore",
                "bidi",
                "spacing",
                "autoSpaceDE",
                "autoSpaceDN",
                "adjustRightInd",
                "pBdr",
                "shd",
                "tabs",
                "keepNext",
                "keepLines",
                "contextualSpacing",
                "outlineLvl",
                "rPr",
                "snapToGrid",
                "suppressAutoHyphens",
                "suppressLineNumbers",
            ] {
                assert!(
                    ppr.child("w", key).is_none(),
                    "{style}: {path}: direct {key}"
                );
            }
            assert_eq!(segments(&open_package(&saved)), inserted, "{style}: {path}");
        }
    }
}

fn project_cell_paragraphs(doc: &EditingDoc, story: &str) -> Vec<docx_parse::BlockContent> {
    let host = open("<w:p/>");
    let mut ids = doc.story_paragraph_ids(story).unwrap().into_iter().rev();
    let mut ops = Vec::new();
    for segment in doc.story_segments(story).unwrap().into_iter().rev() {
        let attrs = segment
            .attributes
            .into_iter()
            .map(|(key, value)| (key.into(), value))
            .collect();
        ops.push(match segment.content {
            SegmentContent::Text(text) => RawOp::Insert {
                index: 0,
                text,
                attrs,
            },
            SegmentContent::Pilcrow(p) => {
                let mut payload: Vec<_> = p.values.into_iter().collect();
                payload.push(("paraId".into(), Any::from(p.para_id)));
                let id = ids.next().unwrap().unwrap();
                payload.push(("ooxmlParaId".into(), Any::from(id)));
                RawOp::InsertEmbed {
                    index: 0,
                    kind: "pilcrow".into(),
                    payload,
                    attrs,
                }
            }
            _ => panic!("unexpected embed in cell"),
        });
    }
    host.apply_raw_ops("body", ops, &EditCtx::local("", ""))
        .unwrap();
    let mut blocks = host
        .project_story("body", &Default::default())
        .unwrap()
        .blocks;
    blocks.pop().unwrap();
    blocks
}

fn save_numbered_insertion(
    doc: &EditingDoc,
    bytes: &[u8],
    inserted_count: usize,
) -> [(&'static str, Vec<u8>); 2] {
    use docx_parse::serializer::{
        S13ParagraphIds, S13PatchedPart, S13SaveOptions, S13SaveRequest, S13SpliceAnchor,
        S13SplicedPart, SerializerDeterminism, write_docx_s13,
    };

    let package = doc
        .project_document(&Default::default())
        .unwrap()
        .document
        .package;
    let mut body = package.document;
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .into_iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert_eq!(part.inserted.len(), inserted_count);
    if !part.replaced.is_empty() {
        let docx_parse::BlockContent::Table(table) = &mut body.content[1] else {
            panic!("expected a table after the first paragraph");
        };
        for (column, cell) in Arc::make_mut(table).rows[0].cells.iter_mut().enumerate() {
            let story = format!("body:t0:r0c{column}");
            let paragraphs = doc.paragraphs(&story).unwrap();
            let key = &paragraphs[0].para_id;
            if part.replaced.iter().any(|(_, id)| id == key) {
                cell.content = project_cell_paragraphs(doc, &story);
            }
        }
    }
    let paragraph_ids = S13ParagraphIds {
        spliced_parts: vec![S13SplicedPart {
            part: part.part,
            sha256: part.sha256,
            paragraphs: part
                .paragraphs
                .into_iter()
                .map(|(ordinal, _)| ordinal)
                .collect(),
            changed: part.changed,
            inserted: part
                .inserted
                .into_iter()
                .map(|anchor| match anchor {
                    docx_edit::SpliceAnchor::Before(ordinal) => S13SpliceAnchor::Before(ordinal),
                    docx_edit::SpliceAnchor::After(ordinal) => S13SpliceAnchor::After(ordinal),
                })
                .collect(),
            removed: part.removed,
            replaced: part.replaced,
            paragraph_patches: part.paragraph_patches,
            legacy_paragraphs: part.legacy_paragraphs,
            table_patches: part.table_patches,
            format_only: part.format_only,
            stayed: part.stayed,
        }],
        patched_parts: plan
            .patched_parts
            .into_iter()
            .map(|(part, para_ids)| S13PatchedPart { part, para_ids })
            .collect(),
        ..Default::default()
    };
    let request = S13SaveRequest {
        determinism: SerializerDeterminism {
            seed: "0".repeat(64),
            now: "2000-01-01T00:00:00.000Z".to_owned(),
        },
        document: docx_parse::DocumentBody {
            content: body.content,
            final_section_properties: body.final_section_properties,
            custom_root_bindings: body.custom_root_bindings,
            comments: body.comments,
            ..Default::default()
        },
        header_entries: package.header_entries.unwrap_or_default(),
        footer_entries: package.footer_entries.unwrap_or_default(),
        footnotes: package.footnotes.unwrap_or_default(),
        endnotes: package.endnotes.unwrap_or_default(),
        footnote_separators: package.footnote_separators.unwrap_or_default(),
        endnote_separators: package.endnote_separators.unwrap_or_default(),
        relationship_entries: package.relationship_entries,
        numbering: None,
        options: S13SaveOptions {
            update_modified_date: false,
            modified_by: None,
        },
        selective: None,
        paragraph_ids: None,
    };
    let whole = write_docx_s13(request.clone(), bytes).unwrap();
    let spliced = write_docx_s13(
        S13SaveRequest {
            paragraph_ids: Some(paragraph_ids),
            ..request
        },
        bytes,
    )
    .unwrap();
    [("whole body", whole), ("splice", spliced)]
}

#[test]
fn paragraph_splice_preserves_existing_style_and_direct_numbering_bytes() {
    let inherited = styled("00000001", "ListNumber", &r("Inherited"));
    let direct = styled("00000002", "ListNumber", &r("Direct")).replace(
        "</w:pPr>",
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>"#,
    );
    let anchor = p("00000003", &r("Anchor"));
    let bytes = numbered_style_package(&format!("{inherited}{direct}{anchor}"), "");
    for style in [None, Some("ListNumber")] {
        let doc = open_package(&bytes);
        apply(
            &doc,
            &UndoSession::new(),
            vec![insert_paragraphs(
                "00000003",
                TargetEdge::End,
                vec![new_paragraph("Inserted", style)],
            )],
        );

        let [_, (_, spliced)] = save_numbered_insertion(&doc, &bytes, 1);
        let (_, xml) = ooxml_opc::unzip_parts(&spliced)
            .unwrap()
            .into_iter()
            .find(|(part, _)| part == "word/document.xml")
            .unwrap();
        let xml = String::from_utf8(xml).unwrap();
        assert!(
            xml.contains(&format!("{inherited}{direct}")),
            "{style:?}: {xml}"
        );
        assert!(xml.contains(">Inserted</w:t>"), "{style:?}: {xml}");
    }
}

fn numbered_refusal(doc: &EditingDoc, step: EditStep, message: &str) {
    let before = doc.encode_state_as_update_v1();
    let failure = refuse(doc, &UndoSession::new(), vec![step]).failure;
    assert_eq!(failure.code, EditFailureCode::Unsupported);
    assert_eq!(failure.message, message);
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

fn list_number_insert_after_anchor() -> EditStep {
    insert_paragraphs(
        "00000001",
        TargetEdge::End,
        vec![new_paragraph("Entry", Some("ListNumber"))],
    )
}

fn assert_host_list_number_insert_refused(doc: &EditingDoc) {
    let before = doc.encode_state_as_update_v1();
    let failure = refuse(
        doc,
        &UndoSession::new(),
        vec![list_number_insert_after_anchor()],
    )
    .failure;
    assert_eq!(failure.code, EditFailureCode::Unsupported);
    assert_eq!(failure.step_index, Some(0));
    assert_eq!(
        failure.target.as_deref(),
        Some(&EditTarget::Paragraph(body("00000001")))
    );
    assert_eq!(
        failure.message,
        r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
    );
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn host_numbered_insert_refuses_after_style_language_edit() {
    let doc = open_package(&numbered_style_package(&p("00000001", &r("Anchor")), ""));
    let insert = request(&doc, vec![list_number_insert_after_anchor()]);
    let validation = doc.validate_edits(&insert).unwrap().unwrap();
    assert!(validation.would_apply);
    assert!(
        doc.set_style_language(
            &EditCtx::local("", ""),
            Some("ListNumber"),
            r#"{"lang":"de-DE"}"#,
        )
        .unwrap()
    );
    assert_host_list_number_insert_refused(&doc);
}

#[test]
fn agent_numbered_inserts_keep_the_main_refusal_with_or_without_a_guard() {
    let doc = open_package(&numbered_style_package(&p("00000001", &r("Anchor")), ""));
    let insert = insert_paragraphs(
        "00000001",
        TargetEdge::End,
        vec![new_paragraph("Entry", Some("ListNumber"))],
    );
    let before = doc.encode_state_as_update_v1();
    for step in [insert.clone(), guarded(insert, "Anchor")] {
        let mut request = request(&doc, vec![step]);
        request.source = EditSource::Agent;
        let validated = doc.validate_edits(&request).unwrap().unwrap_err();
        let refusal = doc
            .apply_edits(&request, &UndoSession::new())
            .unwrap()
            .unwrap_err();
        assert_eq!(refusal, validated);
        let failure = refusal.failure;
        assert_eq!(failure.code, EditFailureCode::Unsupported);
        assert_eq!(failure.step_index, Some(0));
        assert_eq!(
            failure.target.as_deref(),
            Some(&EditTarget::Paragraph(body("00000001")))
        );
        assert_eq!(
            failure.message,
            r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#
        );
        assert_eq!(doc.encode_state_as_update_v1(), before);
    }
}

#[test]
fn host_numbered_insert_refuses_an_anchor_after_a_deleted_paragraph_mark() {
    let body_xml = format!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:rPr><w:del w:id="3" w:author="Ann" w:date="{DATE}"/></w:rPr></w:pPr>{}</w:p>{}"#,
        r("Before"),
        p("00000002", &r("Anchor")),
    );
    let doc = open_package(&numbered_style_package(&body_xml, ""));
    let before = doc.encode_state_as_update_v1();
    let failure = refuse(
        &doc,
        &UndoSession::new(),
        vec![insert_paragraphs(
            "00000002",
            TargetEdge::End,
            vec![new_paragraph("Entry", Some("ListNumber"))],
        )],
    )
    .failure;
    assert_eq!(failure.code, EditFailureCode::TrackedRevisionConflict);
    assert_eq!(failure.step_index, Some(0));
    assert_eq!(
        failure.target.as_deref(),
        Some(&EditTarget::Paragraph(body("00000002")))
    );
    assert_eq!(
        failure.message,
        "the anchor paragraph has a pending paragraph-mark revision"
    );
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

#[test]
fn numbered_insert_before_keeps_the_main_refusal() {
    for ppr in [
        "",
        "<w:pPr><w:suppressLineNumbers/></w:pPr>",
        r#"<w:pPr><w:framePr w:w="1440"/></w:pPr>"#,
    ] {
        let anchor = p("00000001", &format!("{ppr}{}", r("Anchor")));
        let doc = open_package(&numbered_style_package(&anchor, ""));
        let before = doc.encode_state_as_update_v1();
        let failure = refuse(
            &doc,
            &UndoSession::new(),
            vec![insert_paragraphs(
                "00000001",
                TargetEdge::Start,
                vec![new_paragraph("Entry", Some("ListNumber"))],
            )],
        )
        .failure;
        assert_eq!(failure.code, EditFailureCode::Unsupported, "{ppr}");
        assert_eq!(failure.step_index, Some(0), "{ppr}");
        assert_eq!(
            failure.target.as_deref(),
            Some(&EditTarget::Paragraph(body("00000001"))),
            "{ppr}",
        );
        assert_eq!(
            failure.message,
            r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
            "{ppr}",
        );
        assert_eq!(doc.encode_state_as_update_v1(), before, "{ppr}");
    }
}

#[test]
fn numbered_insert_validation_agrees_with_application() {
    let doc = open_package(&numbered_style_package(&p("00000001", &r("Anchor")), ""));
    let undo = UndoSession::new();
    let insert = insert_paragraphs(
        "00000001",
        TargetEdge::End,
        vec![new_paragraph("Entry", Some("ListNumber"))],
    );
    let before = doc.encode_state_as_update_v1();
    for (step, code, message) in [
        (
            suggested(guarded(insert.clone(), "Anchor"), "Ann"),
            EditFailureCode::Unsupported,
            "this operation cannot be recorded as a tracked change",
        ),
        (
            guarded(insert.clone(), "Other"),
            EditFailureCode::ContentMismatch,
            r#"the target reads "Anchor", not the expected "Other""#,
        ),
    ] {
        let request = request(&doc, vec![step]);
        let validation = doc.validate_edits(&request).unwrap().unwrap_err();
        let applied = doc.apply_edits(&request, &undo).unwrap().unwrap_err();
        assert_eq!(validation, applied);
        assert_eq!(applied.failure.code, code);
        assert_eq!(applied.failure.message, message);
        assert_eq!(doc.encode_state_as_update_v1(), before);
        assert!(!undo.can_undo());
    }

    let request = request(&doc, vec![guarded(insert, "Anchor")]);
    let validation = doc.validate_edits(&request).unwrap().unwrap();
    assert_eq!(doc.encode_state_as_update_v1(), before);
    assert!(!undo.can_undo());
    let applied = apply_request(&doc, &undo, &request);
    assert!(validation.would_apply);
    assert_eq!(validation.would_apply, applied.applied);
    assert_eq!(validation.base_version, applied.base_version);
    assert_eq!(validation.previews.len(), 1);
    let preview = &validation.previews[0];
    let receipt = &applied.receipts[0];
    assert_eq!(preview.step_index, receipt.step_index);
    assert_eq!(preview.target, EditTarget::Paragraph(body("00000001")));
    assert_eq!(preview.would_change, receipt.changed);
    assert_eq!(preview.new_paragraph_count, 1);
    assert_eq!(
        preview.new_paragraph_count as usize,
        receipt.new_paragraphs.len()
    );
    assert!(!preview.would_create_revisions);
    assert!(receipt.revision_ids.is_empty());
    assert_eq!(accepted(&doc), ["Anchor", "Entry"]);
}

#[test]
fn numbered_insert_refuses_unlisted_run_properties() {
    let head = p("00000001", &r("Anchor"));
    for rpr in [
        r#"<w:rStyle w:val="Strong"/>"#,
        "<w:snapToGrid/>",
        "<w:caps/>",
        "<w:noProof/>",
    ] {
        let styles = format!(
            r#"<w:style w:type="paragraph" w:styleId="Parent"><w:basedOn w:val="ListNumber"/><w:rPr>{rpr}</w:rPr></w:style><w:style w:type="paragraph" w:styleId="RunProperties"><w:basedOn w:val="Parent"/></w:style>"#
        );
        let doc = open_package(&numbered_style_package(&head, &styles));
        numbered_refusal(
            &doc,
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("Entry", Some("RunProperties"))],
            ),
            r#"style "RunProperties" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
        );
    }
}

#[test]
fn numbered_insert_refuses_marked_or_multiple_runs() {
    let doc = open_package(&numbered_style_package(&p("00000001", &r("Anchor")), ""));
    for runs in [
        vec![TextRun {
            text: "Marked".to_owned(),
            marks: Some(serde_json::Map::from_iter([
                ("fontFamily".to_owned(), "A|B".into()),
                ("color".to_owned(), "0066AA".into()),
            ])),
        }],
        (0..4096)
            .map(|_| TextRun {
                text: "x".to_owned(),
                marks: None,
            })
            .collect(),
    ] {
        let input = ParagraphInput {
            runs: Some(runs),
            ..new_paragraph("", Some("ListNumber"))
        };
        numbered_refusal(
            &doc,
            insert_paragraphs("00000001", TargetEdge::End, vec![input]),
            r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
        );
    }
    let oversized = "x".repeat(1_048_577);
    assert_eq!(
        code(
            &doc,
            vec![insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph(&oversized, Some("ListNumber"))],
            )]
        ),
        EditFailureCode::LimitExceeded,
    );
}

#[test]
fn numbered_insert_refuses_oversized_level_text() {
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), "");
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, numbering) = parts
        .iter_mut()
        .find(|(part, _)| part == "word/numbering.xml")
        .unwrap();
    let level_text = "x".repeat(1024);
    *numbering = std::str::from_utf8(numbering)
        .unwrap()
        .replacen("%1.", &level_text, 1)
        .into_bytes();
    let doc = open_package(&ooxml_opc::rezip_parts(&parts).unwrap());
    let before = doc.encode_state_as_update_v1();
    let request = request(
        &doc,
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![
                new_paragraph("First entry", Some("ListNumber")),
                new_paragraph("Second entry", Some("ListNumber")),
            ],
        )],
    );
    let validated = doc.validate_edits(&request).unwrap().unwrap_err();
    let refusal = doc
        .apply_edits(&request, &UndoSession::new())
        .unwrap()
        .unwrap_err();
    assert_eq!(refusal, validated);
    assert_eq!(refusal.failure.code, EditFailureCode::Unsupported);
    assert_eq!(refusal.failure.step_index, Some(0));
    assert_eq!(
        refusal.failure.target.as_deref(),
        Some(&EditTarget::Paragraph(body("00000001")))
    );
    assert_eq!(
        refusal.failure.message,
        r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
    );
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

fn open_with_modified_numbering(edit: impl FnOnce(&str) -> String) -> EditingDoc {
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), "");
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, numbering) = parts
        .iter_mut()
        .find(|(part, _)| part == "word/numbering.xml")
        .unwrap();
    *numbering = edit(std::str::from_utf8(numbering).unwrap()).into_bytes();
    open_package(&ooxml_opc::rezip_parts(&parts).unwrap())
}

#[test]
fn numbered_insert_refuses_257_numbering_instances() {
    let doc = open_with_modified_numbering(|numbering| {
        let instances: String = (5..=257)
            .map(|id| format!(r#"<w:num w:numId="{id}"><w:abstractNumId w:val="3"/></w:num>"#))
            .collect();
        numbering.replace("</w:numbering>", &format!("{instances}</w:numbering>"))
    });
    assert_host_list_number_insert_refused(&doc);
}

#[test]
fn numbered_insert_refuses_257_abstract_numbering_definitions() {
    let doc = open_with_modified_numbering(|numbering| {
        let abstracts: String = (6..=259)
            .map(|id| {
                format!(
                    r#"<w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#
                )
            })
            .collect();
        let first_num = r#"<w:num w:numId="1">"#;
        numbering.replacen(first_num, &format!("{abstracts}{first_num}"), 1)
    });
    assert_host_list_number_insert_refused(&doc);
}

#[test]
fn numbered_insert_refuses_oversized_override_level_text() {
    let doc = open_with_modified_numbering(|numbering| {
        let level_text = "x".repeat(257);
        numbering.replacen(
            r#"<w:num w:numId="1"><w:abstractNumId w:val="3"/></w:num>"#,
            &format!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="3"/><w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="{level_text}"/></w:lvl></w:lvlOverride></w:num>"#
            ),
            1,
        )
    });
    assert_host_list_number_insert_refused(&doc);
}

#[test]
fn numbered_insert_refuses_excessive_style_tabs() {
    let tabs: String = (1..=65)
        .map(|position| format!(r#"<w:tab w:val="left" w:pos="{position}"/>"#))
        .collect();
    let styles = format!(
        r#"<w:style w:type="paragraph" w:styleId="ManyTabs"><w:basedOn w:val="ListNumber"/><w:pPr><w:tabs>{tabs}</w:tabs></w:pPr></w:style>"#
    );
    let doc = open_package(&numbered_style_package(
        &p("00000001", &r("Anchor")),
        &styles,
    ));
    numbered_refusal(
        &doc,
        insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("Entry", Some("ManyTabs"))],
        ),
        r#"style "ManyTabs" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
    );
}

#[test]
fn numbered_insert_with_64_style_tabs_matches_reopen() {
    let tabs: String = (1..=64)
        .map(|position| format!(r#"<w:tab w:val="left" w:pos="{position}"/>"#))
        .collect();
    let styles = format!(
        r#"<w:style w:type="paragraph" w:styleId="ManyTabs"><w:basedOn w:val="ListNumber"/><w:pPr><w:tabs>{tabs}</w:tabs></w:pPr></w:style>"#
    );
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), &styles);
    let doc = open_package(&bytes);
    let applied = apply(
        &doc,
        &UndoSession::new(),
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("Entry", Some("ManyTabs"))],
        )],
    );
    let live = properties(&doc, &applied.receipts[0].new_paragraphs[0].para_id);
    assert!(matches!(live.get("tabs"), Some(Any::Array(tabs)) if tabs.len() == 64));
    for (writer, saved) in save_numbered_insertion(&doc, &bytes, 1) {
        let reopened = open_package(&saved).paragraphs("body").unwrap().remove(1);
        assert_eq!(reopened.text, "Entry", "{writer}");
        assert_eq!(reopened.properties, live, "{writer}");
    }
}

#[test]
fn one_insert_step_mixes_explicit_plain_and_numbered_styles_and_matches_reopen() {
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), "");
    let doc = open_package(&bytes);
    apply(
        &doc,
        &UndoSession::new(),
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![
                new_paragraph("Plain entry", Some("Normal")),
                new_paragraph("Numbered entry", Some("ListNumber")),
            ],
        )],
    );
    assert_eq!(accepted(&doc), ["Anchor", "Plain entry", "Numbered entry"]);
    let inserted_segments = |doc: &EditingDoc| {
        doc.paragraphs("body").unwrap()[1..]
            .iter()
            .map(|paragraph| {
                let mut segments = doc
                    .paragraph_segments("body", &paragraph.para_id)
                    .unwrap()
                    .unwrap();
                for segment in &mut segments {
                    if let SegmentContent::Pilcrow(mark) = &mut segment.content {
                        mark.para_id.clear();
                        if paragraph.text == "Plain entry" {
                            mark.values.remove("_originalRunBoundaries");
                        }
                    }
                }
                segments
            })
            .collect::<Vec<_>>()
    };
    let live = inserted_segments(&doc);
    let paragraphs = doc.paragraphs("body").unwrap();
    assert_eq!(
        paragraphs[1].properties.get("pStyle"),
        Some(&Any::from("Normal"))
    );
    assert!(!paragraphs[1].properties.contains_key("numPr"));
    assert_eq!(
        paragraphs[2].properties.get("pStyle"),
        Some(&Any::from("ListNumber"))
    );
    assert_eq!(
        paragraphs[2].properties.get("listNumFmt"),
        Some(&Any::from("decimal"))
    );
    for (writer, saved) in save_numbered_insertion(&doc, &bytes, 2) {
        assert_eq!(inserted_segments(&open_package(&saved)), live, "{writer}");
    }
}

#[test]
fn numbered_inserts_in_one_step_and_after_a_list_anchor_match_reopen() {
    let anchor = r("Anchor");
    let tail = p("00000002", &r("Tail"));
    for (anchor, entries) in [
        (p("00000001", &anchor), &["First entry", "Second entry"][..]),
        (
            styled("00000001", "ListNumber", &anchor),
            &["List entry"][..],
        ),
    ] {
        let bytes = numbered_style_package(&format!("{anchor}{tail}"), "");
        let doc = open_package(&bytes);
        let applied = apply(
            &doc,
            &UndoSession::new(),
            vec![insert_paragraphs(
                "00000001",
                TargetEdge::End,
                entries
                    .iter()
                    .map(|text| new_paragraph(text, Some("ListNumber")))
                    .collect(),
            )],
        );
        assert_eq!(applied.receipts[0].new_paragraphs.len(), entries.len());
        let inserted = |doc: &EditingDoc| {
            let paragraphs = doc.paragraphs("body").unwrap();
            assert_eq!(paragraphs.len(), entries.len() + 2);
            assert_eq!(paragraphs[0].text, "Anchor");
            assert_eq!(paragraphs.last().unwrap().text, "Tail");
            paragraphs[1..paragraphs.len() - 1]
                .iter()
                .zip(entries)
                .map(|(paragraph, &entry)| {
                    assert_eq!(paragraph.text, entry);
                    assert_eq!(
                        paragraph.properties.get("listNumFmt"),
                        Some(&Any::from("decimal"))
                    );
                    paragraph_segments_without_id(doc, &paragraph.para_id)
                })
                .collect::<Vec<_>>()
        };
        let live = inserted(&doc);
        for (writer, saved) in save_numbered_insertion(&doc, &bytes, entries.len()) {
            assert_eq!(
                inserted(&open_package(&saved)),
                live,
                "{writer}: {entries:?}"
            );
        }
    }
}

#[test]
fn column_break_anchor_plain_style_insert_reopens_with_leading_break_pinned() {
    assert_column_break_anchor_insert_reopens_with_leading_break("Normal");
}

#[test]
fn column_break_anchor_numbered_style_insert_reopens_with_leading_break_pinned() {
    assert_column_break_anchor_insert_reopens_with_leading_break("ListNumber");
}

fn assert_column_break_anchor_insert_reopens_with_leading_break(style: &str) {
    let anchor = p(
        "00000001",
        r#"<w:r><w:t>Anchor</w:t><w:br w:type="column"/></w:r>"#,
    );
    let tail = p("00000002", &r("Tail"));
    let bytes = numbered_style_package(&format!("{anchor}{tail}"), "");
    let doc = open_package(&bytes);
    apply(
        &doc,
        &UndoSession::new(),
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("Entry", Some(style))],
        )],
    );
    let inserted = |doc: &EditingDoc| {
        assert_eq!(accepted(doc), ["Anchor", "Entry", "Tail"]);
        let paragraph = &doc.paragraphs("body").unwrap()[1];
        let mut segments = paragraph_segments_without_id(doc, &paragraph.para_id);
        if style == "Normal" {
            for segment in &mut segments {
                if let SegmentContent::Pilcrow(mark) = &mut segment.content {
                    mark.values.remove("_originalRunBoundaries");
                }
            }
        }
        segments
    };
    let live = inserted(&doc);
    assert!(matches!(
        live.first().map(|segment| &segment.content),
        Some(SegmentContent::Text(text)) if text == "Entry"
    ));
    for (writer, saved) in save_numbered_insertion(&doc, &bytes, 1) {
        let reopened = inserted(&open_package(&saved));
        let reopened_without_leading_break = if writer == "splice" {
            assert!(
                matches!(
                    reopened.first().map(|segment| &segment.content),
                    Some(SegmentContent::OtherEmbed { kind, .. }) if kind == "columnBreak"
                ),
                "{writer}: {reopened:?}"
            );
            &reopened[1..]
        } else {
            &reopened[..]
        };
        assert_eq!(reopened_without_leading_break, live.as_slice(), "{writer}");
    }
}

#[test]
fn numbered_insert_undo_restores_the_body_and_redo_matches_reopen() {
    let anchor = p("00000001", &r("Anchor"));
    let tail = p("00000002", &r("Tail"));
    let bytes = numbered_style_package(&format!("{anchor}{tail}"), "");
    let doc = open_package(&bytes);
    let undo = UndoSession::new();
    let project = || doc.project_document(&Default::default()).unwrap().document;
    let before = project();
    let before_segments = doc.story_segments("body").unwrap();
    apply(
        &doc,
        &undo,
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("Entry", Some("ListNumber"))],
        )],
    );
    let inserted = |doc: &EditingDoc| {
        assert_eq!(accepted(doc), ["Anchor", "Entry", "Tail"]);
        paragraph_segments_without_id(doc, &doc.paragraphs("body").unwrap()[1].para_id)
    };
    let live = inserted(&doc);
    assert!(undo.undo());
    assert_eq!(project(), before);
    assert_eq!(doc.story_segments("body").unwrap(), before_segments);
    assert!(undo.redo());
    assert_eq!(inserted(&doc), live);
    for (writer, saved) in save_numbered_insertion(&doc, &bytes, 1) {
        assert_eq!(inserted(&open_package(&saved)), live, "{writer}");
    }
}

#[test]
fn plain_numbered_insert_with_bold_matches_both_reopened_writers() {
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), "");
    let doc = open_package(&bytes);
    let insert = ParagraphInput {
        runs: Some(vec![TextRun {
            text: " Entry & text ".to_owned(),
            marks: None,
        }]),
        ..new_paragraph("", Some("ListChild"))
    };
    apply(
        &doc,
        &UndoSession::new(),
        vec![insert_paragraphs("00000001", TargetEdge::End, vec![insert])],
    );
    let segments = |doc: &EditingDoc| {
        let paragraph = &doc.paragraphs("body").unwrap()[1];
        assert_eq!(paragraph.text, " Entry & text ");
        let mut segments = doc
            .paragraph_segments("body", &paragraph.para_id)
            .unwrap()
            .unwrap();
        for segment in &mut segments {
            if let SegmentContent::Pilcrow(mark) = &mut segment.content {
                mark.para_id.clear();
            }
        }
        segments
    };
    let live = segments(&doc);
    for (writer, saved) in save_numbered_insertion(&doc, &bytes, 1) {
        assert_eq!(segments(&open_package(&saved)), live, "{writer}");
    }
}

#[test]
fn insert_refuses_numbering_outside_explicit_body_styles_with_inherited_properties() {
    let head = p("00000001", &r("head"));
    let message = |named: &str| {
        format!(
            "{named} defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"
        )
    };
    let default_list = r#"<w:style w:type="paragraph" w:default="1" w:styleId="DefaultList"><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style>"#;
    let doc = open_package(&numbered_style_package(&head, default_list));
    for at in [TargetEdge::Start, TargetEdge::End] {
        numbered_refusal(
            &doc,
            insert_paragraphs("00000001", at, vec![new_paragraph("entry", None)]),
            &message("the default paragraph style"),
        );
    }

    let anchor = styled("00000001", "ListNumber", &r("listed"));
    let doc = open_package(&numbered_style_package(&anchor, ""));
    numbered_refusal(
        &doc,
        insert_paragraphs(
            "00000001",
            TargetEdge::Start,
            vec![new_paragraph("entry", None)],
        ),
        &message(r#"style "ListNumber""#),
    );

    for numbering in [
        r#"<w:numId w:val="1"/>"#,
        r#"<w:numId w:val="0"/>"#,
        r#"<w:ilvl w:val="1"/>"#,
        "<w:numId/>",
        "<w:ilvl/>",
    ] {
        let defaults = format!(
            "<w:docDefaults><w:pPrDefault><w:pPr><w:numPr>{numbering}</w:numPr></w:pPr></w:pPrDefault></w:docDefaults>"
        );
        let doc = open_package(&numbered_style_package(&head, &defaults));
        numbered_refusal(
            &doc,
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("entry", Some("ListNumber"))],
            ),
            &message(r#"style "ListNumber""#),
        );
    }

    for ppr in [
        r#"<w:jc w:val="center"/>"#,
        "<w:pageBreakBefore/>",
        "<w:bidi/>",
        "<w:autoSpaceDE/>",
        r#"<w:autoSpaceDN w:val="0"/>"#,
        "<w:adjustRightInd/>",
        r#"<w:rPr><w:rFonts w:ascii="Calibri"/></w:rPr>"#,
    ] {
        let styles = format!(
            r#"
            <w:style w:type="paragraph" w:styleId="Parent"><w:basedOn w:val="ListNumber"/><w:pPr>{ppr}</w:pPr></w:style>
            <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Parent"/></w:style>
        "#
        );
        let doc = open_package(&numbered_style_package(&head, &styles));
        numbered_refusal(
            &doc,
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("entry", Some("Child"))],
            ),
            &message(r#"style "Child""#),
        );
    }

    let undefined = r#"<w:style w:type="paragraph" w:styleId="UndefinedList"><w:pPr><w:numPr><w:numId w:val="99"/></w:numPr></w:pPr></w:style>"#;
    let doc = open_package(&numbered_style_package(&head, undefined));
    numbered_refusal(
        &doc,
        insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("entry", Some("UndefinedList"))],
        ),
        &message(r#"style "UndefinedList""#),
    );

    let doc = open_package(&numbered_style_package(&head, ""));
    for text in ["with\ttab", "soft\u{ad}hyphen", "caf\u{e9}", "漢字"] {
        numbered_refusal(
            &doc,
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph(text, Some("ListNumber"))],
            ),
            &message(r#"style "ListNumber""#),
        );
    }
    let mut repeated_marks = new_paragraph("", Some("ListNumber"));
    repeated_marks.runs = Some(
        ["first", "second"]
            .into_iter()
            .map(|text| TextRun {
                text: text.to_owned(),
                marks: Some(serde_json::Map::from_iter([(
                    "bold".to_owned(),
                    true.into(),
                )])),
            })
            .collect(),
    );
    numbered_refusal(
        &doc,
        insert_paragraphs("00000001", TargetEdge::End, vec![repeated_marks]),
        &message(r#"style "ListNumber""#),
    );

    for (style, styles) in [
        (
            "ListNumber",
            r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:asciiTheme="minorHAnsi"/></w:rPr></w:rPrDefault></w:docDefaults>"#,
        ),
        (
            "FontSource",
            r#"<w:style w:type="paragraph" w:styleId="FontSource"><w:basedOn w:val="ListNumber"/><w:rPr><w:rFonts w:hAnsiTheme="majorHAnsi"/></w:rPr></w:style>"#,
        ),
    ] {
        let doc = open_package(&numbered_style_package(&head, styles));
        numbered_refusal(
            &doc,
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("entry", Some(style))],
            ),
            &message(&format!("style {style:?}")),
        );
    }

    let cell = p("0000C001", &r("cell"));
    let control = p("0000D001", &r("control"));
    let reference = p("00000002", NOTE_REFERENCE);
    let doc = open_package(&numbered_style_package(
        &format!(
            r#"{head}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl><w:sdt><w:sdtPr><w:tag w:val="fill"/></w:sdtPr><w:sdtContent>{control}</w:sdtContent></w:sdt>{reference}"#
        ),
        "",
    ));
    let note = doc.paragraphs("fn:1").unwrap().remove(0);
    for (story, id) in [
        ("body:t0:r0c0", "0000C001"),
        ("body:sdt0", "0000D001"),
        ("hf:rIdHeader", "0000E001"),
        ("fn:1", note.para_id.as_str()),
    ] {
        numbered_refusal(
            &doc,
            step(EditOperation::InsertParagraphs {
                target: para(story, id),
                at: TargetEdge::End,
                paragraphs: vec![new_paragraph("entry", Some("ListNumber"))],
            }),
            &message(r#"style "ListNumber""#),
        );
    }
}

#[test]
fn doc_defaults_without_active_numbering_keep_plain_inserts() {
    let head = p("00000001", &r("head"));
    let plain = r#"<w:style w:type="paragraph" w:styleId="Plain"><w:basedOn w:val="ListNumber"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>"#;
    for (numbering, styles_without_numbering) in [
        (
            r#"<w:numId w:val="0"/>"#,
            &[Some("Plain"), None, Some("Normal")][..],
        ),
        (
            r#"<w:ilvl w:val="1"/>"#,
            &[Some("Plain"), None, Some("Normal")][..],
        ),
        (r#"<w:numId w:val="1"/>"#, &[Some("Plain")][..]),
    ] {
        let styles = format!(
            "<w:docDefaults><w:pPrDefault><w:pPr><w:numPr>{numbering}</w:numPr></w:pPr></w:pPrDefault></w:docDefaults>{plain}"
        );
        let doc = open_package(&numbered_style_package(&head, &styles));
        let undo = UndoSession::new();
        for &style in styles_without_numbering {
            let applied = apply(
                &doc,
                &undo,
                vec![insert_paragraphs(
                    "00000001",
                    TargetEdge::End,
                    vec![new_paragraph("entry", style)],
                )],
            );
            let mark = properties(&doc, &applied.receipts[0].new_paragraphs[0].para_id);
            assert!(!mark.contains_key("numPr"), "{style:?}, {numbering}");
            assert!(
                !mark.contains_key("numPrFromStyle"),
                "{style:?}, {numbering}"
            );
        }
    }
}

#[test]
fn insert_refuses_numbered_styles_in_footer_endnote_and_comment_stories() {
    let body = p("00000001", r#"<w:r><w:endnoteReference w:id="1"/></w:r>"#);
    let mut parts = ooxml_opc::unzip_parts(&numbered_style_package(&body, "")).unwrap();
    for (name, close, added) in [
        (
            "[Content_Types].xml",
            "</Types>",
            concat!(
                r#"<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>"#,
                r#"<Override PartName="/word/endnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"/>"#,
            ),
        ),
        (
            "word/_rels/document.xml.rels",
            "</Relationships>",
            concat!(
                r#"<Relationship Id="rIdFooter" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>"#,
                r#"<Relationship Id="rIdEndnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>"#,
            ),
        ),
        (
            "word/document.xml",
            "</w:sectPr>",
            r#"<w:footerReference w:type="default" r:id="rIdFooter"/>"#,
        ),
    ] {
        let (_, xml) = parts.iter_mut().find(|(part, _)| part == name).unwrap();
        *xml = std::str::from_utf8(xml)
            .unwrap()
            .replace(close, &format!("{added}{close}"))
            .into_bytes();
    }
    let footer = p("0000E002", &r("Footer"));
    let endnote = p("0000E003", &r("Endnote"));
    parts.extend([
        (
            "word/footer1.xml".to_owned(),
            format!("<w:ftr {NS}>{footer}</w:ftr>").into_bytes(),
        ),
        (
            "word/endnotes.xml".to_owned(),
            format!(r#"<w:endnotes {NS}><w:endnote w:id="1">{endnote}</w:endnote></w:endnotes>"#)
                .into_bytes(),
        ),
    ]);
    let doc = open_package(&ooxml_opc::rezip_parts(&parts).unwrap());
    doc.create_story("comment:9", "Remark", "Normal", "left")
        .unwrap();
    for story in ["hf:rIdFooter", "en:1", "comment:9"] {
        let anchor = doc.paragraphs(story).unwrap().remove(0);
        numbered_refusal(
            &doc,
            step(EditOperation::InsertParagraphs {
                target: para(story, &anchor.para_id),
                at: TargetEdge::End,
                paragraphs: vec![new_paragraph("entry", Some("ListNumber"))],
            }),
            r#"style "ListNumber" defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"#,
        );
    }
}

#[test]
fn direct_num_id_zero_restyles_keep_only_direct_left_and_first_line_indents() {
    let styles = r#"
        <w:style w:type="paragraph" w:styleId="Block"><w:pPr><w:ind w:start="720" w:right="240" w:hanging="360"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Child"><w:basedOn w:val="Block"/></w:style>
        <w:style w:type="paragraph" w:styleId="First"><w:pPr><w:ind w:left="720" w:right="240" w:firstLine="360"/></w:pPr></w:style>
        <w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="Block"/><w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style>"#;
    let first = r#"<w:ind w:firstLine="180"/>"#;
    let hanging = r#"<w:ind w:hanging="180"/>"#;
    for (style, direct, expected) in [
        ("Block", "", [0.0, 240.0, 0.0]),
        ("Child", "", [0.0, 240.0, 0.0]),
        ("First", "", [0.0, 240.0, 0.0]),
        ("Off", "", [0.0, 240.0, 0.0]),
        ("Block", r#"<w:ind w:left="180"/>"#, [180.0, 240.0, 0.0]),
        ("Block", r#"<w:ind w:start="180"/>"#, [180.0, 240.0, 0.0]),
        ("Block", r#"<w:ind w:right="180"/>"#, [0.0, 180.0, 0.0]),
        ("Block", first, [0.0, 240.0, 180.0]),
        ("First", hanging, [0.0, 240.0, -180.0]),
    ] {
        let body = p(
            "00000001",
            &format!(
                r#"<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr>{direct}</w:pPr>{}"#,
                r("Text")
            ),
        );
        let bytes = numbered_style_package(&body, styles);
        let doc = open_package(&bytes);
        let before = properties(&doc, "00000001");
        let undo = UndoSession::new();
        apply(&doc, &undo, vec![set_style("00000001", style)]);
        let live = properties(&doc, "00000001");
        assert_eq!(live.get("numPr"), before.get("numPr"));
        let keys = ["indentLeft", "indentRight", "indentFirstLine"];
        assert_eq!(keys.map(|key| number(live.get(key))), expected.map(Some));
        let is_hanging = expected[2] < 0.0;
        assert_eq!(live.get("hangingIndent"), Some(&Any::Bool(is_hanging)));
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        assert!(part.legacy_paragraphs.is_empty());
        assert_eq!(part.paragraph_patches.len(), 1);
        for (writer, saved) in save_numbered_insertion(&doc, &bytes, 0) {
            let reopened = open_package(&saved).paragraphs("body").unwrap();
            for key in keys.into_iter().chain(["pStyle", "hangingIndent"]) {
                assert_eq!(
                    live.get(key),
                    reopened[0].properties.get(key),
                    "{writer} {style} {direct} {key}"
                );
            }
        }
        assert!(undo.undo());
        assert_eq!(properties(&doc, "00000001"), before);
        assert!(undo.redo());
        assert_eq!(properties(&doc, "00000001"), live);
    }
}

#[test]
fn direct_num_id_zero_removal_restores_style_indents_after_restyle() {
    let id = "00000001";
    let bytes = docx(&p(
        id,
        r#"<w:pPr><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>Text</w:t></w:r>"#,
    ));
    let doc = open_package(&bytes);
    apply(&doc, &UndoSession::new(), vec![set_style(id, "QuoteChild")]);
    let live = properties(&doc, id);
    assert_eq!(number(live.get("indentLeft")), Some(0.0));
    let mut delta = ParaAttrDelta::default();
    delta.other.insert("numPr".to_owned(), None);
    doc.set_paragraph_attrs(
        &EditCtx::local("", ""),
        &ParaSelector::One(id.to_owned()),
        &delta,
    )
    .unwrap();
    let cleared = properties(&doc, id);
    assert!(!cleared.contains_key("numPr"));
    assert_eq!(number(cleared.get("indentLeft")), Some(720.0));
    for (_, saved) in save_numbered_insertion(&doc, &bytes, 0) {
        let reopened = open_package(&saved).paragraphs("body").unwrap();
        let properties = &reopened[0].properties;
        assert!(!properties.contains_key("numPr"));
        assert_eq!(number(properties.get("indentLeft")), Some(720.0));
    }
}

#[test]
fn clearing_numbering_off_preserves_a_prior_first_line_edit() {
    let first = ParaAttrDelta {
        indent_first_line: docx_edit::Patch::Set(180.0),
        ..Default::default()
    };
    let mut clear = ParaAttrDelta::default();
    clear.other.insert("numPr".to_owned(), None);
    check_first_line_after_clear(&[first, clear]);
}

#[test]
fn clearing_numbering_off_preserves_a_simultaneous_first_line_edit() {
    let mut delta = ParaAttrDelta {
        indent_first_line: docx_edit::Patch::Set(180.0),
        ..Default::default()
    };
    delta.other.insert("numPr".to_owned(), None);
    check_first_line_after_clear(&[delta]);
}

fn block_with_numbering_off(retain_original: bool) -> (Vec<u8>, EditingDoc) {
    let id = "00000001";
    let body = p(
        id,
        r#"<w:pPr><w:pStyle w:val="Block"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr><w:r><w:t>Text</w:t></w:r>"#,
    );
    let bytes = numbered_style_package(
        &body,
        r#"<w:style w:type="paragraph" w:styleId="Block"><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:style>
           <w:style w:type="paragraph" w:styleId="Plain"/>"#,
    );
    let doc = open_package(&bytes);
    if !retain_original {
        doc.set_paragraph_attr(id, "_originalFormatting", Any::Null)
            .unwrap();
    }
    (bytes, doc)
}

fn check_first_line_after_clear(deltas: &[ParaAttrDelta]) {
    let id = "00000001";
    for retain_original in [true, false] {
        let (bytes, doc) = block_with_numbering_off(retain_original);
        for delta in deltas {
            doc.set_paragraph_attrs(
                &EditCtx::local("", ""),
                &ParaSelector::One(id.to_owned()),
                delta,
            )
            .unwrap();
        }
        let live = properties(&doc, id);
        assert!(!live.contains_key("numPr"));
        assert_eq!(number(live.get("indentFirstLine")), Some(180.0));
        assert_eq!(live.get("hangingIndent"), Some(&Any::Bool(false)));
        for (writer, saved) in save_numbered_insertion(&doc, &bytes, 0) {
            let (_, xml) = ooxml_opc::unzip_parts(&saved)
                .unwrap()
                .into_iter()
                .find(|(part, _)| part == "word/document.xml")
                .unwrap();
            let xml = String::from_utf8(xml).unwrap();
            assert!(!xml.contains("w:hanging="), "{writer} {xml}");
            let reopened = open_package(&saved).paragraphs("body").unwrap();
            let attrs = &reopened[0].properties;
            assert!(!attrs.contains_key("numPr"));
            assert_eq!(number(attrs.get("indentLeft")), Some(720.0));
            if retain_original {
                assert!(!xml.contains("<w:ind "), "{writer} {xml}");
                assert_eq!(number(attrs.get("indentFirstLine")), Some(-360.0));
                assert_eq!(attrs.get("hangingIndent"), Some(&Any::Bool(true)));
            } else {
                assert!(xml.contains(r#"w:firstLine="180""#), "{writer} {xml}");
                assert_eq!(number(attrs.get("indentFirstLine")), Some(180.0));
                assert_eq!(attrs.get("hangingIndent"), Some(&Any::Bool(false)));
            }
        }
    }
}

#[test]
fn clearing_numbering_off_with_a_style_change_skips_old_indents() {
    let id = "00000001";
    let mut delta = ParaAttrDelta::default();
    delta.other.insert("numPr".to_owned(), None);
    delta
        .other
        .insert("pStyle".to_owned(), Some(Any::from("Plain")));
    for retain_original in [true, false] {
        let (bytes, doc) = block_with_numbering_off(retain_original);
        doc.set_paragraph_attrs(
            &EditCtx::local("", ""),
            &ParaSelector::One(id.to_owned()),
            &delta,
        )
        .unwrap();
        let live = properties(&doc, id);
        assert!(!live.contains_key("numPr"));
        assert_eq!(live.get("pStyle"), Some(&Any::from("Plain")));
        assert_eq!(number(live.get("indentLeft")), Some(0.0));
        assert_eq!(number(live.get("indentFirstLine")), Some(0.0));
        assert_eq!(live.get("hangingIndent"), Some(&Any::Bool(false)));
        for (_, saved) in save_numbered_insertion(&doc, &bytes, 0) {
            let reopened = open_package(&saved).paragraphs("body").unwrap();
            let attrs = &reopened[0].properties;
            assert!(!attrs.contains_key("numPr"));
            assert_eq!(attrs.get("pStyle"), live.get("pStyle"));
            assert!(!attrs.contains_key("indentLeft"));
            assert!(!attrs.contains_key("indentFirstLine"));
            assert_eq!(attrs.get("hangingIndent"), Some(&Any::Bool(false)));
        }
    }
}

#[test]
fn restyle_to_a_numbered_style_is_refused_regardless_of_direct_numbering() {
    for direct in [
        "",
        r#"<w:numPr><w:numId w:val="0"/></w:numPr>"#,
        r#"<w:numPr><w:ilvl w:val="1"/></w:numPr>"#,
        r#"<w:numPr><w:numId w:val="2"/></w:numPr>"#,
    ] {
        let doc = open_package(&numbered_style_package(
            &p(
                "00000001",
                &format!("<w:pPr>{direct}</w:pPr>{}", r("target")),
            ),
            "",
        ));
        numbered_refusal(
            &doc,
            set_style("00000001", "ListNumber"),
            r#"style "ListNumber" defines list numbering; set_paragraph_style cannot apply a numbered style yet"#,
        );
    }
}

fn open_numbered_restyle(body: &str) -> EditingDoc {
    open_package(&numbered_restyle_package(body))
}

fn numbered_restyle_package(body: &str) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(&docx(body)).unwrap();
    let styles = format!(
        r#"<w:styles {NS}>{STYLES}<w:style w:type="paragraph" w:styleId="Body24"><w:name w:val="Body24"/><w:rPr><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style><w:style w:type="character" w:styleId="Fixed24"><w:name w:val="Fixed24"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style><w:style w:type="character" w:styleId="FootnoteReference"><w:name w:val="Footnote Reference"/><w:rPr><w:sz w:val="18"/><w:vertAlign w:val="superscript"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ScriptBody"><w:name w:val="ScriptBody"/><w:basedOn w:val="Body24"/><w:rPr><w:bCs/><w:iCs/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="ScriptHeading"><w:name w:val="ScriptHeading"/><w:basedOn w:val="Heading1"/><w:rPr><w:bCs/><w:iCs/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="SuperHeading"><w:name w:val="SuperHeading"/><w:basedOn w:val="Heading1"/><w:rPr><w:vertAlign w:val="superscript"/></w:rPr></w:style></w:styles>"#
    );
    parts
        .iter_mut()
        .find(|(name, _)| name == "word/styles.xml")
        .unwrap()
        .1 = styles.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn export_restyled_field_paragraph(doc: &EditingDoc, bytes: &[u8]) -> Vec<u8> {
    let package = docx_parse::parse_docx_s9_wire(
        bytes,
        docx_parse::S9ParseOptions {
            source_ordinals: true,
            ..Default::default()
        },
    )
    .unwrap()
    .document
    .package;
    let mut document = serde_json::to_value(&package.document).unwrap();
    document.as_object_mut().unwrap().remove("sections");
    let mut content = Vec::new();
    for segment in doc.story_segments("body").unwrap() {
        match segment.content {
            SegmentContent::Text(text) => {
                let mut formatting = serde_json::Map::new();
                for key in ["bold", "italic"] {
                    if active(&segment.attributes, key) {
                        formatting.insert(key.to_owned(), serde_json::json!(true));
                    }
                }
                if let Some(Any::Map(size)) = segment.attributes.get("fontSize") {
                    for (key, property) in [("size", "fontSize"), ("sizeCs", "fontSizeCs")] {
                        if let Some(size) = number(size.get(key)) {
                            formatting.insert(property.to_owned(), serde_json::json!(size));
                        }
                    }
                }
                content.push(serde_json::json!({
                    "type": "run", "formatting": formatting,
                    "content": [{"type": "text", "text": text}]
                }));
            }
            SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                let Some(Any::String(data)) = payload.get("fieldData") else {
                    panic!("missing field source")
                };
                content.push(serde_json::from_str(data).unwrap());
            }
            SegmentContent::Pilcrow(paragraph) => {
                document["content"][0]["formatting"]["styleId"] =
                    serde_json::to_value(paragraph.values.get("pStyle")).unwrap();
            }
            _ => panic!("unexpected paragraph content"),
        }
    }
    document["content"][0]["content"] = serde_json::json!(content);
    let plan = doc.paragraph_save_plan();
    let patched_parts: Vec<_> = plan
        .patched_parts
        .iter()
        .map(|(part, ids)| serde_json::json!({"part": part, "paraIds": ids}))
        .collect();
    let spliced_parts: Vec<_> = plan
        .spliced_parts
        .iter()
        .map(|part| {
            serde_json::json!({
                "part": part.part, "sha256": part.sha256, "paragraphs": [0],
                "changed": part.changed, "paragraphPatches": part.paragraph_patches,
                "legacyParagraphs": part.legacy_paragraphs
            })
        })
        .collect();
    let request = serde_json::from_value(serde_json::json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": document,
        "headerEntries": package.header_entries.unwrap_or_default(),
        "footnotes": package.footnotes.unwrap_or_default(),
        "relationshipEntries": package.relationship_entries,
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"patchedParts": patched_parts, "splicedParts": spliced_parts}
    }))
    .unwrap();
    docx_parse::serializer::write_docx_s13(request, bytes).unwrap()
}

#[test]
fn restyle_numbered_runs_keep_provenance_after_in_run_text_replacement() {
    for (formatting, expected) in [
        (r#"<w:rPr><w:b/><w:sz w:val="24"/></w:rPr>"#, 24.0),
        ("", 32.0),
        (r#"<w:rPr><w:rStyle w:val="Fixed24"/><w:i/></w:rPr>"#, 24.0),
    ] {
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr><w:r>{formatting}<w:t>young People</w:t></w:r></w:p>"#
        ));
        doc.replace_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 6, 12),
            "people",
        )
        .unwrap();
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        let attrs = marks(&doc, "body", "young people");
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing run size")
        };
        assert_eq!(number(size.get("size")), Some(expected));
        assert!(active(&attrs, "bold"));
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        assert!(part.legacy_paragraphs.is_empty());
        assert_eq!(part.paragraph_patches.len(), 1);
        assert!(!part.paragraph_patches[0].text_edits.is_empty());
    }
}

#[test]
fn restyle_numbered_runs_keep_a_patch_after_repeated_prefix_insertion() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#,
        r#"<w:rPr><w:rFonts w:cstheme="minorHAnsi"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:pPr>"#,
        r#"<w:r w:rsidRPr="0092171E"><w:rPr><w:rFonts w:cstheme="minorHAnsi"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>"#,
        "<w:t>Some heading</w:t></w:r></w:p>",
    ));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Some ",
        FormatPolicy::Inherit,
    )
    .unwrap();
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    assert_eq!(accepted(&doc), ["Some Some heading"]);
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
    assert_eq!(part.paragraph_patches.len(), 1);
    assert_eq!(part.paragraph_patches[0].ordinal, 0);
    assert!(!part.paragraph_patches[0].text_edits.is_empty());
}

#[test]
fn restyle_numbered_runs_refuse_ambiguous_complex_script_after_text_edits() {
    for property in ["bCs", "iCs"] {
        for linked in [false, true] {
            for (previous, next, value) in [
                ("Body24", "Heading1", ""),
                ("Body24", "Heading1", r#" w:val="0""#),
                ("ScriptBody", "ScriptHeading", r#" w:val="0""#),
            ] {
                let runs = format!(
                    "<w:r><w:rPr><w:{property}{value}/></w:rPr><w:t>Explicit</w:t></w:r><w:r><w:t>young People</w:t></w:r>"
                );
                let content = if linked {
                    format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
                } else {
                    runs
                };
                let doc = open_numbered_restyle(&format!(
                    r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="{previous}"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
                ));
                doc.replace_range(
                    &EditCtx::local("", ""),
                    StoryRange::new("body", 14, 20),
                    "people",
                )
                .unwrap();
                assert_eq!(accepted(&doc), ["Explicityoung people"]);
                let before = doc.story_segments("body").unwrap();
                let version = doc.version();
                let failure =
                    refuse(&doc, &UndoSession::new(), vec![set_style("00000001", next)]).failure;
                assert_eq!(failure.code, EditFailureCode::Unsupported);
                assert!(
                    failure
                        .message
                        .contains("restyle this numbered paragraph before editing its text")
                );
                assert_eq!(doc.story_segments("body").unwrap(), before);
                assert_eq!(doc.version(), version);
            }
        }
    }
}

#[test]
fn restyle_numbered_runs_allow_irrelevant_provenance_differences_after_text_edits() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:i w:val="0"/></w:rPr><w:t>a</w:t></w:r>"#,
        "<w:r><w:t>b</w:t></w:r></w:p>",
    ));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 1),
        "!",
        FormatPolicy::Inherit,
    )
    .unwrap();
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let attrs = marks(&doc, "body", "a!b");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing run size")
    };
    assert_eq!(number(size.get("size")), Some(32.0));
    assert!(active(&attrs, "bold"));
    assert!(!active(&attrs, "italic"));
}

#[test]
fn restyle_numbered_runs_match_distinct_signatures_after_text_edits() {
    for linked in [false, true] {
        let runs = concat!(
            r#"<w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>young People</w:t></w:r>"#,
            "<w:r><w:t>Inherited</w:t></w:r>",
        );
        let content = if linked {
            format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
        } else {
            runs.to_owned()
        };
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
        ));
        doc.replace_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", 6, 12),
            "people",
        )
        .unwrap();
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        for (text, expected) in [("young people", 24.0), ("Inherited", 32.0)] {
            let attrs = marks(&doc, "body", text);
            let Some(Any::Map(size)) = attrs.get("fontSize") else {
                panic!("missing run size")
            };
            assert_eq!(number(size.get("size")), Some(expected));
            assert!(active(&attrs, "bold"));
        }
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        assert!(part.legacy_paragraphs.is_empty());
        assert_eq!(part.paragraph_patches.len(), 1);
    }
}

#[test]
fn restyle_numbered_runs_refuse_unmatched_formatting_after_text_edits() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t>young People</w:t></w:r></w:p>",
    ));
    doc.replace_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 6, 12),
        "people",
    )
    .unwrap();
    doc.format_range(
        &EditCtx::local("", ""),
        StoryRange::new("body", 0, 12),
        &docx_edit::InlineFormatDelta {
            bold: docx_edit::Patch::Set(true),
            ..Default::default()
        },
    )
    .unwrap();
    let before = doc.story_segments("body").unwrap();
    let version = doc.version();
    let failure = refuse(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    )
    .failure;
    assert_eq!(failure.code, EditFailureCode::Unsupported);
    assert_eq!(doc.story_segments("body").unwrap(), before);
    assert_eq!(doc.version(), version);
}

#[test]
fn restyle_numbered_runs_refuse_retyped_equal_text_without_mutation() {
    for linked in [false, true] {
        for remote in [false, true] {
            let runs = concat!(
                "<w:r><w:t>a</w:t></w:r>",
                r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>a</w:t></w:r>"#,
            );
            let content = if linked {
                format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
            } else {
                runs.to_owned()
            };
            let doc = open_numbered_restyle(&format!(
                r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
            ));
            let peer = EditingDoc::new(7002);
            let edited = if remote {
                peer.apply_update_v1(&doc.encode_state_as_update_v1())
                    .unwrap();
                &peer
            } else {
                &doc
            };
            edited
                .delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
                .unwrap();
            edited
                .insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", 1),
                    "a",
                    FormatPolicy::Inherit,
                )
                .unwrap();
            if remote {
                doc.apply_update_v1(&peer.encode_state_as_update_v1())
                    .unwrap();
            }
            let before = doc.story_segments("body").unwrap();
            let text: String = before
                .iter()
                .filter_map(|segment| match &segment.content {
                    SegmentContent::Text(text) => Some(text.as_str()),
                    _ => None,
                })
                .collect();
            assert_eq!(text, "aa");
            let version = doc.version();
            let failure = refuse(
                &doc,
                &UndoSession::new(),
                vec![set_style("00000001", "Heading1")],
            )
            .failure;
            assert_eq!(failure.code, EditFailureCode::Unsupported);
            assert!(
                failure
                    .message
                    .contains("restyle this numbered paragraph before editing its text")
            );
            assert_eq!(doc.story_segments("body").unwrap(), before);
            assert_eq!(doc.version(), version);
        }
    }
}

#[test]
fn restyle_numbered_runs_allow_text_edits_in_other_paragraphs() {
    let numbered = concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t>a</w:t></w:r>",
        r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>a</w:t></w:r></w:p>"#,
    );
    let other = r#"<w:p w14:paraId="00000002"><w:r><w:t>Other</w:t></w:r></w:p>"#;
    for preceding in [false, true] {
        let body = if preceding {
            format!("{other}{numbered}")
        } else {
            format!("{numbered}{other}")
        };
        let doc = open_numbered_restyle(&body);
        let start = if preceding { 0 } else { 3 };
        doc.replace_range(
            &EditCtx::local("", ""),
            StoryRange::new("body", start, start + 5),
            "Edited",
        )
        .unwrap();
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        let segments = doc.story_segments("body").unwrap();
        let sizes: Vec<_> = segments
            .iter()
            .filter(|segment| matches!(&segment.content, SegmentContent::Text(text) if text == "a"))
            .map(|segment| {
                let Some(Any::Map(size)) = segment.attributes.get("fontSize") else {
                    panic!("missing run size")
                };
                number(size.get("size"))
            })
            .collect();
        assert_eq!(sizes, vec![Some(32.0), Some(24.0)]);
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        let ordinal = u32::from(preceding);
        assert!(
            part.paragraph_patches
                .iter()
                .any(|patch| patch.ordinal == ordinal)
        );
        assert!(
            part.legacy_paragraphs
                .iter()
                .all(|paragraph| paragraph.ordinal != ordinal)
        );
    }
}

#[test]
fn restyle_numbered_runs_refuse_deletions_without_mutation() {
    for linked in [false, true] {
        for removed in [0, 1] {
            let runs = concat!(
                "<w:r><w:t>a</w:t></w:r>",
                r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>a</w:t></w:r>"#,
            );
            let content = if linked {
                format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
            } else {
                runs.to_owned()
            };
            let doc = open_numbered_restyle(&format!(
                r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
            ));
            doc.delete_range(
                &EditCtx::local("", ""),
                StoryRange::new("body", removed, removed + 1),
            )
            .unwrap();
            let before = doc.story_segments("body").unwrap();
            let version = doc.version();
            let failure = refuse(
                &doc,
                &UndoSession::new(),
                vec![set_style("00000001", "Heading1")],
            )
            .failure;
            assert_eq!(failure.code, EditFailureCode::Unsupported);
            assert!(
                failure
                    .message
                    .contains("restyle this numbered paragraph before editing its text")
            );
            assert_eq!(doc.story_segments("body").unwrap(), before);
            assert_eq!(doc.version(), version);
        }
    }
}

#[test]
fn restyle_numbered_runs_refuse_replacement_after_deletion() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t>a</w:t></w:r>",
        r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>ab</w:t></w:r></w:p>"#,
    ));
    doc.delete_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1))
        .unwrap();
    doc.replace_range(&EditCtx::local("", ""), StoryRange::new("body", 1, 2), "c")
        .unwrap();
    assert_eq!(
        code(&doc, vec![set_style("00000001", "Heading1")]),
        EditFailureCode::Unsupported
    );
    assert_eq!(
        properties(&doc, "00000001").get("pStyle"),
        Some(&Any::from("Body24"))
    );
}

#[test]
fn restyle_numbered_runs_refuse_replacement_without_mutation() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t>a</w:t></w:r>",
        r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>b</w:t></w:r></w:p>"#,
    ));
    doc.replace_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1), "c")
        .unwrap();
    let before = doc.story_segments("body").unwrap();
    let version = doc.version();
    let failure = refuse(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    )
    .failure;
    assert_eq!(failure.code, EditFailureCode::Unsupported);
    assert!(
        failure
            .message
            .contains("restyle this numbered paragraph before editing its text")
    );
    assert_eq!(doc.story_segments("body").unwrap(), before);
    assert_eq!(doc.version(), version);
}

#[test]
fn restyle_numbered_runs_refuse_inserted_source_characters_without_mutation() {
    for linked in [false, true] {
        let runs = concat!(
            "<w:r><w:t>a</w:t></w:r>",
            r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>b</w:t></w:r>"#,
        );
        let content = if linked {
            format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
        } else {
            runs.to_owned()
        };
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
        ));
        doc.insert_text(
            &EditCtx::local("", ""),
            Position::new("body", 1),
            "b",
            FormatPolicy::Inherit,
        )
        .unwrap();
        let before = doc.story_segments("body").unwrap();
        let version = doc.version();
        let failure = refuse(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        )
        .failure;
        assert_eq!(failure.code, EditFailureCode::Unsupported);
        assert!(
            failure
                .message
                .contains("restyle this numbered paragraph before editing its text")
        );
        assert_eq!(doc.story_segments("body").unwrap(), before);
        assert_eq!(doc.version(), version);
    }
}

#[test]
fn restyle_numbered_runs_with_note_references_stay_patches() {
    for kind in ["footnote", "endnote"] {
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr><w:r><w:t>Chapter 1</w:t></w:r><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:{kind}Reference w:id="1"/></w:r></w:p>"#
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        assert_eq!(
            properties(&doc, "00000001").get("pStyle"),
            Some(&Any::from("Heading1"))
        );
        let attrs = marks(&doc, "body", "Chapter 1");
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing run size")
        };
        assert_eq!(number(size.get("size")), Some(32.0));
        let plan = doc.paragraph_save_plan();
        let part = plan
            .spliced_parts
            .iter()
            .find(|part| part.part == "word/document.xml")
            .unwrap();
        assert!(part.legacy_paragraphs.is_empty());
        assert_eq!(part.paragraph_patches.len(), 1);
    }
}

#[test]
fn restyle_numbered_runs_with_comment_references_allow_in_run_corrections() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t>young People</w:t></w:r>",
        r#"<w:r><w:commentReference w:id="9"/></w:r></w:p>"#,
    ));
    doc.replace_range(&EditCtx::local("", ""), StoryRange::new("body", 6, 7), "p")
        .unwrap();
    let before = embed_marks(&doc, "field");
    assert!(before.is_empty());
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    assert_eq!(embed_marks(&doc, "field"), before);
    let attrs = marks(&doc, "body", "young people");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing run size")
    };
    assert_eq!(number(size.get("size")), Some(32.0));
    assert!(active(&attrs, "bold"));
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
    assert_eq!(part.paragraph_patches.len(), 1);
    assert_eq!(part.paragraph_patches[0].ordinal, 0);
    assert!(!part.paragraph_patches[0].text_edits.is_empty());
}

#[test]
fn restyle_numbered_field_results_keep_their_live_formatting() {
    for field in [
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>1</w:t></w:r></w:fldSimple>"#,
        concat!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            "<w:r><w:instrText> PAGE </w:instrText></w:r>",
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>1</w:t></w:r>"#,
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        ),
    ] {
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr><w:r><w:t>Chapter 1</w:t></w:r>{field}</w:p>"#
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        let attrs = embed_marks(&doc, "field");
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing field result size")
        };
        assert_eq!(number(size.get("size")), Some(24.0));
        assert!(active(&attrs, "bold"));
        let text = marks(&doc, "body", "Chapter 1");
        let Some(Any::Map(size)) = text.get("fontSize") else {
            panic!("missing run size")
        };
        assert_eq!(number(size.get("size")), Some(32.0));
        assert!(active(&text, "bold"));
    }
}

#[test]
fn restyle_field_results_follow_the_style_and_keep_direct_formatting() {
    for numbered in [false, true] {
        for complex in [false, true] {
            for edited in [false, true] {
                for (formatting, expected_size, bold) in [
                    (r#"<w:rPr><w:sz w:val="24"/></w:rPr>"#, 24.0, true),
                    ("", 32.0, true),
                    (
                        r#"<w:rPr><w:b w:val="0"/><w:sz w:val="24"/></w:rPr>"#,
                        24.0,
                        false,
                    ),
                ] {
                    let result = format!("<w:r>{formatting}<w:t>1</w:t></w:r>");
                    let field = if complex {
                        format!(
                            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
                        )
                    } else {
                        format!(r#"<w:fldSimple w:instr="PAGE">{result}</w:fldSimple>"#)
                    };
                    let numbering = if numbered {
                        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#
                    } else {
                        ""
                    };
                    let body = format!(
                        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>{numbering}</w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>young People</w:t></w:r>{field}</w:p>"#
                    );
                    let bytes = numbered_restyle_package(&body);
                    let doc = open_package(&bytes);
                    let field_before = doc
                        .story_segments("body")
                        .unwrap()
                        .into_iter()
                        .find_map(|segment| match segment.content {
                            SegmentContent::OtherEmbed { kind, payload } if kind == "field" => {
                                Some(payload)
                            }
                            _ => None,
                        })
                        .unwrap();
                    if edited {
                        doc.replace_range(
                            &EditCtx::local("", ""),
                            StoryRange::new("body", 6, 7),
                            "p",
                        )
                        .unwrap();
                    }
                    apply(
                        &doc,
                        &UndoSession::new(),
                        vec![set_style("00000001", "Heading1")],
                    );
                    let attrs = embed_marks(&doc, "field");
                    let Some(Any::Map(size)) = attrs.get("fontSize") else {
                        panic!("missing field result size")
                    };
                    assert_eq!(number(size.get("size")), Some(expected_size));
                    assert_eq!(active(&attrs, "bold"), bold);
                    assert!(!active(&attrs, "italic"));
                    assert!(doc.story_segments("body").unwrap().iter().any(|segment| {
                        matches!(&segment.content,
                            SegmentContent::OtherEmbed { kind, payload }
                                if kind == "field" && payload == &field_before)
                    }));
                    let saved = export_restyled_field_paragraph(&doc, &bytes);
                    let (_, xml) = ooxml_opc::unzip_parts(&saved)
                        .unwrap()
                        .into_iter()
                        .find(|(path, _)| path == "word/document.xml")
                        .unwrap();
                    let xml = String::from_utf8(xml).unwrap();
                    assert!(xml.contains(r#"<w:pStyle w:val="Heading1"/>"#), "{xml}");
                    assert!(xml.contains(&result), "{xml}");
                    if complex {
                        assert!(
                            xml.contains(
                                r#"<w:instrText xml:space="preserve"> PAGE </w:instrText>"#
                            ),
                            "{xml}"
                        );
                    } else {
                        assert!(xml.contains(&field), "{xml}");
                    }
                    assert_eq!(embed_marks(&open_package(&saved), "field"), attrs);
                }
            }
        }
    }
}

#[test]
fn restyle_linked_page_numbers_like_the_title_beside_them() {
    for numbered in [false, true] {
        let numbering = if numbered {
            r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#
        } else {
            ""
        };
        let direct = r#"<w:rPr><w:b w:val="0"/><w:sz w:val="24"/></w:rPr>"#;
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>{numbering}</w:pPr><w:hyperlink w:anchor="_Toc1"><w:r>{direct}<w:t>Chapter</w:t></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r>{direct}<w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>"#
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        for attrs in [marks(&doc, "body", "Chapter"), embed_marks(&doc, "field")] {
            let Some(Any::Map(size)) = attrs.get("fontSize") else {
                panic!("missing size")
            };
            let expected = if numbered { 24.0 } else { 32.0 };
            assert_eq!(number(size.get("size")), Some(expected));
            assert_eq!(active(&attrs, "bold"), !numbered);
        }
    }
}

#[test]
fn steps_replace_a_linked_page_number_with_the_text_around_it() {
    let line = r#"<w:p w14:paraId="00000001"><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Chapter</w:t></w:r><w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>"#;
    let whole = || TextTarget::Paragraph(body("00000001"));
    for (edit, left) in [
        (replace(whole(), "New words"), "New words"),
        (delete(whole()), ""),
    ] {
        for suggest in [false, true] {
            let doc = open(line);
            let edit = if suggest {
                suggested(edit.clone(), "Ann")
            } else {
                edit.clone()
            };
            apply(&doc, &UndoSession::new(), vec![edit]);
            assert_eq!(accepted(&doc), [left]);
        }
    }
}

#[test]
fn a_search_target_with_a_linked_page_number_names_the_field() {
    let line = r#"<w:p w14:paraId="00000001"><w:hyperlink w:anchor="_Toc1"><w:r><w:t>Chapter 😀</w:t></w:r><w:r><w:tab/></w:r><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> PAGEREF _Toc1 \h </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>12</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink></w:p>"#;
    let doc = open(line);
    let undo = UndoSession::new();
    for (text, message) in [
        ("12", "reaches into a linked page number"),
        ("2", "reaches into a linked page number"),
        ("😀\t12", "reaches into a linked page number"),
        ("13", "was not found"),
        ("Chapter 12", "was not found"),
    ] {
        let failure = refuse(&doc, &undo, vec![replace(search(text, "00000001"), "x")]).failure;
        assert_eq!(failure.code, EditFailureCode::MissingTarget, "{text}");
        assert!(failure.message.contains(message), "{}", failure.message);
    }
    let number = range("00000001", 11, 12, EditTextView::Accepted);
    apply(&doc, &undo, vec![replace(number, "x")]);
    assert_eq!(accepted(&doc), ["Chapter 😀\tx"]);
}

#[test]
fn restyle_comment_reference_marks_stay_unchanged() {
    for numbered in [false, true] {
        let numbering = if numbered {
            r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#
        } else {
            ""
        };
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>{numbering}</w:pPr><w:r><w:t>Chapter 1</w:t></w:r><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:commentReference w:id="9"/></w:r></w:p>"#
        ));
        let before = embed_marks(&doc, "field");
        assert!(before.is_empty());
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        assert_eq!(embed_marks(&doc, "field"), before);
    }
}

#[test]
fn restyle_numbered_note_references_follow_the_style_and_keep_direct_formatting() {
    for kind in ["footnote", "endnote"] {
        for edited in [false, true] {
            for (formatting, size, size_cs, bold, styled) in [
                ("", 32.0, None, true, false),
                (
                    r#"<w:rPr><w:b w:val="0"/><w:sz w:val="24"/><w:szCs w:val="26"/></w:rPr>"#,
                    24.0,
                    Some(26.0),
                    false,
                    false,
                ),
                (
                    r#"<w:rPr><w:rStyle w:val="FootnoteReference"/></w:rPr>"#,
                    18.0,
                    None,
                    true,
                    true,
                ),
            ] {
                let doc = open_numbered_restyle(&format!(
                    r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr><w:r><w:rPr><w:i/></w:rPr><w:t>Chapter 1</w:t></w:r><w:r>{formatting}<w:{kind}Reference w:id="1"/></w:r></w:p>"#
                ));
                if edited {
                    doc.replace_range(&EditCtx::local("", ""), StoryRange::new("body", 0, 1), "c")
                        .unwrap();
                }
                apply(
                    &doc,
                    &UndoSession::new(),
                    vec![set_style("00000001", "Heading1")],
                );
                let attrs = embed_marks(&doc, "noteRef");
                let Some(Any::Map(font_size)) = attrs.get("fontSize") else {
                    panic!("missing note reference size")
                };
                assert_eq!(number(font_size.get("size")), Some(size));
                assert_eq!(number(font_size.get("sizeCs")), size_cs);
                assert_eq!(active(&attrs, "bold"), bold);
                assert_eq!(active(&attrs, "superscript"), styled);
                if styled {
                    let Some(Any::Map(style)) = attrs.get("runStyle") else {
                        panic!("missing note reference style")
                    };
                    assert_eq!(style.get("styleId"), Some(&Any::from("FootnoteReference")));
                }
                let plan = doc.paragraph_save_plan();
                let part = plan
                    .spliced_parts
                    .iter()
                    .find(|part| part.part == "word/document.xml")
                    .unwrap();
                assert!(part.legacy_paragraphs.is_empty(), "{part:?}");
                assert_eq!(part.paragraph_patches.len(), 1);
            }
        }
    }
}

#[test]
fn restyle_numbered_runs_use_story_positions_around_embeds() {
    for embed in [
        NOTE_REFERENCE,
        BREAK,
        INLINE_CONTROL,
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
    ] {
        let doc = open_numbered_restyle(&format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr><w:r><w:t>Before😀</w:t></w:r>{embed}<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>After</w:t></w:r></w:p>"#
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        for (text, expected) in [("Before😀", 32.0), ("After", 24.0)] {
            let attrs = marks(&doc, "body", text);
            let Some(Any::Map(size)) = attrs.get("fontSize") else {
                panic!("missing run size")
            };
            assert_eq!(number(size.get("size")), Some(expected));
        }
    }
}

#[test]
fn restyle_numbered_runs_keep_complex_script_off_properties() {
    for style in ["Heading1", "ScriptHeading"] {
        let doc = open_numbered_restyle(concat!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
            r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
            r#"<w:r><w:rPr><w:bCs w:val="0"/><w:iCs w:val="0"/></w:rPr><w:t>Explicit</w:t></w:r>"#,
            "<w:r><w:t>Inherited</w:t></w:r></w:p>",
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", style)],
        );
        let explicit = marks(&doc, "body", "Explicit");
        let inherited = marks(&doc, "body", "Inherited");
        for key in ["boldCs", "italicCs"] {
            assert_eq!(explicit.get(key), Some(&Any::Bool(false)));
            assert_eq!(
                inherited.get(key),
                (style == "ScriptHeading").then_some(&Any::Bool(true))
            );
        }
    }
}

#[test]
fn restyle_numbered_runs_refuse_ambiguous_edited_provenance_with_or_without_hyperlinks() {
    for linked in [false, true] {
        for edited in [None, Some(0), Some(8), Some(17)] {
            let runs = concat!(
                r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Explicit</w:t></w:r>"#,
                "<w:r><w:t>Inherited</w:t></w:r>",
            );
            let content = if linked {
                format!(r#"<w:hyperlink w:anchor="target">{runs}</w:hyperlink>"#)
            } else {
                runs.to_owned()
            };
            let doc = open_numbered_restyle(&format!(
                r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>{content}</w:p>"#
            ));
            if let Some(at) = edited {
                doc.insert_text(
                    &EditCtx::local("", ""),
                    Position::new("body", at),
                    "!",
                    FormatPolicy::Inherit,
                )
                .unwrap();
                let before = doc.story_segments("body").unwrap();
                let version = doc.version();
                let failure = refuse(
                    &doc,
                    &UndoSession::new(),
                    vec![set_style("00000001", "Heading1")],
                )
                .failure;
                assert_eq!(failure.code, EditFailureCode::Unsupported);
                assert!(
                    failure
                        .message
                        .contains("restyle this numbered paragraph before editing its text")
                );
                assert_eq!(doc.story_segments("body").unwrap(), before);
                assert_eq!(doc.version(), version);
                continue;
            }
            apply(
                &doc,
                &UndoSession::new(),
                vec![set_style("00000001", "Heading1")],
            );
            for (text, expected) in [("Explicit", 24.0), ("Inherited", 32.0)] {
                let attrs = marks(&doc, "body", text);
                let Some(Any::Map(size)) = attrs.get("fontSize") else {
                    panic!("missing run size");
                };
                assert_eq!(number(size.get("size")), Some(expected));
                assert!(active(&attrs, "bold"));
            }
        }
    }
}

#[test]
fn restyle_numbered_runs_rebase_typing_into_originally_empty_text() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        "<w:r><w:t/></w:r></w:p>",
    ));
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Inherited",
        FormatPolicy::Inherit,
    )
    .unwrap();
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let attrs = marks(&doc, "body", "Inherited");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing run size")
    };
    assert_eq!(number(size.get("size")), Some(32.0));
    assert!(active(&attrs, "bold"));
}

#[test]
fn restyle_numbered_runs_resolve_the_character_style() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:rStyle w:val="Fixed24"/><w:i/></w:rPr><w:t>Character</w:t></w:r>"#,
        "<w:r><w:t>Inherited</w:t></w:r></w:p>",
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let attrs = marks(&doc, "body", "Character");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing character style size");
    };
    assert_eq!(number(size.get("size")), Some(24.0));
    assert!(active(&attrs, "italic"));
    assert!(active(&attrs, "bold"));
    let Some(Any::Map(style)) = attrs.get("runStyle") else {
        panic!("missing character style");
    };
    assert_eq!(style.get("styleId"), Some(&Any::from("Fixed24")));
}

#[test]
fn restyle_numbered_runs_keep_direct_values_equal_to_the_old_style() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>Explicit</w:t></w:r>"#,
        "<w:r><w:t>Inherited</w:t></w:r></w:p>",
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    for (text, expected) in [("Explicit", 24.0), ("Inherited", 32.0)] {
        let attrs = marks(&doc, "body", text);
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("missing run size");
        };
        assert_eq!(number(size.get("size")), Some(expected));
        assert!(size.get("sizeCs").is_none());
    }
}

#[test]
fn restyle_numbered_runs_keep_explicit_off_properties() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:b w:val="0"/></w:rPr><w:t>Explicit</w:t></w:r>"#,
        "<w:r><w:t>Inherited</w:t></w:r></w:p>",
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    assert!(!active(&marks(&doc, "body", "Explicit"), "bold"));
    assert!(active(&marks(&doc, "body", "Inherited"), "bold"));
}

#[test]
fn restyle_numbered_runs_keep_explicit_vertical_alignment() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr></w:pPr>"#,
        r#"<w:r><w:rPr><w:vertAlign w:val="baseline"/></w:rPr><w:t>Baseline</w:t></w:r>"#,
        r#"<w:r><w:rPr><w:vertAlign w:val="subscript"/></w:rPr><w:t>Lowered</w:t></w:r>"#,
        "<w:r><w:t>Inherited</w:t></w:r></w:p>",
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "SuperHeading")],
    );
    let baseline = marks(&doc, "body", "Baseline");
    assert!(!active(&baseline, "superscript"));
    assert!(!active(&baseline, "subscript"));
    let lowered = marks(&doc, "body", "Lowered");
    assert!(active(&lowered, "subscript"));
    assert!(!active(&lowered, "superscript"));
    let inherited = marks(&doc, "body", "Inherited");
    assert!(active(&inherited, "superscript"));
    assert!(!active(&inherited, "subscript"));
}

#[test]
fn restyle_empty_numbered_paragraph_merges_direct_mark_properties() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#,
        "<w:rPr><w:i/></w:rPr></w:pPr></w:p>",
    ));
    let before = properties(&doc, "00000001");
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let after = properties(&doc, "00000001");
    let Some(Any::Map(defaults)) = after.get("defaultTextFormatting") else {
        panic!("missing paragraph defaults");
    };
    assert_eq!(number(defaults.get("fontSize")), Some(32.0));
    assert_eq!(defaults.get("italic"), Some(&Any::Bool(true)));
    assert_eq!(after.get("numPr"), before.get("numPr"));
    let Some(Any::Map(before_direct)) = before.get("_originalFormatting") else {
        panic!("missing source formatting");
    };
    let Some(Any::Map(after_direct)) = after.get("_originalFormatting") else {
        panic!("missing source formatting");
    };
    assert_eq!(
        after_direct.get("runProperties"),
        before_direct.get("runProperties")
    );
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.legacy_paragraphs.is_empty());
    assert_eq!(part.paragraph_patches.len(), 1);
    assert!(part.paragraph_patches[0].run_edits.is_empty());
    doc.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "Typed",
        FormatPolicy::Inherit,
    )
    .unwrap();
    let attrs = marks(&doc, "body", "Typed");
    let Some(Any::Map(size)) = attrs.get("fontSize") else {
        panic!("missing typed run size");
    };
    assert_eq!(number(size.get("size")), Some(32.0));
    assert!(active(&attrs, "italic"));
}

#[test]
fn restyle_numbered_paragraph_keeps_unexplained_mark_changes_for_fallback() {
    let doc = open_numbered_restyle(concat!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Body24"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="43"/></w:numPr>"#,
        "<w:rPr><w:i/></w:rPr></w:pPr></w:p>",
    ));
    doc.set_paragraph_default_format(
        &EditCtx::local("", ""),
        &ParaSelector::One("00000001".to_owned()),
        Some(&std::collections::BTreeMap::from([
            ("fontSize".to_owned(), Any::Number(28.0)),
            ("italic".to_owned(), Any::Bool(true)),
        ])),
    )
    .unwrap();
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let after = properties(&doc, "00000001");
    let Some(Any::Map(defaults)) = after.get("defaultTextFormatting") else {
        panic!("missing paragraph defaults");
    };
    assert_eq!(number(defaults.get("fontSize")), Some(28.0));
    let plan = doc.paragraph_save_plan();
    let part = plan
        .spliced_parts
        .iter()
        .find(|part| part.part == "word/document.xml")
        .unwrap();
    assert!(part.paragraph_patches.is_empty());
    assert_eq!(part.legacy_paragraphs.len(), 1);
    assert_eq!(part.legacy_paragraphs[0].ordinal, 0);
}

#[test]
fn restyle_numbered_paragraphs_keep_direct_numbering_and_formatting() {
    for ilvl in [0, 2] {
        let body = format!(
            r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Normal"/><w:numPr><w:ilvl w:val="{ilvl}"/><w:numId w:val="43"/></w:numPr><w:spacing w:before="0" w:after="160" w:line="259" w:lineRule="auto"/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Some heading</w:t></w:r></w:p>{}"#,
            p("00000002", &r("Following item"))
        );
        let doc = open(&body);
        let before = properties(&doc, "00000001");
        let numbering = before.get("numPr").cloned();
        assert!(numbering.is_some());
        apply(
            &doc,
            &UndoSession::new(),
            vec![set_style("00000001", "Heading1")],
        );
        let after = properties(&doc, "00000001");
        assert_eq!(after.get("pStyle"), Some(&Any::from("Heading1")));
        assert_eq!(after.get("numPr"), numbering.as_ref());
        assert_eq!(after.get("keepNext"), Some(&Any::Bool(true)));
        assert_eq!(number(after.get("spaceBefore")), Some(0.0));
        assert_eq!(number(after.get("spaceAfter")), Some(160.0));
        let Some(Any::Map(original)) = after.get("_originalFormatting") else {
            panic!("seeded paragraphs keep their source formatting record");
        };
        assert_eq!(original.get("styleId"), Some(&Any::from("Heading1")));
        assert!(original.get("numPr").is_some());
        assert_eq!(number(original.get("spaceAfter")), Some(160.0));
        let heading = marks(&doc, "body", "Some heading");
        assert!(active(&heading, "bold"));
        let Some(Any::Map(size)) = heading.get("fontSize") else {
            panic!("missing run size");
        };
        assert_eq!(number(size.get("size")), Some(24.0));
    }
}

#[test]
fn restyle_paragraph_numbered_only_by_its_style_stops_being_numbered() {
    let doc = open(&styled("00000001", "ListNumber", &r("Listed heading")));
    assert!(properties(&doc, "00000001").contains_key("numPr"));
    apply(
        &doc,
        &UndoSession::new(),
        vec![set_style("00000001", "Heading1")],
    );
    let after = properties(&doc, "00000001");
    assert_eq!(after.get("pStyle"), Some(&Any::from("Heading1")));
    assert!(
        after
            .get("numPr")
            .is_none_or(|value| matches!(value, Any::Null | Any::Undefined)),
        "style numbering must not become direct: {after:?}"
    );
    assert!(
        after
            .get("listMarker")
            .is_none_or(|value| matches!(value, Any::Null | Any::Undefined))
    );
    let Some(Any::Map(original)) = after.get("_originalFormatting") else {
        panic!("seeded paragraphs keep their source formatting record");
    };
    assert!(
        original
            .get("numPr")
            .is_none_or(|value| matches!(value, Any::Null | Any::Undefined))
    );
}

#[test]
fn structure_and_styles_need_retained_source_metadata() {
    let doc = EditingDoc::new(7003);
    let id = doc.create_story("body", "text", "Normal", "left").unwrap();
    for steps in [
        vec![insert_paragraphs(
            &id,
            TargetEdge::End,
            vec![new_paragraph("x", None)],
        )],
        vec![set_style(&id, "Normal")],
    ] {
        assert_eq!(code(&doc, steps), EditFailureCode::Unsupported);
    }
    apply(
        &doc,
        &UndoSession::new(),
        vec![replace(TextTarget::Paragraph(body(&id)), "changed")],
    );
    assert_eq!(accepted(&doc), ["changed"]);
}

#[test]
fn suggested_text_steps_author_revisions_that_resolve() {
    let doc = basic();
    let undo = UndoSession::new();
    let applied = apply(
        &doc,
        &undo,
        vec![
            suggested(replace(search("beta", "00000001"), "BETA"), "Ann"),
            suggested(delete(search("Delta", "00000004")), "Ann"),
            suggested(
                insert(search("Title", "00000003"), TargetEdge::End, "!"),
                "Ann",
            ),
        ],
    );
    assert!(
        applied
            .receipts
            .iter()
            .all(|receipt| receipt.revision_ids.len() == 1)
    );
    assert_eq!(accepted(&doc)[0], "Alpha BETA gamma");
    assert_eq!(
        texts(&doc, "body", EditTextView::Original)[0],
        "Alpha beta gamma"
    );
    assert_eq!(accepted(&doc)[3], "");
    let replace_revision = applied.receipts[0].revision_ids[0].clone();
    doc.accept_change(
        &EditCtx::local("", ""),
        &ChangeTarget::Revision(replace_revision),
    )
    .unwrap();
    assert_eq!(
        texts(&doc, "body", EditTextView::Original)[0],
        "Alpha BETA gamma"
    );
    let delete_revision = applied.receipts[1].revision_ids[0].clone();
    doc.reject_change(
        &EditCtx::local("", ""),
        &ChangeTarget::Revision(delete_revision),
    )
    .unwrap();
    assert_eq!(accepted(&doc)[3], "Delta");
    let mut missing_author = suggested(replace(search("gamma", "00000001"), "x"), "");
    missing_author.suggest.as_mut().unwrap().date.clear();
    assert_eq!(
        code(&doc, vec![missing_author]),
        EditFailureCode::InvalidStep
    );
    assert_eq!(
        code(
            &doc,
            vec![suggested(
                insert_paragraphs("00000001", TargetEdge::End, vec![new_paragraph("x", None)]),
                "Ann"
            )]
        ),
        EditFailureCode::Unsupported
    );
}

#[test]
fn page_break_after_preserves_the_body_and_section_boundaries() {
    let closing = p(
        "00000002",
        &format!(
            r#"<w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr>{}"#,
            r("Closing")
        ),
    );
    let fixture = format!(
        "{}{closing}{}{}",
        p("00000001", &r("First")),
        p("00000003", ""),
        p("00000004", &r("Last")),
    );
    for (id, expected, new_count) in [
        ("00000001", &["First", "", "Closing", "", "Last"][..], 1),
        ("00000002", &["First", "Closing", "", "", "Last"], 1),
        ("00000003", &["First", "Closing", "", "Last"], 0),
        ("00000004", &["First", "Closing", "", "Last", "", ""], 2),
    ] {
        let doc = open(&fixture);
        let section = properties(&doc, "00000002");
        let undo = UndoSession::new();
        let request = request(&doc, vec![page_break_after(body(id))]);
        let before = doc.encode_state_as_update_v1();
        let validation = doc.validate_edits(&request).unwrap().unwrap();
        let preview = &validation.previews[0];
        assert_eq!(preview.target, EditTarget::Paragraph(body(id)));
        assert_eq!(preview.new_paragraph_count, new_count);
        assert!(!preview.would_create_revisions);
        assert_eq!(doc.encode_state_as_update_v1(), before);

        let applied = apply_request(&doc, &undo, &request);
        assert_eq!(validation.would_apply, applied.applied);
        assert_eq!(preview.would_change, applied.receipts[0].changed);
        assert_eq!(
            applied.receipts[0].new_paragraphs.len(),
            preview.new_paragraph_count as usize
        );
        assert_eq!(applied.changed_stories, ["body"]);
        assert_eq!(accepted(&doc), expected.to_vec());
        let ids = para_ids(&doc);
        let slot = ids.iter().position(|para_id| para_id == id).unwrap();
        let created = &applied.receipts[0].new_paragraphs;
        let break_id = if id == "00000002" {
            assert_eq!(created[0].para_id, ids[slot - 1]);
            let first = properties(&doc, &created[0].para_id);
            let closing = properties(&doc, id);
            for key in ["sectPr", "sectionBreakType"] {
                assert!(!first.contains_key(key));
                assert_eq!(closing.get(key), section.get(key));
            }
            id
        } else {
            assert_eq!(properties(&doc, "00000002"), section);
            let break_id = created
                .first()
                .map_or(id, |paragraph| paragraph.para_id.as_str());
            assert_eq!(ids[slot + usize::from(new_count != 0)], break_id);
            break_id
        };
        let segments = doc.paragraph_segments("body", break_id).unwrap().unwrap();
        assert!(matches!(
            &segments[..],
            [embed, mark] if matches!(&embed.content, SegmentContent::OtherEmbed { kind, .. } if kind == "pageBreak")
                && !active(&embed.attributes, "ins")
                && matches!(&mark.content, SegmentContent::Pilcrow(_))
        ));
    }
}

#[test]
fn page_break_stays_in_an_empty_paragraph_with_existing_markup() {
    let existing_break = format!("<w:r>{PAGE_BREAK}</w:r>");
    let last = p("00000002", &r("Last"));
    for content in [
        r#"<w:pPr><w:sectPr><w:type w:val="continuous"/></w:sectPr></w:pPr>"#,
        existing_break.as_str(),
        r#"<w:bookmarkStart w:id="7" w:name="Mark"/><w:bookmarkEnd w:id="7"/>"#,
        r#"<w:proofErr w:type="spellStart"/>"#,
    ] {
        let target = p("00000001", content);
        let doc = open(&format!("{target}{last}"));
        assert_eq!(accepted(&doc), ["", "Last"]);
        let target_properties = properties(&doc, "00000001");
        let before = doc.story_segments("body").unwrap();
        let request = request(&doc, vec![page_break_after(body("00000001"))]);
        let preview = doc.validate_edits(&request).unwrap().unwrap();
        assert_eq!(preview.previews[0].new_paragraph_count, 0);
        let result = apply_request(&doc, &UndoSession::new(), &request);
        assert!(result.receipts[0].new_paragraphs.is_empty());
        assert_eq!(para_ids(&doc), ["00000001", "00000002"]);
        assert_eq!(accepted(&doc), ["", "Last"]);
        assert_eq!(properties(&doc, "00000001"), target_properties);

        let mut segments = doc.story_segments("body").unwrap();
        assert!(matches!(
            segments.remove(0).content,
            SegmentContent::OtherEmbed { kind, .. } if kind == "pageBreak"
        ));
        assert_eq!(segments, before);
    }
}

#[test]
fn page_break_stays_in_the_empty_paragraph_after_a_table() {
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("0000C001", &r("Cell")),
    );
    let last = p("00000002", &r("Last"));
    let doc = open(&format!("{table}{}{last}", p("00000001", "")));
    let request = request(&doc, vec![page_break_after(body("00000001"))]);
    let preview = doc.validate_edits(&request).unwrap().unwrap();
    assert_eq!(preview.previews[0].new_paragraph_count, 0);
    let result = apply_request(&doc, &UndoSession::new(), &request);
    assert!(result.receipts[0].new_paragraphs.is_empty());
    assert_eq!(para_ids(&doc), ["00000001", "00000002"]);

    let segments = doc.paragraph_segments("body", "00000001").unwrap().unwrap();
    let [table, page_break, mark] = segments.as_slice() else {
        panic!("expected a table, a page break and a paragraph mark: {segments:?}");
    };
    assert!(matches!(
        &table.content,
        SegmentContent::OtherEmbed { kind, .. } if kind == "table"
    ));
    assert!(matches!(
        &page_break.content,
        SegmentContent::OtherEmbed { kind, .. } if kind == "pageBreak"
    ));
    assert!(matches!(&mark.content, SegmentContent::Pilcrow(_)));
}

#[test]
fn page_break_refuses_without_a_final_mark_or_on_a_tracked_change_or_field_result() {
    let trailing_break = format!("{}<w:r>{PAGE_BREAK}</w:r>", r("Last"));
    let tracked = r#"<w:ins w:id="7" w:author="Ann"><w:r><w:t>Last</w:t></w:r></w:ins>"#;
    let field = concat!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> 0 </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
    );
    let field_result = format!(
        "{}{}{}",
        p("00000002", field),
        p("00000001", &r("Cached")),
        p("00000003", r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#),
    );
    for (fixture, code, message) in [
        (
            p("00000001", &trailing_break),
            EditFailureCode::Unsupported,
            "the body story does not end in a paragraph mark",
        ),
        (
            p("00000001", tracked),
            EditFailureCode::TrackedRevisionConflict,
            "the paragraph carries a tracked change",
        ),
        (
            field_result,
            EditFailureCode::Unsupported,
            "the paragraph holds a field's cached result",
        ),
    ] {
        let doc = open(&fixture);
        let undo = UndoSession::new();
        let before = doc.encode_state_as_update_v1();
        let request = request(&doc, vec![page_break_after(body("00000001"))]);
        let preview = doc.validate_edits(&request).unwrap().unwrap_err();
        assert_eq!(preview.failure.code, code);
        assert_eq!(preview.failure.message, message);
        assert_eq!(preview.failure.step_index, Some(0));
        assert_eq!(
            doc.apply_edits(&request, &undo).unwrap().unwrap_err(),
            preview
        );
        assert_eq!(doc.encode_state_as_update_v1(), before);
        assert_eq!(doc.version(), request.expect_version);
        assert!(!undo.can_undo());
    }
}

#[test]
fn native_save_refuses_a_session_inserted_page_break() {
    let doc = open(&format!(
        "{}{}",
        p("00000001", &r("First")),
        p("00000002", &r("Last")),
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![page_break_after(body("00000001"))],
    );
    let saved = doc.save_docx();
    assert!(
        matches!(
            &saved,
            Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, paragraph: 1, .. }))
                if kind == "pageBreak"
        ),
        "{saved:?}"
    );
}

#[test]
fn page_break_undoes_with_the_rest_of_the_batch() {
    let doc = open(&p("00000001", &r("First")));
    let undo = UndoSession::new();
    let before = doc.paragraphs("body").unwrap();
    let segments_before = doc.story_segments("body").unwrap();
    let request = request(
        &doc,
        vec![
            page_break_after(body("00000001")),
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("Last", None)],
            ),
        ],
    );
    let validation = doc.validate_edits(&request).unwrap().unwrap();
    assert_eq!(validation.previews[0].new_paragraph_count, 1);
    let applied = apply_request(&doc, &undo, &request);
    assert_eq!(applied.receipts[0].new_paragraphs.len(), 1);
    assert_eq!(accepted(&doc), ["First", "", "Last"]);
    let break_id = &applied.receipts[0].new_paragraphs[0].para_id;
    assert_eq!(&para_ids(&doc)[1], break_id);
    assert!(!active(&embed_marks(&doc, "pageBreak"), "ins"));
    assert!(undo.undo());
    assert!(!undo.can_undo());
    assert_eq!(doc.paragraphs("body").unwrap(), before);
    assert_eq!(doc.story_segments("body").unwrap(), segments_before);
}

#[test]
fn page_break_refusals_leave_the_batch_unchanged() {
    let doc = open(&format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("00000001", &r("Body")),
        p("0000C001", &r("Cell")),
    ));
    let undo = UndoSession::new();
    let valid = page_break_after(body("00000001"));
    let mut stale = request(&doc, vec![valid.clone()]);
    stale.expect_version = DocumentVersion::from("stale");
    let before = doc.encode_state_as_update_v1();
    let version = doc.version();
    for (request, code) in [
        (stale, EditFailureCode::StaleVersion),
        (
            request(&doc, vec![valid.clone(), page_break_after(body("missing"))]),
            EditFailureCode::MissingTarget,
        ),
        (
            request(
                &doc,
                vec![page_break_after(para("body:t0:r0c0", "0000C001"))],
            ),
            EditFailureCode::Unsupported,
        ),
        (
            request(&doc, vec![suggested(valid.clone(), "Ann")]),
            EditFailureCode::Unsupported,
        ),
        (
            request(&doc, vec![guarded(valid, "Body")]),
            EditFailureCode::InvalidStep,
        ),
    ] {
        let preview = doc.validate_edits(&request).unwrap().unwrap_err();
        assert_eq!(preview.failure.code, code);
        assert_eq!(
            doc.apply_edits(&request, &undo).unwrap().unwrap_err(),
            preview
        );
        assert_eq!(doc.encode_state_as_update_v1(), before);
        assert_eq!(doc.version(), version);
        assert!(!undo.can_undo());
    }
}

#[test]
fn validation_previews_the_resolved_plan_without_reserving() {
    let doc = basic();
    let steps = vec![
        suggested(replace(search("beta", "00000001"), "BETA"), "Ann"),
        insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![new_paragraph("a", None), new_paragraph("b", None)],
        ),
        replace(search("Delta", "00000004"), "Delta"),
    ];
    let before = doc.encode_state_as_update_v1();
    let validation = doc
        .validate_edits(&request(&doc, steps.clone()))
        .unwrap()
        .unwrap();
    assert_eq!(doc.encode_state_as_update_v1(), before);
    assert_eq!(validation.base_version, doc.version());
    assert!(validation.would_apply);
    let previews = &validation.previews;
    assert!(matches!(
        &previews[0].target,
        EditTarget::Range(range) if (range.start.offset, range.end.offset) == (6, 10)
    ));
    assert!(previews[0].would_create_revisions);
    assert_eq!(previews[1].new_paragraph_count, 2);
    assert!(!previews[2].would_change);
    let expected = request(&doc, steps.clone());
    let peer = EditingDoc::new(7004);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "x",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.apply_update_v1(&peer.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(
        doc.apply_edits(&expected, &UndoSession::new())
            .unwrap()
            .unwrap_err()
            .failure
            .code,
        EditFailureCode::StaleVersion
    );
    apply(&doc, &UndoSession::new(), steps);
}

#[test]
fn budgets_return_limit_exceeded() {
    let doc = basic();
    let many = (0..129)
        .map(|_| insert(search("Delta", "00000004"), TargetEdge::End, "x"))
        .collect();
    assert_eq!(code(&doc, many), EditFailureCode::LimitExceeded);
    let long = "x".repeat(1_048_577);
    assert_eq!(
        code(&doc, vec![replace(search("Delta", "00000004"), &long)]),
        EditFailureCode::LimitExceeded
    );
    let paragraphs = (0..1_025).map(|_| new_paragraph("p", None)).collect();
    assert_eq!(
        code(
            &doc,
            vec![insert_paragraphs("00000004", TargetEdge::End, paragraphs)]
        ),
        EditFailureCode::LimitExceeded
    );
}

#[test]
fn numbered_insert_refusal_precedes_later_paragraph_limits() {
    use docx_edit::content_controls::ContentControlSelector;

    let anchor = p("00000001", &r("Anchor"));
    let control = p("00000002", &r("Control"));
    let content = format!(
        r#"{anchor}<w:sdt><w:sdtPr><w:tag w:val="fill"/></w:sdtPr><w:sdtContent>{control}</w:sdtContent></w:sdt>"#
    );
    let undefined = r#"<w:style w:type="paragraph" w:styleId="UndefinedList"><w:pPr><w:numPr><w:numId w:val="99"/></w:numPr></w:pPr></w:style>"#;
    let control_doc = open_package(&numbered_style_package(&content, undefined));
    let section_doc = open_package(&numbered_style_package(&anchor, ""));
    let insert = |paragraphs| insert_paragraphs("00000001", TargetEdge::End, paragraphs);
    for (doc, style, steps) in [
        (
            &section_doc,
            "ListNumber",
            vec![
                insert(vec![new_paragraph("Entry", Some("ListNumber")); 1024]),
                step(EditOperation::InsertSectionBreakAfter {
                    target: body("00000001"),
                    kind: "nextPage".to_owned(),
                }),
            ],
        ),
        (
            &control_doc,
            "UndefinedList",
            vec![
                insert(vec![new_paragraph("Entry", Some("UndefinedList"))]),
                step(EditOperation::SetContentControlText {
                    target: ContentControlSelector::Tag {
                        tag: "fill".to_owned(),
                    },
                    text: "\n".repeat(1024),
                }),
            ],
        ),
    ] {
        let before = doc.encode_state_as_update_v1();
        let validated = doc
            .validate_edits(&request(doc, steps.clone()))
            .unwrap()
            .unwrap_err();
        assert_eq!(refuse(doc, &UndoSession::new(), steps), validated);
        let failure = validated.failure;
        assert_eq!(failure.code, EditFailureCode::Unsupported);
        assert_eq!(
            failure.target.as_deref(),
            Some(&EditTarget::Paragraph(body("00000001")))
        );
        assert_eq!(failure.step_index, Some(0));
        assert_eq!(
            failure.message,
            format!(
                "style {style:?} defines list numbering, which v1 batches do not apply; retaining numbering definitions for batches is a follow-up"
            ),
        );
        assert_eq!(doc.encode_state_as_update_v1(), before);
    }
}

#[test]
fn numbered_insert_batch_validates_all_steps_against_the_operation_limit() {
    let bytes = numbered_style_package(&p("00000001", &r("Anchor")), "");
    let doc = open_package(&bytes);
    let before = doc.encode_state_as_update_v1();
    let steps: Vec<_> = (0..129)
        .map(|_| {
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("Entry", Some("ListNumber"))],
            )
        })
        .collect();

    let validated = doc
        .validate_edits(&request(&doc, steps.clone()))
        .unwrap()
        .unwrap_err();
    assert_eq!(validated.failure.code, EditFailureCode::LimitExceeded);
    assert_eq!(validated.failure.message, "a batch holds at most 128 steps");
    assert_eq!(validated.failure.step_index, None);
    assert_eq!(refuse(&doc, &UndoSession::new(), steps), validated);
    assert_eq!(doc.encode_state_as_update_v1(), before);
}

/// Applies a peer's second edit without its first, so `doc` holds an update it cannot integrate.
fn hold_pending_update(doc: &EditingDoc) {
    let peer = EditingDoc::new(7005);
    peer.apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 0),
        "one ",
        FormatPolicy::Plain,
    )
    .unwrap();
    let known = peer.encode_state_vector_v1();
    peer.insert_text(
        &EditCtx::local("", ""),
        Position::new("body", 4),
        "two ",
        FormatPolicy::Plain,
    )
    .unwrap();
    doc.apply_update_v1(&peer.encode_diff_v1(&known).unwrap())
        .unwrap();
}

#[test]
fn pending_updates_make_batches_unsupported() {
    let doc = basic();
    hold_pending_update(&doc);
    assert_eq!(
        code(&doc, vec![replace(search("beta", "00000001"), "x")]),
        EditFailureCode::Unsupported
    );
}

#[test]
fn pending_updates_make_settling_unsupported() {
    let doc = basic();
    let undo = UndoSession::new();
    let mut proposed = request(
        &doc,
        vec![suggested(
            replace(search("beta", "00000001"), "delta"),
            "Ann",
        )],
    );
    proposed.history = EditHistory::None;
    let replaced = apply_request(&doc, &undo, &proposed).receipts[0]
        .revision_ids
        .clone();
    hold_pending_update(&doc);
    let revision_ids = |doc: &EditingDoc| {
        doc.list_revisions()
            .unwrap()
            .into_iter()
            .map(|revision| revision.change.revision_id)
            .collect::<Vec<_>>()
    };
    let (version, texts, revisions) = (doc.version(), accepted(&doc), revision_ids(&doc));

    let refused = doc
        .settle_revisions(&[], &replaced, &undo)
        .unwrap()
        .unwrap_err();
    assert_eq!(refused.failure.code, EditFailureCode::Unsupported);
    assert_eq!(refused.version, version);
    assert_eq!(doc.version(), version);
    assert_eq!(accepted(&doc), texts);
    assert_eq!(revision_ids(&doc), revisions);
}

#[test]
fn requests_decode_from_json_and_malformed_input_is_an_error() {
    let doc = basic();
    let json = format!(
        r#"{{"expectVersion":"{}","steps":[{{"op":"replaceText","target":{{"kind":"search","text":"beta","within":{{"kind":"paragraph","story":"body","paraId":"00000001"}},"view":"accepted"}},"text":"B","expect":{{"text":"beta"}},"suggest":null}},{{"op":"insertParagraphs","target":{{"story":"body","paraId":"00000004"}},"at":"end","paragraphs":[{{"text":"x","styleId":"Quote"}}]}},{{"op":"deleteParagraphs","story":"body","firstParaId":"00000003","lastParaId":"00000003"}}]}}"#,
        doc.version()
    );
    let parsed: EditRequest = serde_json::from_str(&json).unwrap();
    assert_eq!(parsed.source, EditSource::Host);
    assert_eq!(parsed.history, EditHistory::Separate);
    assert_eq!(parsed.steps.len(), 3);
    assert!(parsed.steps[0].suggest.is_none());
    apply_request(&doc, &UndoSession::new(), &parsed);
    for malformed in [
        r#"{"steps":[]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"moveText"}]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"insertPageBreakAfter","target":{"story":"body","paraId":"p"},"offset":0}]}"#,
        r#"{"expectVersion":"v","steps":[],"extra":1}"#,
        r#"{"expectVersion":"v","steps":[{"op":"deleteText","target":{"kind":"range","story":"body","start":{"paraId":"p","offset":-1},"end":{"paraId":"p","offset":1},"view":"accepted"}}]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"deleteText","target":{"kind":"paragraph","story":"body","paraId":"p"},"expect":{"txt":"x"}}]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"deleteText","target":{"kind":"paragraph","story":"body","paraId":"p","view":"accepted"}}]}"#,
        r#"{"expectVersion":"v","history":"sometimes","steps":[]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"deleteText","target":{"kind":"search","text":"x","within":{"kind":"story","story":"body"},"view":"final"}}]}"#,
        r#"{"expectVersion":"v","steps":[{"op":"deleteText","target":{"kind":"range","story":"body","start":{"paraId":"p","offset":1.5},"end":{"paraId":"p","offset":2},"view":"accepted"}}]}"#,
    ] {
        assert!(
            serde_json::from_str::<EditRequest>(malformed).is_err(),
            "{malformed}"
        );
    }
    let refusal = serde_json::to_value(refuse(
        &doc,
        &UndoSession::new(),
        vec![replace(search("zzz", "00000001"), "x")],
    ))
    .unwrap();
    assert_eq!(refusal["failure"]["code"], "missing-target");
    assert_eq!(refusal["failure"]["stepIndex"], 0);
    assert_eq!(refusal["failure"]["target"]["kind"], "search");
}

#[test]
fn deleting_the_story_tail_keeps_a_final_paragraph_mark() {
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("0000C001", &r("cell"))
    );
    let doc = open(&format!(
        "{}{table}{}",
        p("00000001", &r("head")),
        p("00000002", &r("after table"))
    ));
    assert_eq!(
        code(&doc, vec![delete_paragraphs("00000002", "00000002")]),
        EditFailureCode::Unsupported
    );
    let trailing = open(&format!("{}{table}", p("00000001", &r("head"))));
    let tail = para_ids(&trailing).pop().unwrap();
    assert_eq!(
        code(&trailing, vec![delete_paragraphs(&tail, &tail)]),
        EditFailureCode::Unsupported
    );
    apply(
        &doc,
        &UndoSession::new(),
        vec![delete_paragraphs("00000001", "00000001")],
    );
    assert_eq!(accepted(&doc), ["after table"]);
}

#[test]
fn deleting_a_paragraph_keeps_the_blocks_before_it() {
    let table = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("0000C001", &r("cell"))
    );
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
        p("0000D001", &r("control"))
    );
    for (block, kind) in [(table, "table"), (control, "blockSdt")] {
        let doc = open(&format!(
            "{}{block}{}{}",
            p("00000001", &r("head")),
            p("00000002", &r("gone")),
            p("00000003", &r("tail"))
        ));
        apply(
            &doc,
            &UndoSession::new(),
            vec![delete_paragraphs("00000002", "00000002")],
        );
        let order: Vec<String> = doc
            .story_segments("body")
            .unwrap()
            .into_iter()
            .filter_map(|segment| match segment.content {
                SegmentContent::Text(text) => Some(text),
                SegmentContent::OtherEmbed { kind, .. } => Some(kind),
                SegmentContent::Pilcrow(_) => None,
            })
            .collect();
        assert_eq!(order, ["head", kind, "tail"]);
    }
}

#[test]
fn opaque_blocks_follow_the_live_paragraphs_they_are_restored_before() {
    let doc = open(&format!(
        "{}{RAW}{}{}",
        p("00000001", &r("A")),
        p("00000002", &r("B")),
        p("00000003", &r("C"))
    ));
    let undo = UndoSession::new();
    let add = |id: &str, at| insert_paragraphs(id, at, vec![new_paragraph("new", None)]);
    assert_eq!(
        code(&doc, vec![add("00000001", TargetEdge::End)]),
        EditFailureCode::Unsupported
    );
    apply(&doc, &undo, vec![add("00000003", TargetEdge::Start)]);
    assert_eq!(
        code(&doc, vec![delete_paragraphs("00000002", "00000002")]),
        EditFailureCode::Unsupported
    );
    assert!(undo.undo());
    apply(&doc, &undo, vec![delete_paragraphs("00000002", "00000002")]);
    for steps in [
        vec![add("00000003", TargetEdge::Start)],
        vec![add("00000001", TargetEdge::End)],
        vec![delete_paragraphs("00000003", "00000003")],
    ] {
        assert_eq!(code(&doc, steps), EditFailureCode::Unsupported);
    }
    assert!(undo.undo());
    assert_eq!(accepted(&doc), ["A", "B", "C"]);
    apply(&doc, &undo, vec![add("00000003", TargetEdge::Start)]);
    assert_eq!(accepted(&doc), ["A", "B", "new", "C"]);
}

#[test]
fn opaque_blocks_before_other_blocks_refuse_steps_whose_save_would_move_them() {
    let table = |id: &str| {
        format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
            p(id, &r("cell"))
        )
    };
    let blocks = format!(
        r#"{}<w:sdt><w:sdtPr><w:tag w:val="nested"/></w:sdtPr><w:sdtContent>{}{}</w:sdtContent></w:sdt>"#,
        table("0000C001"),
        table("0000D002"),
        p("0000D001", &r("control"))
    );
    let add = |id: &str, at| insert_paragraphs(id, at, vec![new_paragraph("X", None)]);
    let owned = |story: &str, id: &str| replace(TextTarget::Paragraph(para(story, id)), "edited");
    let nested = || {
        [
            owned("body:t0:r0c0", "0000C001"),
            owned("body:sdt0", "0000D001"),
            owned("body:sdt0:t0:r0c0", "0000D002"),
        ]
    };
    let displaced = open(&format!(
        "{}{RAW}{blocks}{}",
        p("00000001", &r("A")),
        p("00000002", &r("B"))
    ));
    for step in [
        add("00000001", TargetEdge::End),
        replace(search("A", "00000001"), "A2"),
        set_style("00000002", "Quote"),
    ]
    .into_iter()
    .chain(nested())
    {
        assert_eq!(code(&displaced, vec![step]), EditFailureCode::Unsupported);
    }
    let in_place = open(&format!(
        "{}{blocks}{RAW}{}",
        p("00000001", &r("A")),
        p("00000002", &r("B"))
    ));
    assert_eq!(
        code(&in_place, vec![add("00000002", TargetEdge::Start)]),
        EditFailureCode::Unsupported
    );
    let mut steps = vec![
        add("00000001", TargetEdge::End),
        replace(search("B", "00000002"), "B2"),
    ];
    steps.extend(nested());
    apply(&in_place, &UndoSession::new(), steps);
    assert_eq!(accepted(&in_place), ["A", "X", "B2"]);
    assert_eq!(
        texts(&in_place, "body:sdt0:t0:r0c0", EditTextView::Accepted),
        ["edited"]
    );
}

#[test]
fn tracked_run_formatting_changes_refuse_edits_that_would_drop_them() {
    let changed = format!(
        r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="Ann" w:date="{DATE}"><w:rPr/></w:rPrChange></w:rPr><w:t>bold</w:t></w:r>"#
    );
    let doc = open(&format!(
        "{}{}{}",
        p("00000001", &format!("{}{changed}", r("plain "))),
        p(
            "00000002",
            &format!(
                r#"<w:hyperlink w:anchor="top"><w:r><w:t>link</w:t></w:r></w:hyperlink>{changed}"#
            )
        ),
        p("00000003", &r("free")),
    ));
    for id in ["00000001", "00000002"] {
        for steps in [
            vec![insert(
                TextTarget::Paragraph(body(id)),
                TargetEdge::End,
                "!",
            )],
            vec![set_style(id, "Quote")],
            vec![delete_paragraphs(id, id)],
        ] {
            assert_eq!(
                code(&doc, steps),
                EditFailureCode::TrackedRevisionConflict,
                "{id}"
            );
        }
    }
    apply(
        &doc,
        &UndoSession::new(),
        vec![
            replace(search("free", "00000003"), "FREE"),
            insert_paragraphs(
                "00000001",
                TargetEdge::End,
                vec![new_paragraph("next", None)],
            ),
        ],
    );
}

#[test]
fn searches_stream_matches_with_incremental_offsets() {
    let doc = open(&p(
        "00000001",
        &r(&format!("😀a😀a{}", "b".repeat(200_000))),
    ));
    let find = |text: &str, limit| {
        doc.find_text(&FindTextRequest {
            text: text.to_owned(),
            within: SearchScope::Paragraph(body("00000001")),
            view: EditTextView::Accepted,
            limit,
        })
        .unwrap()
    };
    let found = find("a", None);
    assert_eq!(
        found
            .matches
            .iter()
            .map(|found| (found.range.start.offset, found.range.end.offset))
            .collect::<Vec<_>>(),
        [(2, 3), (5, 6)]
    );
    let limited = find("bb", Some(1));
    assert_eq!(limited.matches.len(), 1);
    assert_eq!(limited.matches[0].range.start.offset, 6);
    assert_eq!(limited.matches[0].text, "bb");
    assert!(limited.truncated);
    assert_eq!(
        code(&doc, vec![delete(search("bb", "00000001"))]),
        EditFailureCode::AmbiguousTarget
    );
}

#[test]
fn original_view_reads_imported_and_authored_style_changes() {
    let doc = open(&format!(
        r#"<w:p w14:paraId="00000001"><w:pPr><w:pStyle w:val="Quote"/><w:pPrChange w:id="4" w:author="Ann" w:date="{DATE}"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr></w:pPrChange></w:pPr>{}</w:p>{}"#,
        r("imported"),
        styled("00000002", "Heading1", &r("authored"))
    ));
    doc.set_paragraph_attrs(
        &EditCtx::local("Ann", DATE).suggesting(),
        &ParaSelector::One("00000002".to_owned()),
        &ParaAttrDelta {
            other: std::collections::BTreeMap::from([(
                "pStyle".to_owned(),
                Some(Any::from("Quote")),
            )]),
            ..ParaAttrDelta::default()
        },
    )
    .unwrap();
    let styles = |view| {
        doc.read_paragraphs(&ReadParagraphsRequest {
            story: None,
            para_ids: None,
            view,
        })
        .unwrap()
        .paragraphs
        .into_iter()
        .map(|paragraph| paragraph.style_id)
        .collect::<Vec<_>>()
    };
    assert_eq!(
        styles(EditTextView::Accepted),
        [Some("Quote".to_owned()), Some("Quote".to_owned())]
    );
    assert_eq!(
        styles(EditTextView::Original),
        [Some("Heading1".to_owned()), Some("Heading1".to_owned())]
    );
}

#[test]
fn story_searches_refuse_matches_in_duplicated_paragraph_ids() {
    let doc = open(&format!(
        "{}{}",
        p("000000DD", &r("unique words")),
        p("00000003", &r("other"))
    ));
    duplicate_key(&doc, "000000DD");
    let story = TextTarget::Search {
        text: "unique".to_owned(),
        within: SearchScope::Story {
            story: "body".to_owned(),
        },
        view: EditTextView::Accepted,
    };
    assert_eq!(
        code(&doc, vec![replace(story, "x")]),
        EditFailureCode::AmbiguousTarget
    );
}

fn identities(doc: &EditingDoc) -> Vec<ParagraphIdentity> {
    doc.paragraph_identities().paragraphs
}

fn identity(doc: &EditingDoc, key: &str) -> ParagraphIdentity {
    identities(doc)
        .into_iter()
        .find(|identity| {
            identity.paragraph
                == ParagraphRef::Session {
                    story: "body".to_owned(),
                    para_id: key.to_owned(),
                }
        })
        .unwrap()
}

fn new_key(applied: &EditApplication) -> String {
    applied.receipts[0].new_paragraphs[0].para_id.clone()
}

fn after_first() -> Vec<EditStep> {
    vec![insert_paragraphs(
        "00000001",
        TargetEdge::End,
        vec![new_paragraph("New", None)],
    )]
}

/// Types what `after_first` inserts: a split at the end of the first paragraph, then its text.
fn type_after_first(doc: &EditingDoc) {
    let ctx = EditCtx::local("", "");
    let mark = doc.paragraph_mark_position("00000001").unwrap();
    let split = doc.split_paragraph(&ctx, mark, None).unwrap();
    let at = doc.paragraph_mark_position(&split.second_para_id).unwrap();
    doc.insert_text(&ctx, at, "New", FormatPolicy::Inherit)
        .unwrap();
}

#[test]
fn batch_paragraphs_never_take_an_id_retained_content_holds() {
    let body = p("00000001", &r("One"));
    let probe = open(&body);
    let key = new_key(&apply(&probe, &UndoSession::new(), after_first()));
    let natural = identity(&probe, &key)
        .ooxml_para_id
        .expect("a batch paragraph saves with a Word paragraph ID");
    let doc = open_package(&with_comment(&body, &p(&natural, &r("Remark"))));
    assert_eq!(
        new_key(&apply(&doc, &UndoSession::new(), after_first())),
        key
    );
    let id = identity(&doc, &key).ooxml_para_id.unwrap();
    assert_ne!(id, natural, "the comment paragraph keeps its ID");
}

#[test]
fn batch_paragraphs_take_the_identities_typed_paragraphs_take() {
    let body = format!(
        r#"{}<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("00000001", &r("One")),
        p("00000002", &r("cell"))
    );
    let (batched, typed) = (open(&body), open(&body));
    let tail = para_ids(&batched).pop().unwrap();
    assert_eq!(identity(&batched, &tail).origin, ParagraphOrigin::Synthetic);
    let key = new_key(&apply(
        &batched,
        &UndoSession::new(),
        vec![insert_paragraphs(
            &tail,
            TargetEdge::End,
            vec![new_paragraph("New", None)],
        )],
    ));
    let ctx = EditCtx::local("", "");
    let mark = typed.paragraph_mark_position(&tail).unwrap();
    let split = typed.split_paragraph(&ctx, mark, None).unwrap();
    let at = typed
        .paragraph_mark_position(&split.second_para_id)
        .unwrap();
    typed
        .insert_text(&ctx, at, "New", FormatPolicy::Inherit)
        .unwrap();

    assert_eq!(identities(&batched), identities(&typed));
    for key in [&tail, &key] {
        let identity = identity(&batched, key);
        assert_eq!(identity.origin, ParagraphOrigin::Authored);
        assert!(identity.ooxml_para_id.is_some());
        assert_eq!(identity.id_origin, Some(ParagraphIdOrigin::Authored));
    }
}

#[test]
fn staged_batches_allocate_and_adopt_as_direct_edits_do() {
    let (batched, typed) = (basic(), basic());
    let mut reserved = String::new();
    for doc in [&batched, &typed] {
        let minted = next_minted_id(doc, "probe");
        let (client, counter) = minted.split_once(':').unwrap();
        reserved = format!("{client}:{}", counter.parse::<u64>().unwrap() + 1);
        let ops = [
            RawOp::InsertEmbed {
                index: 0,
                kind: "pilcrow".to_owned(),
                payload: vec![("paraId".to_owned(), Any::from(reserved.as_str()))],
                attrs: Default::default(),
            },
            RawOp::Delete { index: 0, len: 1 },
        ];
        for op in ops {
            doc.apply_raw_ops("body", vec![op], &EditCtx::local("", ""))
                .unwrap();
        }
    }
    let request = request(&batched, after_first());
    assert!(
        batched
            .validate_edits(&request)
            .unwrap()
            .unwrap()
            .would_apply
    );
    let key = new_key(&apply_request(&batched, &UndoSession::new(), &request));
    assert_ne!(key, reserved, "a deleted paragraph's key stays reserved");
    type_after_first(&typed);
    assert_eq!(identities(&batched), identities(&typed));

    for doc in [&batched, &typed] {
        let at = doc.paragraph_mark_position(&key).unwrap();
        doc.split_paragraph(
            &EditCtx::local("", ""),
            Position::new("body", at.index - 1),
            None,
        )
        .unwrap();
    }
    assert_eq!(identities(&batched), identities(&typed));
}

#[test]
fn text_typed_into_a_run_less_paragraph_takes_its_mark_formatting() {
    let marked = |id: &str| {
        format!(
            r#"<w:p w14:paraId="{id}"><w:pPr><w:rPr><w:b/><w:sz w:val="18"/></w:rPr></w:pPr></w:p>"#
        )
    };
    let doc = open(&format!(
        "{}{}{}{}",
        marked("00000001"),
        marked("00000002"),
        p("00000003", ""),
        p(
            "00000004",
            r#"<w:r><w:rPr><w:i/></w:rPr><w:t>Ital</w:t></w:r>"#
        ),
    ));
    apply(
        &doc,
        &UndoSession::new(),
        vec![
            suggested(
                insert(
                    TextTarget::Paragraph(body("00000001")),
                    TargetEdge::Start,
                    "Filled",
                ),
                "Ann",
            ),
            suggested(
                replace(range("00000002", 0, 0, EditTextView::Accepted), "Replaced"),
                "Ann",
            ),
            insert(
                TextTarget::Paragraph(body("00000003")),
                TargetEdge::Start,
                "Plain",
            ),
            insert(
                TextTarget::Paragraph(body("00000004")),
                TargetEdge::End,
                "ic",
            ),
        ],
    );
    for marker in ["Filled", "Replaced"] {
        let attrs = marks(&doc, "body", marker);
        assert!(active(&attrs, "bold"), "{marker}: {attrs:?}");
        let Some(Any::Map(size)) = attrs.get("fontSize") else {
            panic!("{marker} has no font size: {attrs:?}");
        };
        assert_eq!(number(size.get("size")), Some(18.0));
    }
    let plain = marks(&doc, "body", "Plain");
    assert!(!active(&plain, "bold") && !active(&plain, "fontSize"));
    let italic = marks(&doc, "body", "Italic");
    assert!(active(&italic, "italic") && !active(&italic, "fontSize"));
}

#[test]
fn settled_revisions_apply_outside_undo_history() {
    let doc = basic();
    let undo = UndoSession::new();
    let mut proposed = request(
        &doc,
        vec![
            suggested(replace(search("beta", "00000001"), "delta"), "Ann"),
            suggested(
                insert(
                    TextTarget::Paragraph(body("00000004")),
                    TargetEdge::End,
                    "!",
                ),
                "Ann",
            ),
        ],
    );
    proposed.history = EditHistory::None;
    let receipts = apply_request(&doc, &undo, &proposed).receipts;
    let [replaced, inserted] = [&receipts[0].revision_ids, &receipts[1].revision_ids];
    type_text(&doc, &undo, "00000002", "?");
    assert!(undo.can_undo());
    let version = doc.version();

    let resolved = doc
        .settle_revisions(
            inserted,
            &[replaced.clone(), vec!["404".to_owned()]].concat(),
            &undo,
        )
        .unwrap()
        .unwrap();
    assert_eq!(
        resolved.iter().collect::<std::collections::BTreeSet<_>>(),
        inserted
            .iter()
            .chain(replaced)
            .collect::<std::collections::BTreeSet<_>>()
    );
    assert_ne!(doc.version(), version);
    assert!(doc.list_revisions().unwrap().is_empty());
    let settled = accepted(&doc);
    assert_eq!(settled[0], "Alpha beta gamma");
    assert!(settled[3].ends_with('!'));
    assert_eq!(texts(&doc, "body", EditTextView::Original), settled);

    assert!(undo.undo());
    assert!(!undo.can_undo());
    assert_eq!(accepted(&doc)[0], "Alpha beta gamma");
    assert!(accepted(&doc)[3].ends_with('!'));
    assert!(!accepted(&doc)[1].contains('?'));
}

#[test]
fn settling_keeps_another_paragraphs_format_revision_undoable() {
    let doc = basic();
    let undo = UndoSession::new();
    let mut proposed = request(
        &doc,
        vec![suggested(
            replace(search("beta", "00000001"), "delta"),
            "Ann",
        )],
    );
    proposed.history = EditHistory::None;
    let replaced = apply_request(&doc, &undo, &proposed).receipts[0]
        .revision_ids
        .clone();
    undo.track(&doc);
    let styled = doc
        .set_paragraph_attrs(
            &EditCtx::local("Ann", DATE).suggesting(),
            &ParaSelector::One("00000002".to_owned()),
            &ParaAttrDelta {
                other: std::collections::BTreeMap::from([(
                    "pStyle".to_owned(),
                    Some(Any::from("Quote")),
                )]),
                ..ParaAttrDelta::default()
            },
        )
        .unwrap()
        .revision_ids;
    assert_eq!(styled.len(), 1);

    doc.settle_revisions(&[], &replaced, &undo)
        .unwrap()
        .unwrap();
    let ids = |doc: &EditingDoc| {
        doc.list_revisions()
            .unwrap()
            .into_iter()
            .map(|revision| revision.change.revision_id)
            .collect::<Vec<_>>()
    };
    assert_eq!(ids(&doc), styled);
    assert!(undo.undo());
    assert!(ids(&doc).is_empty());
}

#[test]
fn body_bookmarks_do_not_apply_opaque_block_restrictions() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>"#;
    let start = r#"<w:bookmarkStart w:id="7" w:name="Range"/>"#;
    let end = r#"<w:bookmarkEnd w:id="7"/>"#;
    for body in [
        format!(
            "{}{start}{}{end}{table}{}",
            p("00000001", &r("Before")),
            p("00000002", &r("Anchor")),
            p("00000003", &r("After"))
        ),
        format!(
            "{}{start}{}{end}",
            p("00000001", &r("Before")),
            p("00000002", &r("Anchor"))
        ),
    ] {
        let doc = open(&body);
        apply(
            &doc,
            &UndoSession::new(),
            vec![delete_paragraphs("00000002", "00000002")],
        );
        assert_eq!(accepted(&doc)[0], "Before");
    }
}

fn formatted(text: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/><w:b/><w:sz w:val="24"/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#
    )
}

/// The formatting of every unit of the body that is not text.
fn embed_formatting(doc: &EditingDoc) -> Vec<std::collections::BTreeMap<String, Any>> {
    doc.story_segments("body")
        .unwrap()
        .into_iter()
        .filter(|segment| !matches!(segment.content, SegmentContent::Text(_)))
        .map(|segment| segment.attributes)
        .collect()
}

#[test]
fn replacing_the_end_of_a_paragraph_keeps_the_formatting_of_the_marks_and_table_after_it() {
    let table = r#"<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:p w14:paraId="00000003"><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"#;
    let doc = open(
        &[
            p("00000001", &formatted("Dose of [compound]")),
            p("00000002", ""),
            table.to_owned(),
            p("00000004", &formatted("Tail")),
        ]
        .concat(),
    );
    let before = embed_formatting(&doc);
    let replica = EditingDoc::new(7002);
    replica
        .apply_update_v1(&doc.encode_state_as_update_v1())
        .unwrap();
    apply(
        &doc,
        &UndoSession::new(),
        vec![replace(search("[compound]", "00000001"), "Agent X")],
    );
    assert_eq!(accepted(&doc)[0], "Dose of Agent X");
    assert_eq!(embed_formatting(&doc), before);
    replica
        .apply_update_v1(
            &doc.encode_diff_v1(&replica.encode_state_vector_v1())
                .unwrap(),
        )
        .unwrap();
    assert_eq!(embed_formatting(&replica), before);
    assert_eq!(accepted(&replica), accepted(&doc));
    let body = doc
        .paragraph_save_plan()
        .spliced_parts
        .into_iter()
        .find(|part| part.part == "word/document.xml")
        .expect("the body splices");
    assert_eq!(body.changed, vec![0]);
}

#[test]
fn removing_the_end_of_a_paragraph_keeps_the_formatting_of_the_marks_after_it() {
    let doc = open(
        &[
            p("00000001", &formatted("One")),
            p("00000002", ""),
            p("00000003", &formatted("Two")),
        ]
        .concat(),
    );
    let before = embed_formatting(&doc);
    let undo = UndoSession::new();
    let at = |id: &str, start: u32, end: u32| range(id, start, end, EditTextView::Accepted);
    apply(&doc, &undo, vec![delete(at("00000001", 2, 3))]);
    assert_eq!(embed_formatting(&doc), before);
    let ann = EditCtx::local("Ann", DATE).suggesting();
    let typed = doc
        .insert_text(&ann, Position::new("body", 2), "ly", FormatPolicy::Inherit)
        .unwrap();
    doc.delete_range(&ann, StoryRange::new("body", 3, 4))
        .unwrap();
    assert_eq!(accepted(&doc)[0], "Onl");
    assert_eq!(embed_formatting(&doc), before);
    doc.reject_change(
        &EditCtx::local("", ""),
        &ChangeTarget::Revision(typed.revision_ids[0].clone()),
    )
    .unwrap();
    assert_eq!(embed_formatting(&doc), before);
    apply(&doc, &undo, vec![delete(at("00000003", 2, 3))]);
    assert_eq!(embed_formatting(&doc), before);
    assert_eq!(accepted(&doc), ["On", "", "Tw"]);
}

#[test]
fn a_built_step_with_both_text_and_runs_is_invalid() {
    let doc = basic();
    let run = docx_edit::TextRun {
        text: "x".to_owned(),
        marks: None,
    };
    let both = step(EditOperation::InsertText {
        target: TextTarget::Paragraph(body("00000001")),
        at: TargetEdge::End,
        text: "x".to_owned(),
        runs: Some(vec![run.clone()]),
    });
    let mut paragraph = new_paragraph("x", None);
    paragraph.runs = Some(vec![run]);
    let before = doc.encode_state_as_update_v1();
    for steps in [
        vec![both],
        vec![insert_paragraphs(
            "00000001",
            TargetEdge::End,
            vec![paragraph],
        )],
    ] {
        let refusal = refuse(&doc, &UndoSession::new(), steps);
        assert_eq!(refusal.failure.code, EditFailureCode::InvalidStep);
        assert_eq!(doc.encode_state_as_update_v1(), before);
    }
}

#[test]
fn block_control_fill_with_unnumbered_style_adds_paragraphs() {
    use docx_edit::content_controls::ContentControlSelector;

    let fill = |tag: &str| {
        step(EditOperation::SetContentControlText {
            target: ContentControlSelector::Tag {
                tag: tag.to_owned(),
            },
            text: "first\nsecond".to_owned(),
        })
    };
    for (style_id, num_pr) in [
        ("Subtitle", r#"<w:ilvl w:val="1"/>"#),
        ("Unnumbered", r#"<w:ilvl w:val="0"/><w:numId w:val="0"/>"#),
        ("Numbered1", r#"<w:ilvl w:val="0"/><w:numId w:val="1"/>"#),
    ] {
        let body = format!(
            r#"<w:sdt><w:sdtPr><w:tag w:val="fill"/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>"#,
            styled("0000D001", style_id, &r("before")),
        );
        let mut parts = ooxml_opc::unzip_parts(&docx(&body)).unwrap();
        parts.iter_mut().find(|(name, _)| name == "word/styles.xml").unwrap().1 = format!(
            r#"<w:styles {NS}>{STYLES}<w:style w:type="paragraph" w:styleId="{style_id}"><w:name w:val="{style_id}"/><w:pPr><w:numPr>{num_pr}</w:numPr></w:pPr></w:style></w:styles>"#,
        ).into_bytes();
        let doc = open_package(&ooxml_opc::rezip_parts(&parts).unwrap());
        if style_id == "Numbered1" {
            numbered_refusal(
                &doc,
                fill("fill"),
                "the control's paragraph style defines list numbering, which v1 batches do not apply to new paragraphs; retaining numbering definitions for batches is a follow-up",
            );
            continue;
        }
        let applied = apply(&doc, &UndoSession::new(), vec![fill("fill")]);
        assert_eq!(
            texts(&doc, "body:sdt0", EditTextView::Accepted),
            ["first", "second"]
        );
        let added = &applied.receipts[0].new_paragraphs;
        assert_eq!(added.len(), 1);
        let paragraph = doc
            .paragraphs("body:sdt0")
            .unwrap()
            .into_iter()
            .find(|paragraph| paragraph.para_id == added[0].para_id)
            .unwrap();
        assert_eq!(paragraph.text, "second");
        assert_eq!(
            paragraph.properties.get("pStyle"),
            Some(&Any::from(style_id))
        );
        assert!(!paragraph.properties.contains_key("numPr"));
        assert!(!paragraph.properties.contains_key("numPrFromStyle"));
    }
}
