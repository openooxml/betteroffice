use std::collections::BTreeMap;

use yrs::{Any, Transact};

use super::verify::verify_saved_comparison;
use super::*;
use crate::ops::ChunkKind;
use crate::{ChangeTarget, DEL, EditCtx, INS, OpError};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const OFFICE: &str = "application/vnd.openxmlformats-officedocument";
const AUTHOR: &str = "Reviewer <R&D>";
const DATE: &str = "2024-05-06T07:08:09+02:00";
const UTC: &str = "2024-05-06T05:08:09Z";

fn ns() -> String {
    format!(
        r#"xmlns:w="{W}" xmlns:r="{REL}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml""#
    )
}

fn p(text: &str) -> String {
    format!(r#"<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#)
}

fn parts(body: &str) -> BTreeMap<String, Vec<u8>> {
    let ns = ns();
    let mut parts = BTreeMap::new();
    let mut set = |name: &str, content: String| {
        parts.insert(name.to_owned(), content.into_bytes());
    };
    set(
        "[Content_Types].xml",
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="{OFFICE}.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="{OFFICE}.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="{OFFICE}.wordprocessingml.settings+xml"/><Override PartName="/word/header1.xml" ContentType="{OFFICE}.wordprocessingml.header+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>"#
        ),
    );
    set(
        "_rels/.rels",
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdDoc" Type="{REL}/officeDocument" Target="word/document.xml"/><Relationship Id="rIdCore" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>"#
        ),
    );
    set(
        "word/_rels/document.xml.rels",
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="{REL}/styles" Target="styles.xml"/><Relationship Id="rIdSettings" Type="{REL}/settings" Target="settings.xml"/><Relationship Id="rIdHeader" Type="{REL}/header" Target="header1.xml"/><Relationship Id="rIdLink" Type="{REL}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>"#
        ),
    );
    set(
        "word/styles.xml",
        format!(
            r#"<w:styles {ns}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:keepNext/></w:pPr><w:rPr><w:b/></w:rPr></w:style></w:styles>"#
        ),
    );
    set(
        "word/settings.xml",
        format!(
            r#"<w:settings {ns}><w:zoom w:percent="100"/><w:rsids><w:rsidRoot w:val="00A1B2C3"/></w:rsids></w:settings>"#
        ),
    );
    set(
        "word/header1.xml",
        format!(r#"<w:hdr {ns}>{}</w:hdr>"#, p("Header text")),
    );
    set(
        "docProps/core.xml",
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>Fixture</dc:title><dcterms:modified xsi:type="dcterms:W3CDTF">2024-01-01T00:00:00Z</dcterms:modified></cp:coreProperties>"#.to_owned(),
    );
    set(
        "word/document.xml",
        format!(
            r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document {ns}><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/></w:sectPr></w:body></w:document>"#
        ),
    );
    parts
}

fn zip(parts: &BTreeMap<String, Vec<u8>>) -> Vec<u8> {
    let entries: Vec<(String, Vec<u8>)> = parts
        .iter()
        .map(|(name, bytes)| (name.clone(), bytes.clone()))
        .collect();
    ooxml_opc::rezip_parts(&entries).unwrap()
}

fn docx(body: &str) -> Vec<u8> {
    zip(&parts(body))
}

fn options(extra: &str) -> ResolvedOptions {
    parse_options(&format!(
        r#"{{"author":{},"date":"{DATE}"{extra}}}"#,
        serde_json::to_string(AUTHOR).unwrap()
    ))
    .unwrap()
    .unwrap()
}

fn compare(
    original: &[u8],
    revised: &[u8],
    options: &ResolvedOptions,
) -> (EditingDoc, CompareOutcome) {
    let doc = EditingDoc::new(9);
    let outcome = compare_into(&doc, &UndoSession::new(), original, revised, options).unwrap();
    (doc, outcome)
}

fn texts(doc: &EditingDoc, view: EditTextView) -> Vec<String> {
    let txn = doc.yrs_doc().transact();
    StoryView::build(doc, &txn, BODY, view)
        .unwrap()
        .paragraphs
        .into_iter()
        .map(|paragraph| paragraph.text)
        .collect()
}

fn refused(outcome: &CompareOutcome) -> Vec<CompareDiagnosticCode> {
    match outcome {
        CompareOutcome::Refused(diagnostics) => diagnostics.items.iter().map(|d| d.code).collect(),
        _ => panic!("the comparison was not refused"),
    }
}

fn unsupported_content(original: &[u8], revised: &[u8]) {
    let result = compare_docx(original, revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
    assert!(
        matches!(&result, CompareResult::Refused { diagnostics }
            if diagnostics.iter().any(|d| d.code == CompareDiagnosticCode::UnsupportedContent
                && d.severity == Severity::Error)),
        "{result:?}"
    );
}

fn applied(outcome: &CompareOutcome) -> (&[ComparedChange], &SaveManifest) {
    let applied = applied_state(outcome);
    (&applied.changes, &applied.manifest)
}

fn applied_state(outcome: &CompareOutcome) -> &CompareApplied {
    match outcome {
        CompareOutcome::Applied(applied) => applied,
        CompareOutcome::Refused(diagnostics) => panic!("refused: {:?}", diagnostics.items),
        CompareOutcome::Unchanged(_) => panic!("unchanged"),
        CompareOutcome::Composed(..) => panic!("expected the session save"),
    }
}

/// Every stamped unit's revision key and value in the body, in story order.
fn stamps(doc: &EditingDoc) -> Vec<(String, String, Any)> {
    let txn = doc.yrs_doc().transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    crate::ops::snapshot(&story, &txn)
        .into_iter()
        .flat_map(|chunk| {
            let text = match &chunk.kind {
                ChunkKind::Text(text) => text.clone(),
                _ => "\u{FFFC}".to_owned(),
            };
            [INS, DEL]
                .into_iter()
                .filter(|key| chunk.attr_active(key))
                .map(|key| (key.to_owned(), text.clone(), chunk.attrs[key].clone()))
                .collect::<Vec<_>>()
        })
        .collect()
}

fn field(value: &Any, key: &str) -> String {
    match value {
        Any::Map(map) => match map.get(key) {
            Some(Any::String(value)) => value.to_string(),
            other => format!("{other:?}"),
        },
        _ => String::new(),
    }
}

fn resolve_all(doc: &EditingDoc, manifest: &SaveManifest, accept: bool) {
    let ctx = EditCtx::local(String::new(), String::new());
    for id in manifest.revision_ids.keys() {
        let target = ChangeTarget::Revision(id.clone());
        if accept {
            doc.accept_change(&ctx, &target).unwrap();
        } else {
            doc.reject_change(&ctx, &target).unwrap();
        }
    }
}

#[test]
fn text_differences_become_attributed_tracked_changes() {
    let original = docx(
        &[
            p("The quick brown fox."),
            p("Keep this."),
            p("Remove the word here."),
            p("Add at end"),
        ]
        .concat(),
    );
    let revised = docx(
        &[
            p("The slow brown fox."),
            p("Keep this."),
            p("Remove the here."),
            p("Add at end now"),
        ]
        .concat(),
    );
    let (doc, outcome) = compare(&original, &revised, &options(""));
    let (changes, manifest) = applied(&outcome);
    let summary: Vec<_> = changes
        .iter()
        .map(|change| {
            (
                change.id.as_str(),
                change.kind,
                change.original.text.as_str(),
                change.revised.text.as_str(),
                change.original.path.clone(),
                (change.original.start, change.original.end),
                (change.revised.start, change.revised.end),
            )
        })
        .collect();
    assert_eq!(
        summary,
        vec![
            (
                "change-0",
                ChangeKind::Replacement,
                "quick",
                "slow",
                vec![0, 0],
                (4, 9),
                (4, 8)
            ),
            (
                "change-1",
                ChangeKind::Deletion,
                "word ",
                "",
                vec![0, 2],
                (11, 16),
                (11, 11)
            ),
            (
                "change-2",
                ChangeKind::Insertion,
                "",
                " now",
                vec![0, 3],
                (10, 10),
                (10, 14)
            ),
        ]
    );
    let original_sha = sha256(
        &parts(
            &[
                p("The quick brown fox."),
                p("Keep this."),
                p("Remove the word here."),
                p("Add at end"),
            ]
            .concat(),
        )["word/document.xml"],
    );
    assert_eq!(changes[0].original.part, "word/document.xml");
    assert_eq!(changes[0].original.part_sha256, original_sha);
    assert_eq!(manifest.part_sha256, original_sha);
    assert_eq!(
        manifest.paragraphs,
        vec![
            SourceParagraphTarget {
                path: vec![0, 0],
                block: 0
            },
            SourceParagraphTarget {
                path: vec![0, 2],
                block: 2
            },
            SourceParagraphTarget {
                path: vec![0, 3],
                block: 3
            },
        ]
    );
    let mut ids: Vec<u32> = manifest
        .revision_ids
        .values()
        .flat_map(|numbers| numbers.deletion.into_iter().chain(numbers.insertion))
        .collect();
    ids.sort_unstable();
    assert_eq!(ids, vec![1, 2, 3, 4]);
    assert_eq!(manifest.now, "2024-05-06T05:08:09.000Z");
    assert_eq!(manifest.seed, sha256(&original));
    assert_eq!(
        texts(&doc, EditTextView::Accepted),
        [
            "The slow brown fox.",
            "Keep this.",
            "Remove the here.",
            "Add at end now"
        ]
    );
    assert_eq!(
        texts(&doc, EditTextView::Original),
        [
            "The quick brown fox.",
            "Keep this.",
            "Remove the word here.",
            "Add at end"
        ]
    );
    let stamped = stamps(&doc);
    assert_eq!(
        stamped
            .iter()
            .map(|(key, text, _)| (key.as_str(), text.as_str()))
            .collect::<Vec<_>>(),
        vec![(DEL, "quick"), (INS, "slow"), (DEL, "word "), (INS, " now")]
    );
    assert!(
        stamped
            .iter()
            .all(|(_, _, revision)| field(revision, "author") == AUTHOR
                && field(revision, "date") == UTC)
    );
    resolve_all(&doc, manifest, true);
    assert_eq!(
        texts(&doc, EditTextView::Original),
        [
            "The slow brown fox.",
            "Keep this.",
            "Remove the here.",
            "Add at end now"
        ]
    );
    let (rejected, outcome) = compare(&original, &revised, &options(""));
    resolve_all(&rejected, applied(&outcome).1, false);
    assert_eq!(
        texts(&rejected, EditTextView::Accepted),
        [
            "The quick brown fox.",
            "Keep this.",
            "Remove the word here.",
            "Add at end"
        ]
    );
    assert!(stamps(&rejected).is_empty());
}

#[test]
fn char_granularity_reports_grapheme_changes() {
    let original = docx(&p("colour"));
    let revised = docx(&p("color"));
    let (_, word) = compare(&original, &revised, &options(""));
    assert_eq!(applied(&word).0[0].original.text, "colour");
    let (_, chars) = compare(&original, &revised, &options(r#","granularity":"char""#));
    let change = &applied(&chars).0[0];
    assert_eq!(
        (change.kind, change.original.text.as_str()),
        (ChangeKind::Deletion, "u")
    );
}

#[test]
fn identical_documents_are_a_no_op_with_bookkeeping_noted() {
    let original = docx(&p("Same"));
    let mut revised =
        parts(&p("Same").replace("<w:p>", r#"<w:p w:rsidR="00FF00FF" w14:paraId="1234ABCD">"#));
    revised.insert(
        "docProps/core.xml".to_owned(),
        String::from_utf8(parts("")["docProps/core.xml"].clone())
            .unwrap()
            .replace("2024-01-01", "2025-02-02")
            .into_bytes(),
    );
    revised.insert(
        "word/settings.xml".to_owned(),
        String::from_utf8(parts("")["word/settings.xml"].clone())
            .unwrap()
            .replace("00A1B2C3", "00D4E5F6")
            .into_bytes(),
    );
    let (_, outcome) = compare(&original, &zip(&revised), &options(""));
    let CompareOutcome::Unchanged(diagnostics) = outcome else {
        panic!("expected a no-op");
    };
    assert_eq!(
        diagnostics
            .items
            .iter()
            .map(|d| (d.code, d.severity))
            .collect::<Vec<_>>(),
        vec![
            (CompareDiagnosticCode::MetadataDifference, Severity::Info),
            (CompareDiagnosticCode::MetadataDifference, Severity::Info),
        ]
    );
}

fn replace_xml(parts: &mut BTreeMap<String, Vec<u8>>, path: &str, from: &str, to: &str) {
    let bytes = parts.get_mut(path).unwrap();
    let xml = std::str::from_utf8(bytes).unwrap();
    assert!(xml.contains(from), "{path}: {from}");
    *bytes = xml.replace(from, to).into_bytes();
}

const FONT_TABLE: &str = "word/fontTable.xml";
const ARIAL: &str = r#"<w:font w:name="Arial"/>"#;
const CALIBRI: &str = r#"<w:font w:name="Calibri"/>"#;
const TIMES: &str = r#"<w:font w:name="Times"/>"#;

fn font_table(entries: &str) -> String {
    format!(r#"<w:fonts xmlns:w="{W}">{entries}</w:fonts>"#)
}

fn font_parts(body: &str, table: &str) -> BTreeMap<String, Vec<u8>> {
    let mut parts = parts(body);
    replace_xml(
        &mut parts,
        "[Content_Types].xml",
        "</Types>",
        &format!(
            r#"<Override PartName="/{FONT_TABLE}" ContentType="{OFFICE}.wordprocessingml.fontTable+xml"/></Types>"#
        ),
    );
    replace_xml(
        &mut parts,
        "word/_rels/document.xml.rels",
        "</Relationships>",
        &format!(
            r#"<Relationship Id="rIdFonts" Type="{REL}/fontTable" Target="fontTable.xml"/></Relationships>"#
        ),
    );
    parts.insert(FONT_TABLE.into(), table.as_bytes().to_vec());
    parts
}

fn font_redline(original: &[u8], revised: &[u8], merge: bool) -> Vec<u8> {
    let result = compare_docx(original, revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
    let CompareResult::Compared {
        docx, diagnostics, ..
    } = result
    else {
        panic!("refused: {result:?}");
    };
    let message = if merge {
        "lists other fonts; the redline lists the fonts of both files"
    } else {
        "differs; the original's list is kept"
    };
    let metadata: Vec<_> = diagnostics
        .iter()
        .filter(|d| d.code == CompareDiagnosticCode::MetadataDifference)
        .collect();
    assert_eq!(metadata.len(), 1);
    let info = metadata[0];
    assert_eq!(info.severity, Severity::Info);
    assert_eq!(info.message, format!("{FONT_TABLE} {message}"));
    assert_eq!(
        info.locations,
        [location(CompareInput::Revised, Some(FONT_TABLE), None)]
    );
    let main = "word/document.xml";
    let (mut output, mut before, after) = (unzip(&docx), unzip(original), unzip(revised));
    assert!(resolve::matches(
        &output[main],
        &before[main],
        &after[main],
        main
    ));
    output.remove(main);
    before.remove(main);
    if merge {
        output.remove(FONT_TABLE);
        before.remove(FONT_TABLE);
    }
    assert_eq!(output, before);
    docx
}

#[test]
fn font_additions_follow_the_original_entries_in_revised_order() {
    let prefix =
        format!("<?xml version='1.0'?>\n<w:fonts xmlns:w='{W}'>\n  <w:font w:name='Calibri' />");
    let suffix = "\n<!-- end --></w:fonts>\n<!-- after -->";
    let original = zip(&font_parts(&p("old"), &format!("{prefix}{suffix}")));
    for (entries, additions) in [
        (format!("{CALIBRI}{ARIAL}"), ARIAL.to_owned()),
        (
            format!("{TIMES}{CALIBRI}{ARIAL}"),
            format!("{TIMES}{ARIAL}"),
        ),
        (ARIAL.to_owned(), ARIAL.to_owned()),
    ] {
        let revised = zip(&font_parts(&p("new"), &font_table(&entries)));
        let (_, live) = compare(&original, &revised, &options(""));
        assert_eq!(refused(&live), [CompareDiagnosticCode::FormattingChange]);
        assert!(matches!(live, CompareOutcome::Refused(d) if d.needs_composer));
        let saved = font_redline(&original, &revised, true);
        assert_eq!(
            unzip(&saved)[FONT_TABLE],
            format!("{prefix}{additions}{suffix}").as_bytes()
        );
    }
}

#[test]
fn font_removals_and_reordering_keep_the_equal_table_save_path() {
    let table = font_table(&format!("{ARIAL}{CALIBRI}"));
    let original = zip(&font_parts(&p("old"), &table));
    let equal = zip(&font_parts(&p("new"), &table));
    let (baseline, _, _) = checked_redline(&original, &equal, &CompareOptions::new(AUTHOR, DATE));
    for entries in [CALIBRI.to_owned(), format!("{CALIBRI}{ARIAL}")] {
        let revised = zip(&font_parts(&p("new"), &font_table(&entries)));
        let (_, live) = compare(&original, &revised, &options(""));
        assert!(matches!(live, CompareOutcome::Applied(_)));
        assert_eq!(font_redline(&original, &revised, false), baseline);
    }
    let fewer = zip(&font_parts(&p("new"), &font_table(CALIBRI)));
    let reverse = font_redline(&fewer, &original, true);
    assert_eq!(
        unzip(&reverse)[FONT_TABLE],
        font_table(&format!("{CALIBRI}{ARIAL}")).as_bytes()
    );
}

#[test]
fn fonts_alone_leave_both_routes_unchanged() {
    let a = zip(&font_parts(&p("same"), &font_table(ARIAL)));
    let b = zip(&font_parts(&p("same"), &font_table(CALIBRI)));
    for (original, revised) in [(&a, &b), (&b, &a)] {
        let (_, live) = compare(original, revised, &options(""));
        assert!(matches!(live, CompareOutcome::Unchanged(_)));
        assert_eq!(&font_redline(original, revised, false), original);
    }
}

#[test]
fn font_additions_accompany_run_and_whole_paragraph_changes() {
    let body = p("End");
    let original = zip(&font_parts(&body, &font_table(CALIBRI)));
    let table = font_table(&format!("{CALIBRI}{ARIAL}"));
    for (changed, marker) in [
        (
            format!("<w:p>{}</w:p>", formatted("End", "<w:b/>")),
            "w:rPrChange",
        ),
        (format!("{}{body}", p("Added")), "w:ins"),
    ] {
        let revised = zip(&font_parts(&changed, &table));
        let (_, live) = compare(&original, &revised, &options(""));
        assert!(matches!(live, CompareOutcome::Refused(d) if d.needs_composer));
        let output = unzip(&font_redline(&original, &revised, true));
        assert_eq!(output[FONT_TABLE], table.as_bytes());
        assert!(
            std::str::from_utf8(&output["word/document.xml"])
                .unwrap()
                .contains(marker)
        );
        let reverse = unzip(&font_redline(&revised, &original, false));
        assert_eq!(reverse[FONT_TABLE], table.as_bytes());
    }
}

#[test]
fn empty_font_tables_keep_the_root_and_bind_copied_prefixes() {
    let table = format!(
        r#"<x:fonts xmlns:x="{W}"><x:font x:name="Arial"><x:family x:val="swiss"/></x:font></x:fonts>"#
    );
    let revised = zip(&font_parts(&p("new"), &table));
    let open = format!("<w:fonts xmlns:w='{W}' xmlns:x='urn:old'");
    for root in [format!("{open}/>"), format!("{open}></w:fonts>")] {
        let original = zip(&font_parts(&p("old"), &format!("{root}\n<!-- end -->")));
        let saved = unzip(&font_redline(&original, &revised, true));
        let xml = std::str::from_utf8(&saved[FONT_TABLE]).unwrap();
        assert!(xml.starts_with(&format!("{open}><x:font ")));
        assert!(xml.ends_with("</x:font></w:fonts>\n<!-- end -->"));
        assert!(xml.contains(&format!(r#"xmlns:x="{W}""#)));
    }
}

#[test]
fn shared_fonts_match_by_namespace_and_exact_name() {
    let left = format!(
        r#"<w:fonts xmlns:w="{W}" w:flag="1"><w:font w:name="Arial"><w:family w:val="swiss"/></w:font></w:fonts>"#
    );
    let right = format!(
        r#"<fonts xmlns="{W}" xmlns:q="{W}" q:flag="1"><font q:name="Arial"><family q:val="swiss"/></font><font q:name="arial"/></fonts>"#
    );
    let original = zip(&font_parts(&p("old"), &left));
    let revised = zip(&font_parts(&p("new"), &right));
    let saved = unzip(&font_redline(&original, &revised, true));
    let xml = std::str::from_utf8(&saved[FONT_TABLE]).unwrap();
    assert!(xml.starts_with(left.strip_suffix("</w:fonts>").unwrap()));
    assert!(xml.contains(r#"<font q:name="arial""#));
    assert!(xml.contains(&format!(r#"xmlns="{W}""#)));
    assert!(xml.contains(&format!(r#"xmlns:q="{W}""#)));
}

#[test]
fn incompatible_or_missing_font_tables_keep_their_refusals() {
    let original = font_parts(&p("old"), &font_table(ARIAL));
    let refuse = |left: &BTreeMap<String, Vec<u8>>, right: &BTreeMap<String, Vec<u8>>| {
        let (a, b) = (zip(left), zip(right));
        for policy in [UnsupportedPolicy::Fail, UnsupportedPolicy::Report] {
            let mut settings = options("");
            settings.unsupported = policy;
            let (_, live) = compare(&a, &b, &settings);
            let CompareOutcome::Refused(live) = live else {
                panic!("expected a live refusal");
            };
            assert!(!live.needs_composer);
            let mut opts = CompareOptions::new(AUTHOR, DATE);
            opts.unsupported = policy;
            let result = compare_docx(&a, &b, &opts).unwrap();
            let CompareResult::Refused { diagnostics } = result else {
                panic!("expected a refusal");
            };
            assert_eq!(live.items[0], diagnostics[0]);
            assert_eq!(diagnostics[0].code, CompareDiagnosticCode::FormattingChange);
            assert!(
                diagnostics[0]
                    .message
                    .ends_with("shared formatting definitions differ")
            );
        }
    };
    for entries in [
        r#"<w:font w:name="Arial"><w:family w:val="swiss"/></w:font>"#.to_owned(),
        r#"<w:font w:name="New"><w:embedRegular/></w:font>"#.to_owned(),
        format!(r#"<w:font w:name="New"><w:family xmlns:q="{REL}" q:other="rId1"/></w:font>"#),
        r#"<w:font w:name="New" xmlns:q="urn:other" q:id="1"/>"#.into(),
        r#"<w:font w:name="New"><q:extra xmlns:q="urn:other"/></w:font>"#.into(),
        format!("{ARIAL}{ARIAL}"),
        "<w:font/>".into(),
        "<w:font w:name=''/>".into(),
        "<w:other/>".into(),
    ] {
        refuse(&original, &font_parts(&p("new"), &font_table(&entries)));
    }
    for table in [
        format!("<w:fonts xmlns:w='{W}' flag='1'>{ARIAL}</w:fonts>"),
        format!("<w:other xmlns:w='{W}'/>"),
        font_table(&format!("{CALIBRI}{CALIBRI}")),
    ] {
        let other = font_parts(&p("new"), &table);
        refuse(&original, &other);
        refuse(&other, &original);
    }
    for (encoding, taken) in [("ISO-8859-1", false), ("us-ascii", false), ("utf-8", true)] {
        let table = format!(
            "<?xml version='1.0' encoding='{encoding}'?>{}",
            font_table(CALIBRI)
        );
        let declared = font_parts(&p("new"), &table);
        if taken {
            font_redline(&zip(&declared), &zip(&original), true);
        } else {
            refuse(&declared, &original);
        }
    }
    let mut missing = original.clone();
    missing.remove(FONT_TABLE);
    refuse(&original, &missing);
    refuse(&missing, &original);
}

#[test]
fn a_report_lists_only_real_blockers_beside_font_additions() {
    let with = |text: &str, entries: &str, field: &str| {
        let field = format!(
            "<w:p><w:fldSimple w:instr=\"{field}\">{}</w:fldSimple></w:p>",
            plain("1")
        );
        zip(&font_parts(
            &format!("{}{field}", p(text)),
            &font_table(entries),
        ))
    };
    let original = with("old", CALIBRI, "PAGE");
    let revised = with("new", ARIAL, "NUMPAGES");
    let (_, live) = compare(&original, &revised, &options(r#","unsupported":"report""#));
    let CompareOutcome::Refused(live) = live else {
        panic!("expected a live refusal");
    };
    assert!(!live.needs_composer);
    let mut options = CompareOptions::new(AUTHOR, DATE);
    options.unsupported = UnsupportedPolicy::Report;
    let result = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a refusal: {result:?}");
    };
    assert_eq!(live.items, diagnostics);
    assert_eq!(
        diagnostics
            .iter()
            .map(|d| (d.code, d.severity))
            .collect::<Vec<_>>(),
        [
            (CompareDiagnosticCode::FieldChange, Severity::Error),
            (CompareDiagnosticCode::MetadataDifference, Severity::Info),
        ]
    );
}

#[test]
fn merged_font_tables_count_toward_the_output_limits() {
    let original = font_parts(&p("old"), &font_table(CALIBRI));
    let revised = font_parts(&p("new"), &font_table(ARIAL));
    let mut options = CompareOptions::new(AUTHOR, DATE);
    let (a, b) = (zip(&original), zip(&revised));
    let saved = font_redline(&a, &b, true);
    let mut expanded = options.clone();
    expanded.limits.max_expanded_bytes = unzip(&saved).values().map(Vec::len).sum::<usize>() - 1;
    options.limits.max_output_bytes = saved.len() - 1;
    for limits in [expanded, options] {
        let result = compare_docx(&a, &b, &limits).unwrap();
        let CompareResult::Refused { diagnostics } = result else {
            panic!("expected an oversized comparison");
        };
        assert_eq!(
            diagnostics.last().unwrap().code,
            CompareDiagnosticCode::LimitExceeded
        );
    }
}

#[test]
fn verification_requires_the_exact_font_table_splice() {
    let original = zip(&font_parts(&p("old"), &font_table(CALIBRI)));
    let revised = zip(&font_parts(&p("new"), &font_table(ARIAL)));
    let saved = font_redline(&original, &revised, true);
    let settings = options("");
    let revised_doc = EditingDoc::new(2);
    let mut diagnostics = Diagnostics::new(256, UnsupportedPolicy::Fail);
    let inspection = inspect_comparison(
        (&EditingDoc::new(1), &original),
        (&revised_doc, &revised),
        &settings,
        true,
        &mut diagnostics,
    )
    .unwrap_or_else(|_| panic!("inspection refused: {:?}", diagnostics.items));
    let plan = plan_comparison(&inspection, &revised_doc, &settings);
    let mut table = unzip(&original).remove(FONT_TABLE).unwrap();
    let fonts = inspection
        .fonts
        .unwrap()
        .write(&mut table, settings.limits.max_expanded_bytes);
    let expected = ComparePostconditions {
        original,
        revised: None,
        fonts,
        document_part: "word/document.xml".into(),
        author: AUTHOR.into(),
        date: UTC.into(),
        paragraphs: plan.paragraphs,
        change_ids: vec![RevisionNumbers {
            deletion: Some(1),
            insertion: Some(2),
        }],
    };
    verify_saved_comparison(&saved, &expected, &settings.limits).unwrap();
    let doubled = ARIAL.repeat(2);
    for (from, to) in [
        (ARIAL, ""),
        ("Arial", "Other"),
        (ARIAL, doubled.as_str()),
        ("Calibri", "Other"),
        ("Calibri\"", "Calibri\" "),
        ("</w:fonts>", " </w:fonts>"),
    ] {
        let mut damaged = unzip(&saved);
        replace_xml(&mut damaged, FONT_TABLE, from, to);
        let errors =
            verify_saved_comparison(&zip(&damaged), &expected, &settings.limits).unwrap_err();
        assert_eq!(errors[0].code, CompareDiagnosticCode::RoundtripMismatch);
        assert_eq!(errors[0].locations[0].part.as_deref(), Some(FONT_TABLE));
    }
}

fn metadata_parts(body: &str) -> BTreeMap<String, Vec<u8>> {
    let mut parts = parts(body);
    replace_xml(
        &mut parts,
        "[Content_Types].xml",
        "</Types>",
        &format!(
            r#"<Override PartName="/docProps/app.xml" ContentType="{OFFICE}.extended-properties+xml"/><Override PartName="/word/webSettings.xml" ContentType="{OFFICE}.wordprocessingml.webSettings+xml"/></Types>"#
        ),
    );
    parts.insert(
        "docProps/app.xml".to_owned(),
        br#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Company>Acme</Company><Words>2</Words></Properties>"#.to_vec(),
    );
    parts.insert(
        "word/webSettings.xml".to_owned(),
        format!(r#"<w:webSettings xmlns:w="{W}"><w:allowPNG/></w:webSettings>"#).into_bytes(),
    );
    parts
}

#[test]
fn a_text_edit_keeps_unshown_properties_and_editing_state() {
    let mut original = metadata_parts(&p("old words"));
    let mut revised = metadata_parts(&p("new words"));
    replace_xml(
        &mut revised,
        "docProps/core.xml",
        "Fixture</dc:title>",
        "Draft</dc:title><dc:creator>Writer</dc:creator><cp:lastModifiedBy>Editor</cp:lastModifiedBy>",
    );
    replace_xml(
        &mut revised,
        "docProps/core.xml",
        "2024-01-01",
        "2025-02-02",
    );
    replace_xml(&mut revised, "docProps/app.xml", "Acme", "Other");
    replace_xml(&mut revised, "docProps/app.xml", "<Words>2", "<Words>3");
    replace_xml(
        &mut revised,
        "word/settings.xml",
        r#"<w:zoom w:percent="100"/>"#,
        r#"<w:zoom w:percent="125"/><w:proofState w:spelling="clean"/><w14:docId w14:val="12345678"/><w15:docId xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" w15:val="{00000000-0000-0000-0000-000000000001}"/>"#,
    );
    replace_xml(&mut revised, "word/webSettings.xml", "<w:allowPNG/>", "");
    let options = CompareOptions::new(AUTHOR, DATE);
    let result = compare_docx(&zip(&original), &zip(&revised), &options).unwrap();
    let CompareResult::Compared {
        docx,
        changes,
        diagnostics,
    } = result
    else {
        panic!("comparison refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);
    assert_eq!(changes[0].kind, ChangeKind::Replacement);
    assert_eq!(changes[0].original.text, "old");
    assert_eq!(changes[0].revised.text, "new");
    let mut saved = unzip(&docx);
    saved.remove("word/document.xml");
    original.remove("word/document.xml");
    assert_eq!(saved, original);
    let expected = [
        ("docProps/app.xml", "Company, Words"),
        (
            "docProps/core.xml",
            "creator, lastModifiedBy, modified, title",
        ),
        ("word/settings.xml", "docId, proofState, zoom"),
        ("word/webSettings.xml", "allowPNG"),
    ];
    assert_eq!(diagnostics.len(), expected.len());
    for (diagnostic, (path, names)) in diagnostics.iter().zip(expected) {
        assert_eq!(diagnostic.code, CompareDiagnosticCode::MetadataDifference);
        assert_eq!(diagnostic.severity, Severity::Info);
        assert_eq!(
            diagnostic.message,
            format!("{path} differs in {names}; the original's values are kept")
        );
    }
}

fn complex_field(code: &str) -> String {
    format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
    )
}

fn field_parts(place: &str, inline: &str) -> BTreeMap<String, Vec<u8>> {
    let paragraph = format!("<w:p>{inline}</w:p>");
    let ns = ns();
    let (path, xml) = match place {
        "body" => return metadata_parts(&paragraph),
        "textbox" => {
            return metadata_parts(&format!(
                "<w:p><w:r><w:pict><w:txbxContent>{paragraph}</w:txbxContent></w:pict></w:r></w:p>"
            ));
        }
        "header" => (
            "word/header1.xml",
            format!("<w:hdr {ns}>{paragraph}</w:hdr>"),
        ),
        "footer" => (
            "word/footer1.xml",
            format!("<w:ftr {ns}>{paragraph}</w:ftr>"),
        ),
        "footnote" => (
            "word/footnotes.xml",
            format!(
                r#"<w:footnotes {ns}><w:footnote w:id="1">{paragraph}</w:footnote></w:footnotes>"#
            ),
        ),
        "endnote" => (
            "word/endnotes.xml",
            format!(r#"<w:endnotes {ns}><w:endnote w:id="1">{paragraph}</w:endnote></w:endnotes>"#),
        ),
        "comments" => (
            "word/comments.xml",
            format!(r#"<w:comments {ns}><w:comment w:id="1">{paragraph}</w:comment></w:comments>"#),
        ),
        "glossary" => (
            "word/glossary/document.xml",
            format!(
                "<w:glossaryDocument {ns}><w:docParts><w:docPart><w:docPartBody>{paragraph}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>"
            ),
        ),
        _ => unreachable!(),
    };
    let mut parts = metadata_parts(&p("Body"));
    parts.insert(path.to_owned(), xml.into_bytes());
    parts
}

fn assert_property_guard(outcome: &CompareOutcome, path: &str, case: &str) {
    let CompareOutcome::Refused(diagnostics) = outcome else {
        panic!("expected a property refusal for {case}");
    };
    let diagnostic = &diagnostics.items[0];
    assert_eq!(
        diagnostic.code,
        CompareDiagnosticCode::OpaquePartChange,
        "{case}"
    );
    assert_eq!(
        diagnostic.message,
        format!(
            "{path} differs: the document may show its properties in a field, a bound content control or imported content"
        ),
        "{case}"
    );
}

#[test]
fn either_input_can_show_properties_in_any_story() {
    let bound = r#"<w:sdt><w:sdtPr><w:dataBinding w:xpath="/a"/></w:sdtPr><w:sdtContent/></w:sdt>"#;
    for (inline, path, from, to) in [
        (
            complex_field("TITLE"),
            "docProps/core.xml",
            "Fixture",
            "Draft",
        ),
        (
            complex_field("AUTHOR"),
            "docProps/core.xml",
            "Fixture",
            "Draft",
        ),
        (
            complex_field("DOCPROPERTY Company"),
            "docProps/app.xml",
            "Acme",
            "Other",
        ),
        (bound.to_owned(), "docProps/core.xml", "Fixture", "Draft"),
    ] {
        for place in [
            "body", "header", "footer", "footnote", "endnote", "textbox", "comments", "glossary",
        ] {
            for (left, right) in [(true, false), (false, true), (true, true)] {
                let input = |shown| field_parts(place, if shown { &inline } else { "" });
                let original = input(left);
                let mut revised = input(right);
                replace_xml(&mut revised, path, from, to);
                let (_, outcome) = compare(&zip(&original), &zip(&revised), &options(""));
                assert_property_guard(&outcome, path, &format!("{place} {inline} {left} {right}"));
            }
        }
    }
}

#[test]
fn fields_bindings_and_external_content_guard_properties() {
    let nested = |code| {
        complex_field(&format!(
            "IF </w:instrText></w:r>{}<w:r><w:instrText> = 1",
            complex_field(code)
        ))
    };
    let names = [
        "TITLE",
        "SUBJECT",
        "AUTHOR",
        "KEYWORDS",
        "COMMENTS",
        "DOCPROPERTY",
        "INFO",
        "LASTSAVEDBY",
        "CREATEDATE",
        "SAVEDATE",
        "PRINTDATE",
        "EDITTIME",
        "REVNUM",
        "TEMPLATE",
        "INCLUDE",
        "AUTOTEXT",
        "GLOSSARY",
    ];
    let cases = [
        r#"<w:fldSimple w:instr=" title "/>"#.to_owned(),
        r#"<w:fldSimple instr="title"/>"#.to_owned(),
        r#"<w:fldSimple xmlns:x="urn:other" x:instr="prefix ti-tle"/>"#.to_owned(),
        "<w:fldSimple/>".to_owned(),
        r#"<w:fldSimple xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" w:instr="TITLE"/>"#.to_owned(),
        format!(r#"<x:fldSimple xmlns:x="{W}" x:instr="AUTHOR"/>"#),
        complex_field(r#"HYPERLINK "https://example.com/TITLE""#),
        complex_field("DOCPROPERTY</w:instrText><w:tab/><w:instrText>Company"),
        complex_field("TI</w:instrText></w:r></w:p><w:p><w:r><w:instrText>TLE"),
        complex_field("prefix TITLE"),
        r#"<w:r><w:instrText>PAGE</w:instrText></w:r>"#.to_owned(),
        r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>TI</w:instrText><w:br/><w:t>TLE</w:t><w:fldChar w:fldCharType="end"/></w:r>"#.to_owned(),
        complex_field("INCLUDETEXT source"),
        nested("PAGE"),
        nested("AUTHOR"),
        complex_field(r#"TITLE\* Upper"#),
        complex_field(r#"TITLE"x""#),
        complex_field(" 123:TITLE").replace("w:instrText", "w:t"),
        complex_field("PAGE").replace(
            "</w:instrText></w:r>",
            r#"</w:instrText></w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w14"/><mc:Fallback/></mc:AlternateContent>"#,
        ),
        concat!(
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">"#,
            r#"<mc:Choice Requires="w14"><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            "<w:r><w:instrText>TI</w:instrText></w:r></mc:Choice>",
            "<mc:Fallback><w:r><w:instrText>other</w:instrText></w:r></mc:Fallback>",
            "</mc:AlternateContent><w:r><w:instrText>TLE</w:instrText></w:r>",
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        )
        .to_owned(),
        complex_field(concat!(
            r#"TI</w:instrText></w:r><x:extra xmlns:x="urn:other">"#,
            "<w:r><w:instrText>other</w:instrText></w:r></x:extra>",
            "<w:r><w:instrText>TLE"
        )),
        complex_field("TI</w:instrText></w:r><w:r><w:t>other</w:t></w:r><w:r><w:instrText>TLE"),
        r#"<w:altChunk r:id="rIdChunk"/>"#.to_owned(),
        r#"<w:subDoc r:id="rIdSub"/>"#.to_owned(),
        complex_field("doC</w:instrText></w:r><w:r><w:instrText>Property Company"),
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#.to_owned(),
        r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#.to_owned(),
        r#"<w:sdt><w:sdtPr><w15:dataBinding xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"/></w:sdtPr><w:sdtContent/></w:sdt>"#.to_owned(),
        r#"<w:sdt><w:sdtPr><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w14"><w:dataBinding w:xpath="/a"/></mc:Choice><mc:Fallback/></mc:AlternateContent></w:sdtPr><w:sdtContent/></w:sdt>"#.to_owned(),
        r#"<x:dataBinding xmlns:x="urn:other"/>"#.to_owned(),
    ];
    for inline in cases
        .into_iter()
        .chain(names.into_iter().map(complex_field))
    {
        let mut parts = field_parts("body", &inline);
        let original = zip(&parts);
        replace_xml(&mut parts, "docProps/core.xml", "Fixture", "Draft");
        let (_, outcome) = compare(&original, &zip(&parts), &options(""));
        assert_property_guard(&outcome, "docProps/core.xml", &inline);
    }
}

#[test]
fn unrelated_fields_allow_property_changes() {
    for inline in [
        complex_field("PAGE"),
        complex_field(r#"HYPERLINK "https://example.com/page""#),
        complex_field("PAGE").replace(
            "<w:instrText ",
            r#"<w:rPr><w14:ligatures w14:val="standard"/></w:rPr><w:instrText "#,
        ),
    ] {
        let mut parts = field_parts("body", &inline);
        let original = zip(&parts);
        replace_xml(&mut parts, "docProps/core.xml", "Fixture", "Draft");
        let (_, outcome) = compare(&original, &zip(&parts), &options(""));
        assert!(matches!(outcome, CompareOutcome::Unchanged(_)), "{inline}");
    }
}

#[test]
fn savedate_allows_bookkeeping_and_editing_state() {
    let mut parts = field_parts("body", &complex_field("SAVEDATE"));
    let original = zip(&parts);
    replace_xml(&mut parts, "docProps/core.xml", "2024-01-01", "2025-02-02");
    replace_xml(&mut parts, "docProps/app.xml", "<Words>2", "<Words>3");
    replace_xml(&mut parts, "word/settings.xml", "100", "125");
    replace_xml(&mut parts, "word/webSettings.xml", "<w:allowPNG/>", "");
    let (_, outcome) = compare(&original, &zip(&parts), &options(""));
    let CompareOutcome::Unchanged(diagnostics) = outcome else {
        panic!("expected a no-op");
    };
    assert_eq!(diagnostics.items.len(), 4);
    let paths = ["docProps/app.xml", "docProps/core.xml"];
    for (diagnostic, path) in diagnostics.items.iter().zip(paths) {
        assert_eq!(
            diagnostic.message,
            format!("{path} differs only in bookkeeping; the original's is kept")
        );
    }
}

#[test]
fn other_properties_settings_and_missing_parts_still_block_comparison() {
    let original = metadata_parts(&p("Body"));
    for (path, child) in [
        ("docProps/app.xml", "<HyperlinkBase>base</HyperlinkBase>"),
        ("docProps/app.xml", "<DocSecurity>1</DocSecurity>"),
        (
            "docProps/app.xml",
            "<HyperlinksChanged>true</HyperlinksChanged>",
        ),
        ("docProps/core.xml", "<cp:unknown/>"),
        ("docProps/core.xml", "<cp:title/>"),
        ("word/settings.xml", "<w:compat/>"),
        ("word/settings.xml", r#"<w:defaultTabStop w:val="720"/>"#),
        (
            "word/settings.xml",
            r#"<w:documentProtection w:edit="readOnly"/>"#,
        ),
        ("word/webSettings.xml", "<w:divs/>"),
        ("word/webSettings.xml", "<w:frameset/>"),
        (
            "word/webSettings.xml",
            r#"<x:allowPNG xmlns:x="urn:other"/>"#,
        ),
    ] {
        let mut revised = original.clone();
        let xml = std::str::from_utf8(&original[path]).unwrap();
        let end = &xml[xml.rfind("</").unwrap()..];
        replace_xml(&mut revised, path, end, &format!("{child}{end}"));
        let (_, outcome) = compare(&zip(&original), &zip(&revised), &options(""));
        assert_eq!(
            refused(&outcome),
            [CompareDiagnosticCode::OpaquePartChange],
            "{child}"
        );
    }
    let with_core = zip(&original);
    let mut without_core = original;
    without_core.remove("docProps/core.xml");
    let without_core = zip(&without_core);
    for (before, after) in [(&with_core, &without_core), (&without_core, &with_core)] {
        let (_, outcome) = compare(before, after, &options(""));
        assert_eq!(refused(&outcome), [CompareDiagnosticCode::OpaquePartChange]);
    }
}

#[test]
fn clearing_a_paragraph_keeps_its_mark() {
    let (doc, outcome) = compare(
        &docx(&[p("Gone text"), p("Stay")].concat()),
        &docx(&["<w:p/>".to_owned(), p("Stay")].concat()),
        &options(""),
    );
    let (changes, _) = applied(&outcome);
    assert_eq!(changes[0].kind, ChangeKind::Deletion);
    assert_eq!(texts(&doc, EditTextView::Accepted), ["", "Stay"]);
    assert_eq!(texts(&doc, EditTextView::Original), ["Gone text", "Stay"]);
}

#[test]
fn whole_paragraph_changes_are_refused_in_both_modes() {
    let original = docx(&[p("One"), p("Two"), p("Three")].concat());
    for (revised, code) in [
        (
            docx(&[p("One"), p("Two"), p("New"), p("Three")].concat()),
            CompareDiagnosticCode::ParagraphInsertion,
        ),
        (
            docx(&[p("One"), p("Three")].concat()),
            CompareDiagnosticCode::ParagraphDeletion,
        ),
        (
            docx(&[p("One"), "<w:p/>".to_owned(), p("Two"), p("Three")].concat()),
            CompareDiagnosticCode::ParagraphInsertion,
        ),
    ] {
        for policy in ["fail", "report"] {
            let (_, outcome) = compare(
                &original,
                &revised,
                &options(&format!(r#","unsupported":"{policy}""#)),
            );
            assert_eq!(refused(&outcome), vec![code], "{policy}");
            assert!(matches!(outcome, CompareOutcome::Refused(d) if d.needs_composer));
        }
        let (_, changes, diagnostics) =
            checked_redline(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
        assert_eq!(changes.len(), 1);
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(diagnostics[0].code, code);
        assert_eq!(diagnostics[0].severity, Severity::Info);
    }
    let revised = docx(&[p("Uno"), p("Two"), p("New"), p("Three")].concat());
    let (_, failed) = compare(&original, &revised, &options(""));
    assert_eq!(refused(&failed).len(), 1);
    let (_, reported) = compare(
        &original,
        &docx(&[p("One changed"), p("Two"), p("New"), p("Three"), p("More")].concat()),
        &options(r#","unsupported":"report""#),
    );
    assert_eq!(
        refused(&reported),
        vec![
            CompareDiagnosticCode::ParagraphInsertion,
            CompareDiagnosticCode::ParagraphInsertion
        ]
    );
}

#[test]
fn existing_revisions_anywhere_are_refused() {
    let tracked = r#"<w:p><w:ins w:id="7" w:author="A" w:date="2024-01-01T00:00:00Z"><w:r><w:t>x</w:t></w:r></w:ins></w:p>"#;
    let mark = r#"<w:p><w:pPr><w:rPr><w:del w:id="8" w:author="A" w:date="2024-01-01T00:00:00Z"/></w:rPr></w:pPr><w:r><w:t>x</w:t></w:r></w:p>"#;
    let clean = docx(&p("x"));
    for body in [tracked, mark] {
        let (_, outcome) = compare(&docx(body), &clean, &options(""));
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::ExistingRevisions]
        );
        let (_, outcome) = compare(&clean, &docx(body), &options(""));
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::ExistingRevisions]
        );
    }
    let mut header = parts(&p("x"));
    header.insert(
        "word/header1.xml".to_owned(),
        format!(
            r#"<w:hdr {}><w:p><w:r><w:rPr><w:rPrChange w:id="3" w:author="A"><w:rPr/></w:rPrChange></w:rPr><w:t>H</w:t></w:r></w:p></w:hdr>"#,
            ns()
        )
        .into_bytes(),
    );
    let (_, outcome) = compare(
        &clean,
        &zip(&header),
        &options(r#","unsupported":"report""#),
    );
    let codes = refused(&outcome);
    assert_eq!(codes[0], CompareDiagnosticCode::ExistingRevisions);
}

#[test]
fn tables_are_kept_and_their_changes_diagnosed() {
    let table = |text: &str| {
        format!(
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
            p(text)
        )
    };
    let original = docx(&[p("Before"), table("Cell"), p("After")].concat());
    let (doc, outcome) = compare(
        &original,
        &docx(&[p("Before edit"), table("Cell"), p("After")].concat()),
        &options(""),
    );
    let (changes, manifest) = applied(&outcome);
    assert_eq!(changes.len(), 1);
    assert_eq!(manifest.paragraphs[0].block, 0);
    assert_eq!(texts(&doc, EditTextView::Accepted)[0], "Before edit");
    let (_, changed) = compare(
        &original,
        &docx(&[p("Before"), table("Cell edited"), p("After")].concat()),
        &options(""),
    );
    assert_eq!(refused(&changed), vec![CompareDiagnosticCode::TableChange]);
    let (_, added) = compare(
        &original,
        &docx(&[p("Before"), table("Cell"), table("New"), p("After")].concat()),
        &options(""),
    );
    assert_eq!(refused(&added), vec![CompareDiagnosticCode::TableChange]);
    let (_, after_table) = compare(
        &original,
        &docx(&[p("Before"), table("Cell"), p("After, edited")].concat()),
        &options(""),
    );
    assert_eq!(applied(&after_table).1.paragraphs[0].block, 2);
}

#[test]
fn live_session_keeps_its_formatting_refusals() {
    let run = |props: &str, text: &str| {
        format!(r#"<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let original = docx(&format!(
        "<w:p>{}{}</w:p>",
        run("", "plain "),
        run("", "word")
    ));
    let bold_only = docx(&format!(
        "<w:p>{}{}</w:p>",
        run("", "plain "),
        run("<w:b/>", "word")
    ));
    let (_, outcome) = compare(&original, &bold_only, &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::FormattingChange]
    );
    let bold_and_longer = docx(&format!(
        "<w:p>{}{}</w:p>",
        run("", "plain "),
        run("<w:b/>", "words")
    ));
    let (_, outcome) = compare(&original, &bold_and_longer, &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::FormattingChange]
    );
    let restyled = docx(&format!(
        r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr>{}{}</w:p>"#,
        run("", "plain "),
        run("", "words")
    ));
    let (_, outcome) = compare(&original, &restyled, &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::FormattingChange]
    );
    let mut styles = parts(&format!(
        "<w:p>{}{}</w:p>",
        run("", "plain "),
        run("", "word")
    ));
    styles.insert(
        "word/styles.xml".to_owned(),
        String::from_utf8(styles["word/styles.xml"].clone())
            .unwrap()
            .replace("<w:keepNext/>", "<w:keepLines/>")
            .into_bytes(),
    );
    let (_, outcome) = compare(&original, &zip(&styles), &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::FormattingChange]
    );
    let unsupported = docx(&format!(
        "<w:p>{}{}</w:p>",
        run("", "plain "),
        run(r#"<w:lang w:val="de-DE"/>"#, "Wort")
    ));
    let (_, outcome) = compare(&original, &unsupported, &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::UnsupportedFormatting]
    );
}

#[test]
fn inserted_runs_carry_revised_formatting_and_deleted_runs_keep_theirs() {
    let run = |props: &str, text: &str| {
        format!(r#"<w:r><w:rPr>{props}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#)
    };
    let original = docx(&format!(
        "<w:p>{}{}</w:p>",
        run("", "Keep "),
        run("<w:i/>", "old")
    ));
    let revised = docx(&format!(
        "<w:p>{}{}{}</w:p>",
        run("", "Keep "),
        run("<w:b/>", "new"),
        run(r#"<w:color w:val="FF0000"/>"#, " hue")
    ));
    let (doc, outcome) = compare(&original, &revised, &options(""));
    assert_eq!(applied(&outcome).0.len(), 1);
    let txn = doc.yrs_doc().transact();
    let story = crate::story_ref(&txn, BODY).unwrap();
    let styled: Vec<(String, bool, bool, bool, bool)> = crate::ops::snapshot(&story, &txn)
        .into_iter()
        .filter_map(|chunk| match &chunk.kind {
            ChunkKind::Text(text) => Some((
                text.clone(),
                chunk.attr_active(INS),
                chunk.attr_active(DEL),
                chunk.attr_active("bold"),
                chunk.attr_active("italic"),
            )),
            _ => None,
        })
        .collect();
    assert_eq!(
        styled,
        vec![
            ("Keep ".to_owned(), false, false, false, false),
            ("old".to_owned(), false, true, false, true),
            ("new".to_owned(), true, false, true, false),
            (" hue".to_owned(), true, false, false, false),
        ]
    );
}

#[test]
fn compare_keeps_complex_script_bold_on_retained_text() {
    let input = |prefix| {
        docx(&format!(
            r#"<w:p><w:r><w:t xml:space="preserve">{prefix}</w:t></w:r><w:r><w:rPr><w:bCs/></w:rPr><w:t>AB</w:t></w:r><w:r><w:t>C</w:t></w:r></w:p>"#
        ))
    };
    let original = input("X ");
    let revised = input("X AB ");
    let resolved = options(r#","granularity":"word""#);
    let (doc, outcome) = compare(&original, &revised, &resolved);
    let CompareOutcome::Applied(applied) = outcome else {
        panic!("expected a comparison with changes");
    };
    let manifest = &applied.manifest;
    doc.retain_source_docx(original.as_slice());
    let projection_input = serde_json::from_value(json!({
        "rootStories": [BODY],
        "revisionIds": manifest.revision_ids,
    }))
    .unwrap();
    let projection = doc.project_document(&projection_input).unwrap();
    let request = json!({
        "determinism": {"seed": manifest.seed, "now": manifest.now},
        "document": {"content": projection.document.package.document.content},
        "options": {"updateModifiedDate": false},
        "selective": {"sourceParagraphs": {
            "partSha256": manifest.part_sha256,
            "paragraphs": manifest.paragraphs,
        }},
    });
    let saved = docx_parse::write_docx_s13_json(&request.to_string(), &original).unwrap();
    let session_result = applied
        .finish(&saved, &resolved.limits)
        .unwrap()
        .into_result(&original, Some(saved));

    let mut typed = CompareOptions::new(AUTHOR, DATE);
    typed.granularity = Granularity::Word;
    let native_result = compare_docx(&original, &revised, &typed).unwrap();
    for result in [session_result, native_result] {
        let CompareResult::Compared { docx, .. } = result else {
            panic!("comparison refused: {result:?}");
        };
        let parts = unzip(&docx);
        let xml = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
        let paragraph = &xml[docx_parse::element_span(xml, &[0, 0]).unwrap()];
        assert_eq!(paragraph.matches("<w:bCs/>").count(), 1, "{paragraph}");
        assert!(
            paragraph
                .split("</w:r>")
                .any(|run| run.contains("<w:bCs/>") && run.contains(">AB</w:t>")),
            "{paragraph}"
        );
    }
}

#[test]
fn fields_hyperlinks_and_objects_block_edits_to_their_paragraphs() {
    let link = |text: &str| {
        format!(
            r#"<w:p><w:r><w:t xml:space="preserve">See </w:t></w:r><w:hyperlink r:id="rIdLink"><w:r><w:t>{text}</w:t></w:r></w:hyperlink></w:p>"#
        )
    };
    let original = docx(&[link("site"), p("Plain")].concat());
    let (_, kept) = compare(
        &original,
        &docx(&[link("site"), p("Plain edit")].concat()),
        &options(""),
    );
    assert_eq!(applied(&kept).0.len(), 1);
    let (_, edited) = compare(
        &original,
        &docx(&[link("page"), p("Plain")].concat()),
        &options(""),
    );
    assert_eq!(
        refused(&edited),
        vec![CompareDiagnosticCode::UnsupportedContent]
    );
    let field = |instruction| format!("<w:p>{}</w:p>", complex_field(instruction));
    let (_, outcome) = compare(
        &docx(&field("PAGE")),
        &docx(&field("NUMPAGES")),
        &options(""),
    );
    assert_eq!(refused(&outcome), vec![CompareDiagnosticCode::FieldChange]);
}

#[test]
fn moves_and_unresolved_correspondence_are_diagnosed() {
    let original = docx(&[p("Alpha clause"), p("Beta clause"), p("Gamma clause")].concat());
    let (_, moved) = compare(
        &original,
        &docx(&[p("Beta clause"), p("Alpha clause"), p("Gamma clause")].concat()),
        &options(""),
    );
    assert_eq!(refused(&moved), vec![CompareDiagnosticCode::ParagraphMove]);
    let (_, ambiguous) = compare(
        &docx(&[p("Start"), p("red green"), p("blue yellow"), p("End")].concat()),
        &docx(&[p("Start"), p("one two"), p("three four"), p("End")].concat()),
        &options(""),
    );
    assert_eq!(
        refused(&ambiguous),
        vec![CompareDiagnosticCode::AmbiguousAlignment]
    );
}

#[test]
fn parts_outside_the_body_are_diagnosed() {
    let original = parts(&p("Body"));
    let mut header = original.clone();
    header.insert(
        "word/header1.xml".to_owned(),
        format!(r#"<w:hdr {}>{}</w:hdr>"#, ns(), p("New header")).into_bytes(),
    );
    let mut custom = original.clone();
    custom.insert("customXml/item1.xml".to_owned(), b"<root/>".to_vec());
    let mut section = original.clone();
    section.insert(
        "word/document.xml".to_owned(),
        String::from_utf8(section["word/document.xml"].clone())
            .unwrap()
            .replace(
                "<w:sectPr>",
                r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>"#,
            )
            .into_bytes(),
    );
    for (revised, code) in [
        (header, CompareDiagnosticCode::OutOfScopeChange),
        (custom, CompareDiagnosticCode::OpaquePartChange),
        (section, CompareDiagnosticCode::StructureChange),
    ] {
        let (_, outcome) = compare(&zip(&original), &zip(&revised), &options(""));
        assert_eq!(refused(&outcome), vec![code]);
    }
}

#[test]
fn comparison_keeps_revised_source_characters() {
    let original = docx(&p("ab"));
    let revised = docx(&p("a\u{1}b"));
    let (doc, outcome) = compare(&original, &revised, &options(r#","granularity":"char""#));
    let (changes, _) = applied(&outcome);
    assert_eq!(changes[0].revised.text, "\u{1}");
    assert_eq!(texts(&doc, EditTextView::Accepted), ["a\u{1}b"]);
}

#[test]
fn unicode_text_keeps_exact_spelling_and_offsets() {
    let cases = [
        ("Hi \u{1F600} there", "Hi \u{1F601} there"),
        ("cafe\u{0301} au lait", "caf\u{00e9} au lait"),
        (
            "\u{4F60}\u{597D}\u{4E16}\u{754C}",
            "\u{4F60}\u{597D}\u{670B}\u{53CB}",
        ),
        (
            "\u{05E9}\u{05DC}\u{05D5}\u{05DD} world",
            "\u{05E9}\u{05DC}\u{05D5}\u{05DD} there",
        ),
        ("a\u{1F468}\u{200D}\u{1F469}\u{200D}\u{1F467}b", "ab"),
    ];
    for granularity in ["word", "char"] {
        for (before, after) in cases {
            let (doc, outcome) = compare(
                &docx(&p(before)),
                &docx(&p(after)),
                &options(&format!(r#","granularity":"{granularity}""#)),
            );
            let (changes, _) = applied(&outcome);
            for change in changes {
                assert_eq!(
                    text::slice(before, change.original.start..change.original.end),
                    change.original.text
                );
                assert_eq!(
                    text::slice(after, change.revised.start..change.revised.end),
                    change.revised.text
                );
            }
            assert_eq!(texts(&doc, EditTextView::Accepted), [after]);
            assert_eq!(texts(&doc, EditTextView::Original), [before]);
        }
    }
    let special = |tail: &str| {
        format!(
            r#"<w:p><w:r><w:t>co</w:t><w:softHyphen/><w:t>op</w:t><w:tab/><w:t>x</w:t><w:noBreakHyphen/><w:t>{tail}</w:t></w:r></w:p>"#
        )
    };
    let (doc, outcome) = compare(&docx(&special("y")), &docx(&special("z")), &options(""));
    assert_eq!(applied(&outcome).0.len(), 1);
    assert_eq!(
        texts(&doc, EditTextView::Accepted),
        ["co\u{00ad}op\tx\u{2011}z"]
    );
}

#[test]
fn line_breaks_are_kept_but_not_inserted() {
    let broken =
        |tail: &str| format!(r#"<w:p><w:r><w:t>one</w:t><w:br/><w:t>{tail}</w:t></w:r></w:p>"#);
    let (doc, outcome) = compare(&docx(&broken("two")), &docx(&broken("three")), &options(""));
    assert_eq!(applied(&outcome).0[0].original.text, "two");
    assert_eq!(texts(&doc, EditTextView::Accepted), ["one\u{FFFC}three"]);
    let (_, outcome) = compare(&docx(&p("one two")), &docx(&broken("two")), &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::UnsupportedContent]
    );
}

#[test]
fn compare_rejects_nonempty_session_before_input_size_check() {
    let doc = EditingDoc::new(9);
    doc.create_story(BODY, "Existing text", "Normal", "left")
        .unwrap();
    let outcome = compare_into(
        &doc,
        &UndoSession::new(),
        b"large",
        b"large",
        &options(r#","limits":{"maxInputBytes":4}"#),
    );
    assert_eq!(
        outcome.err(),
        Some(EditError::InvalidUpdate(
            "a comparison needs a session that holds no document".to_owned()
        ))
    );
}

#[test]
#[cfg(not(target_arch = "wasm32"))]
fn native_input_sizes_are_checked_before_package_inspection() {
    use crate::session::{EditSessionCore, Host};

    let mut typed = CompareOptions::new(AUTHOR, DATE);
    typed.limits.max_input_bytes = 4;
    let bridge =
        r#"{"author":"Reviewer","date":"2024-01-31T09:30:00Z","limits":{"maxInputBytes":4}}"#;
    let session = EditSessionCore::new(1, Host::deterministic());
    let small: &[u8] = b"bad";
    let large: &[u8] = b"large";
    for (original, revised, name) in [(large, small, "original"), (small, large, "revised")] {
        let diagnostics = vec![CompareDiagnostic {
            code: CompareDiagnosticCode::LimitExceeded,
            severity: Severity::Error,
            message: format!("the {name} document has 5 bytes, more than maxInputBytes (4)"),
            locations: Vec::new(),
        }];
        assert_eq!(
            compare_docx(original, revised, &typed).unwrap(),
            CompareResult::Refused {
                diagnostics: diagnostics.clone()
            }
        );
        let expected = serde_json::json!({"ok": false, "diagnostics": diagnostics});
        let (json, saved) = compare_docx_json(original, revised, bridge).unwrap();
        assert_eq!(saved, None);
        assert_eq!(
            serde_json::from_str::<serde_json::Value>(&json).unwrap(),
            expected
        );
        let json = session
            .compare_docx_json(original, revised, bridge)
            .unwrap();
        assert_eq!(
            serde_json::from_str::<serde_json::Value>(&json).unwrap(),
            expected
        );
    }
}

#[test]
fn limits_and_diagnostics_are_bounded() {
    let original = docx(&[p("a one"), p("b two")].concat());
    let revised = docx(&[p("a uno"), p("b dos")].concat());
    let (_, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxChanges":1}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    let (_, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxParagraphs":1}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    let (_, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxInputBytes":100}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    let (_, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxDiffCells":2}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    let many = docx(&[p("a"), p("b"), p("c"), p("d")].concat());
    let (_, outcome) = compare(
        &many,
        &docx(
            &[
                p("a"),
                p("new 1"),
                p("b"),
                p("new 2"),
                p("c"),
                p("new 3"),
                p("d"),
            ]
            .concat(),
        ),
        &options(r#","unsupported":"report","limits":{"maxDiagnostics":2}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![
            CompareDiagnosticCode::ParagraphInsertion,
            CompareDiagnosticCode::DiagnosticsTruncated
        ]
    );
    let settled = Settled::new(
        true,
        false,
        Vec::new(),
        vec![CompareDiagnostic {
            code: CompareDiagnosticCode::MetadataDifference,
            severity: Severity::Info,
            message: "x".repeat(64),
            locations: Vec::new(),
        }],
        32,
    )
    .unwrap();
    assert!(settled.json.contains("limit-exceeded") && settled.json.contains("\"ok\":false"));
    assert!(matches!(
        settled.into_result(&[], None),
        CompareResult::Refused { diagnostics } if diagnostics[0].code == CompareDiagnosticCode::LimitExceeded
    ));
}

#[test]
fn options_are_refused_as_diagnostics_and_malformed_ones_throw() {
    let refusal = |json: &str| parse_options(json).unwrap().unwrap_err().code;
    assert_eq!(
        refusal(r#"{"author":" ","date":"2024-01-01T00:00:00Z"}"#),
        CompareDiagnosticCode::InvalidOptions
    );
    assert_eq!(
        refusal(r#"{"author":"A","date":"2024-01-01T00:00:00"}"#),
        CompareDiagnosticCode::InvalidOptions
    );
    assert_eq!(
        refusal(r#"{"author":"A","date":"2024-01-01T00:00:00Z","limits":{"maxChanges":1000}}"#),
        CompareDiagnosticCode::InvalidOptions
    );
    assert_eq!(
        refusal(r#"{"author":"A","date":"2024-01-01T00:00:00Z","limits":{"maxResultBytes":1023}}"#),
        CompareDiagnosticCode::InvalidOptions
    );
    assert!(parse_options(r#"{"author":"A"}"#).is_err());
    assert!(parse_options(r#"{"author":"A","date":"2024-01-01T00:00:00Z","extra":1}"#).is_err());
    let (_, outcome) = compare(b"not a zip", &docx(&p("x")), &options(""));
    assert_eq!(refused(&outcome), vec![CompareDiagnosticCode::InvalidDocx]);
}

#[test]
fn repeated_paragraph_ids_warn_and_changes_target_positions() {
    let with_id = |text: &str| p(text).replace("<w:p>", r#"<w:p w14:paraId="0000ABCD">"#);
    let (doc, outcome) = compare(
        &docx(&[with_id("First"), with_id("Second")].concat()),
        &docx(&[with_id("First"), with_id("Second edit")].concat()),
        &options(""),
    );
    let diagnostics = &applied_state(&outcome).diagnostics.items;
    assert_eq!(
        diagnostics[0].code,
        CompareDiagnosticCode::AmbiguousIdentity
    );
    assert_eq!(diagnostics[0].severity, Severity::Warning);
    assert_eq!(
        texts(&doc, EditTextView::Accepted),
        ["First", "Second edit"]
    );
}

#[test]
fn a_fresh_session_is_required() {
    let doc = EditingDoc::new(9);
    let bytes = docx(&p("x"));
    compare_into(&doc, &UndoSession::new(), &bytes, &bytes, &options("")).unwrap();
    assert!(compare_into(&doc, &UndoSession::new(), &bytes, &bytes, &options("")).is_err());
}

/// The original with each changed paragraph written as `redline` renders it.
fn saved(
    original: &BTreeMap<String, Vec<u8>>,
    outcome: &CompareOutcome,
    redline: impl Fn(&ComparedChange, RevisionNumbers) -> String,
    rest: impl Fn(&str) -> String,
) -> Vec<u8> {
    let CompareApplied {
        changes,
        postconditions,
        ..
    } = applied_state(outcome);
    let xml = String::from_utf8(original["word/document.xml"].clone()).unwrap();
    let mut patched = xml.clone();
    for paragraph in postconditions.paragraphs.iter().rev() {
        let span = docx_parse::element_span(&xml, &paragraph.path).unwrap();
        let full = texts_of(&xml, &paragraph.path);
        let mut content = String::new();
        let mut cursor = 0;
        for index in paragraph.changes.clone() {
            let change = &changes[index];
            content.push_str(&rest(text::slice(&full, cursor..change.original.start)));
            content.push_str(&redline(change, postconditions.change_ids[index]));
            cursor = change.original.end;
        }
        content.push_str(&rest(text::slice(&full, cursor..u32::MAX)));
        let fragment = &xml[span.clone()];
        let ppr = fragment
            .find("<w:pPr>")
            .zip(fragment.find("</w:pPr>"))
            .map_or("", |(start, end)| &fragment[start..end + "</w:pPr>".len()]);
        patched.replace_range(span, &format!("<w:p>{ppr}{content}</w:p>"));
    }
    let mut parts = original.clone();
    parts.insert("word/document.xml".to_owned(), patched.into_bytes());
    zip(&parts)
}

fn texts_of(xml: &str, path: &[u32]) -> String {
    let span = docx_parse::element_span(xml, path).unwrap();
    let fragment = &xml[span];
    fragment
        .split("<w:t")
        .skip(1)
        .map(|piece| {
            let start = piece.find('>').unwrap() + 1;
            let end = piece.find("</w:t>").unwrap();
            piece[start..end].to_owned()
        })
        .collect()
}

fn escape(text: &str) -> String {
    text.replace('&', "&amp;")
        .replace('<', "&lt;")
        .replace('>', "&gt;")
}

fn plain(text: &str) -> String {
    if text.is_empty() {
        String::new()
    } else {
        format!(
            r#"<w:r><w:t xml:space="preserve">{}</w:t></w:r>"#,
            escape(text)
        )
    }
}

fn faithful(change: &ComparedChange, ids: RevisionNumbers) -> String {
    let mut out = String::new();
    if let Some(id) = ids.deletion {
        out.push_str(&format!(
            r#"<w:del w:id="{id}" w:author="{}" w:date="{UTC}"><w:r><w:delText xml:space="preserve">{}</w:delText></w:r></w:del>"#,
            escape(AUTHOR),
            escape(&change.original.text)
        ));
    }
    if let Some(id) = ids.insertion {
        out.push_str(&format!(
            r#"<w:ins w:id="{id}" w:author="{}" w:date="{UTC}">{}</w:ins>"#,
            escape(AUTHOR),
            plain(&change.revised.text)
        ));
    }
    out
}

#[test]
fn saved_results_are_verified_against_both_inputs() {
    let body = [p("Alpha beta."), p("Unchanged."), p("Gamma delta.")].concat();
    let original = parts(&body);
    let revised = docx(&[p("Alpha gamma."), p("Unchanged."), p("Gamma delta!")].concat());
    let (_, outcome) = compare(&zip(&original), &revised, &options(""));
    let postconditions = &applied_state(&outcome).postconditions;
    let limits = options("").limits;
    let good = saved(&original, &outcome, faithful, plain);
    assert_eq!(
        verify_saved_comparison(&good, postconditions, &limits),
        Ok(())
    );

    let code = |bytes: &[u8]| {
        verify_saved_comparison(bytes, postconditions, &limits)
            .unwrap_err()
            .into_iter()
            .map(|diagnostic| diagnostic.code)
            .collect::<Vec<_>>()
    };
    let wrong_author = saved(
        &original,
        &outcome,
        |change, ids| faithful(change, ids).replace(&escape(AUTHOR), "Someone"),
        plain,
    );
    assert_eq!(
        code(&wrong_author),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    let wrong_id = saved(
        &original,
        &outcome,
        |change, ids| {
            faithful(
                change,
                RevisionNumbers {
                    deletion: ids.deletion.map(|id| id + 100),
                    ..ids
                },
            )
        },
        plain,
    );
    assert_eq!(
        code(&wrong_id),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    let bolded = saved(&original, &outcome, faithful, |text| {
        plain(text).replace("<w:r>", "<w:r><w:rPr><w:b/></w:rPr>")
    });
    assert_eq!(
        code(&bolded),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    let untracked = saved(
        &original,
        &outcome,
        |change, _| plain(&change.revised.text),
        plain,
    );
    assert_eq!(
        code(&untracked),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    let mut header = unzip(&good);
    header.insert("word/header1.xml".to_owned(), b"<w:hdr/>".to_vec());
    assert_eq!(
        code(&zip(&header)),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    let mut outside = unzip(&good);
    let document = String::from_utf8(outside["word/document.xml"].clone())
        .unwrap()
        .replace("Unchanged.", "Unchanged!");
    outside.insert("word/document.xml".to_owned(), document.into_bytes());
    assert_eq!(
        code(&zip(&outside)),
        vec![CompareDiagnosticCode::RoundtripMismatch]
    );
    assert_eq!(
        verify_saved_comparison(
            &good,
            postconditions,
            &CompareLimits {
                max_output_bytes: 10,
                ..limits
            }
        )
        .unwrap_err()[0]
            .code,
        CompareDiagnosticCode::LimitExceeded
    );
}

fn unzip(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    ooxml_opc::unzip_parts(bytes).unwrap().into_iter().collect()
}

#[test]
fn revision_ids_follow_the_original_annotation_ids() {
    let bookmarked = r#"<w:p><w:bookmarkStart w:id="41" w:name="kept"/><w:r><w:t>Anchor</w:t></w:r><w:bookmarkEnd w:id="41"/></w:p>"#;
    let foreign = r#"<w:p><w:r><w:t id="900">Other</w:t></w:r></w:p>"#;
    let (_, outcome) = compare(
        &docx(&[bookmarked.to_owned(), foreign.to_owned(), p("old words")].concat()),
        &docx(&[bookmarked.to_owned(), foreign.to_owned(), p("new words")].concat()),
        &options(""),
    );
    let ids: Vec<RevisionNumbers> = applied(&outcome).1.revision_ids.values().copied().collect();
    assert_eq!(
        ids,
        vec![RevisionNumbers {
            deletion: Some(42),
            insertion: Some(43)
        }]
    );
}

#[test]
fn the_native_save_writes_the_comparison_revision_ids() {
    let bookmarked = r#"<w:p><w:bookmarkStart w:id="41" w:name="kept"/><w:r><w:t>Anchor</w:t></w:r><w:bookmarkEnd w:id="41"/></w:p>"#;
    let original = docx(&[bookmarked.to_owned(), p("old words"), p("keep this")].concat());
    let revised = docx(&[bookmarked.to_owned(), p("new words"), p("keep that")].concat());
    let doc = EditingDoc::new(COMPARE_CLIENT_ID);
    let outcome = compare_into_with_save_seed(
        &doc,
        &UndoSession::new(),
        &original,
        &revised,
        &options(""),
        true,
    )
    .unwrap();
    let CompareOutcome::Applied(applied) = outcome else {
        panic!("expected changes");
    };
    let ids: Vec<RevisionNumbers> = applied.manifest.revision_ids.values().copied().collect();
    let bytes = save_applied(&doc, &applied, &CompareLimits::default()).unwrap();
    let xml = String::from_utf8(unzip(&bytes)["word/document.xml"].clone()).unwrap();
    let mut expected: Vec<u32> = ids
        .iter()
        .flat_map(|ids| [ids.deletion, ids.insertion])
        .flatten()
        .collect();
    expected.sort_unstable();
    let mut written: Vec<u32> = ["<w:ins ", "<w:del "]
        .iter()
        .flat_map(|open| xml.match_indices(open).map(|(at, _)| at))
        .map(|at| {
            let id = at + xml[at..].find(r#"w:id=""#).unwrap() + r#"w:id=""#.len();
            xml[id..id + xml[id..].find('"').unwrap()].parse().unwrap()
        })
        .collect();
    written.sort_unstable();
    assert_eq!(written, expected, "{xml}");
    assert_eq!(expected, vec![42, 43, 44, 45]);
    let limits = options("").limits;
    let result: serde_json::Value =
        serde_json::from_str(&applied.finish(&bytes, &limits).unwrap().json).unwrap();
    assert_eq!(result["ok"], true, "{result}");

    let ctx = EditCtx::local(AUTHOR, UTC);
    for id in written {
        let id = id.to_string();
        let target = ChangeTarget::Revision(id.clone());
        let error = OpError::UnknownChange(id);
        assert_eq!(doc.accept_change(&ctx, &target).unwrap_err(), error);
        assert_eq!(doc.reject_change(&ctx, &target).unwrap_err(), error);
    }
}

#[test]
fn a_late_batch_refusal_applies_nothing() {
    let opaque = r#"<bofx:block xmlns:bofx="urn:fidelity" bofx:value="kept"/>"#;
    let table = format!(
        r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        p("Cell")
    );
    let last = p("Last").replace("<w:p>", r#"<w:p w14:paraId="0000AAAA">"#);
    let body = |text: &str| [p(text), opaque.to_owned(), table.clone(), last.clone()].concat();
    let (doc, outcome) = compare(&docx(&body("Before")), &docx(&body("After")), &options(""));
    assert_eq!(refused(&outcome), vec![CompareDiagnosticCode::BatchRefused]);
    assert_eq!(texts(&doc, EditTextView::Accepted), ["Before", "Last"]);
    assert!(stamps(&doc).is_empty());
}

#[test]
fn wrapper_and_body_level_changes_are_structure_changes() {
    let wrapped = |element: &str, text: &str| {
        format!(
            r#"<w:customXml w:element="{element}">{}</w:customXml>"#,
            p(text)
        )
    };
    let original = docx(&[wrapped("clause", "Same"), p("Other")].concat());
    for revised in [
        [wrapped("term", "Same"), p("Other")].concat(),
        [p("Same"), p("Other")].concat(),
        [
            wrapped("clause", "Same"),
            r#"<w:bookmarkStart w:id="5" w:name="mark"/><w:bookmarkEnd w:id="5"/>"#.to_owned(),
            p("Other"),
        ]
        .concat(),
    ] {
        let (_, outcome) = compare(&original, &docx(&revised), &options(""));
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::StructureChange]
        );
    }
    let (doc, outcome) = compare(
        &original,
        &docx(&[wrapped("clause", "Same edited"), p("Other")].concat()),
        &options(""),
    );
    assert_eq!(applied(&outcome).1.paragraphs[0].path, vec![0, 0, 0]);
    assert_eq!(
        texts(&doc, EditTextView::Accepted),
        ["Same edited", "Other"]
    );
}

#[test]
fn paragraph_counts_do_not_hide_frame_changes() {
    let sized = |body: &str, width: u32| {
        let mut input = parts(body);
        replace_xml(
            &mut input,
            "word/document.xml",
            "</w:sectPr>",
            &format!(r#"<w:pgSz w:w="{width}" w:h="15840"/></w:sectPr>"#),
        );
        zip(&input)
    };
    let wrapped = |body: &str| format!(r#"<w:customXml w:element="clause">{body}</w:customXml>"#);
    let end = p("End");
    let added = format!("{}{end}", p("Added"));
    let base = sized(&end, 12240);
    let opts = CompareOptions::new(AUTHOR, DATE);
    for changed in [sized(&added, 11906), sized(&wrapped(&added), 12240)] {
        for (from, to, code) in [
            (&base, &changed, CompareDiagnosticCode::ParagraphInsertion),
            (&changed, &base, CompareDiagnosticCode::ParagraphDeletion),
        ] {
            let (_, live) = compare(from, to, &options(""));
            assert_eq!(refused(&live), [code]);
            assert!(matches!(live, CompareOutcome::Refused(d) if !d.needs_composer));
            let result = compare_docx(from, to, &opts).unwrap();
            assert!(matches!(
                result, CompareResult::Refused { diagnostics }
                    if diagnostics[0].code == CompareDiagnosticCode::StructureChange
                        && diagnostics[0].message.contains("around its body blocks")
            ));
        }
    }
    let a = docx(&wrapped(&end));
    let b = docx(&wrapped(&added));
    for (from, to) in [(&a, &b), (&b, &a)] {
        let (_, live) = compare(from, to, &options(""));
        assert!(matches!(live, CompareOutcome::Refused(d) if d.needs_composer));
        let (_, changes, _) = checked_redline(from, to, &opts);
        assert_eq!(changes.len(), 1);
        assert_eq!(changes[0].original.path, [0, 0, 0]);
        assert_eq!(changes[0].revised.path, [0, 0, 0]);
    }
}

#[test]
fn formatting_the_save_path_cannot_keep_is_refused() {
    let shaded = |fill: &str, text: &str| {
        format!(
            r#"<w:p><w:r><w:t xml:space="preserve">Keep </w:t></w:r><w:r><w:rPr><w:shd {fill}/></w:rPr><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let pattern = r#"w:val="pct20" w:color="auto" w:fill="FFFF00""#;
    let (_, outcome) = compare(
        &docx(&shaded(pattern, "old")),
        &docx(&shaded(pattern, "new")),
        &options(""),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::UnsupportedFormatting]
    );
    let fill = r#"w:val="clear" w:color="auto" w:fill="FFFF00""#;
    let (_, outcome) = compare(
        &docx(&shaded(fill, "old")),
        &docx(&shaded(fill, "new")),
        &options(""),
    );
    applied(&outcome);
    let hinted = |text: &str| {
        format!(
            r#"<w:p><w:r><w:rPr><w:rFonts w:hint="eastAsia" w:ascii="Arial"/></w:rPr><w:t>{text}</w:t></w:r></w:p>"#
        )
    };
    let (_, outcome) = compare(&docx(&hinted("a b")), &docx(&hinted("a c")), &options(""));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::UnsupportedFormatting]
    );
}

#[test]
fn retained_characters_are_checked_in_every_granularity() {
    let original = docx(&p("the cat sat"));
    let revised = docx(&format!(
        r#"<w:p>{}<w:r><w:rPr><w:b/></w:rPr><w:t>car</w:t></w:r>{}</w:p>"#,
        r#"<w:r><w:t xml:space="preserve">the </w:t></w:r>"#,
        r#"<w:r><w:t xml:space="preserve"> sat</w:t></w:r>"#
    ));
    for granularity in ["word", "char"] {
        let (_, outcome) = compare(
            &original,
            &revised,
            &options(&format!(r#","granularity":"{granularity}""#)),
        );
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::FormattingChange],
            "{granularity}"
        );
        let mut settings = CompareOptions::new(AUTHOR, DATE);
        let word = granularity == "word";
        if !word {
            settings.granularity = Granularity::Char;
        }
        let (bytes, changes, diagnostics) = composed(&original, &revised, &settings);
        assert_eq!(changes.len(), 1);
        assert_eq!(changes[0].original.text, if word { "cat" } else { "t" });
        assert_eq!(changes[0].revised.text, if word { "car" } else { "r" });
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(diagnostics[0].locations[0].start, Some(4));
        assert_eq!(diagnostics[0].locations[0].end, Some(6));
        let xml = String::from_utf8(unzip(&bytes)["word/document.xml"].clone()).unwrap();
        assert_eq!(xml.contains("<w:rPrChange"), !word);
        assert!(xml.find("<w:del ").unwrap() < xml.find("<w:ins ").unwrap());
        settings.limits.max_changes = 1;
        assert!(matches!(
            compare_docx(&original, &revised, &settings).unwrap(),
            CompareResult::Refused { diagnostics }
                if diagnostics[0].code == CompareDiagnosticCode::LimitExceeded
        ));
    }
}

fn composed(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> (Vec<u8>, Vec<ComparedChange>, Vec<CompareDiagnostic>) {
    let (docx, changes, diagnostics) = checked_redline(original, revised, options);
    assert!(changes.iter().all(|c| c.original.text != c.revised.text));
    for diagnostic in &diagnostics {
        assert_eq!(diagnostic.code, CompareDiagnosticCode::FormattingChange);
        assert_eq!(diagnostic.severity, Severity::Info);
        assert_eq!(diagnostic.locations[0].input, CompareInput::Original);
        assert_eq!(diagnostic.locations[1].input, CompareInput::Revised);
    }
    (docx, changes, diagnostics)
}

fn checked_redline(
    original: &[u8],
    revised: &[u8],
    options: &CompareOptions,
) -> (Vec<u8>, Vec<ComparedChange>, Vec<CompareDiagnostic>) {
    let result = compare_docx(original, revised, options).unwrap();
    let CompareResult::Compared {
        docx,
        changes,
        diagnostics,
    } = result
    else {
        panic!("refused: {result:?}");
    };
    let main = "word/document.xml";
    let (mut output, mut before, after) = (unzip(&docx), unzip(original), unzip(revised));
    assert!(resolve::matches(
        &output[main],
        &before[main],
        &after[main],
        main
    ));
    output.remove(main);
    before.remove(main);
    assert_eq!(output, before);
    let read = |doc: &EditingDoc| {
        let txn = doc.yrs_doc().transact();
        let view = StoryView::build(doc, &txn, BODY, EditTextView::Accepted).unwrap();
        drop(txn);
        view.paragraphs
            .iter()
            .map(|p| {
                let attrs = text::unit_attrs(doc, BODY, p);
                (
                    p.text.clone(),
                    p.atoms.clone(),
                    attrs,
                    verify::frame(doc, p, None),
                )
            })
            .collect::<Vec<_>>()
    };
    for (accept, input) in [(true, revised), (false, original)] {
        let doc = EditingDoc::new(9);
        let expected = EditingDoc::new(10);
        crate::seed::seed_from_docx(&doc, &docx).unwrap();
        crate::seed::seed_from_docx(&expected, input).unwrap();
        let revisions = doc.list_changes(BODY).unwrap();
        assert!(!revisions.is_empty());
        let ctx = EditCtx::local(options.author.trim(), UTC);
        for revision in revisions {
            assert_eq!(revision.author, options.author.trim());
            assert_eq!(revision.date, UTC);
            let target = ChangeTarget::Revision(revision.revision_id);
            if accept {
                doc.accept_change(&ctx, &target).unwrap();
            } else {
                doc.reject_change(&ctx, &target).unwrap();
            }
        }
        assert!(doc.list_changes(BODY).unwrap().is_empty());
        assert_eq!(read(&doc), read(&expected));
    }
    (docx, changes, diagnostics)
}

#[test]
fn whole_paragraphs_anchor_to_the_next_kept_paragraph() {
    let base = docx(&[p("One"), p("Two"), p("End")].concat());
    let more = docx(&format!(
        "<w:p/>{}{}{}{}<w:p></w:p>{}{}",
        p("A😀"),
        p("One"),
        p("B"),
        p("C"),
        p("Two"),
        p("End")
    ));
    let settings = CompareOptions::new(AUTHOR, DATE);
    for (from, to, kind, code) in [
        (
            &base,
            &more,
            ChangeKind::Insertion,
            CompareDiagnosticCode::ParagraphInsertion,
        ),
        (
            &more,
            &base,
            ChangeKind::Deletion,
            CompareDiagnosticCode::ParagraphDeletion,
        ),
    ] {
        let (saved, changes, diagnostics) = checked_redline(from, to, &settings);
        assert_eq!(changes.len(), 5);
        assert_eq!(diagnostics.len(), 5);
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        let name = if kind == ChangeKind::Insertion {
            "ins"
        } else {
            "del"
        };
        let ids = xml
            .split("w:id=\"")
            .skip(1)
            .map(|s| s.split('"').next().unwrap().parse::<u32>().unwrap())
            .collect::<Vec<_>>();
        assert_eq!(ids, [1, 2, 3, 4, 5, 6, 7, 8]);
        assert_eq!(xml.matches(&format!("</w:{name}>")).count(), 3);
        for pos in [0, 5] {
            let span = docx_parse::element_span(&xml, &[0, pos]).unwrap();
            assert!(xml[span].ends_with("</w:rPr></w:pPr></w:p>"));
        }
        for (index, (position, anchor, text)) in [
            (0, 0, ""),
            (1, 0, "A😀"),
            (3, 1, "B"),
            (4, 1, "C"),
            (5, 1, ""),
        ]
        .into_iter()
        .enumerate()
        {
            let change = &changes[index];
            assert_eq!(change.id, format!("change-{index}"));
            assert_eq!(change.kind, kind);
            let (full, empty) = if kind == ChangeKind::Insertion {
                (&change.revised, &change.original)
            } else {
                (&change.original, &change.revised)
            };
            assert_eq!(full.path, [0, position]);
            assert_eq!(full.text, text);
            assert_eq!(
                (full.start, full.end),
                (0, text.encode_utf16().count() as u32)
            );
            assert_eq!(empty.path, [0, anchor]);
            assert_eq!((empty.start, empty.end, empty.text.as_str()), (0, 0, ""));
            let diagnostic = &diagnostics[index];
            assert_eq!(
                (diagnostic.code, diagnostic.severity),
                (code, Severity::Info)
            );
            assert_eq!(diagnostic.locations.len(), 2);
            for (location, span) in diagnostic
                .locations
                .iter()
                .zip([&change.original, &change.revised])
            {
                assert_eq!(location.path.as_ref(), Some(&span.path));
                assert_eq!(
                    (location.start, location.end),
                    (Some(span.start), Some(span.end))
                );
            }
        }
    }
}

#[test]
fn empty_runs_still_need_a_content_revision() {
    let a = docx(&p("End"));
    let b = docx(&format!("<w:p><w:r/></w:p>{}", p("End")));
    let opts = CompareOptions::new(AUTHOR, DATE);
    let part = "word/document.xml";
    for (from, to) in [(&a, &b), (&b, &a)] {
        let (saved, _, _) = checked_redline(from, to, &opts);
        let xml = String::from_utf8(unzip(&saved)[part].clone()).unwrap();
        let wrapper = docx_parse::element_span(&xml, &[0, 0, 1]).unwrap();
        assert!(xml[wrapper.clone()].contains("w:id=\"2\""));
        for replacement in ["", "<w:r/>"] {
            let mut damaged = xml.clone();
            damaged.replace_range(wrapper.clone(), replacement);
            assert!(!resolve::matches(
                damaged.as_bytes(),
                &unzip(from)[part],
                &unzip(to)[part],
                part
            ));
        }
    }
}

#[test]
fn paragraph_replacements_keep_mark_formatting_and_source_spelling() {
    let opts = CompareOptions::new(AUTHOR, DATE);
    let tail = p("End");
    let a = docx(&format!(
        "<w:p w14:paraId='0000AAAA'><w:pPr><w:rPr><w:b/></w:rPr></w:pPr>\
         <w:r w:rsidR='11111111'><w:t xml:space='preserve'>A&#38;B</w:t><w:t/></w:r></w:p>{tail}"
    ));
    let b = docx(&format!(
        r#"<w:p xmlns:mc="{}" w14:paraId="0000AAAA" w14:textId="0000BBBB" mc:Ignorable="w14"><w:pPr><w:rPr><w:i/></w:rPr></w:pPr><w:r w:rsidR="22222222"><w:t>A&amp;B</w:t></w:r></w:p>{tail}"#,
        docx_parse::namespaces::MC
    ));
    let (saved, changes, _) = checked_redline(&a, &b, &opts);
    assert_eq!(changes[0].revised.path, [0, 1]);
    assert_eq!(changes[1].original.path, [0, 1]);
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(xml.matches("paraId=").count(), 1);
    assert!(!xml.contains("textId=") && !xml.contains("22222222") && !xml.contains("Ignorable"));
    assert!(xml.contains(
        "<w:r w:rsidR='11111111'><w:delText xml:space='preserve'>A&#38;B</w:delText><w:delText/>"
    ));
    assert!(xml.contains("<w:pPr><w:rPr><w:del "));
    assert!(xml.contains("<w:pPr><w:rPr><w:ins "));
    for props in [
        r#"<w:pStyle w:val="Heading1"/>"#,
        r#"<w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr>"#,
        r#"<w:spacing w:after="120"/>"#,
        "<w:bidi/>",
        "<w:rPr/>",
    ] {
        let changed = format!("<w:p><w:pPr>{props}</w:pPr>{}</w:p>", plain("Same"));
        let a = docx(&format!("{}{tail}", p("Same")));
        let b = docx(&format!("{changed}{tail}"));
        for (from, to) in [(&a, &b), (&b, &a)] {
            let (_, changes, diagnostics) = checked_redline(from, to, &opts);
            assert_eq!(changes.len(), 2);
            assert_eq!(changes[0].kind, ChangeKind::Deletion);
            assert_eq!(changes[1].kind, ChangeKind::Insertion);
            assert_eq!(diagnostics.len(), 2);
        }
    }
}

#[test]
fn uneditable_runs_and_line_breaks_use_whole_paragraphs() {
    let a = docx(&format!("{}{}", p("Text"), p("End")));
    for run in [
        formatted("Text", r#"<w:bdr w:val="single"/>"#),
        formatted("New", r#"<w:b w:val="0"/>"#),
        "<w:r><w:t>Text</w:t><w:br/><w:tab/><w:softHyphen/><w:noBreakHyphen/></w:r>".into(),
    ] {
        let b = docx(&format!("<w:p>{run}</w:p>{}", p("End")));
        for (from, to) in [(&a, &b), (&b, &a)] {
            let (_, live) = compare(from, to, &options(""));
            assert!(matches!(live, CompareOutcome::Refused(d) if d.needs_composer));
            let (_, changes, _) = checked_redline(from, to, &CompareOptions::new(AUTHOR, DATE));
            assert_eq!(changes.len(), 2);
        }
    }
}

#[test]
fn moves_ambiguous_gaps_and_large_gaps_are_in_document_order() {
    let opts = CompareOptions::new(AUTHOR, DATE);
    let body = |items: &[&str]| docx(&items.iter().map(|s| p(s)).collect::<String>());
    let a = body(&["A", "B", "End"]);
    let b = body(&["B", "A", "End"]);
    let (_, changes, _) = checked_redline(&a, &b, &opts);
    assert_eq!(changes.len(), 2);
    assert_eq!(changes[0].original.text, "A");
    assert_eq!(changes[1].revised.text, "A");
    let b = body(&["C", "D", "End"]);
    let (_, changes, _) = checked_redline(&a, &b, &opts);
    assert_eq!(
        changes.iter().map(|c| c.kind).collect::<Vec<_>>(),
        [
            ChangeKind::Deletion,
            ChangeKind::Deletion,
            ChangeKind::Insertion,
            ChangeKind::Insertion
        ]
    );
    let gap = |prefix| {
        let mut body = (0..65)
            .map(|i| p(&format!("{prefix} {i}")))
            .collect::<String>();
        body.push_str(&p("End"));
        docx(&body)
    };
    let many = gap("Old");
    let (_, live) = compare(&many, &b, &options(""));
    assert_eq!(refused(&live), [CompareDiagnosticCode::LimitExceeded]);
    assert!(matches!(live, CompareOutcome::Refused(d) if d.needs_composer));
    let (_, changes, _) = checked_redline(&many, &b, &opts);
    assert_eq!(changes.len(), 67);
    assert!(matches!(
        compare_docx(&many, &gap("New"), &opts).unwrap(),
        CompareResult::Refused { diagnostics }
            if diagnostics[0].code == CompareDiagnosticCode::LimitExceeded
    ));
}

#[test]
fn segments_keep_their_final_mark_and_require_one_on_both_sides() {
    let table = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";
    let opts = CompareOptions::new(AUTHOR, DATE);
    let a = docx(&format!("{}{table}{}{}", p("One"), p("Old"), p("Two")));
    let b = docx(&format!("{}{}{table}{}", p("One"), p("Last"), p("Two")));
    let (saved, changes, _) = checked_redline(&a, &b, &opts);
    resolve_each_alone(&saved);
    assert_eq!(changes.len(), 2);
    assert_eq!(changes[0].kind, ChangeKind::Insertion);
    assert_eq!(changes[0].original.path, [0, 0]);
    assert_eq!((changes[0].original.start, changes[0].original.end), (3, 3));
    assert_eq!(changes[0].revised.text, "Last");
    assert_eq!(changes[1].kind, ChangeKind::Deletion);
    assert_eq!(changes[1].original.text, "Old");
    let (saved, _, _) = checked_redline(&b, &a, &opts);
    resolve_each_alone(&saved);
    let empty = docx(&format!("{table}{}{}", p("Old"), p("Two")));
    let different = docx(&format!(
        "{}<w:p><w:pPr><w:bidi/></w:pPr>{}</w:p>{table}{}{}",
        p("One"),
        plain("Last"),
        p("Old"),
        p("Two")
    ));
    for (from, to, code) in [
        (&empty, &a, CompareDiagnosticCode::ParagraphInsertion),
        (&a, &empty, CompareDiagnosticCode::ParagraphDeletion),
        (&a, &different, CompareDiagnosticCode::FormattingChange),
    ] {
        assert!(matches!(
            compare_docx(from, to, &opts).unwrap(),
            CompareResult::Refused { diagnostics } if diagnostics[0].code == code
        ));
    }
}

fn resolve_each_alone(saved: &[u8]) {
    let source = EditingDoc::new(1);
    crate::seed::seed_from_docx(&source, saved).unwrap();
    let changes = source.list_changes(BODY).unwrap();
    let ctx = EditCtx::local(AUTHOR, UTC);
    for change in &changes {
        for accept in [true, false] {
            let doc = EditingDoc::new(2);
            crate::seed::seed_from_docx(&doc, saved).unwrap();
            let target = ChangeTarget::Revision(change.revision_id.clone());
            if accept {
                doc.accept_change(&ctx, &target).unwrap();
            } else {
                doc.reject_change(&ctx, &target).unwrap();
            }
            let remaining = doc.list_changes(BODY).unwrap();
            assert_eq!(remaining.len(), changes.len() - 1);
            assert!(
                remaining
                    .iter()
                    .all(|c| c.revision_id != change.revision_id)
            );
        }
    }
}

#[test]
fn trailing_paragraphs_track_the_preceding_mark_and_anchor_at_the_end() {
    let opts = CompareOptions::new(AUTHOR, DATE);
    let anchor = p("C😀");
    let base = docx(&anchor);
    for tail in [vec!["D"], vec![""], vec!["D", "", "E😀"], vec!["", ""]] {
        let mut body = anchor.clone();
        for text in &tail {
            if text.is_empty() {
                body.push_str("<w:p/>");
            } else {
                body.push_str(&p(text));
            }
        }
        let more = docx(&body);
        for (from, to, kind, code, name) in [
            (
                &base,
                &more,
                ChangeKind::Insertion,
                CompareDiagnosticCode::ParagraphInsertion,
                "ins",
            ),
            (
                &more,
                &base,
                ChangeKind::Deletion,
                CompareDiagnosticCode::ParagraphDeletion,
                "del",
            ),
        ] {
            let (saved, changes, diagnostics) = checked_redline(from, to, &opts);
            resolve_each_alone(&saved);
            assert_eq!(changes.len(), tail.len());
            assert_eq!(diagnostics.len(), tail.len());
            let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
            let block = |i| &xml[docx_parse::element_span(&xml, &[0, i]).unwrap()];
            assert!(block(0).contains(&plain("C😀")));
            assert!(!block(tail.len() as u32).contains("<w:pPr>"));
            let mut id = 1usize;
            let mark = |i| &xml[docx_parse::element_span(&xml, &[0, i, 0, 0, 0]).unwrap()];
            assert!(mark(0).starts_with(&format!(r#"<w:{name} w:id="1""#)));
            for (i, &text) in tail.iter().enumerate() {
                let pos = i as u32 + 1;
                if i + 1 < tail.len() {
                    id += 1;
                    assert!(mark(pos).starts_with(&format!(r#"<w:{name} w:id="{id}""#)));
                }
                if !text.is_empty() {
                    id += 1;
                    assert!(block(pos).contains(&format!(r#"<w:{name} w:id="{id}""#)));
                }
                let change = &changes[i];
                assert_eq!(change.id, format!("change-{i}"));
                assert_eq!(change.kind, kind);
                let (full, empty) = if kind == ChangeKind::Insertion {
                    (&change.revised, &change.original)
                } else {
                    (&change.original, &change.revised)
                };
                assert_eq!(empty.path, [0, 0]);
                assert_eq!((empty.start, empty.end, empty.text.as_str()), (3, 3, ""));
                assert_eq!(full.path, [0, i as u32 + 1]);
                assert_eq!(full.text, text);
                assert_eq!(
                    (full.start, full.end),
                    (0, text.encode_utf16().count() as u32)
                );
                let diagnostic = &diagnostics[i];
                assert_eq!(
                    (diagnostic.code, diagnostic.severity),
                    (code, Severity::Info)
                );
                let action = if kind == ChangeKind::Insertion {
                    "inserted"
                } else {
                    "deleted"
                };
                assert_eq!(
                    diagnostic.message,
                    format!("a whole paragraph was {action}")
                );
                assert_eq!(diagnostic.locations.len(), 2);
                for (location, span) in diagnostic
                    .locations
                    .iter()
                    .zip([&change.original, &change.revised])
                {
                    assert_eq!(location.path.as_ref(), Some(&span.path));
                    assert_eq!(
                        (location.start, location.end),
                        (Some(span.start), Some(span.end))
                    );
                }
            }
            assert_eq!(xml.matches("w:id=").count(), id);
        }
    }
}

#[test]
fn trailing_marks_precede_text_and_run_edits_and_restore_the_final_properties() {
    let opts = CompareOptions::new(AUTHOR, DATE);
    let last = r#"<w:pPr><w:spacing w:after="120"/></w:pPr>"#;
    let short = docx(&format!("<w:p>{last}{}</w:p>", plain("Keep old")));
    let front = "<w:pPr><w:bidi/><w:rPr><w:i/></w:rPr></w:pPr>";
    let long = docx(&format!(
        "<w:p>{front}{}{}</w:p><w:p>{last}{}</w:p>",
        formatted("Keep", "<w:b/>"),
        plain(" new"),
        plain("Tail")
    ));
    for (from, to, before, after, code) in [
        (
            &short,
            &long,
            "old",
            "new",
            CompareDiagnosticCode::ParagraphInsertion,
        ),
        (
            &long,
            &short,
            "new",
            "old",
            CompareDiagnosticCode::ParagraphDeletion,
        ),
    ] {
        let (saved, changes, diagnostics) = checked_redline(from, to, &opts);
        resolve_each_alone(&saved);
        assert_eq!(changes.len(), 2);
        assert_eq!(changes[0].kind, ChangeKind::Replacement);
        assert_eq!(changes[0].original.text, before);
        assert_eq!(changes[0].revised.text, after);
        let (full, empty) = if code == CompareDiagnosticCode::ParagraphInsertion {
            (&changes[1].revised, &changes[1].original)
        } else {
            (&changes[1].original, &changes[1].revised)
        };
        assert_eq!(full.text, "Tail");
        assert_eq!((empty.start, empty.end), (8, 8));
        assert_eq!(diagnostics.len(), 3);
        let properties = &diagnostics[0];
        assert_eq!(properties.code, CompareDiagnosticCode::FormattingChange);
        assert_eq!(properties.severity, Severity::Info);
        assert_eq!(properties.message, "paragraph properties changed");
        assert_eq!(
            properties.locations,
            [CompareInput::Original, CompareInput::Revised].map(|input| location(
                input,
                Some("word/document.xml"),
                Some(vec![0, 0])
            ))
        );
        assert_eq!(diagnostics[1].code, CompareDiagnosticCode::FormattingChange);
        assert!(diagnostics[1].message.contains("w:b"));
        assert_eq!(diagnostics[2].code, code);
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        let ids: Vec<_> = xml
            .split("w:id=\"")
            .skip(1)
            .map(|s| s.split('"').next().unwrap())
            .collect();
        assert_eq!(ids, ["1", "2", "3", "4", "5"]);
        assert!(xml.contains(r#"<w:rPrChange w:id="2""#));
        let mark = docx_parse::element_span(&xml, &[0, 0, 0, 1, 0]).unwrap();
        assert!(xml[mark].contains(r#"w:id="1""#));
    }
}

#[test]
fn both_sides_unmatched_or_uneditable_front_keeps_the_final_pair() {
    let opts = CompareOptions::new(AUTHOR, DATE);
    let a = docx(&[p("Keep"), p("A"), p("B")].concat());
    let b = docx(&[p("Keep"), p("C"), p("D")].concat());
    let (_, changes, _) = checked_redline(&a, &b, &opts);
    assert_eq!(changes.len(), 3);
    assert_eq!(changes[0].original.text, "A");
    assert_eq!(changes[1].revised.text, "C");
    assert_eq!(changes[2].original.text, "B");
    assert_eq!(changes[2].revised.text, "D");
    let a = docx(&p("Keep"));
    for front in [
        formatted("Keep", r#"<w:bdr w:val="single"/>"#),
        format!(
            r#"<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>{}"#,
            plain("Keep")
        ),
    ] {
        let b = docx(&format!("<w:p>{front}</w:p>{}", p("Tail")));
        for (from, to) in [(&a, &b), (&b, &a)] {
            let (_, changes, _) = checked_redline(from, to, &opts);
            assert_eq!(changes.len(), 2);
            assert_eq!(changes[1].kind, ChangeKind::Replacement);
        }
    }
}

#[test]
fn paragraphs_with_other_ids_keep_the_ids_of_the_original() {
    let identified = |id: &str, text: &str| {
        format!(
            r#"<w:p w14:paraId="{id}" w14:textId="77777777">{}</w:p>"#,
            plain(text)
        )
    };
    let a = docx(&[identified("00000001", "One"), identified("00000002", "End")].concat());
    let b = docx(
        &[
            identified("00000011", "One"),
            identified("00000002", "New"),
            identified("00000012", "End"),
        ]
        .concat(),
    );
    let opts = CompareOptions::new(AUTHOR, DATE);
    for (from, to, kept) in [
        (&a, &b, ["00000001", "00000002"]),
        (&b, &a, ["00000011", "00000012"]),
    ] {
        let (saved, changes, _) = checked_redline(from, to, &opts);
        assert_eq!(changes.len(), 1);
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        for id in kept {
            assert_eq!(xml.matches(&format!(r#"paraId="{id}""#)).count(), 1);
        }
    }
}

#[test]
fn an_appended_paragraph_leaves_the_id_with_the_text_in_front() {
    let identified = |ids: &str, text: &str| format!("<w:p {ids}>{}</w:p>", plain(text));
    let one = identified(r#"w14:paraId="00000001""#, "One");
    let end = identified(r#"w14:paraId="00000002""#, "End");
    let tail = identified(
        r#"w14:paraId="00000003" w:paraId="00000004" w:textId="00000005""#,
        "Tail",
    );
    let a = docx(&[one.clone(), end.clone()].concat());
    let b = docx(&[one, end, tail].concat());
    let (saved, changes, _) = checked_redline(&a, &b, &CompareOptions::new(AUTHOR, DATE));
    assert_eq!(changes.len(), 1);
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(xml.matches("paraId=").count(), 2, "{xml}");
    assert!(!xml.contains("textId="), "{xml}");
    let span = docx_parse::element_span(&xml, &[0, 1]).unwrap();
    assert!(xml[span.clone()].contains(r#"paraId="00000002""#) && xml[span].contains("End"));
}

#[test]
fn both_routes_name_the_same_reason_for_a_changed_last_paragraph() {
    let original = docx(&p("End"));
    for (content, code) in [
        (plain("New"), CompareDiagnosticCode::FormattingChange),
        (
            r#"<w:r><w:br w:type="page"/><w:t>New</w:t></w:r>"#.to_owned(),
            CompareDiagnosticCode::UnsupportedContent,
        ),
    ] {
        let revised = docx(&format!("<w:p><w:pPr><w:bidi/></w:pPr>{content}</w:p>"));
        let (_, live) = compare(&original, &revised, &options(""));
        assert_eq!(refused(&live), [code]);
        let result = compare_docx(&original, &revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
        assert!(matches!(
            result, CompareResult::Refused { diagnostics } if diagnostics[0].code == code
        ));
    }
}

#[test]
fn copied_paragraphs_strip_foreign_attributes_and_refuse_foreign_properties() {
    let tail = p("End");
    let original = docx(&tail);
    let extra = format!(
        r#"<w:p xmlns:x="urn:extra" xmlns:mc="{}" mc:Ignorable="x" x:tag="1" w14:other="2"><w:r x:tag="3"><w:t>New</w:t></w:r></w:p>"#,
        docx_parse::namespaces::MC
    );
    let revised = docx(&format!("{extra}{tail}"));
    let opts = CompareOptions::new(AUTHOR, DATE);
    let (saved, _, _) = checked_redline(&original, &revised, &opts);
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert!(!xml.contains("x:tag") && !xml.contains("w14:other") && !xml.contains("Ignorable"));
    for (ppr, rpr) in [
        ("<w:pPr><x:extra/></w:pPr>", ""),
        (r#"<w:pPr x:tag="1"/>"#, ""),
        (r#"<w:pPr><w:rPr><w:b x:tag="1"/></w:rPr></w:pPr>"#, ""),
        ("", "<w:rPr><x:extra/></w:rPr>"),
        ("", r#"<w:rPr x:tag="1"/>"#),
        ("", r#"<w:rPr><w14:ligatures w14:val="standard"/></w:rPr>"#),
    ] {
        let paragraph = |text| {
            format!(r#"<w:p xmlns:x="urn:extra">{ppr}<w:r>{rpr}<w:t>{text}</w:t></w:r></w:p>"#)
        };
        unsupported_content(&original, &docx(&format!("{}{tail}", paragraph("New"))));
        if !ppr.is_empty() {
            let trailing = docx(&format!("{}{}", paragraph("End"), p("New")));
            unsupported_content(&original, &trailing);
        }
    }
}

#[test]
fn copied_word_extensions_use_the_originals_namespaces_by_uri() {
    let main = "word/document.xml";
    let opts = CompareOptions::new(AUTHOR, DATE);
    for uri in [
        docx_parse::namespaces::W14,
        docx_parse::namespaces::W15,
        "http://schemas.microsoft.com/office/word/2018/wordml",
    ] {
        let new = format!(
            r#"<w:p xmlns:ext="{uri}" ext:tag="added"><w:pPr><ext:extra/></w:pPr>{}</w:p>"#,
            plain("New")
        );
        let end = p("End");
        let revised = docx(&format!("{new}{end}"));
        for used in [true, false] {
            let mut original = parts(&end);
            let root = format!(
                r#"<w:document xmlns:mc="{}" xmlns:other="{uri}" "#,
                docx_parse::namespaces::MC
            );
            if used {
                replace_xml(&mut original, main, "<w:document ", &root);
                replace_xml(&mut original, main, "<w:p>", r#"<w:p other:tag="kept">"#);
            } else {
                replace_xml(
                    &mut original,
                    main,
                    "<w:document ",
                    &format!(r#"{root}mc:Ignorable="other" "#),
                );
            }
            let (saved, _, _) = checked_redline(&zip(&original), &revised, &opts);
            let xml = String::from_utf8(unzip(&saved)[main].clone()).unwrap();
            assert!(xml.contains(r#"ext:tag="added""#), "{xml}");
            assert!(xml.contains("<ext:extra/>"), "{xml}");
        }
    }
}

#[test]
fn whole_paragraphs_bind_word_namespaces_in_both_directions() {
    let main = "word/document.xml";
    for namespace in [W, "http://purl.oclc.org/ooxml/wordprocessingml/main"] {
        let input = |prefix: &str, body: &str| {
            let mut input = parts("");
            let xml = format!(
                r#"<w:document xmlns:{prefix}="{namespace}"><w:body>{body}</w:body></w:document>"#
            );
            input.insert(
                main.into(),
                xml.replace("w:", &format!("{prefix}:")).into_bytes(),
            );
            zip(&input)
        };
        let a = input("w", &p("End"));
        for body in [[p("New"), p("End")], [p("End"), p("New")]] {
            let b = input("x", &body.concat());
            for (from, to) in [(&a, &b), (&b, &a)] {
                checked_redline(from, to, &CompareOptions::new(AUTHOR, DATE));
            }
        }
    }
}

#[test]
fn outer_spaces_are_trimmed_for_text_formatting_and_paragraph_marks() {
    let a = docx(&format!("{}{}{}", p("Old"), p("Keep"), p("End")));
    let b = docx(&format!(
        "{}<w:p>{}</w:p>{}{}",
        p("New"),
        formatted("Keep", "<w:b/>"),
        p("Added"),
        p("End")
    ));
    let opts = CompareOptions::new(" Review team ", DATE);
    let (saved, changes, diagnostics) = checked_redline(&a, &b, &opts);
    assert_eq!(changes.len(), 2);
    assert_eq!(diagnostics[0].code, CompareDiagnosticCode::FormattingChange);
    assert_eq!(
        diagnostics[1].code,
        CompareDiagnosticCode::ParagraphInsertion
    );
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(xml.matches(r#"w:author="Review team""#).count(), 5);
}

#[test]
fn whole_paragraphs_share_the_id_sequence_and_limits_with_text_and_formatting() {
    let inputs = |id| {
        let marker = format!(
            r#"<w:p><w:bookmarkStart w:id="{id}" w:name="x"/><w:bookmarkEnd w:id="{id}"/></w:p>"#
        );
        (
            docx(&format!("{marker}{}{}{}", p("Old"), p("Keep"), p("End"))),
            docx(&format!(
                "{marker}{}<w:p>{}</w:p>{}{}",
                p("New"),
                formatted("Keep", "<w:b/>"),
                p("Added"),
                p("End")
            )),
        )
    };
    let (a, b) = inputs(41);
    let opts = CompareOptions::new(AUTHOR, DATE);
    let (saved, changes, diagnostics) = checked_redline(&a, &b, &opts);
    assert_eq!(changes.len(), 2);
    assert_eq!(changes[0].kind, ChangeKind::Replacement);
    assert_eq!(changes[1].revised.text, "Added");
    assert_eq!(diagnostics.len(), 2);
    assert_eq!(diagnostics[0].code, CompareDiagnosticCode::FormattingChange);
    assert_eq!(
        diagnostics[1].code,
        CompareDiagnosticCode::ParagraphInsertion
    );
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    let ids = xml
        .split("w:id=\"")
        .skip(1)
        .map(|s| s.split('"').next().unwrap().parse::<u32>().unwrap())
        .collect::<Vec<_>>();
    assert_eq!(ids, [41, 41, 42, 43, 44, 45, 46]);
    for (name, value, code) in [
        ("maxChanges", 2usize, CompareDiagnosticCode::LimitExceeded),
        (
            "maxDiagnostics",
            1,
            CompareDiagnosticCode::DiagnosticsTruncated,
        ),
        ("maxOutputBytes", 1, CompareDiagnosticCode::LimitExceeded),
        ("maxStagedBytes", 1, CompareDiagnosticCode::BatchRefused),
        (
            "maxExpandedBytes",
            unzip(&b).values().map(Vec::len).sum(),
            CompareDiagnosticCode::LimitExceeded,
        ),
    ] {
        let wire = json!({"author": AUTHOR, "date": DATE, "limits": {(name): value}});
        let (result, bytes) = compare_docx_json(&a, &b, &wire.to_string()).unwrap();
        let result: serde_json::Value = serde_json::from_str(&result).unwrap();
        assert_eq!(bytes, None, "{name}");
        let last = result["diagnostics"].as_array().unwrap().last().unwrap();
        assert_eq!(last["code"], json!(code));
    }
    let (a, b) = inputs(i32::MAX - 4);
    assert!(matches!(
        compare_docx(&a, &b, &opts).unwrap(),
        CompareResult::Refused { diagnostics }
            if diagnostics.last().unwrap().code == CompareDiagnosticCode::LimitExceeded
    ));
}

#[test]
fn whole_paragraphs_reject_non_text_content_and_section_boundaries() {
    let end = p("End");
    let a = docx(&end);
    for content in [
        r#"<w:hyperlink r:id="rIdLink"><w:r><w:t>Link</w:t></w:r></w:hyperlink>"#,
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        "<w:r><w:drawing/></w:r>",
        r#"<w:bookmarkStart w:id="7" w:name="x"/><w:bookmarkEnd w:id="7"/>"#,
        r#"<w:commentRangeStart w:id="3"/><w:commentRangeEnd w:id="3"/>"#,
        "<w:sdt><w:sdtContent><w:r><w:t>Control</w:t></w:r></w:sdtContent></w:sdt>",
        r#"<w:r><w:br w:type="page"/></w:r>"#,
        "<w:pPr><w:sectPr/></w:pPr>",
    ] {
        let b = docx(&format!("<w:p>{content}</w:p>{end}"));
        let code = if content.contains("sectPr") {
            CompareDiagnosticCode::FormattingChange
        } else {
            CompareDiagnosticCode::UnsupportedContent
        };
        for (from, to) in [(&a, &b), (&b, &a)] {
            let result = compare_docx(from, to, &CompareOptions::new(AUTHOR, DATE)).unwrap();
            assert!(
                matches!(
                    &result, CompareResult::Refused { diagnostics } if diagnostics[0].code == code
                ),
                "{content}: {result:?}"
            );
        }
    }
}

#[test]
fn a_live_refusal_carries_the_standalone_redline() {
    use crate::session::{EditSessionCore, Host};

    let session = EditSessionCore::new(1, Host::deterministic());
    let original = docx(&p("End"));
    let revised = docx(&format!("{}{}", p("New"), p("End")));
    let wire = json!({"author": AUTHOR, "date": DATE}).to_string();
    let result = session
        .compare_docx_json(&original, &revised, &wire)
        .unwrap();
    let result: serde_json::Value = serde_json::from_str(&result).unwrap();
    assert_eq!(result["ok"], false);
    assert_eq!(result["diagnostics"][0]["code"], "paragraph-insertion");
    let (json, saved) = compare_docx_json(&original, &revised, &wire).unwrap();
    assert_eq!(result["standalone"]["result"], json);
    assert!(saved.is_some() && result["standalone"]["docx"].is_string());
}

#[test]
fn a_trailing_mark_must_be_on_the_planned_paragraph_with_the_planned_text() {
    let a = docx(&format!("{}<w:p/>", p("A")));
    let b = docx(&format!("{}<w:p/>{}", p("A"), p("B")));
    let part = "word/document.xml";
    let settings = options("");
    for (original, revised, insertion) in [(&a, &b, true), (&b, &a, false)] {
        let (saved, _, _) = checked_redline(original, revised, &CompareOptions::new(AUTHOR, DATE));
        let revised_doc = EditingDoc::new(2);
        let mut diagnostics = Diagnostics::new(256, UnsupportedPolicy::Fail);
        let inspection = inspect_comparison(
            (&EditingDoc::new(1), original),
            (&revised_doc, revised),
            &settings,
            true,
            &mut diagnostics,
        )
        .unwrap_or_else(|_| panic!("inspection refused: {:?}", diagnostics.items));
        let mut plan = plan_comparison(&inspection, &revised_doc, &settings);
        plan.paragraphs[0].mark_id = Some(1);
        let expected = ComparePostconditions {
            original: original.clone(),
            revised: Some(revised.clone()),
            fonts: None,
            document_part: part.into(),
            author: AUTHOR.into(),
            date: UTC.into(),
            paragraphs: plan.paragraphs,
            change_ids: vec![RevisionNumbers {
                deletion: (!insertion).then_some(2),
                insertion: insertion.then_some(2),
            }],
        };
        verify_saved_comparison(&saved, &expected, &settings.limits).unwrap();
        let mut parts = unzip(&saved);
        let xml = String::from_utf8(parts[part].clone()).unwrap();
        let properties = docx_parse::element_span(&xml, &[0, 1, 0]).unwrap();
        let mut moved = xml.clone();
        moved.replace_range(properties.clone(), "");
        let start = docx_parse::element_span(&xml, &[0, 0, 0]).unwrap().start;
        moved.insert_str(start, &xml[properties]);
        let mut lost = xml.clone();
        lost.replace_range(docx_parse::element_span(&xml, &[0, 2, 0]).unwrap(), "");
        let matches = |s: &str| {
            resolve::matches(
                s.as_bytes(),
                &unzip(original)[part],
                &unzip(revised)[part],
                part,
            )
        };
        assert!(matches(&moved));
        assert!(!matches(&lost));
        if insertion {
            let last = docx_parse::element_span(&xml, &[0, 2]).unwrap();
            let mut identified = xml.clone();
            identified.insert_str(last.start + "<w:p".len(), r#" w14:paraId="00000042""#);
            assert!(matches(&identified));
            parts.insert(part.into(), identified.into_bytes());
            let errors =
                verify_saved_comparison(&zip(&parts), &expected, &settings.limits).unwrap_err();
            assert_eq!(errors[0].code, CompareDiagnosticCode::RoundtripMismatch);
            assert!(errors[0].message.contains("source id"));
        }
        for damaged in [moved, lost] {
            parts.insert(part.into(), damaged.into_bytes());
            let errors =
                verify_saved_comparison(&zip(&parts), &expected, &settings.limits).unwrap_err();
            assert_eq!(errors[0].code, CompareDiagnosticCode::RoundtripMismatch);
        }
    }
}

#[test]
fn joined_runs_cannot_cross_body_markup() {
    let part = "word/document.xml";
    let stamp = r#"w:author="A" w:date="2024-01-01T00:00:00Z""#;
    for (start, end) in [
        (r#"<w:permStart w:id="7"/>"#, r#"<w:permEnd w:id="7"/>"#),
        (
            r#"<w:commentRangeStart w:id="7"/>"#,
            r#"<w:commentRangeEnd w:id="7"/>"#,
        ),
        (r#"<w:altChunk r:id="rIdChunk"/>"#, ""),
        (
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Fallback/></mc:AlternateContent>"#,
            "",
        ),
    ] {
        for text in ["F", ""] {
            let front = plain(text);
            let short = parts(&format!("{start}<w:p>{front}</w:p>{end}"));
            let long = parts(&format!("<w:p>{front}</w:p>{start}{}{end}", p("D")));
            for (name, tag, from, to) in [
                ("ins", "t", &short, &long),
                ("del", "delText", &long, &short),
            ] {
                let output = parts(&format!(
                    r#"<w:p><w:pPr><w:rPr><w:{name} w:id="1" {stamp}/></w:rPr></w:pPr>{front}</w:p>{start}<w:p><w:{name} w:id="2" {stamp}><w:r><w:{tag}>D</w:{tag}></w:r></w:{name}></w:p>{end}"#
                ));
                assert_eq!(
                    resolve::matches(&output[part], &from[part], &to[part], part),
                    text.is_empty(),
                    "{name} {start} {text:?}"
                );
            }
        }
    }
}

#[test]
fn a_disappearing_mark_requires_a_following_paragraph_block() {
    let part = "word/document.xml";
    let mark = r#"<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="A" w:date="2024-01-01T00:00:00Z"/></w:rPr></w:pPr></w:p>"#;
    for rest in ["", "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl><w:p/>"] {
        let output = parts(&format!("{mark}{rest}"));
        let original = parts(rest);
        let revised = parts(&format!("<w:p/>{rest}"));
        assert!(!resolve::matches(
            &output[part],
            &original[part],
            &revised[part],
            part
        ));
    }
}

#[test]
fn resolver_and_verifier_reject_broken_whole_paragraphs() {
    let original = docx(&p("End"));
    let revised = docx(&format!("{}{}", p("New"), p("End")));
    let (saved, _, _) = checked_redline(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
    let part = "word/document.xml";
    let settings = options("");
    let revised_doc = EditingDoc::new(2);
    let mut diagnostics = Diagnostics::new(256, UnsupportedPolicy::Fail);
    let inspection = inspect_comparison(
        (&EditingDoc::new(1), &original),
        (&revised_doc, &revised),
        &settings,
        true,
        &mut diagnostics,
    )
    .unwrap_or_else(|_| panic!("inspection refused: {:?}", diagnostics.items));
    let mut plan = plan_comparison(&inspection, &revised_doc, &settings);
    plan.paragraphs[0].mark_id = Some(1);
    let expected = ComparePostconditions {
        original: original.clone(),
        revised: Some(revised.clone()),
        fonts: None,
        document_part: part.into(),
        author: AUTHOR.into(),
        date: UTC.into(),
        paragraphs: plan.paragraphs,
        change_ids: vec![RevisionNumbers {
            deletion: None,
            insertion: Some(2),
        }],
    };
    verify_saved_comparison(&saved, &expected, &settings.limits).unwrap();
    let mut parts = unzip(&saved);
    let xml = String::from_utf8(parts[part].clone()).unwrap();
    let remove = |path: &[u32]| {
        let mut damaged = xml.clone();
        damaged.replace_range(docx_parse::element_span(&xml, path).unwrap(), "");
        damaged
    };
    for damaged in [
        remove(&[0, 0, 0, 0, 0]),
        remove(&[0, 0, 1]),
        xml.replace(
            &xml[docx_parse::element_span(&xml, &[0, 0, 1]).unwrap()],
            &plain("New"),
        ),
        remove(&[0, 1]),
        xml.replacen("Reviewer", "Other", 1),
        xml.replacen("w:ins ", "w:del ", 1),
        xml.replace("</w:ins>", "</w:ins><w:r/>"),
    ] {
        assert!(!resolve::matches(
            damaged.as_bytes(),
            &unzip(&original)[part],
            &unzip(&revised)[part],
            part
        ));
        parts.insert(part.into(), damaged.into_bytes());
        let errors =
            verify_saved_comparison(&zip(&parts), &expected, &settings.limits).unwrap_err();
        assert_eq!(errors[0].code, CompareDiagnosticCode::RoundtripMismatch);
    }
    for damaged in [
        xml.replace("Reviewer", "Other"),
        xml.replacen("w:id=\"1\"", "w:id=\"7\"", 1),
        xml.replacen(UTC, "2024-01-01T00:00:00Z", 1),
        xml.replace("<w:body>", "<w:body>\n"),
        xml.replacen("<w:p>", r#"<w:p w14:paraId="00000042">"#, 1),
        xml.replace("w:id=\"2\"", "w:id=\"1\""),
    ] {
        parts.insert(part.into(), damaged.into_bytes());
        let errors =
            verify_saved_comparison(&zip(&parts), &expected, &settings.limits).unwrap_err();
        assert_eq!(errors[0].code, CompareDiagnosticCode::RoundtripMismatch);
    }
}

fn formatted(text: &str, props: &str) -> String {
    format!("<w:r><w:rPr>{props}</w:rPr><w:t>{text}</w:t></w:r>")
}

#[test]
fn explicit_empty_properties_and_missing_properties_restore_distinctly() {
    let a = docx(&format!("<w:p>{}{}</w:p>", formatted("A", ""), plain("B")));
    let b = docx(&format!("<w:p>{}</w:p>", formatted("AB", "<w:b/>")));
    for (from, to) in [(&a, &b), (&b, &a)] {
        let mut settings = CompareOptions::new(AUTHOR, DATE);
        let (_, changes, diagnostics) = composed(from, to, &settings);
        assert!(changes.is_empty());
        assert_eq!(diagnostics.len(), 2);
        settings.limits.max_changes = 1;
        assert!(matches!(
            compare_docx(from, to, &settings).unwrap(),
            CompareResult::Refused { diagnostics }
                if diagnostics[0].code == CompareDiagnosticCode::LimitExceeded
        ));
    }
}

#[test]
fn shared_run_properties_roundtrip_in_both_directions() {
    let options = CompareOptions::new(AUTHOR, DATE);
    let style = r#"<w:style w:type="character" w:styleId="Strong"><w:rPr><w:b/></w:rPr></w:style>"#;
    let plain = zip(&styled(&p("A😀BC"), style));
    for (name, property) in [
        ("b", "<w:b/>"),
        ("bCs", "<w:bCs/>"),
        ("iCs", "<w:iCs/>"),
        ("strike", "<w:strike/>"),
        ("vertAlign", r#"<w:vertAlign w:val="superscript"/>"#),
        ("caps", "<w:caps/>"),
        (
            "shd",
            r#"<w:shd w:val="clear" w:color="auto" w:fill="AABBCC"/>"#,
        ),
        ("spacing", r#"<w:spacing w:val="20"/>"#),
        ("color", r#"<w:color w:val="11AA33"/>"#),
        (
            "color",
            r#"<w:color w:val="4472C4" w:themeColor="accent1"/>"#,
        ),
        (
            "color",
            r#"<w:color w:val="8FAADC" w:themeColor="accent1" w:themeTint="99"/>"#,
        ),
        ("sz", r#"<w:sz w:val="28"/>"#),
        ("szCs", r#"<w:szCs w:val="32"/>"#),
        ("rFonts", r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>"#),
        ("rFonts", r#"<w:rFonts w:asciiTheme="majorHAnsi"/>"#),
        ("u", r#"<w:u w:val="double"/>"#),
        ("highlight", r#"<w:highlight w:val="yellow"/>"#),
        ("rStyle", r#"<w:rStyle w:val="Strong"/>"#),
    ] {
        let body = format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{}<w:r><w:t>C</w:t></w:r></w:p>",
            formatted("😀B", property)
        );
        let marked = zip(&styled(&body, style));
        for (a, b) in [(&plain, &marked), (&marked, &plain)] {
            let (_, changes, diagnostics) = composed(a, b, &options);
            assert!(changes.is_empty());
            assert_eq!(diagnostics.len(), 1);
            assert!(diagnostics[0].message.contains(&format!("w:{name}")));
            for loc in &diagnostics[0].locations {
                assert_eq!((loc.start, loc.end), (Some(1), Some(4)));
            }
        }
    }
}

#[test]
fn run_properties_roundtrip_with_paragraph_styles_and_a_theme() {
    let styles = concat!(
        r#"<w:style w:type="paragraph" w:styleId="Bold"><w:rPr><w:b/></w:rPr></w:style>"#,
        r#"<w:style w:type="paragraph" w:styleId="Derived"><w:basedOn w:val="Bold"/></w:style>"#,
        r#"<w:style w:type="paragraph" w:styleId="Toggled"><w:basedOn w:val="Derived"/><w:rPr><w:b/></w:rPr></w:style>"#,
    );
    let theme = r#"<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Test"><a:accent1><a:srgbClr val="123456"/></a:accent1></a:clrScheme><a:fontScheme name="Test"><a:majorFont><a:latin typeface="Carlito"/></a:majorFont></a:fontScheme></a:themeElements></a:theme>"#;
    let options = CompareOptions::new(AUTHOR, DATE);
    for (style, property) in [
        ("Bold", "<w:b/>"),
        ("Derived", "<w:b/>"),
        ("Toggled", "<w:b/>"),
        (
            "Normal",
            r#"<w:color w:val="4472C4" w:themeColor="accent1"/>"#,
        ),
        ("Normal", r#"<w:rFonts w:asciiTheme="majorHAnsi"/>"#),
    ] {
        let package = |run: &str| {
            let body = format!(r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr>{run}</w:p>"#);
            let mut parts = styled(&body, styles);
            replace_xml(
                &mut parts,
                "[Content_Types].xml",
                "</Types>",
                &format!(
                    r#"<Override PartName="/word/theme/theme1.xml" ContentType="{OFFICE}.theme+xml"/></Types>"#
                ),
            );
            replace_xml(
                &mut parts,
                "word/_rels/document.xml.rels",
                "</Relationships>",
                &format!(
                    r#"<Relationship Id="rIdTheme" Type="{REL}/theme" Target="theme/theme1.xml"/></Relationships>"#
                ),
            );
            parts.insert("word/theme/theme1.xml".into(), theme.as_bytes().to_vec());
            zip(&parts)
        };
        let inherited = package(&plain("Text"));
        let direct = package(&formatted("Text", property));
        for (a, b) in [(&inherited, &direct), (&direct, &inherited)] {
            let (_, changes, diagnostics) = composed(a, b, &options);
            assert!(changes.is_empty());
            assert_eq!(diagnostics.len(), 1);
        }
    }
}

#[test]
fn hyperlink_style_outside_a_link_restores_its_inherited_color_and_underline() {
    let style = r#"<w:style w:type="character" w:styleId="Hyperlink"><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>"#;
    let run = formatted("site", r#"<w:rStyle w:val="Hyperlink"/>"#);
    let original = styled(&format!("<w:p>{run}</w:p>"), style);
    let revised = styled(&p("site"), style);
    let options = CompareOptions::new(AUTHOR, DATE);
    let result = compare_docx(&zip(&original), &zip(&revised), &options).unwrap();
    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("refused: {result:?}");
    };
    assert!(changes.is_empty());
    let main = "word/document.xml";
    assert!(resolve::matches(
        &unzip(&docx)[main],
        &original[main],
        &revised[main],
        main
    ));
}

#[test]
fn unchanged_paragraph_spellings_survive_a_nearby_formatting_change() {
    let options = CompareOptions::new(AUTHOR, DATE);
    let run = |xml: &str| format!("<w:p><w:r>{xml}</w:r></w:p>");
    for (left, right) in [
        (p("\u{2011}"), run("<w:noBreakHyphen/>")),
        (p("\u{ad}"), run("<w:softHyphen/>")),
        (run("<w:br/>"), run(r#"<w:br w:type="textWrapping"/>"#)),
        (p("a\nb"), p("a b")),
        (run("<w:t/>"), "<w:p/>".to_owned()),
        (p("A"), p("A").replace("<w:p>", r#"<w:p xml:lang="en">"#)),
    ] {
        let a = docx(&format!("{left}{}", p("Keep")));
        let b = docx(&format!(
            "{right}<w:p>{}</w:p>",
            formatted("Keep", "<w:b/>")
        ));
        let (_, changes, diagnostics) = composed(&a, &b, &options);
        assert!(changes.is_empty());
        assert_eq!(diagnostics.len(), 1);
    }
}

#[test]
fn bookkeeping_can_move_or_disappear_in_changed_and_unchanged_paragraphs() {
    let options = CompareOptions::new(AUTHOR, DATE);
    let hint = "<w:lastRenderedPageBreak/>";
    let proof = r#"<w:proofErr w:type="spellStart"/>"#;
    let empty = format!("<w:r><w:rPr><w:i/></w:rPr>{hint}</w:r>");
    let original = docx(&format!(
        "<w:p><w:r><w:t>A</w:t>{hint}{proof}<w:t>B</w:t></w:r>{empty}</w:p>\
         <w:p><w:r><w:t>C</w:t>{hint}{proof}<w:t>D</w:t></w:r>{empty}</w:p>"
    ));
    for marks in [String::new(), format!("{proof}{hint}")] {
        let revised = docx(&format!(
            "<w:p><w:r><w:t>AB</w:t>{marks}</w:r></w:p>\
             <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>CD</w:t>{marks}</w:r></w:p>"
        ));
        for (from, to) in [(&original, &revised), (&revised, &original)] {
            let (_, changes, diagnostics) = composed(from, to, &options);
            assert!(changes.is_empty());
            assert_eq!(diagnostics.len(), 1);
        }
    }
}

#[test]
fn deletions_keep_intervening_markup_and_rename_empty_text() {
    let gap = "<w:proofErr w:type='spellStart'/><w:r/><w:r><w:lastRenderedPageBreak/></w:r>";
    let original = docx(&format!(
        "<w:p>{}<w:r><w:t>go</w:t><w:t/></w:r>{gap}<w:r><w:t/></w:r>\
         <w:r><w:t>ne</w:t></w:r></w:p>",
        plain("Stay ")
    ));
    let revised = format!("<w:p>{}</w:p>", formatted("Stay ", "<w:b/>"));
    unsupported_content(&original, &docx(&revised));
    let revised = docx(&revised.replace("<w:t>", r#"<w:t xml:space="preserve">"#));
    let (saved, _, _) = composed(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    let (_, deletion) = xml.split_once("<w:del ").unwrap();
    assert!(deletion.contains(&format!(
        "<w:r><w:delText>go</w:delText><w:delText/></w:r>{gap}<w:r><w:delText/></w:r>\
         <w:r><w:delText>ne</w:delText></w:r></w:del>"
    )));
}

#[test]
fn cut_runs_keep_inline_content_and_trailing_hints() {
    let hint = "<w:lastRenderedPageBreak/>";
    for child in ["<w:tab/>", "<w:br/>", "<w:softHyphen/>"] {
        let original = docx(&format!(
            "<w:p><w:r><w:t>AB</w:t>{child}<w:t>C</w:t>{hint}</w:r></w:p>"
        ));
        let revised = docx(&format!(
            "<w:p>{}<w:r><w:rPr><w:b/></w:rPr><w:t>B</w:t>{child}<w:t>C</w:t></w:r></w:p>",
            plain("A")
        ));
        let (saved, _, _) = composed(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        assert_eq!(xml.matches(child).count(), 1);
        assert_eq!(xml.matches(hint).count(), 1);
        assert!(xml.contains(&format!("<w:t>C</w:t>{hint}</w:r>")));
    }
}

#[test]
fn cdata_in_text_must_be_unchanged_and_cannot_be_tracked_whole() {
    let part = "word/document.xml";
    let end = p("End");
    for text in ["<![CDATA[Fee: 100]]>", "Fee: <![CDATA[100]]>"] {
        let a = p(text);
        let b = p(&text.replace("100", "200"));
        let original = docx(&a);
        let revised = docx(&b);
        for (from, to) in [(&original, &revised), (&revised, &original)] {
            unsupported_content(from, to);
            let (_, live) = compare(from, to, &options(""));
            assert_eq!(refused(&live), [CompareDiagnosticCode::UnsupportedContent]);
        }
        assert!(!resolve::matches(
            &parts(&a)[part],
            &parts(&a)[part],
            &parts(&b)[part],
            part
        ));
        unsupported_content(&docx(&end), &docx(&format!("{a}{end}")));
        unsupported_content(&docx(&format!("{a}{end}")), &docx(&end));
        assert!(matches!(
            compare(&original, &original, &options("")).1,
            CompareOutcome::Unchanged(_)
        ));
    }
}

#[test]
fn outer_blanks_follow_inherited_space_and_local_overrides() {
    let part = "word/document.xml";
    for text in ["Total ", "  Total", "  ", "😀 "] {
        let explicit = p(text);
        let inherited = format!(r#"<w:p xml:space="preserve"><w:r><w:t>{text}</w:t></w:r></w:p>"#);
        let reset = inherited.replace("<w:t>", r#"<w:t xml:space="default">"#);
        let default = format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>");
        for (a, b) in [(&explicit, &default), (&inherited, &reset)] {
            let (from, to) = (docx(a), docx(b));
            unsupported_content(&from, &to);
            unsupported_content(&to, &from);
            let (_, live) = compare(&from, &to, &options(""));
            assert_eq!(refused(&live), [CompareDiagnosticCode::UnsupportedContent]);
            assert!(!resolve::matches(
                &parts(a)[part],
                &parts(a)[part],
                &parts(b)[part],
                part
            ));
        }
        for (a, b) in [(&explicit, &inherited), (&default, &reset)] {
            assert!(matches!(
                compare(&docx(a), &docx(b), &options("")).1,
                CompareOutcome::Unchanged(_)
            ));
        }
    }
    let wrapped = |attr| {
        docx(&format!(
            r#"<w:customXml xml:space="preserve"><w:p><w:r><w:t{attr}>Total </w:t></w:r></w:p></w:customXml>"#
        ))
    };
    unsupported_content(&wrapped(""), &wrapped(r#" xml:space="default""#));
    let original = docx("<w:p><w:r><w:t> Old </w:t></w:r></w:p>");
    unsupported_content(&original, &docx(&p(" New ")));
}

#[test]
fn only_cut_text_needs_new_space_preservation() {
    let bold = formatted("here", "<w:b/>");
    let preserved = r#"<w:t xml:space="preserve">Stay </w:t>"#;
    for (source, left, right) in [
        ("<w:t>Stay here</w:t>", preserved, "<w:t>here</w:t>"),
        (
            r#"<w:t xml:space="preserve">Stay here</w:t>"#,
            preserved,
            r#"<w:t xml:space="preserve">here</w:t>"#,
        ),
        (
            "<w:t>Stay </w:t><w:t>here</w:t>",
            "<w:t>Stay </w:t>",
            "<w:t>here</w:t>",
        ),
    ] {
        let original = docx(&format!("<w:p><w:r>{source}</w:r></w:p>"));
        if left != preserved {
            unsupported_content(
                &original,
                &docx(&format!("<w:p>{}{bold}</w:p>", plain("Stay "))),
            );
        }
        let revised = docx(&format!("<w:p><w:r>{left}</w:r>{bold}</w:p>"));
        let (saved, _, _) = composed(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        assert!(xml.contains(left), "{xml}");
        assert!(xml.contains(right), "{xml}");
    }
}

#[test]
fn only_new_edges_need_space_preservation() {
    for (source, left, right, expected) in [
        (" foo bar", " foo", " bar", "<w:t> foo</w:t>"),
        ("foo bar ", "foo ", "bar ", "<w:t>bar </w:t>"),
    ] {
        let original = docx(&format!("<w:p><w:r><w:t>{source}</w:t></w:r></w:p>"));
        let bold = formatted(right, "<w:b/>");
        let revised = docx(&format!("<w:p>{}{bold}</w:p>", plain(left)));
        let revised = if source.starts_with(' ') {
            unsupported_content(&original, &revised);
            let bold = bold.replace("<w:t>", r#"<w:t xml:space="preserve">"#);
            docx(&format!("<w:p><w:r>{expected}</w:r>{bold}</w:p>"))
        } else {
            revised
        };
        let (saved, _, _) = composed(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
        let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
        assert!(xml.contains(expected), "{xml}");
        assert_eq!(xml.matches(r#"xml:space="preserve""#).count(), 1, "{xml}");
    }
}

#[test]
fn formatting_and_insertion_into_an_empty_paragraph_bind_the_word_namespace() {
    let main = "word/document.xml";
    let options = CompareOptions::new(AUTHOR, DATE);
    let strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
    let cases = [
        (strict, "xmlns:w", "w:"),
        (W, "xmlns:x", "x:"),
        (W, "xmlns", ""),
    ];
    for (namespace, declaration, prefix) in cases {
        let input = |body: &str, declaration: &str, prefix: &str| {
            let mut input = parts("");
            let xml = format!(
                r#"<w:document {declaration}="{namespace}"><w:body>{body}</w:body></w:document>"#
            );
            input.insert(main.to_owned(), xml.replace("w:", prefix).into_bytes());
            zip(&input)
        };
        let original = input(&format!("{}<w:p/>", p("Keep")), declaration, prefix);
        let body = format!("<w:p>{}</w:p>{}", formatted("Keep", "<w:b/>"), p("New"));
        let revised = input(&body, "xmlns:w", "w:");
        let (saved, changes, diagnostics) = composed(&original, &revised, &options);
        assert_eq!(diagnostics.len(), 1);
        assert_eq!(changes.len(), 1);
        assert_eq!(changes[0].kind, ChangeKind::Insertion);
        assert_eq!(changes[0].revised.text, "New");
        let xml = String::from_utf8(unzip(&saved)[main].clone()).unwrap();
        assert!(xml.contains(&format!(r#"xmlns:w="{namespace}""#)));
    }
}

#[test]
fn revised_runs_keep_namespace_bindings_without_session_ids_or_ignorable_lists() {
    let original = docx(r#"<w:p><w:r w:rsidR="11111111"><w:t>Stay</w:t></w:r></w:p>"#);
    let revised = docx(&format!(
        r#"<w:p xmlns:mc="{}"><w:r xmlns:x="{W}" w:rsidR="22222222" mc:Ignorable="w14"><w:rPr mc:Ignorable="w14"><x:b/></w:rPr><w:t>Stay here</w:t></w:r></w:p>"#,
        docx_parse::namespaces::MC
    ));
    let (saved, _, _) = composed(&original, &revised, &CompareOptions::new(AUTHOR, DATE));
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert!(xml.contains(r#"w:rsidR="11111111""#));
    assert!(!xml.contains("22222222"));
    assert!(!xml.contains("Ignorable"));
    assert_eq!(xml.matches("<x:b/>").count(), 2);
}

#[test]
fn composing_revisions_stops_at_the_expanded_byte_limit() {
    let original = parts(&format!("<w:p>{}</w:p>", plain("a").repeat(64)));
    let run = formatted(&"a".repeat(64), "<w:b/>");
    let revised = parts(&format!("<w:p>{run}</w:p>"));
    let mut options = CompareOptions::new(AUTHOR, DATE);
    options.limits.max_expanded_bytes = original.values().map(Vec::len).sum();
    let result = compare_docx(&zip(&original), &zip(&revised), &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected an oversized comparison");
    };
    let error = diagnostics.last().unwrap();
    assert_eq!(error.code, CompareDiagnosticCode::LimitExceeded);
    assert_eq!(
        error.message,
        "the compared document exceeds maxExpandedBytes"
    );
}

#[test]
fn formatting_spans_runs_and_preserves_original_bytes() {
    let anchor = r#"<w:p><w:bookmarkStart w:id="41" w:name="x"/><w:bookmarkEnd w:id="41"/></w:p>"#;
    let kept = "<w:r w:rsidR='ABCD1234'><w:t>Stay</w:t></w:r>";
    let a = docx(&format!(
        "{anchor}<w:p>{kept}{}{}</w:p>{}",
        plain(" here"),
        plain(" now"),
        p("old words")
    ));
    let b = docx(&format!(
        r#"{anchor}<w:p xmlns:x="{W}">{kept}<x:r><x:rPr><x:b/></x:rPr><x:t xml:space="preserve"> here now</x:t></x:r></w:p>{}"#,
        p("new words")
    ));
    let (saved, changes, diagnostics) = composed(&a, &b, &CompareOptions::new(AUTHOR, DATE));
    assert_eq!(changes.len(), 1);
    assert_eq!(diagnostics.len(), 1);
    let xml = String::from_utf8(unzip(&saved)["word/document.xml"].clone()).unwrap();
    assert!(xml.contains(kept));
    assert_eq!(xml.matches("<w:rPrChange ").count(), 2);
    let ids: Vec<_> = (42..=45)
        .map(|id| xml.find(&format!(r#"w:id="{id}""#)).unwrap())
        .collect();
    assert!(ids.windows(2).all(|pair| pair[0] < pair[1]));
}

#[test]
fn resolver_detects_lost_changes_wrong_history_and_missing_deleted_text() {
    let a = docx(&format!(
        "<w:p>{}{}</w:p>",
        formatted("Keep", "<w:b/>"),
        plain(" old")
    ));
    let b = docx(&format!(
        "<w:p>{}{}</w:p>",
        formatted("Keep", "<w:i/>"),
        plain(" new")
    ));
    let (saved, _, _) = composed(&a, &b, &CompareOptions::new(AUTHOR, DATE));
    let part = "word/document.xml";
    let xml = String::from_utf8(unzip(&saved)[part].clone()).unwrap();
    let mut lost = xml.clone();
    let end = "</w:rPrChange>";
    lost.replace_range(
        xml.find("<w:rPrChange").unwrap()..xml.find(end).unwrap() + end.len(),
        "",
    );
    for broken in [
        lost,
        xml.replace("<w:b/>", "<w:u/>"),
        xml.replace(">old<", "><"),
        xml.replace("w:delText", "w:t"),
        xml.replace("<w:t>Keep</w:t>", "<w:delText>Keep</w:delText>"),
    ] {
        assert_ne!(broken, xml);
        assert!(!resolve::matches(
            broken.as_bytes(),
            &unzip(&a)[part],
            &unzip(&b)[part],
            part
        ));
    }
}

#[test]
fn resolver_rejects_changes_to_paragraph_properties_tables_and_the_frame() {
    let part = "word/document.xml";
    let input = parts(
        "<w:p><w:pPr><w:keepNext/></w:pPr></w:p>\
         <w:tbl><w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>",
    );
    let xml = std::str::from_utf8(&input[part]).unwrap();
    let bytes = xml.as_bytes();
    assert!(resolve::matches(bytes, bytes, bytes, part));
    for (from, to) in [
        ("keepNext", "keepLines"),
        ("Cell", "Other"),
        ("rIdHeader", "rIdOther"),
    ] {
        let broken = xml.replace(from, to);
        assert!(!resolve::matches(broken.as_bytes(), bytes, bytes, part));
    }
}

#[test]
fn formatting_does_not_admit_blocked_paragraphs() {
    let field = r#"<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#;
    for (prefix, revised_prefix, props) in [
        ("", "", "<w:unknown/>"),
        ("", "", r#"<w:b w:val="0"/>"#),
        ("", "<w:pPr><w:rPr><w:i/></w:rPr></w:pPr>", "<w:b/>"),
        (field, field, "<w:b/>"),
    ] {
        let a = docx(&format!("<w:p>{prefix}{}</w:p>", plain("same")));
        let b = docx(&format!(
            "<w:p>{revised_prefix}{}</w:p>",
            formatted("same", props)
        ));
        assert!(matches!(
            compare_docx(&a, &b, &CompareOptions::new(AUTHOR, DATE)).unwrap(),
            CompareResult::Refused { diagnostics }
                if diagnostics[0].code == CompareDiagnosticCode::FormattingChange
                    && diagnostics[0].severity == Severity::Error
        ));
    }
}

#[test]
fn report_lists_all_blockers_alongside_supported_formatting() {
    let original = docx(&format!(
        "{}{}<w:p><w:fldSimple w:instr=\"PAGE\">{}</w:fldSimple></w:p>",
        p("Keep"),
        p("Other"),
        plain("1")
    ));
    let revised = docx(&format!(
        "<w:p>{}</w:p><w:p><w:pPr><w:keepNext/></w:pPr>{}</w:p>\
         <w:p><w:fldSimple w:instr=\"NUMPAGES\">{}</w:fldSimple></w:p>",
        formatted("Keep", "<w:b/>"),
        plain("Other"),
        plain("1")
    ));
    let (_, live) = compare(&original, &revised, &options(r#","unsupported":"report""#));
    assert_eq!(
        refused(&live),
        [
            CompareDiagnosticCode::FormattingChange,
            CompareDiagnosticCode::FormattingChange,
            CompareDiagnosticCode::FieldChange,
        ]
    );
    let mut options = CompareOptions::new(AUTHOR, DATE);
    options.unsupported = UnsupportedPolicy::Report;
    let result = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a refusal: {result:?}");
    };
    assert_eq!(
        diagnostics
            .iter()
            .map(|d| (d.code, d.severity))
            .collect::<Vec<_>>(),
        [(CompareDiagnosticCode::FieldChange, Severity::Error)]
    );
}

#[test]
fn parts_are_found_by_content_type_and_must_be_readable() {
    let tracked = format!(
        r#"<w:hdr {}><w:p><w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p></w:hdr>"#,
        ns()
    );
    let with = |name: &str, content_type: &str, content: &str| {
        let mut parts = parts(&p("Body"));
        parts.insert(name.to_owned(), content.as_bytes().to_vec());
        let types = String::from_utf8(parts["[Content_Types].xml"].clone())
            .unwrap()
            .replace(
                "</Types>",
                &format!(r#"<Override PartName="/{name}" ContentType="{content_type}"/></Types>"#),
            );
        parts.insert("[Content_Types].xml".to_owned(), types.into_bytes());
        zip(&parts)
    };
    let header = format!("{OFFICE}.wordprocessingml.header+xml");
    for bytes in [
        with("word/HEADER2.XML", &header, &tracked),
        with("word/extra.bin", "application/xml", &tracked),
    ] {
        let (_, outcome) = compare(&bytes, &bytes, &options(""));
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::ExistingRevisions]
        );
    }
    let retyped = |name: &str, content: &str| {
        let mut parts = parts(content);
        let types = String::from_utf8(parts["[Content_Types].xml"].clone())
            .unwrap()
            .replace(
                &format!(r#"PartName="/{name}" ContentType="#),
                &format!(r#"PartName="/{name}" ContentType="application/octet-stream" Ignored="#),
            );
        parts.insert("[Content_Types].xml".to_owned(), types.into_bytes());
        parts
    };
    let tracked_body = r#"<w:p><w:ins w:id="1" w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p>"#;
    let mut tracked_header = retyped("word/header1.xml", &p("Body"));
    tracked_header.insert("word/header1.xml".to_owned(), tracked.as_bytes().to_vec());
    for parts in [retyped("word/document.xml", tracked_body), tracked_header] {
        let bytes = zip(&parts);
        let (_, outcome) = compare(&bytes, &bytes, &options(""));
        assert_eq!(
            refused(&outcome),
            vec![CompareDiagnosticCode::ExistingRevisions]
        );
    }
    let broken = with("word/extra.bin", "application/xml", "<unclosed>");
    let (_, outcome) = compare(&broken, &broken, &options(""));
    assert_eq!(refused(&outcome), vec![CompareDiagnosticCode::InvalidDocx]);
    let mut untyped = parts(&p("Body"));
    untyped.insert("word/orphan.dat".to_owned(), b"data".to_vec());
    let untyped = zip(&untyped);
    let (_, outcome) = compare(&untyped, &untyped, &options(""));
    assert_eq!(refused(&outcome), vec![CompareDiagnosticCode::InvalidDocx]);
}

#[test]
fn inspection_limits_cover_every_story_before_seeding() {
    let original = docx(&[p("one"), p("two"), p("three")].concat());
    let revised = docx(&[p("one"), p("two"), p("three!")].concat());
    let (doc, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxParagraphs":3}"#),
    );
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    assert!(doc.story_len(BODY).is_err());
    let header_units = "Header text".len() * 2;
    let body_units = "onetwothree".len() + "onetwothree!".len();
    let exact = format!(
        r#","limits":{{"maxTextUnits":{}}}"#,
        header_units + body_units
    );
    applied(&compare(&original, &revised, &options(&exact)).1);
    let short = format!(
        r#","limits":{{"maxTextUnits":{}}}"#,
        header_units + body_units - 1
    );
    let (doc, outcome) = compare(&original, &revised, &options(&short));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    assert!(doc.story_len(BODY).is_err());
}

const CUSTOM_XML: &str = "customXml/item1.xml";

fn deep_custom_xml_docx(depth: usize) -> Vec<u8> {
    let mut deep = parts(&p("Original"));
    deep.insert(
        CUSTOM_XML.to_owned(),
        format!(
            "<entries xmlns=\"urn:test\">{}{}</entries>",
            "<entry>".repeat(depth),
            "</entry>".repeat(depth),
        )
        .into_bytes(),
    );
    let rels = deep.get_mut("word/_rels/document.xml.rels").unwrap();
    *rels = std::str::from_utf8(rels)
        .unwrap()
        .replace(
            "</Relationships>",
            &format!(
                r#"<Relationship Id="rIdCustom" Type="{REL}/customXml" Target="../{CUSTOM_XML}"/></Relationships>"#
            ),
        )
        .into_bytes();
    zip(&deep)
}

#[test]
fn compare_near_the_parser_xml_depth_limit_on_a_small_stack() {
    let original = deep_custom_xml_docx(docx_parse::ParseLimits::default().max_xml_depth - 8);
    let input = original.clone();
    let result = std::thread::Builder::new()
        .stack_size(2 * 1024 * 1024)
        .spawn(move || compare_docx(&input, &input, &CompareOptions::new(AUTHOR, DATE)))
        .unwrap()
        .join()
        .unwrap()
        .unwrap();

    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("comparison refused: {result:?}");
    };
    assert!(changes.is_empty());
    assert_eq!(docx, original);
}

#[test]
#[cfg(not(target_arch = "wasm32"))]
fn session_compare_json_handles_deep_custom_xml_on_a_small_stack() {
    use crate::session::{EditSessionCore, Host};

    let input = deep_custom_xml_docx(1200);
    let json = std::thread::Builder::new()
        .stack_size(2 * 1024 * 1024)
        .spawn(move || {
            let session = EditSessionCore::new(1, Host::deterministic());
            session
                .compare_docx_json(
                    &input,
                    &input,
                    r#"{"author":"Reviewer","date":"2024-01-31T09:30:00Z"}"#,
                )
                .unwrap()
        })
        .unwrap()
        .join()
        .unwrap();

    let result: serde_json::Value = serde_json::from_str(&json).unwrap();
    assert_eq!(result["ok"], true);
    assert_eq!(result["noop"], true);
    assert_eq!(result["changes"], serde_json::json!([]));
}

#[test]
fn compare_accepts_a_300_deep_typed_part() {
    let original = deep_custom_xml_docx(300);
    let mut revised = ooxml_opc::unzip_parts(&original).unwrap();
    let document = revised
        .iter_mut()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    document.1 = std::str::from_utf8(&document.1)
        .unwrap()
        .replace(">Original</w:t>", ">Changed</w:t>")
        .into_bytes();
    let revised = ooxml_opc::rezip_parts(&revised).unwrap();
    applied(&compare(&original, &revised, &options("")).1);

    let result = compare_docx(&original, &revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("comparison refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);
    let original = unzip(&original);
    let saved = unzip(&docx);
    assert_eq!(saved[CUSTOM_XML], original[CUSTOM_XML]);
}

#[test]
fn compare_refuses_to_drop_aliased_paragraph_properties() {
    let input = |text| {
        docx(&format!(
            r#"<w:p xmlns:x="{W}"><x:pPr><w:suppressAutoHyphens/></x:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
        ))
    };
    let original = input("Alpha");
    let revised = input("Beta");
    let mut options = CompareOptions::new(AUTHOR, DATE);
    let result = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a refusal for aliased paragraph properties");
    };
    assert!(
        diagnostics.iter().any(|diagnostic| {
            diagnostic.code == CompareDiagnosticCode::SerializationFailed
                && diagnostic
                    .message
                    .contains("a whole write of word/document.xml")
        }),
        "{diagnostics:?}"
    );

    options.limits.max_output_bytes = 64;
    let result = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a refusal for oversized output");
    };
    assert_eq!(diagnostics[0].code, CompareDiagnosticCode::LimitExceeded);
}

#[test]
fn compare_preserves_section_properties_in_an_edited_paragraph() {
    let properties = r#"<w:pPr><w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>"#;
    let body = |text| {
        format!(
            "<w:p>{properties}<w:r><w:t>{text}</w:t></w:r></w:p>{}",
            p("Next section")
        )
    };
    let original = docx(&body("Old"));
    let revised = docx(&body("New"));
    let result = compare_docx(&original, &revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("comparison refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);
    let parts = unzip(&docx);
    let xml = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
    let span = docx_parse::element_span(xml, &[0, 0, 0]).unwrap();
    assert_eq!(&xml[span], properties);
    assert!(xml.contains("<w:delText>Old</w:delText>"), "{xml}");
    assert!(xml.contains("<w:t>New</w:t>"), "{xml}");
}

#[test]
fn compare_writes_a_changed_paragraph_holding_a_tab() {
    let body = |text| format!("<w:p><w:r><w:t>Alpha</w:t><w:tab/><w:t>{text}</w:t></w:r></w:p>");
    let original = docx(&body("Beta"));
    let revised = docx(&body("Gamma"));
    let result = compare_docx(&original, &revised, &CompareOptions::new(AUTHOR, DATE)).unwrap();
    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("comparison refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);

    let parts = unzip(&docx);
    let xml = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
    let paragraph = &xml[docx_parse::element_span(xml, &[0, 0]).unwrap()];
    assert_eq!(paragraph.matches("<w:tab/>").count(), 1, "{paragraph}");
    let (_, deletion) = paragraph.split_once("<w:del ").unwrap();
    let (deletion, _) = deletion.split_once("</w:del>").unwrap();
    assert!(deletion.contains(">Beta</w:delText>"), "{paragraph}");
    let (_, insertion) = paragraph.split_once("<w:ins ").unwrap();
    let (insertion, _) = insertion.split_once("</w:ins>").unwrap();
    assert!(insertion.contains(">Gamma</w:t>"), "{paragraph}");
}

fn many_unchanged_tabs() -> (Vec<u8>, Vec<u8>) {
    let unchanged = "<w:t>A</w:t><w:tab/>".repeat(4096);
    let input = |text| {
        docx(&format!(
            "<w:p><w:r>{unchanged}<w:t>{text}</w:t></w:r></w:p>"
        ))
    };
    (input("Beta"), input("Gamma"))
}

#[test]
fn compare_fits_staging_limit_with_many_unchanged_tabs() {
    let (original, revised) = many_unchanged_tabs();
    let (_, outcome) = compare(
        &original,
        &revised,
        &options(r#","limits":{"maxStagedBytes":65536}"#),
    );
    assert_eq!(applied(&outcome).0.len(), 1);
}

#[test]
fn native_compare_refuses_typed_over_staging_limit_with_many_unchanged_tabs() {
    let (original, revised) = many_unchanged_tabs();
    let mut options = CompareOptions::new(AUTHOR, DATE);
    options.limits.max_staged_bytes = 65_536;
    let result = compare_docx(&original, &revised, &options).unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a staging limit refusal");
    };
    assert_eq!(diagnostics[0].code, CompareDiagnosticCode::BatchRefused);
    assert!(
        diagnostics[0]
            .message
            .contains("batches stage documents of at most 65536 bytes"),
        "{diagnostics:?}"
    );
}

#[test]
fn compare_refuses_unmodelled_tab_attribute_where_typescript_compare_drops_it() {
    let input = |text| {
        let mut package = parts(&format!(
            r#"<w:p><w:r><w:t>Alpha</w:t><w:tab x:tag="keep"/><w:t>{text}</w:t></w:r></w:p>"#
        ));
        let document = package.get_mut("word/document.xml").unwrap();
        *document = std::str::from_utf8(document)
            .unwrap()
            .replacen(
                "<w:document ",
                r#"<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:compare-test" mc:Ignorable="x" mc:PreserveAttributes="x:tag" "#,
                1,
            )
            .into_bytes();
        zip(&package)
    };
    let result = compare_docx(
        &input("Beta"),
        &input("Gamma"),
        &CompareOptions::new(AUTHOR, DATE),
    )
    .unwrap();
    let CompareResult::Refused { diagnostics } = result else {
        panic!("expected a refusal for the preserved tab attribute");
    };
    assert_eq!(
        diagnostics[0].code,
        CompareDiagnosticCode::UnsupportedContent
    );
    assert!(diagnostics[0].message.contains("x:tag"), "{diagnostics:?}");
}

#[test]
fn native_compare_checks_hyphen_attributes_and_allows_xml_space_on_tabs() {
    let input = |inline: &str, tail: &str| {
        docx(&format!(
            "<w:p><w:r><w:t>Alpha</w:t>{inline}<w:t>{tail}</w:t></w:r></w:p>"
        ))
    };
    let options = CompareOptions::new(AUTHOR, DATE);
    for name in ["softHyphen", "noBreakHyphen"] {
        let hyphen = format!(r#"<w:{name} xmlns:x="urn:compare-test" x:tag="keep"/>"#);
        let result =
            compare_docx(&input(&hyphen, "Beta"), &input(&hyphen, "Gamma"), &options).unwrap();
        let CompareResult::Refused { diagnostics } = result else {
            panic!("expected a refusal for the {name} attribute");
        };
        assert_eq!(
            diagnostics[0].code,
            CompareDiagnosticCode::UnsupportedContent
        );
        assert!(diagnostics[0].message.contains("x:tag"), "{diagnostics:?}");
    }

    let result = compare_docx(
        &input("<w:tab/>", "Beta"),
        &input(r#"<w:tab xml:space="default"/>"#, "Gamma"),
        &options,
    )
    .unwrap();
    assert!(
        matches!(result, CompareResult::Compared { .. }),
        "{result:?}"
    );
}

#[test]
fn compare_writes_the_main_part_from_the_package_relationship() {
    let renamed = |text| {
        let mut package = parts(&p(text));
        for path in ["_rels/.rels", "[Content_Types].xml"] {
            let xml = package.get_mut(path).unwrap();
            *xml = std::str::from_utf8(xml)
                .unwrap()
                .replace("word/document.xml", "word/document2.xml")
                .into_bytes();
        }
        let document = package.remove("word/document.xml").unwrap();
        package.insert("word/document2.xml".to_owned(), document);
        let rels = package.remove("word/_rels/document.xml.rels").unwrap();
        package.insert("word/_rels/document2.xml.rels".to_owned(), rels);
        package.insert("word/document.xml".to_owned(), b"<unused/>".to_vec());
        package
    };
    let mut original = renamed("Old");
    let revised = renamed("New");
    let result = compare_docx(
        &zip(&original),
        &zip(&revised),
        &CompareOptions::new(AUTHOR, DATE),
    )
    .unwrap();
    let CompareResult::Compared { docx, changes, .. } = result else {
        panic!("comparison refused: {result:?}");
    };
    assert_eq!(changes.len(), 1);
    let mut saved = unzip(&docx);
    let xml = String::from_utf8(saved.remove("word/document2.xml").unwrap()).unwrap();
    assert!(xml.contains("<w:delText>Old</w:delText>"), "{xml}");
    assert!(xml.contains(">New</w:t>"), "{xml}");
    original.remove("word/document2.xml").unwrap();
    assert_eq!(saved, original);
}

#[test]
fn every_outcome_respects_the_result_limits() {
    let same = docx(&p("Same"));
    let (_, outcome) = compare(&same, &same, &options(r#","limits":{"maxOutputBytes":1}"#));
    assert_eq!(
        refused(&outcome),
        vec![CompareDiagnosticCode::LimitExceeded]
    );
    let with_id = |text: &str| p(text).replace("<w:p>", r#"<w:p w14:paraId="0000ABCD">"#);
    let original = docx(&[with_id("First"), with_id("Second")].concat());
    let revised = docx(&[with_id("First"), with_id("Second edit")].concat());
    let limited = options(r#","limits":{"maxDiagnostics":1}"#);
    let (_, outcome) = compare(&original, &revised, &limited);
    let CompareOutcome::Applied(applied) = outcome else {
        panic!("expected changes");
    };
    let result: serde_json::Value =
        serde_json::from_str(&applied.finish(&original, &limited.limits).unwrap().json).unwrap();
    assert_eq!(result["ok"], false);
    assert_eq!(result["diagnostics"][0]["code"], "diagnostics-truncated");
    let within = |max_result_bytes: usize| CompareLimits {
        max_result_bytes,
        ..options("").limits
    };
    let source = parts(&[p("Alpha beta."), p("Gamma.")].concat());
    let target = docx(&[p("Alpha gamma."), p("Gamma!")].concat());
    let finish = |limits: &CompareLimits| {
        let (_, outcome) = compare(&zip(&source), &target, &options(""));
        let good = saved(&source, &outcome, faithful, plain);
        let CompareOutcome::Applied(applied) = outcome else {
            panic!("expected changes");
        };
        applied.finish(&good, limits).unwrap().json
    };
    let full = finish(&within(usize::MAX));
    assert_eq!(
        serde_json::from_str::<serde_json::Value>(&full).unwrap()["ok"],
        true
    );
    let short = within(full.len() - 1);
    let limited = finish(&short);
    assert!(limited.len() <= short.max_result_bytes, "{limited}");
    let result: serde_json::Value = serde_json::from_str(&limited).unwrap();
    assert_eq!(result["diagnostics"][0]["code"], "limit-exceeded");
    let unchanged = CompareOutcome::Unchanged(Diagnostics::new(1, UnsupportedPolicy::Fail));
    let full = unchanged.to_json(&within(usize::MAX)).unwrap();
    let limited = unchanged.to_json(&within(full.len() - 1)).unwrap();
    assert_eq!(
        serde_json::from_str::<serde_json::Value>(&limited).unwrap()["diagnostics"][0]["code"],
        "limit-exceeded"
    );
}

fn styled(body: &str, styles: &str) -> BTreeMap<String, Vec<u8>> {
    let mut parts = parts(body);
    parts.insert(
        "word/styles.xml".to_owned(),
        format!(
            r#"<w:styles {}>{styles}<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style></w:styles>"#,
            ns()
        )
        .into_bytes(),
    );
    parts
}

/// Saves `outcome` with every run of the changed paragraphs carrying `props`.
fn saved_with(
    original: &BTreeMap<String, Vec<u8>>,
    outcome: &CompareOutcome,
    props: &str,
) -> Vec<u8> {
    let run = |text: &str, element: &str| {
        format!(
            r#"<w:r><w:rPr>{props}</w:rPr><w:{element} xml:space="preserve">{}</w:{element}></w:r>"#,
            escape(text)
        )
    };
    saved(
        original,
        outcome,
        |change, ids| {
            format!(
                r#"<w:del w:id="{}" w:author="{}" w:date="{UTC}">{}</w:del><w:ins w:id="{}" w:author="{}" w:date="{UTC}">{}</w:ins>"#,
                ids.deletion.unwrap(),
                escape(AUTHOR),
                run(&change.original.text, "delText"),
                ids.insertion.unwrap(),
                escape(AUTHOR),
                run(&change.revised.text, "t")
            )
        },
        |text| {
            if text.is_empty() {
                String::new()
            } else {
                run(text, "t")
            }
        },
    )
}

#[test]
fn verification_compares_effective_formatting_with_the_source() {
    let defaults = r#"<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/><w:sz w:val="22"/><w:szCs w:val="24"/></w:rPr></w:rPrDefault></w:docDefaults>"#;
    let body = |text: &str| {
        format!(r#"<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>{text} words</w:t></w:r></w:p>"#)
    };
    let original = styled(&body("old"), defaults);
    let revised = zip(&styled(&body("new"), defaults));
    let (_, outcome) = compare(&zip(&original), &revised, &options(""));
    let postconditions = &applied_state(&outcome).postconditions;
    let limits = options("").limits;
    let verify = |props: &str| {
        verify_saved_comparison(
            &saved_with(&original, &outcome, props),
            postconditions,
            &limits,
        )
        .map_err(|diagnostics| diagnostics[0].code)
    };
    assert_eq!(verify("<w:b/>"), Ok(()));
    assert_eq!(
        verify(
            r#"<w:rFonts w:ascii="Carlito" w:hAnsi="Carlito"/><w:b/><w:sz w:val="22"/><w:szCs w:val="24"/>"#
        ),
        Ok(())
    );
    for invented in [
        "<w:b/><w:bCs/>",
        r#"<w:b/><w:szCs w:val="22"/>"#,
        r#"<w:rFonts w:ascii="Carlito" w:hAnsi="Carlito" w:cs="Carlito"/><w:b/>"#,
    ] {
        assert_eq!(
            verify(invented),
            Err(CompareDiagnosticCode::RoundtripMismatch),
            "{invented}"
        );
    }
}

#[test]
fn style_toggles_are_read_at_every_level_of_a_chain() {
    let styles = r#"<w:style w:type="paragraph" w:styleId="Strong"><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Toggled"><w:basedOn w:val="Strong"/><w:rPr><w:b/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Off"><w:basedOn w:val="Strong"/><w:rPr><w:b w:val="0"/></w:rPr></w:style>"#;
    let limits = options("").limits;
    for style in ["Toggled", "Off"] {
        let body = |text: &str| {
            format!(
                r#"<w:p><w:pPr><w:pStyle w:val="{style}"/></w:pPr><w:r><w:t>{text} words</w:t></w:r></w:p>"#
            )
        };
        let original = styled(&body("old"), styles);
        let revised = zip(&styled(&body("new"), styles));
        let (_, outcome) = compare(&zip(&original), &revised, &options(""));
        let postconditions = &applied_state(&outcome).postconditions;
        let verify = |props: &str| {
            verify_saved_comparison(
                &saved_with(&original, &outcome, props),
                postconditions,
                &limits,
            )
            .map_err(|diagnostics| diagnostics[0].code)
        };
        let (same, changed) = if style == "Toggled" {
            ("<w:b/>", r#"<w:b w:val="0"/>"#)
        } else {
            (r#"<w:b w:val="0"/>"#, "<w:b/>")
        };
        assert_eq!(verify(""), Ok(()), "{style}");
        assert_eq!(verify(same), Ok(()), "{style}");
        assert_eq!(
            verify(changed),
            Err(CompareDiagnosticCode::RoundtripMismatch),
            "{style}"
        );
    }
}
