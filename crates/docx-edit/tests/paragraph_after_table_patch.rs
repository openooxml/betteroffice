use docx_edit::save::session::{SessionSaveError, Unsupported};
use docx_edit::{
    ChangeTarget, EditCtx, EditFailureCode, EditHistory, EditOperation, EditRequest, EditSource,
    EditStep, EditSuggestion, EditingDoc, ParagraphTarget, StoryRange, TargetEdge, TextTarget,
    UndoCaptureMode, UndoSession, seed_from_docx,
};

const PART: &str = "word/document.xml";
const HEAD: &str = concat!(
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\n",
    r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
    r#"xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="w14">"#,
    "\n<w:body>\n"
);
const TEXTBOX: &str = concat!(
    r#"<w:p w14:paraId="10000001" w14:textId="20000001"><w:r><w:t>Supplier questionnaire</w:t></w:r>"#,
    r#"<w:r><w:rPr><w:noProof/></w:rPr><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>"#,
    r#"<wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" "#,
    r#"relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">"#,
    r#"<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>"#,
    r#"<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
    r#"<wp:extent cx="2743200" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/>"#,
    r#"<wp:wrapNone/><wp:docPr id="1" name="Text Box 1"/><wp:cNvGraphicFramePr/>"#,
    r#"<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">"#,
    r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm>"#,
    r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx>"#,
    "<w:txbxContent><w:p><w:r><w:t>Box title</w:t></w:r></w:p></w:txbxContent>",
    r#"</wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" "#,
    r#"rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr>"#,
    "</wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice>",
    r#"<mc:Fallback><w:pict><v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202" path="m,l,21600r21600,l21600,xe">"#,
    r#"<v:stroke joinstyle="miter"/><v:path gradientshapeok="t" o:connecttype="rect"/></v:shapetype>"#,
    r##"<v:shape id="Text Box 1" o:spid="_x0000_s1026" type="#_x0000_t202" "##,
    r#"style="position:absolute;margin-left:0;margin-top:0;width:3in;height:36pt;z-index:251659264"><v:textbox>"#,
    "<w:txbxContent><w:p><w:r><w:t>Box title</w:t></w:r></w:p></w:txbxContent>",
    "</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r></w:p>"
);
const TABLE: &str = concat!(
    r#"<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>"#,
    r#"<w:tr><w:tc><w:tcPr><w:tcW w:w="9000" w:type="dxa"/></w:tcPr>"#,
    "<w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>"
);
const NOTES: &str =
    r#"<w:p w14:paraId="10000006" w14:textId="20000006"><w:r><w:t>Notes.</w:t></w:r></w:p>"#;
const SPACER: &str = r#"<w:p w14:paraId="10000003"><w:r><w:t>Spacer.</w:t></w:r></w:p>"#;
const END: &str = concat!(
    r#"<w:p w14:paraId="10000005" w14:textId="20000005"><w:r><w:rPr><w:b/></w:rPr>"#,
    "<w:lastRenderedPageBreak/><w:t>End of form.</w:t></w:r></w:p>"
);
const TAIL: &str = concat!(
    "\n",
    r#"<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" "#,
    r#"w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>"#,
    "\n</w:body>\n</w:document>"
);

fn package(blocks: &str) -> Vec<u8> {
    let xml = format!("{HEAD}{blocks}{TAIL}");
    let related = if blocks.contains("w:commentRangeEnd") {
        Some((
            "comments",
            r#"<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:comment w:id="1" w:author="Ann"><w:p><w:r><w:t>Remark</w:t></w:r></w:p></w:comment></w:comments>"#,
        ))
    } else if blocks.contains("w:footnoteReference") {
        Some((
            "footnotes",
            r#"<w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="1"><w:p><w:r><w:t>Note text</w:t></w:r></w:p></w:footnote></w:footnotes>"#,
        ))
    } else if blocks.contains("w:endnoteReference") {
        Some((
            "endnotes",
            r#"<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:id="1"><w:p><w:r><w:t>Note text</w:t></w:r></w:p></w:endnote></w:endnotes>"#,
        ))
    } else {
        None
    };
    let extra_type = related.map_or_else(String::new, |(kind, _)| {
        format!(
            r#"<Override PartName="/word/{kind}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"/>"#
        )
    });
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{extra_type}</Types>"#
            )
            .into_bytes(),
        ),
        (
            "_rels/.rels".to_owned(),
            br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="main" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
        ),
        (PART.to_owned(), xml.into_bytes()),
    ];
    if let Some((kind, content)) = related {
        parts.push((
            "word/_rels/document.xml.rels".to_owned(),
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}" Target="{kind}.xml"/></Relationships>"#
            )
            .into_bytes(),
        ));
        parts.push((format!("word/{kind}.xml"), content.as_bytes().to_vec()));
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(bytes: &[u8]) -> EditingDoc {
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, bytes).unwrap();
    doc
}

fn apply(doc: &EditingDoc, step: EditStep, undo: &UndoSession) -> Result<(), EditFailureCode> {
    let request = EditRequest {
        expect_version: doc.version(),
        source: EditSource::Agent,
        history: EditHistory::Separate,
        steps: vec![step],
    };
    doc.apply_edits(&request, undo)
        .unwrap()
        .map(|_| ())
        .map_err(|refusal| refusal.failure.code)
}

fn delete(story: &str, id: &str) -> EditStep {
    EditStep::new(EditOperation::DeleteParagraphs {
        story: story.into(),
        first_para_id: id.into(),
        last_para_id: id.into(),
    })
}

fn delete_notes(bytes: &[u8], tracked: bool) -> Result<EditingDoc, EditFailureCode> {
    let doc = open(bytes);
    let mut step = delete("body", "10000006");
    if tracked {
        step.suggest = Some(EditSuggestion {
            author: "Ann".into(),
            date: "2000-01-01T00:00:00Z".into(),
        });
    }
    apply(&doc, step, &UndoSession::new())?;
    Ok(doc)
}

fn saved_xml(doc: &EditingDoc) -> String {
    let saved = doc.save_docx().unwrap();
    let (_, xml) = ooxml_opc::unzip_parts(&saved.bytes)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == PART)
        .unwrap();
    String::from_utf8(xml).unwrap()
}

fn assert_patch(doc: &EditingDoc, blocks: &str, removed: u32) {
    let plan = doc.paragraph_save_plan();
    assert_eq!(doc.paragraph_save_plan_from_records(), plan);
    let splice = plan.spliced_parts.iter().find(|p| p.part == PART).unwrap();
    assert_eq!(splice.removed, [removed]);
    assert!(splice.changed.is_empty());
    assert!(splice.inserted.is_empty());
    assert!(splice.table_patches.is_empty());
    let expected = format!("{HEAD}{blocks}{TAIL}").replacen(NOTES, "", 1);
    assert_eq!(saved_xml(doc), expected);
}

#[test]
fn deletion_keeps_the_entire_text_box_run_and_fallback() {
    let empty = TABLE.replace("<w:p><w:r><w:t>Cell</w:t></w:r></w:p>", "<w:p/>");
    for table in [TABLE, &empty] {
        for spacer in ["", SPACER] {
            let blocks = format!("{TEXTBOX}\n{table}\n{spacer}\t{NOTES}\r\n{END}");
            let doc = delete_notes(&package(&blocks), false).unwrap();
            assert_patch(&doc, &blocks, if spacer.is_empty() { 4 } else { 5 });
        }
    }
}

#[test]
fn first_table_with_multiple_paragraphs_rows_and_merged_cells() {
    let table = concat!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>"#,
        "<w:p><w:r><w:t>Heading</w:t></w:r></w:p><w:p/></w:tc></w:tr>",
        "<w:tr><w:tc><w:p/></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>"
    );
    let blocks = format!("{table}{NOTES}{END}{TABLE}{SPACER}<w:p/>");
    let doc = delete_notes(&package(&blocks), false).unwrap();
    assert_patch(&doc, &blocks, 4);
}

#[test]
fn typing_in_the_removed_paragraph_does_not_change_the_table() {
    let blocks = format!("{TABLE}{NOTES}{END}");
    let doc = open(&package(&blocks));
    insert(&doc, "body", "10000006");
    apply(&doc, delete("body", "10000006"), &UndoSession::new()).unwrap();
    assert_patch(&doc, &blocks, 1);
}

#[test]
fn typing_elsewhere_before_or_after_deletion_keeps_the_whole_write() {
    let blocks = format!("{TEXTBOX}\n{TABLE}\n{NOTES}\r\n{END}\n{SPACER}");
    let bytes = package(&blocks);
    for edit_first in [true, false] {
        let doc = open(&bytes);
        if edit_first {
            insert(&doc, "body", "10000003");
        }
        apply(&doc, delete("body", "10000006"), &UndoSession::new()).unwrap();
        if !edit_first {
            insert(&doc, "body", "10000003");
        }
        assert_whole_plan(&doc);
    }
}

#[test]
fn only_a_single_deletion_in_the_body_can_transfer_the_table() {
    #[derive(Debug)]
    enum Change {
        Text,
        TypedBack,
        Insert,
        Delete,
        Section(&'static str),
        PersistKeptIds,
        PersistSourceIds,
    }
    use Change::*;

    let middle = r#"<w:p w14:paraId="10000004"><w:pPr><w:sectPr><w:pgSz w:w="11000" w:h="15840"/></w:sectPr></w:pPr></w:p>"#;
    let other = r#"<w:p w14:paraId="10000007"><w:r><w:t>More.</w:t></w:r></w:p>"#;
    let blocks = format!("{SPACER}{middle}{TABLE}{NOTES}{END}{TABLE}{other}<w:p/>");
    let identified_table = TABLE.replace("<w:p>", r#"<w:p w14:paraId="10000002">"#);
    let boxed = format!("{TEXTBOX}{identified_table}{NOTES}{END}");
    for change in [
        Text,
        TypedBack,
        Insert,
        Delete,
        Section("10000004"),
        Section("final"),
        PersistKeptIds,
        PersistSourceIds,
    ] {
        let (body, removed) = match change {
            PersistSourceIds => (&boxed, 4),
            _ => (&blocks, 3),
        };
        let doc = delete_notes(&package(body), false).unwrap();
        assert_patch(&doc, body, removed);
        let undo = UndoSession::new();
        undo.set_capture_mode(UndoCaptureMode::Manual);
        undo.track(&doc);
        let ctx = EditCtx::local("", "");
        match change {
            Text | TypedBack => {
                doc.delete_range(&ctx, StoryRange::new("body", 1, 2))
                    .unwrap();
                if matches!(change, TypedBack) {
                    doc.replace_range(&ctx, StoryRange::new("body", 1, 2), "pa")
                        .unwrap();
                    assert_eq!(doc.paragraphs("body").unwrap()[0].text, "Spacer.");
                }
            }
            Insert => {
                let end = doc.paragraph_mark_position("10000003").unwrap();
                doc.split_paragraph(&ctx, end, None).unwrap();
            }
            Delete => apply(&doc, delete("body", "10000007"), &undo).unwrap(),
            Section(section) => {
                let step = EditStep::new(EditOperation::SetSectionProperties {
                    section: section.into(),
                    properties: serde_json::json!({"pageWidth": 12000}),
                });
                apply(&doc, step, &undo).unwrap();
            }
            PersistKeptIds | PersistSourceIds => {
                assert!(!doc.persist_paragraph_ids().unwrap().assignments.is_empty());
            }
        }
        let plan = doc.paragraph_save_plan_from_records();
        assert!(
            plan.spliced_parts
                .iter()
                .chain(&plan.section_spliced_parts)
                .all(|p| p.part != PART),
            "{change:?}"
        );
        if matches!(change, PersistKeptIds | PersistSourceIds) {
            assert_eq!(
                plan.assignments.is_empty(),
                matches!(change, PersistKeptIds)
            );
        } else {
            assert!(undo.undo(), "{change:?}");
            assert_patch(&doc, body, removed);
        }
    }
}

#[test]
fn undo_and_redo_each_deletion_across_two_tables() {
    let blocks = format!("{TABLE}{NOTES}{END}{TABLE}{SPACER}<w:p/>");
    let doc = open(&package(&blocks));
    let undo = UndoSession::new();
    apply(&doc, delete("body", "10000006"), &undo).unwrap();
    assert_patch(&doc, &blocks, 1);
    assert!(undo.undo());
    assert_eq!(saved_xml(&doc), format!("{HEAD}{blocks}{TAIL}"));
    assert!(undo.redo());
    assert_patch(&doc, &blocks, 1);
    apply(&doc, delete("body", "10000003"), &undo).unwrap();
    assert_whole_plan(&doc);
    assert!(undo.undo());
    assert_patch(&doc, &blocks, 1);
    assert!(undo.redo());
    assert_whole_plan(&doc);
}

#[test]
fn deleting_the_successor_as_well_keeps_the_whole_write() {
    let blocks = format!("{TABLE}{NOTES}{END}{SPACER}");
    let doc = delete_notes(&package(&blocks), false).unwrap();
    assert_patch(&doc, &blocks, 1);
    apply(&doc, delete("body", "10000005"), &UndoSession::new()).unwrap();
    assert_whole_plan(&doc);
}

fn assert_whole(blocks: &str) {
    let doc = delete_notes(&package(blocks), false).unwrap();
    assert_whole_plan(&doc);
}

fn assert_whole_plan(doc: &EditingDoc) {
    let plan = doc.paragraph_save_plan();
    assert!(plan.touched_parts.iter().any(|(path, _)| path == PART));
    assert!(!plan.patched_parts.iter().any(|(path, _)| path == PART));
    assert!(!plan.spliced_parts.iter().any(|p| p.part == PART));
    assert!(!plan.section_spliced_parts.iter().any(|p| p.part == PART));
    assert!(matches!(
        doc.save_docx(),
        Err(SessionSaveError::Unsupported(_))
    ));
}

#[test]
fn a_missing_cell_paragraph_or_a_row_without_cells_is_not_a_source_range() {
    for table in [
        TABLE.replace("</w:tr>", "<w:tc/></w:tr>"),
        TABLE.replace("</w:tbl>", "<w:tr/></w:tbl>"),
    ] {
        assert_whole(&format!("{table}{NOTES}{END}"));
    }
}

#[test]
fn a_skipped_vertical_merge_continuation_leaves_a_gap_in_the_source_ordinals() {
    let table = concat!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>"#,
        r#"<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr><w:p/></w:tc>"#,
        "<w:tc><w:p/></w:tc></w:tr>",
        "<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc>",
        "<w:tc><w:p/></w:tc></w:tr></w:tbl>"
    );
    assert_whole(&format!("{table}{NOTES}{END}"));
}

#[test]
fn spanning_fields_keep_the_original_refusal_for_each_layout() {
    let begin = concat!(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
        r#"<w:r><w:instrText xml:space="preserve"> QUOTE "Notes." </w:instrText></w:r>"#,
        r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r></w:p>"#
    );
    let close = r#"<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let inside = TABLE.replace("<w:p><w:r><w:t>Cell</w:t></w:r></w:p>", begin);
    let plain = delete_notes(&package(&format!("{begin}{NOTES}{END}{close}")), false).unwrap();
    assert!(matches!(
        plain.save_docx(),
        Err(SessionSaveError::Unsupported(Unsupported::Paragraph { kind, .. }))
            if kind == "spanningField"
    ));
    for before in [format!("{begin}{TABLE}"), inside] {
        let blocks = format!("{before}{NOTES}{END}{close}");
        let doc = delete_notes(&package(&blocks), false).unwrap();
        assert!(matches!(
            doc.save_docx(),
            Err(SessionSaveError::Unsupported(Unsupported::WholePart { part })) if part == PART
        ));
    }
}

#[test]
fn moving_comment_start_left_in_successor_keeps_whole_write() {
    let successor = concat!(
        r#"<w:p w14:paraId="10000005"><w:r><w:t>AB</w:t></w:r>"#,
        r#"<w:commentRangeStart w:id="1"/><w:r><w:t>CD</w:t></w:r></w:p>"#
    );
    let last = concat!(
        r#"<w:p w14:paraId="10000007"><w:r><w:t>EF</w:t></w:r>"#,
        r#"<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>"#
    );
    let bytes = package(&format!("{TABLE}{NOTES}{successor}{last}"));
    let doc = delete_notes(&bytes, false).unwrap();
    let range = || {
        let anchors = doc.resolve_comment("1").unwrap();
        assert_eq!(anchors.len(), 1);
        (anchors[0].start, anchors[0].end)
    };
    assert_eq!(range(), (3, 8));
    doc.set_comment_ranges("1", &[StoryRange::new("body", 2, 8)])
        .unwrap();
    assert_eq!(range(), (2, 8));
    assert_whole_plan(&doc);
}

#[test]
fn proofing_range_across_deletion_keeps_whole_write() {
    let notes = NOTES.replace("<w:r>", r#"<w:proofErr w:type="spellStart"/><w:r>"#);
    let end = END.replace("</w:p>", r#"<w:proofErr w:type="spellEnd"/></w:p>"#);
    assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{end}"));
}

#[test]
fn trailing_page_break_before_empty_successor_keeps_whole_write() {
    for kind in ["page", "column"] {
        let line = format!(r#"<w:r><w:br w:type="{kind}"/></w:r></w:p>"#);
        let notes = NOTES.replace("</w:p>", &line);
        assert_whole(&format!("{TEXTBOX}{TABLE}{notes}<w:p/>"));
    }
}

#[test]
fn conflict_revision_on_paragraph_mark_keeps_whole_write() {
    for kind in ["conflictIns", "conflictDel"] {
        let mark = format!(r#"<w14:{kind} w:id="2" w:author="Ann"/>"#);
        let properties = format!("<w:pPr><w:rPr>{mark}</w:rPr></w:pPr><w:r>");
        let notes = NOTES.replace("<w:r>", &properties);
        assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{END}"));
    }
}

#[test]
fn tracked_numbering_change_keeps_whole_write() {
    let properties = concat!(
        r#"<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>"#,
        r#"<w:numberingChange w:id="2" w:author="Ann" w:original="1."/></w:numPr></w:pPr>"#
    );
    let notes = NOTES.replace("<w:r>", &format!("{properties}<w:r>"));
    assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{END}"));
}

#[test]
fn bookmark_markers_in_successor_keep_whole_write() {
    let end = END
        .replace("<w:r>", r#"<w:bookmarkStart w:id="1" w:name="mark"/><w:r>"#)
        .replace("</w:p>", r#"<w:bookmarkEnd w:id="1"/></w:p>"#);
    assert_whole(&format!("{TEXTBOX}{TABLE}{NOTES}{end}"));
}

#[test]
fn hyperlink_in_unchanged_successor_keeps_whole_write() {
    let end = END
        .replace("<w:r>", r#"<w:hyperlink w:anchor="_top"><w:r>"#)
        .replace("</w:r>", "</w:r></w:hyperlink>");
    assert_whole(&format!("{TEXTBOX}{TABLE}{NOTES}{end}"));
}

#[test]
fn fields_and_inline_controls_in_the_successor_keep_the_whole_write() {
    for content in [
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
        r#"<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>Value</w:t></w:r></w:sdtContent></w:sdt>"#,
    ] {
        assert_whole(&format!("{TABLE}{NOTES}<w:p>{content}</w:p>"));
    }
}

fn insert(doc: &EditingDoc, story: &str, id: &str) {
    let step = EditStep::new(EditOperation::InsertText {
        target: TextTarget::Paragraph(ParagraphTarget {
            story: story.into(),
            para_id: id.into(),
        }),
        at: TargetEdge::End,
        text: " changed".into(),
        runs: None,
    });
    apply(doc, step, &UndoSession::new()).unwrap();
}

#[test]
fn changed_cell_or_successor() {
    let table = TABLE.replace("<w:p>", r#"<w:p w14:paraId="10000002">"#);
    let bytes = package(&format!("{TEXTBOX}{table}{NOTES}{END}"));
    for (story, para_id) in [("body:t0:r0c0", "10000002"), ("body", "10000005")] {
        let doc = delete_notes(&bytes, false).unwrap();
        insert(&doc, story, para_id);
        assert_whole_plan(&doc);
    }
}

#[test]
fn between_tables() {
    let next = TABLE.replace("Cell", "Next");
    assert_whole(&format!("{TEXTBOX}{TABLE}{NOTES}{next}{END}"));
}

#[test]
fn nested_table() {
    let inner = TABLE.replace("Cell", "Inner");
    let nested = TABLE.replace("</w:tcPr>", &format!("</w:tcPr>{inner}"));
    assert_whole(&format!("{TEXTBOX}{nested}{NOTES}{END}"));
}

#[test]
fn nested_table_with_nonstandard_prefix_keeps_whole_write() {
    let alternate = concat!(
        r#"<mc:AlternateContent><mc:Choice Requires="x">"#,
        r#"<x:tbl xmlns:x="urn:foo"/></mc:Choice><mc:Fallback/></mc:AlternateContent>"#
    );
    let nested = TABLE.replace("</w:tcPr>", &format!("</w:tcPr>{alternate}"));
    assert_whole(&format!("{TEXTBOX}{nested}{NOTES}{END}"));
}

#[test]
fn nested_table_without_prefix_keeps_whole_write() {
    let nested = TABLE.replace("</w:tcPr>", "</w:tcPr><tbl xmlns=\"urn:foo\"/>");
    assert_whole(&format!("{TEXTBOX}{nested}{NOTES}{END}"));
}

#[test]
fn paragraph_after_a_table_inside_a_cell_or_control_keeps_the_whole_write() {
    let inner = format!("{TABLE}{NOTES}{END}");
    let cell = TABLE.replace("<w:p><w:r><w:t>Cell</w:t></w:r></w:p>", &inner);
    let control = format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent>{inner}</w:sdtContent></w:sdt>"#
    );
    for (prefix, story) in [(cell, "body:t0:r0c0"), (control, "body:sdt0")] {
        let doc = open(&package(&format!("{prefix}{SPACER}")));
        apply(&doc, delete(story, "10000006"), &UndoSession::new()).unwrap();
        assert_whole_plan(&doc);
    }
}

#[test]
fn transparent_wrapper_around_table_and_paragraphs_keeps_whole_write() {
    for (wrapper, tail) in [("w:customXml", ""), ("w:smartTag", TEXTBOX)] {
        assert_whole(&format!("<{wrapper}>{TABLE}{NOTES}{END}</{wrapper}>{tail}"));
    }
}

#[test]
fn table_in_content_control() {
    assert_whole(&format!(
        r#"{TEXTBOX}<w:sdt><w:sdtPr><w:tag w:val="block"/></w:sdtPr><w:sdtContent>{TABLE}</w:sdtContent></w:sdt>{NOTES}{END}"#
    ));
}

#[test]
fn bookmark_end() {
    let notes = NOTES
        .replace("<w:r>", r#"<w:bookmarkStart w:id="1" w:name="mark"/><w:r>"#)
        .replace("</w:p>", r#"<w:bookmarkEnd w:id="1"/></w:p>"#);
    assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{END}"));
}

#[test]
fn permission_end() {
    let notes = NOTES
        .replace(
            "<w:r>",
            r#"<w:permStart w:id="1" w:edGrp="everyone"/><w:r>"#,
        )
        .replace("</w:p>", r#"<w:permEnd w:id="1"/></w:p>"#);
    assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{END}"));
    let notes = notes.replace(r#"<w:permEnd w:id="1"/>"#, "");
    let end = END.replace("</w:p>", r#"<w:permEnd w:id="1"/></w:p>"#);
    assert_whole(&format!("{TEXTBOX}{TABLE}{notes}{end}"));
}

fn assert_refused(notes: &str, end: &str, tracked: bool) {
    let bytes = package(&format!("{TEXTBOX}{TABLE}{notes}{end}"));
    assert_eq!(
        delete_notes(&bytes, tracked).err(),
        Some(EditFailureCode::Unsupported)
    );
}

#[test]
fn section_break_refuses_deletion_before_save() {
    let notes = NOTES.replace("<w:r>", "<w:pPr><w:sectPr/></w:pPr><w:r>");
    assert_refused(&notes, END, false);
}

#[test]
fn accepted_deletion_of_section_break_keeps_whole_write() {
    let notes = NOTES.replace("<w:r>", "<w:pPr><w:sectPr/></w:pPr><w:r>");
    let bytes = package(&format!("{TABLE}{notes}{END}"));
    let doc = EditingDoc::new(71);
    seed_from_docx(&doc, &bytes).unwrap();
    let receipt = doc
        .delete_range(
            &EditCtx::local("Ann", "2000-01-01T00:00:00Z").suggesting(),
            StoryRange::new("body", 1, 8),
        )
        .unwrap();
    doc.accept_change(
        &EditCtx::local("", ""),
        &ChangeTarget::Revision(receipt.revision_ids[0].clone()),
    )
    .unwrap();
    assert_eq!(
        doc.story_paragraph_ids("body").unwrap(),
        [Some("10000005".to_owned())]
    );
    assert_whole_plan(&doc);
}

#[test]
fn bookmark_start_refuses_deletion_before_save() {
    let notes = NOTES.replace("<w:r>", r#"<w:bookmarkStart w:id="1" w:name="mark"/><w:r>"#);
    let end = END.replace("</w:p>", r#"<w:bookmarkEnd w:id="1"/></w:p>"#);
    assert_refused(&notes, &end, false);
}

#[test]
fn comment_start_refuses_deletion_before_save() {
    let notes = NOTES.replace("<w:r>", r#"<w:commentRangeStart w:id="1"/><w:r>"#);
    let end = END.replace(
        "</w:p>",
        r#"<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>"#,
    );
    assert_refused(&notes, &end, false);
}

#[test]
fn note_references_refuse_deletion_before_save() {
    for kind in ["footnoteReference", "endnoteReference"] {
        let run = format!(r#"<w:r><w:{kind} w:id="1"/></w:r></w:p>"#);
        assert_refused(&NOTES.replace("</w:p>", &run), END, false);
    }
}

#[test]
fn inline_control_refuses_deletion_before_save() {
    let notes = NOTES
        .replace("<w:r>", "<w:sdt><w:sdtPr/><w:sdtContent><w:r>")
        .replace("</w:r>", "</w:r></w:sdtContent></w:sdt>");
    assert_refused(&notes, END, false);
}

#[test]
fn comment_end_refuses_deletion_before_save() {
    let notes = NOTES
        .replace("<w:r>", r#"<w:commentRangeStart w:id="1"/><w:r>"#)
        .replace(
            "</w:p>",
            r#"<w:commentRangeEnd w:id="1"/><w:r><w:commentReference w:id="1"/></w:r></w:p>"#,
        );
    assert_refused(&notes, END, false);
}

#[test]
fn body_tail_refuses_deletion_before_save() {
    assert_refused(NOTES, "", false);
}

#[test]
fn tracked_deletion_is_refused_before_save() {
    assert_refused(NOTES, END, true);
}
