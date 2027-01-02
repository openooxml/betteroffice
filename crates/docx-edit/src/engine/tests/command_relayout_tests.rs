use super::*;
use equal_column_pictures::{PAGE, first_section, margins, opened, picture, text_end};
use lowering_fixture::{Package, para, run};

/// The worker's text-command loop over one engine: each command edits, lays
/// the document out again and builds the frame the host applies.
struct CommandHost<'a> {
    engine: &'a EngineSession,
    request: String,
    extras: String,
    retained: HashMap<u64, crate::frame_delta::TestFramePage>,
    /// The client id and package `engine` was seeded from, which cold
    /// sessions seed from too.
    seed: Option<(u64, Vec<u8>)>,
}

impl<'a> CommandHost<'a> {
    fn open(engine: &'a EngineSession, font: u32) -> Self {
        Self::open_with(engine, small_page_request(font))
    }

    /// [`Self::open`] with the region request `request`, whose fonts the
    /// frames use too.
    fn open_with(engine: &'a EngineSession, request: String) -> Self {
        engine.set_local_lowering(true);
        engine
            .layout_document_with_regions_retained(&request)
            .unwrap();
        let parsed: serde_json::Value = serde_json::from_str(&request).unwrap();
        let extras = json!({"fontChains": parsed["measurement"]["fontChains"]}).to_string();
        let mut retained = HashMap::new();
        let frame = engine.build_display_list_frame(&extras, 0).unwrap();
        crate::frame_delta::apply_placeholder_test_frame(&frame, &mut retained);
        Self {
            engine,
            request,
            extras,
            retained,
            seed: None,
        }
    }

    /// Checks against cold sessions seeded from `bytes` under `client_id`, the
    /// package and id `engine` was seeded from.
    fn seeded(mut self, client_id: u64, bytes: Vec<u8>) -> Self {
        self.seed = Some((client_id, bytes));
        self
    }

    fn insert(&mut self, offset: u32, text: &str) {
        self.engine
            .edit_resident_text(
                crate::StoryRange::new("body", offset, offset),
                Some(text),
                true,
            )
            .unwrap();
        self.relayout(Some("body"));
    }

    fn delete(&mut self, start: u32, end: u32) {
        self.engine
            .edit_resident_text(crate::StoryRange::new("body", start, end), None, true)
            .unwrap();
        self.relayout(Some("body"));
    }

    /// A plain text command as the worker routes it: the resident edit and
    /// relayout where the engine takes them, else the generic edit and the full
    /// relayout. Returns whether it was resident.
    fn command(&mut self, story: &str, start: u32, end: u32, text: Option<&str>) -> bool {
        let index = self.engine.doc().paragraph_index(story).unwrap();
        let paragraph = |offset| index.para_at(offset).unwrap().para_id.to_string();
        let resident =
            self.engine
                .takes_resident_text_edit(story, &paragraph(start), &paragraph(end), text);
        if resident {
            self.engine
                .edit_resident_text(crate::StoryRange::new(story, start, end), text, true)
                .unwrap();
            self.relayout(Some(story));
            return true;
        }
        let ctx = crate::EditCtx::local("", "");
        match text {
            Some(text) if start != end => self.engine.doc().replace_range(
                &ctx,
                crate::StoryRange::new(story, start, end),
                text,
            ),
            Some(text) => self.engine.doc().insert_text(
                &ctx,
                crate::Position::new(story, start),
                text,
                crate::FormatPolicy::Inherit,
            ),
            None => self
                .engine
                .doc()
                .delete_range(&ctx, crate::StoryRange::new(story, start, end)),
        }
        .unwrap();
        self.relayout(None);
        false
    }

    /// A key typed with the cursor's `marks` on (Ctrl+B with nothing
    /// selected) as the worker routes it where the engine takes it resident:
    /// the one marked edit and the relayout of its story.
    fn marked(
        &mut self,
        story: &str,
        start: u32,
        end: u32,
        text: &str,
        marks: &crate::format::CaretMarks,
    ) {
        let index = self.engine.doc().paragraph_index(story).unwrap();
        let paragraph = |offset| index.para_at(offset).unwrap().para_id.to_string();
        assert!(self.engine.takes_resident_text_edit(
            story,
            &paragraph(start),
            &paragraph(end),
            Some(text)
        ));
        self.engine
            .edit_resident_text_marked(
                crate::StoryRange::new(story, start, end),
                Some(text),
                true,
                Some(marks),
            )
            .unwrap();
        self.relayout(Some(story));
    }

    fn relayout(&mut self, story: Option<&str>) {
        self.engine
            .layout_document_with_regions_after_edit(&self.request, story)
            .unwrap();
        let epoch = self.engine.display.borrow().binary_frame_epoch;
        let frame = self
            .engine
            .build_display_list_frame(&self.extras, epoch)
            .unwrap();
        crate::frame_delta::apply_placeholder_test_frame(&frame, &mut self.retained);
    }

    fn assert_matches_cold(&mut self, label: &str) {
        let epoch = self.engine.display.borrow().binary_frame_epoch;
        let frame = self
            .engine
            .build_display_list_frame(&self.extras, epoch)
            .unwrap();
        let seed = self
            .seed
            .as_ref()
            .map(|(client_id, bytes)| (*client_id, bytes.as_slice()));
        assert_returned_frame_matches_seeded_cold(
            self.engine,
            &self.request,
            &frame,
            &mut self.retained,
            seed,
        );
        let cold = cold_session(self.engine, 9712, seed);
        cold.layout_regions_for_trigger(&self.request, None, RelayoutTrigger::Open)
            .unwrap();
        assert_eq!(
            self.engine.retained_headers_footers_json().unwrap(),
            cold.retained_headers_footers_json().unwrap(),
            "{label}: headers and footers"
        );
    }
}

fn paragraph_end(engine: &EngineSession, index: usize) -> u32 {
    let paragraph = engine.doc().paragraphs("body").unwrap()[index]
        .para_id
        .clone();
    engine
        .doc()
        .paragraph_index("body")
        .unwrap()
        .para_span(&paragraph)
        .unwrap()
        .1
}

/// The body's segments and every root as JSON, whose maps compare whatever
/// order their entries were integrated in.
fn document_content(engine: &EngineSession) -> (Vec<crate::StorySegment>, BTreeMap<String, Any>) {
    use yrs::types::ToJson;
    use yrs::{ReadTxn, Transact};
    let roots = {
        let txn = engine.doc().doc.transact();
        txn.root_refs()
            .map(|(name, root)| (name.to_owned(), root.to_json(&txn)))
            .collect()
    };
    (engine.doc().story_segments("body").unwrap(), roots)
}

#[test]
fn document_content_tells_documents_apart() {
    let ctx = crate::EditCtx::local("", "");
    let engine = paragraphs_engine(9715, 3);
    assert_eq!(
        document_content(&engine),
        document_content(&paragraphs_engine(9715, 3))
    );
    let typed = paragraphs_engine(9715, 3);
    typed
        .doc()
        .insert_text(
            &ctx,
            crate::Position::new("body", 2),
            "x",
            crate::FormatPolicy::Inherit,
        )
        .unwrap();
    let bold = paragraphs_engine(9715, 3);
    bold.doc()
        .toggle_format(
            &ctx,
            crate::StoryRange::new("body", 1, 3),
            crate::SimpleFormat::Bold,
        )
        .unwrap();
    let renumbered = paragraphs_engine(9716, 3);
    for (label, other) in [
        ("an extra character", &typed),
        ("a run attribute", &bold),
        ("paragraph ids", &renumbered),
    ] {
        assert_ne!(
            document_content(&engine),
            document_content(other),
            "{label}"
        );
    }
}

/// The work one keystroke does that would scale with the document.
#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
struct KeystrokeWork {
    paragraphs_flushed: usize,
    full_lowerings: u64,
    transcoded: usize,
    resolved_lines: usize,
    measured_blocks: u64,
    paginated_pages: usize,
    full_paginations: u64,
    rebuilt_display_pages: u64,
    full_display_builds: u64,
}

fn keystroke_work(engine: &EngineSession, keystroke: impl FnOnce()) -> KeystrokeWork {
    crate::bridge::PARAGRAPHS_FLUSHED.with(|flushed| flushed.set(0));
    docx_layout::work_counters::take();
    let before = engine.stats();
    keystroke();
    let after = engine.stats();
    let layout = docx_layout::work_counters::take();
    KeystrokeWork {
        paragraphs_flushed: crate::bridge::PARAGRAPHS_FLUSHED.with(Cell::get),
        full_lowerings: after.lower_cache_misses - before.lower_cache_misses,
        transcoded: layout.transcoded,
        resolved_lines: layout.resolved_lines,
        measured_blocks: after.resident_measure_calls - before.resident_measure_calls,
        paginated_pages: after.rebuilt_pages,
        full_paginations: (after.pagination_calls - before.pagination_calls)
            - (after.incremental_pagination_calls - before.incremental_pagination_calls),
        rebuilt_display_pages: after.rebuilt_display_pages - before.rebuilt_display_pages,
        full_display_builds: (after.display_builds - before.display_builds)
            - (after.incremental_display_builds - before.incremental_display_builds),
    }
}

/// Types into, then deletes from, the fifth paragraph of a document of
/// `paragraphs` paragraphs, returning each keystroke's work.
fn typing_work(font: u32, paragraphs: usize) -> Vec<KeystrokeWork> {
    let engine = paragraphs_engine(9711, paragraphs);
    let mut host = CommandHost::open(&engine, font);
    let end = paragraph_end(&engine, 4);
    let mut work: Vec<_> = (0..4)
        .map(|key| keystroke_work(&engine, || host.insert(end + key, "x")))
        .collect();
    work.extend(
        (0..2).map(|key| keystroke_work(&engine, || host.delete(end + 3 - key, end + 4 - key))),
    );
    work
}

#[test]
fn command_keystroke_work_does_not_grow_with_the_document() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let small = typing_work(font, 10);
    assert_eq!(small, typing_work(font, 1000));
    for work in &small {
        assert_eq!(work.full_lowerings, 0, "{small:?}");
        assert_eq!(work.full_paginations, 0, "{small:?}");
        assert_eq!(work.full_display_builds, 0, "{small:?}");
        assert_eq!(work.paragraphs_flushed, 1, "{small:?}");
        assert_eq!(work.measured_blocks, 1, "{small:?}");
    }
}

#[test]
fn command_edits_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let engine = paragraphs_engine(9713, 40);
    let twin = paragraphs_engine(9713, 40);
    let mut host = CommandHost::open(&engine, font);
    twin.set_local_lowering(true);
    twin.layout_document_with_regions_retained(&host.request)
        .unwrap();
    let mut undo = engine.doc().undo_manager();
    let mut twin_undo = twin.doc().undo_manager();
    let ctx = crate::EditCtx::local("", "");
    let twin_insert = |offset: u32, text: &str| {
        twin.doc()
            .insert_text(
                &ctx,
                crate::Position::new("body", offset),
                text,
                crate::FormatPolicy::Inherit,
            )
            .unwrap();
    };
    let twin_delete = |start: u32, end: u32| {
        twin.doc()
            .delete_range(&ctx, crate::StoryRange::new("body", start, end))
            .unwrap();
    };
    let check = |host: &mut CommandHost, label: &str| {
        twin.layout_document_with_regions_retained(&host.request)
            .unwrap();
        assert_eq!(
            document_content(host.engine),
            document_content(&twin),
            "{label}: document"
        );
        host.assert_matches_cold(label);
    };

    let end = paragraph_end(&engine, 5);
    host.insert(end - 4, "x");
    twin_insert(end - 4, "x");
    check(&mut host, "typing");

    host.insert(end - 2, "pasted, several words long");
    twin_insert(end - 2, "pasted, several words long");
    check(&mut host, "paste");

    host.delete(end - 3, end - 2);
    twin_delete(end - 3, end - 2);
    check(&mut host, "backspace");

    host.delete(end, end + 5);
    twin_delete(end, end + 5);
    check(&mut host, "forward delete");

    let end = paragraph_end(&engine, 7);
    engine
        .doc()
        .split_paragraph(&ctx, crate::Position::new("body", end - 6), None)
        .unwrap();
    twin.doc()
        .split_paragraph(&ctx, crate::Position::new("body", end - 6), None)
        .unwrap();
    host.relayout(None);
    check(&mut host, "enter");
    host.insert(end - 5, "y");
    twin_insert(end - 5, "y");
    check(&mut host, "typing after enter");

    undo.add_undo_barrier();
    twin_undo.add_undo_barrier();
    let end = paragraph_end(&engine, 2);
    let long = "A long pasted passage that wraps over several lines and moves the page breaks. ";
    host.insert(end, &long.repeat(6));
    twin_insert(end, &long.repeat(6));
    check(&mut host, "page-break-moving paste");

    assert!(undo.undo());
    assert!(twin_undo.undo());
    host.relayout(None);
    check(&mut host, "undo");

    let end = paragraph_end(&engine, 2);
    host.insert(end, "z");
    twin_insert(end, "z");
    check(&mut host, "typing after undo");

    let start = paragraph_end(&engine, 0) - 3;
    host.delete(start, start + 3);
    twin_delete(start, start + 3);
    check(&mut host, "delete to the paragraph end");
}

const INLINE_SHAPE: &str = r#"<w:r><w:drawing><wp:inline><wp:extent cx="457200" cy="228600"/><wp:docPr id="3" name="shape"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;

const ANCHORED_SHAPE: &str = r#"<w:r><w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>left</wp:align></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="457200" cy="228600"/><wp:wrapNone/><wp:docPr id="4" name="anchored"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>"#;

/// Six short paragraphs ahead of pages holding paragraphs split across pages
/// and the `objects` named: "table", "image" (inline), "shape" (inline) or
/// "anchored" (a floating shape).
fn objects_engine(client_id: u64, objects: &[&str]) -> EngineSession {
    seeded_engine(client_id, &objects_package(objects))
}

/// A session seeded from `bytes`, as a host opens it.
fn seeded_engine(client_id: u64, bytes: &[u8]) -> EngineSession {
    let engine = EngineSession::new(client_id);
    crate::seed_from_docx(engine.doc(), bytes).unwrap();
    engine.set_relayout_trigger(RelayoutTrigger::Open);
    engine
}

fn page_end_body(content: &str, tail: &str) -> String {
    let lead = lowering_pages::p(
        "71000001",
        r#"<w:pPr><w:spacing w:lineRule="exact" w:line="4034"/></w:pPr><w:r><w:t>A</w:t></w:r>"#,
    );
    let mark = lowering_pages::p(
        "71000002",
        &format!(
            r#"<w:pPr><w:spacing w:lineRule="auto" w:line="276"/><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr></w:pPr>{content}"#
        ),
    );
    format!("{lead}{mark}{tail}")
}

fn small_page_xml(body: &str) -> String {
    format!(
        r#"{body}<w:sectPr><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>"#
    )
}

fn late_reference(last: &str) -> Vec<u8> {
    let mut tail: String = (0..64)
        .map(|index| {
            lowering_pages::p(
                &format!("{:08X}", 0x7200_0000 + index),
                "<w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Next</w:t></w:r>",
            )
        })
        .collect();
    tail.push_str(&lowering_pages::p("73000000", last));
    lowering_pages::with_body(&small_page_xml(&page_end_body("", &tail)))
}

#[test]
fn tab_reference_beyond_preview_keeps_the_first_page_stable() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let bytes = late_reference("<w:r><w:tab/></w:r>");
    let render = |preview| {
        let engine = seeded_engine(9902, &bytes);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        {
            let mut cache = engine.render.borrow_mut();
            let body = cache.stories.get_mut("body").unwrap();
            let blocks = Rc::make_mut(&mut body.blocks).shared_mut();
            let LayoutBlock::Paragraph(last) = Rc::make_mut(blocks.last_mut().unwrap()) else {
                panic!("expected the trailing paragraph");
            };
            let Run::Tab(tab) = &mut last.runs[0] else {
                panic!("expected the trailing tab");
            };
            tab.fmt.footnote_ref_id = Some(1.0);
            assert!(collect_note_refs(&body.blocks.to_vec()).is_empty());
        }
        let output = if preview {
            engine.layout_document_with_regions_prefix_retained_json(&request, 1)
        } else {
            engine.layout_document_with_regions_retained_json(&request)
        }
        .unwrap();
        let value: serde_json::Value = serde_json::from_str(&output).unwrap();
        assert_eq!(value["provisional"] == true, preview);
        if !preview {
            let pagination = engine.pagination.borrow();
            let last = pagination.input.as_ref().unwrap().measured.last().unwrap();
            let LayoutBlock::Paragraph(paragraph) = &last.block else {
                panic!("expected the trailing paragraph");
            };
            assert!(matches!(
                &paragraph.runs[0],
                Run::Tab(tab) if tab.fmt.footnote_ref_id == Some(1.0)
            ));
        }
        let fragments = &value["layout"]["pages"][0]["fragments"];
        assert!(!fragments.as_array().unwrap().is_empty());
        fragments.clone()
    };
    assert_eq!(render(true), render(false));
}

#[test]
fn a_note_outside_the_seeded_preview_preserves_the_first_page() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let bytes = late_reference(r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#);
    let full = seeded_engine(9904, &bytes);
    let mut request = lowering_pages::region_request(&full, &bytes, font);
    request["notes"]["contents"] = json!([]);
    let request = request.to_string();
    let preview = EngineSession::new(9904);
    assert!(crate::seed::seed_docx_preview(preview.doc(), &bytes, 40).unwrap());
    assert!(preview.doc().paragraphs("body").unwrap().len() < 67);
    let prefix = preview
        .layout_document_with_regions_prefix_retained_json(&request, 1)
        .unwrap();
    let complete = full
        .layout_document_with_regions_retained_json(&request)
        .unwrap();
    let prefix: serde_json::Value = serde_json::from_str(&prefix).unwrap();
    let complete: serde_json::Value = serde_json::from_str(&complete).unwrap();
    assert_eq!(prefix["provisional"], true);
    let first = &prefix["layout"]["pages"][0];
    assert_eq!(first["fragments"].as_array().unwrap().len(), 1);
    assert_eq!(first, &complete["layout"]["pages"][0]);
}

#[test]
fn a_hidden_footnote_reference_keeps_the_full_empty_line() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let tail = lowering_pages::p(
        "71000003",
        r#"<w:r><w:t>Next</w:t></w:r><w:r><w:rPr><w:vanish/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#,
    );
    let bytes = lowering_pages::with_body(&small_page_xml(&page_end_body("", &tail)));
    let engine = seeded_engine(9905, &bytes);
    let mut request = lowering_pages::region_request(&engine, &bytes, font);
    request["notes"]["contents"] = json!([]);
    request["options"]["documentHasNotes"] = json!(false);
    request["renderEnv"]["showHiddenText"] = json!(false);
    engine
        .layout_document_with_regions_retained(&request.to_string())
        .unwrap();
    let pagination = engine.pagination.borrow();
    let pages = &pagination.layout.as_ref().unwrap().pages;
    assert_eq!(pages.len(), 2);
    assert_eq!(pages[0].fragments.len(), 1);
    assert_eq!(pages[1].fragments.len(), 2);
}

#[test]
fn a_note_after_the_prefix_probe_keeps_the_probe_boundary() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let mut body: String = (0..30)
        .map(|index| {
            lowering_pages::p(
                &format!("{:08X}", 0x7400_0000 + index),
                r#"<w:pPr><w:spacing w:line="135" w:lineRule="exact"/></w:pPr><w:r><w:t>x</w:t></w:r>"#,
            )
        })
        .collect();
    let note = lowering_pages::p("75000000", r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#);
    body.push_str(&page_end_body("", &note));
    let bytes = lowering_pages::with_body(&small_page_xml(&body));
    let engine = seeded_engine(9910, &bytes);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let output = engine
        .layout_document_with_regions_prefix_retained_json(&request, 1)
        .unwrap();
    let preview: serde_json::Value = serde_json::from_str(&output).unwrap();
    assert_eq!(preview["provisional"], true);
    let pagination = engine.pagination.borrow();
    let input = pagination.input.as_ref().unwrap();
    assert_eq!(input.measured.len(), 32);
}

#[test]
fn inserting_removing_and_restoring_the_first_note_matches_fresh_layout() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let bytes = lowering_pages::without_notes(&small_page_xml(&page_end_body("", "")));
    let engine = seeded_engine(9912, &bytes);
    let mut request = lowering_pages::region_request(&engine, &bytes, font);
    request["options"]["documentHasNotes"] = json!(true);
    let host = CommandHost::open_with(&engine, request.to_string());
    assert_eq!(engine.stats().retained_pages, 1);
    let check = |pages| {
        let epoch = engine.display.borrow().binary_frame_epoch;
        engine.apply_and_layout("body", epoch).unwrap();
        let cold = cold_session(&engine, 9913, Some((9912, &bytes)));
        cold.layout_document_with_regions_retained(&host.request)
            .unwrap();
        assert_eq!(engine.stats().retained_pages, pages);
        assert_eq!(retained_pages(&engine), retained_pages(&cold));
    };
    let mut undo = engine.doc().undo_manager();
    engine.doc().create_story("fn:1", "Note", "", "").unwrap();
    check(2);
    undo.add_undo_barrier();
    engine.doc().delete_story("fn:1").unwrap();
    check(1);
    assert!(undo.undo());
    check(2);
}

/// The package of [`objects_engine`].
fn objects_package(objects: &[&str]) -> Vec<u8> {
    use super::lowering_fixture::{Package, image, para, run};
    let cell = |content: String| {
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{content}</w:tc>"#)
    };
    let words = (0..120)
        .map(|word| format!("word{word}"))
        .collect::<Vec<_>>()
        .join(" ");
    let mut body: String = (0..6)
        .map(|index| {
            para(
                &format!("{:08X}", 0x100 + index),
                &run(&format!(
                    "Paragraph {index}: the quick brown fox jumps over the lazy dog."
                )),
            )
        })
        .collect();
    for round in 0..3 {
        let id = |offset: u32| format!("{:08X}", 0x200 + round * 0x10 + offset);
        body += &para(&id(0), &run(&words));
        if objects.contains(&"table") {
            body += &format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
                cell(para(&id(1), &run("Left cell"))),
                cell(para(&id(2), &run("A right cell long enough to wrap"))),
            );
        }
        if objects.contains(&"rich table") {
            let nested = format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="1200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1200"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1200" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
                para(&id(9), &run("Nested cell")),
            );
            body += &format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
                cell(para(
                    &id(7),
                    &format!(
                        r#"{}<w:r><w:tab/></w:r>{}<w:r><w:br/></w:r>{}<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
                        run("Tab"),
                        run("then a break"),
                        run("page "),
                    ),
                )),
                cell(format!(
                    "{nested}{}",
                    para(&id(8), &run("After the nested table"))
                )),
            );
        }
        if objects.contains(&"image") {
            body += &para(
                &id(3),
                &format!(
                    "{}{}{}",
                    run("Image "),
                    image("rIdImage", "picture"),
                    run(" then text")
                ),
            );
        }
        if objects.contains(&"shape") {
            body += &para(
                &id(4),
                &format!("{}{INLINE_SHAPE}{}", run("Shape "), run(" then text")),
            );
        }
        if objects.contains(&"anchored") && round == 1 {
            body += &para(&id(5), &format!("{}{ANCHORED_SHAPE}", run("Anchor ")));
        }
        body += &para(&id(6), &run("A closing paragraph."));
    }
    Package::new(&body)
        .rel("rIdImage", "image", "media/image1.png")
        .bytes()
}

#[test]
fn command_edits_ahead_of_tables_images_and_split_paragraphs_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for anchored in [false, true] {
        let objects: &[&str] = if anchored {
            &["table", "image", "shape", "anchored"]
        } else {
            &["table", "image", "shape"]
        };
        let engine = objects_engine(9714, objects);
        let mut host = CommandHost::open(&engine, font);
        let mut undo = engine.doc().undo_manager();
        let ctx = crate::EditCtx::local("", "");
        let typed = |host: &mut CommandHost, label: &str, work: KeystrokeWork| {
            let label = format!("{label}, anchored {anchored}");
            if !anchored {
                assert_eq!(work.full_paginations, 0, "{label}: {work:?}");
            }
            host.assert_matches_cold(&label);
        };

        let end = paragraph_end(&engine, 1);
        let work = keystroke_work(&engine, || host.insert(end - 3, "x"));
        typed(&mut host, "typing", work);
        let work = keystroke_work(&engine, || host.delete(end - 3, end - 2));
        typed(&mut host, "backspace", work);
        let work = keystroke_work(&engine, || host.delete(end - 6, end - 5));
        typed(&mut host, "forward delete", work);

        undo.add_undo_barrier();
        let end = paragraph_end(&engine, 2);
        let long =
            "A long pasted passage that wraps over several lines and moves the page breaks. ";
        host.insert(end, &long.repeat(4));
        host.assert_matches_cold(&format!("page-break-moving paste, anchored {anchored}"));
        assert!(undo.undo());
        host.relayout(None);
        host.assert_matches_cold(&format!("undo, anchored {anchored}"));

        let end = paragraph_end(&engine, 3);
        engine
            .doc()
            .split_paragraph(&ctx, crate::Position::new("body", end - 6), None)
            .unwrap();
        host.relayout(None);
        host.assert_matches_cold(&format!("enter, anchored {anchored}"));
        let work = keystroke_work(&engine, || host.insert(end - 2, "y"));
        typed(&mut host, "typing after enter", work);
    }
}

/// `edited` as the first body paragraph, then `between`, then filler that runs
/// over several small pages.
fn breadth_engine(client_id: u64, edited: &str, between: &str) -> EngineSession {
    use super::lowering_fixture::{Package, para, run};
    let filler: String = (0..30)
        .map(|index| {
            para(
                &format!("{:08X}", 0x300 + index),
                &run(&format!(
                    "Filler paragraph {index} with enough words to wrap over two lines."
                )),
            )
        })
        .collect();
    let body = format!("{}{between}{filler}", para("10000001", edited));
    let engine = EngineSession::new(client_id);
    crate::seed_from_docx(engine.doc(), &Package::new(&body).bytes()).unwrap();
    engine.set_relayout_trigger(RelayoutTrigger::Open);
    engine
}

/// The start of the body paragraph keyed `id`.
fn paragraph_start(engine: &EngineSession, id: &str) -> u32 {
    engine
        .doc()
        .paragraph_index("body")
        .unwrap()
        .para_span(id)
        .unwrap()
        .0
}

#[test]
fn command_edits_around_rich_content_lay_out_as_a_full_recompute_does() {
    use super::lowering_fixture::run;
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let cell = |id: &str, text: &str| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            super::lowering_fixture::para(id, &run(text))
        )
    };
    let table = format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>"#,
        cell("10000011", "Left cell"),
        cell("10000012", "Right cell"),
    );
    let tracked = format!(
        r#"{}<w:ins w:id="1" w:author="Ann" w:date="2026-01-02T00:00:00Z">{}</w:ins><w:del w:id="2" w:author="Bob" w:date="2026-01-03T00:00:00Z"><w:r><w:delText xml:space="preserve">removed </w:delText></w:r></w:del>{}"#,
        run("Kept "),
        run("inserted "),
        run("tail")
    );
    let control = format!(
        r#"{}<w:sdt><w:sdtPr><w:tag w:val="name"/><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
        run("Before "),
        run("Ada Lovelace"),
        run(" after")
    );
    let field_and_link = format!(
        r#"{}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>{}<w:hyperlink w:anchor="target"><w:r><w:t>a link</w:t></w:r></w:hyperlink>{}"#,
        run("Page "),
        run(" and "),
        run(" end")
    );
    let cases: [(&str, String, &str, &str); 4] = [
        (
            "table cell",
            run("Before the table"),
            table.as_str(),
            "body:t0:r0c0",
        ),
        ("tracked changes", tracked, "", "body"),
        ("inline control", control, "", "body"),
        ("field and hyperlink", field_and_link, "", "body"),
    ];
    for (label, edited, between, story) in cases {
        let engine = breadth_engine(9720, &edited, between);
        let mut host = CommandHost::open(&engine, font);
        assert!(host.command(story, 2, 2, Some("x")), "{label}");
        host.assert_matches_cold(&format!("{label}: typing"));
        assert!(host.command(story, 2, 3, None), "{label}");
        host.assert_matches_cold(&format!("{label}: delete"));
    }

    let engine = breadth_engine(9721, &run("First paragraph text"), &table);
    let mut host = CommandHost::open(&engine, font);
    let second = paragraph_start(&engine, "00000300");
    assert!(!host.command("body", 3, second + 3, None));
    host.assert_matches_cold("delete across a table");
    let second = paragraph_start(&engine, "00000301");
    assert!(!host.command("body", 3, second + 3, None));
    host.assert_matches_cold("delete across paragraphs");
}

#[test]
fn command_edits_with_a_page_numbered_header_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = format!(
        r#"{}<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader2"/><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>"#,
        (0..24)
            .map(|index| lowering_pages::p(
                &format!("{:08X}", 0x500 + index),
                &lowering_pages::r(&format!(
                    "Body paragraph {index} under a header that numbers its page."
                ))
            ))
            .collect::<String>()
    );
    let bytes = lowering_pages::with_body(&body);
    let engine = EngineSession::new(9722);
    crate::seed_from_docx(engine.doc(), &bytes).unwrap();
    engine.set_relayout_trigger(RelayoutTrigger::Open);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request);
    host.command("body", 2, 2, Some("x"));
    host.assert_matches_cold("typing under a page-numbered header");
    let long = "A long pasted passage that adds a page and renumbers the pages after it. ";
    host.command("body", 2, 2, Some(&long.repeat(12)));
    host.assert_matches_cold("a paste that adds pages");
    assert!(!host.command("hf:rIdHeader2", 1, 1, Some("x")));
    host.assert_matches_cold("a header edit");
    host.command("body", 2, 2, Some("y"));
    host.assert_matches_cold("typing after a header edit");
}

#[test]
fn retained_pages_of_rich_runs_lay_out_as_a_full_recompute_does() {
    use super::lowering_fixture::{NS, Package, para, run};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let filler = |from: u32, count: u32| -> String {
        (from..from + count)
            .map(|index| {
                para(
                    &format!("{:08X}", 0x600 + index),
                    &run(&format!(
                        "Filler paragraph {index} with enough words to wrap over two lines."
                    )),
                )
            })
            .collect()
    };
    let rich = [
        format!(
            r#"{}<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>{}<w:fldSimple w:instr=" SEQ Figure "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
            run("Page "),
            run(" figure ")
        ),
        format!(
            r#"{}<w:hyperlink w:anchor="target"><w:r><w:t>a link</w:t></w:r></w:hyperlink>{}<w:commentRangeStart w:id="0"/>{}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>"#,
            run("Before "),
            run(" and "),
            run("commented words")
        ),
        format!(
            r#"{}<w:ins w:id="1" w:author="Ann" w:date="2026-01-02T00:00:00Z">{}</w:ins><w:del w:id="2" w:author="Bob" w:date="2026-01-03T00:00:00Z"><w:r><w:delText xml:space="preserve">removed </w:delText></w:r></w:del>{}"#,
            run("Kept "),
            run("inserted "),
            run("tail")
        ),
        format!(
            r#"{}<w:sdt><w:sdtPr><w:tag w:val="name"/><w:id w:val="7"/><w:text/></w:sdtPr><w:sdtContent>{}</w:sdtContent></w:sdt>{}"#,
            run("Before "),
            run("Ada Lovelace"),
            run(" after")
        ),
        format!(
            r#"<w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="3600"/></w:tabs></w:pPr>{}<w:r><w:tab/></w:r>{}"#,
            run("Chapter"),
            run("7")
        ),
    ];
    let body = format!(
        "{}{}{}{}",
        filler(0, 24),
        rich.iter()
            .enumerate()
            .map(|(index, content)| para(&format!("{:08X}", 0x700 + index), content))
            .collect::<String>(),
        filler(24, 4),
        rich.iter()
            .enumerate()
            .map(|(index, content)| para(&format!("{:08X}", 0x710 + index), content))
            .collect::<String>(),
    );
    let comments = format!(
        r#"<w:comments {NS}><w:comment w:id="0" w:author="A"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:comment></w:comments>"#
    );
    let bytes = Package::new(&body)
        .part(
            "comments.xml",
            "rIdComments",
            "comments",
            "comments",
            &comments,
        )
        .bytes();
    let engine = EngineSession::new(9723);
    crate::seed_from_docx(engine.doc(), &bytes).unwrap();
    engine.set_relayout_trigger(RelayoutTrigger::Open);
    let mut host = CommandHost::open(&engine, font);
    let pages = engine
        .pagination
        .borrow()
        .layout
        .as_ref()
        .unwrap()
        .pages
        .len();
    let start = paragraph_start(&engine, "00000601");
    for (label, edit) in [
        ("positions moving up", (start + 2, start + 2, Some("xyz"))),
        ("positions moving down", (start + 2, start + 7, None)),
        ("positions moving down again", (start + 1, start + 3, None)),
        (
            "positions moving up again",
            (start + 1, start + 1, Some("x")),
        ),
    ] {
        let (from, to, text) = edit;
        let work = keystroke_work(&engine, || {
            assert!(host.command("body", from, to, text), "{label}");
        });
        assert_eq!(work.full_paginations, 0, "{label}: {work:?}");
        assert!(work.paginated_pages <= 2, "{label}: {work:?} of {pages}");
        host.assert_matches_cold(label);
    }
}

/// [`small_page_request`] as the worker sends it for a document whose only
/// section is its final one: the final section listed twice.
/// How many pages the retained layout holds.
fn page_count(engine: &EngineSession) -> usize {
    engine
        .pagination
        .borrow()
        .layout
        .as_ref()
        .map_or(0, |layout| layout.pages.len())
}

/// Runs `edit` and checks it against a cold full pass. Returns whether the
/// edit stayed off the full region pass, asserting that it did when the page
/// count held: a page count change falls back by design, as the page number
/// fields of headers and footers may change width.
fn stays_resident<'a>(
    host: &mut CommandHost<'a>,
    label: &str,
    edit: &mut dyn FnMut(&mut CommandHost<'a>),
) -> bool {
    let pages = page_count(host.engine);
    REGION_FULL_PASSES.with(|count| count.set(0));
    edit(host);
    let full = REGION_FULL_PASSES.with(Cell::get);
    if page_count(host.engine) == pages {
        assert_eq!(full, 0, "{label}: the edit ran the full region pass");
    }
    host.assert_matches_cold(label);
    full == 0
}

fn repeated_final_section_request(font: u32) -> String {
    let mut request: serde_json::Value = serde_json::from_str(&small_page_request(font)).unwrap();
    let section = request["regions"]["sections"][0].clone();
    request["regions"]["sections"] = json!([section.clone(), section]);
    request.to_string()
}

#[test]
fn keystrokes_with_a_repeated_final_section_stay_resident() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for (label, engine, seed, paragraph) in [
        ("paragraphs", paragraphs_engine(9724, 40), None, 5),
        (
            "tables",
            objects_engine(9725, &["table"]),
            Some((9725, objects_package(&["table"]))),
            8,
        ),
    ] {
        let mut host = CommandHost::open_with(&engine, repeated_final_section_request(font));
        if let Some((client_id, bytes)) = seed {
            host = host.seeded(client_id, bytes);
        }
        let end = paragraph_end(&engine, paragraph);
        for key in 0..4 {
            let label = format!("{label}: key {key}");
            REGION_FULL_PASSES.with(|count| count.set(0));
            let work = keystroke_work(&engine, || {
                assert!(
                    host.command("body", end + key, end + key, Some("x")),
                    "{label}"
                );
            });
            assert_eq!(REGION_FULL_PASSES.with(Cell::get), 0, "{label}: {work:?}");
            assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
            assert_eq!(work.full_paginations, 0, "{label}: {work:?}");
            host.assert_matches_cold(&label);
        }
        let work = keystroke_work(&engine, || {
            assert!(
                host.command("body", end + 3, end + 4, None),
                "{label}: backspace"
            );
        });
        assert_eq!(work.full_lowerings, 0, "{label}: backspace {work:?}");
        assert_eq!(work.full_paginations, 0, "{label}: backspace {work:?}");
        host.assert_matches_cold(&format!("{label}: backspace"));
    }
}

/// A keystroke's walk moves each unchanged table out of the retained arena and gives it the new
/// positions, instead of copying the table lowered now, ahead of the tables, between them and
/// after them, and the layout stays the one a full recompute builds.
#[test]
fn typing_moves_unchanged_tables_instead_of_copying_them() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for (label, request) in [
        ("one section", small_page_request(font)),
        (
            "repeated final section",
            repeated_final_section_request(font),
        ),
    ] {
        let engine = objects_engine(9741, &["table"]);
        let mut host =
            CommandHost::open_with(&engine, request).seeded(9741, objects_package(&["table"]));
        let tables = engine
            .pagination
            .borrow()
            .input
            .as_ref()
            .unwrap()
            .measured
            .iter()
            .filter(|measured| matches!(measured.block, LayoutBlock::Table(_)))
            .count() as u64;
        assert_eq!(tables, 3, "{label}");
        for (place, paragraph) in [("ahead", 2), ("between", 8), ("after", 11)] {
            let end = paragraph_end(&engine, paragraph);
            for (key, start, end, text) in [
                ("x", end, end, Some("x")),
                ("y", end + 1, end + 1, Some("y")),
                ("backspace", end + 1, end + 2, None),
            ] {
                let label = format!("{label}: {place}: {key}");
                REGION_FULL_PASSES.with(|count| count.set(0));
                PLAIN_WALK_REUSE.with(|reuse| reuse.set((0, 0)));
                PLAIN_WALK_TABLE_COPIES.with(|copies| copies.set(0));
                assert!(host.command("body", start, end, text), "{label}");
                assert_eq!(REGION_FULL_PASSES.with(Cell::get), 0, "{label}");
                assert_eq!(
                    PLAIN_WALK_REUSE.with(Cell::get),
                    (0, tables),
                    "{label}: (copied, moved) tables"
                );
                assert_eq!(PLAIN_WALK_TABLE_COPIES.with(Cell::get), 0, "{label}");
                host.assert_matches_cold(&label);
            }
        }
    }
}

/// The walk moves tables whose cells hold tab, line break and field runs and a nested table too,
/// and each moved table takes every position of the table lowered now (test builds compare the
/// two field for field), so the layout stays the one a full recompute builds.
#[test]
fn typing_moves_unchanged_tables_with_tabs_breaks_fields_and_nested_tables() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    fn kinds(block: &LayoutBlock, found: &mut std::collections::BTreeSet<&'static str>) {
        match block {
            LayoutBlock::Table(table) => {
                for block in table
                    .rows
                    .iter()
                    .flat_map(|row| &row.cells)
                    .flat_map(|cell| &cell.blocks)
                {
                    if matches!(block, LayoutBlock::Table(_)) {
                        found.insert("nested table");
                    }
                    kinds(block, found);
                }
            }
            LayoutBlock::Paragraph(paragraph) => {
                for run in &paragraph.runs {
                    found.insert(match run {
                        Run::Text(_) => "text",
                        Run::Tab(_) => "tab",
                        Run::LineBreak(_) => "line break",
                        Run::Field(_) => "field",
                        _ => "other",
                    });
                }
            }
            _ => {}
        }
    }
    let engine = objects_engine(9742, &["rich table"]);
    let mut host = CommandHost::open_with(&engine, small_page_request(font))
        .seeded(9742, objects_package(&["rich table"]));
    let tables: Vec<LayoutBlock> = engine
        .pagination
        .borrow()
        .input
        .as_ref()
        .unwrap()
        .measured
        .iter()
        .filter(|measured| matches!(measured.block, LayoutBlock::Table(_)))
        .map(|measured| measured.block.clone())
        .collect();
    assert_eq!(tables.len(), 3);
    for table in &tables {
        assert!(positions_adoptable(table));
        let mut found = std::collections::BTreeSet::new();
        kinds(table, &mut found);
        assert_eq!(
            found,
            std::collections::BTreeSet::from([
                "field",
                "line break",
                "nested table",
                "tab",
                "text"
            ])
        );
    }
    for (place, paragraph) in [("ahead", 2), ("between", 8), ("after", 11)] {
        let end = paragraph_end(&engine, paragraph);
        for (key, start, end, text) in [
            ("x", end, end, Some("x")),
            ("y", end + 1, end + 1, Some("y")),
            ("backspace", end + 1, end + 2, None),
        ] {
            let label = format!("{place}: {key}");
            PLAIN_WALK_REUSE.with(|reuse| reuse.set((0, 0)));
            assert!(host.command("body", start, end, text), "{label}");
            assert_eq!(
                PLAIN_WALK_REUSE.with(Cell::get),
                (0, tables.len() as u64),
                "{label}: (copied, moved) tables"
            );
            host.assert_matches_cold(&label);
        }
    }
}

#[test]
fn a_table_reusing_its_measurement_keeps_the_new_zero_sign() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let engine = objects_engine(9783, &["table"]);
    let para_id = "00000201";
    let story = cell_holding(&engine, para_id);
    let set_indent = |indent| {
        engine
            .doc()
            .set_paragraph_attr(para_id, "indentLeft", Any::Number(indent))
            .unwrap();
    };
    set_indent(0.0);
    let _host = CommandHost::open(&engine, font);
    let env = engine.render.borrow().stories["body"].env.clone();
    let measured_table = || {
        let pagination = engine.pagination.borrow();
        let table = pagination
            .input
            .as_ref()
            .unwrap()
            .measured
            .iter()
            .map(|entry| &entry.block)
            .find(|block| matches!(block, LayoutBlock::Table(_)))
            .unwrap();
        serde_json::to_vec(table).unwrap()
    };
    assert!(
        std::str::from_utf8(&measured_table())
            .unwrap()
            .contains(r#""left":0.0"#)
    );

    set_indent(-0.0);
    let lowered_table = engine
        .with_resident_story("body", &env, |blocks| {
            let table = blocks
                .iter()
                .map(Rc::as_ref)
                .find(|block| matches!(block, LayoutBlock::Table(_)))
                .unwrap();
            serde_json::to_vec(table).unwrap()
        })
        .unwrap();
    assert!(
        std::str::from_utf8(&lowered_table)
            .unwrap()
            .contains(r#""left":-0.0"#)
    );

    REGION_FULL_PASSES.with(|count| count.set(0));
    let before = engine.stats();
    let epoch = engine.display.borrow().binary_frame_epoch;
    engine.apply_and_layout(&story, epoch).unwrap();
    assert_eq!(REGION_FULL_PASSES.with(Cell::get), 0);
    assert_eq!(
        engine.stats().resident_measure_calls,
        before.resident_measure_calls
    );
    assert_eq!(measured_table(), lowered_table);
}

#[test]
fn table_negative_zero_check_visits_nested_drawings() {
    use docx_layout::display_list::ShapePathCommand;
    use docx_layout::drawing::{
        DrawingEffect, LineEnd, PaintStop, PictureRect, PictureTile, ShapeFill, ShapeStroke,
        ShapeTransform, SimplePosition,
    };
    use docx_layout::types::{AxisPosition, CellBorderSpec, ImageRunPosition};
    use ooxml_drawingml::scene::{
        Axis, DrawingScene, Margins, Position, SceneColor, SceneColorTransform, SceneCommand,
        SceneEffect, SceneFill, SceneGradient, SceneImageEffect, SceneImageEffects, SceneLineEnd,
        SceneNode, SceneOutline, ScenePaint, ScenePattern, ScenePicture, ScenePoint, SceneShape,
        SceneSize, SceneStop, SceneStroke, SceneTile, SceneTransform, TextBodyProperties, Wrap,
    };
    use ooxml_drawingml::{ImageCrop, ImagePadding, ImageRotationBounds};
    use serde_json::{Number, Value};

    macro_rules! record {
        ($name:ident { $($field:ident: $value:expr),* $(,)? } omit { $($empty:ident),* $(,)? }) => {
            $name { $($field: $value,)* $($empty: None,)* }
        }
    }

    fn table(block: Value) -> LayoutBlock {
        serde_json::from_value(json!({
            "kind": "table", "id": "table",
            "rows": [{"id": "row", "cells": [{"id": "cell", "blocks": [block]}]}]
        }))
        .unwrap()
    }

    fn check(block: &Value, value: &Value, path: &str, positive: &LayoutBlock) {
        match value {
            Value::Object(map) => {
                for (key, field) in map {
                    check(block, field, &format!("{path}/{key}"), positive);
                }
            }
            Value::Array(items) => {
                for (index, item) in items.iter().enumerate() {
                    check(block, item, &format!("{path}/{index}"), positive);
                }
            }
            Value::Number(number) if number.is_f64() => {
                let mut changed = block.clone();
                *changed.pointer_mut(path).unwrap() = json!(-0.0);
                let negative = table(changed);
                assert!(!blocks_have_no_negative_zero(&negative, positive), "{path}");
                assert!(!blocks_have_no_negative_zero(positive, &negative), "{path}");
            }
            _ => {}
        }
    }

    let number = || Some(Some(Number::from_f64(0.0).unwrap()));
    let zero = Some(0.0);
    let bounds = ImageRotationBounds {
        width: zero,
        height: zero,
        offset_x: zero,
        offset_y: zero,
    };
    let axis = AxisPosition {
        align: None,
        pos_offset: zero,
        relative_to: None,
    };
    let position = record!(ImageRunPosition {
        horizontal: Some(axis.clone()), vertical: Some(axis),
        simple_pos: Some(SimplePosition { x: zero, y: zero })
    } omit { use_simple_pos, relative_height, behind_doc });
    let effect = record!(DrawingEffect {
        amount: number(), blur_radius: number(), direction: number(), distance: number(),
        opacity: number(), size: number(), threshold: number()
    } omit { color, colors, kind, raw_name });
    let outline = record!(CellBorderSpec { width: zero } omit { color, style, ooxml_style });
    let crop = ImageCrop {
        left: zero,
        top: zero,
        right: zero,
        bottom: zero,
    };
    let extent = ImagePadding {
        left: zero,
        top: zero,
        right: zero,
        bottom: zero,
    };
    let picture = json!({
        "kind": "image", "id": "picture", "src": "", "width": 1, "height": 1,
        "anchor": {"position": position}, "rotationBounds": bounds, "crop": crop,
        "effects": [effect], "outline": outline
    });
    let paragraph = json!({
        "kind": "paragraph", "id": "inline", "runs": [{
            "kind": "image", "src": "", "width": 1, "height": 1, "position": position,
            "effectExtent": extent, "rotationBounds": bounds, "effects": [effect], "outline": outline,
            "cropLeft": zero, "cropRight": zero, "cropTop": zero, "cropBottom": zero
        }]
    });

    let rect = PictureRect {
        left: number(),
        top: number(),
        right: number(),
        bottom: number(),
    };
    let tile = record!(PictureTile {
        offset_x: number(), offset_y: number(), scale_x: number(), scale_y: number()
    } omit { alignment, flip });
    let scalar = Some(docx_layout::types::LayoutNumber::Float(0.0));
    let fill = record!(ShapeFill {
        gradient_angle: scalar, gradient_stops: Some(vec![PaintStop { color: None, position: number() }]),
        picture_opacity: scalar, picture_src_rect: Some(rect.clone()), picture_stretch_rect: Some(rect),
        picture_tile: Some(tile), theme_ref_index: scalar
    } omit { background_color, color, foreground_color, gradient_type, pattern_preset,
        picture_fill_mode, picture_rel_id, picture_src, kind });
    let end = LineEnd {
        length: None,
        end_type: None,
        width: None,
    };
    let stroke = record!(ShapeStroke {
        width: zero, miter_limit: zero, custom_dash: Some(vec![0.0, 0.0]),
        head_end: Some(end.clone()), tail_end: Some(end)
    } omit { alignment, cap, color, compound, dash, join });
    let transform = record!(ShapeTransform {
        rotation: scalar, rotation_bounds: Some(bounds)
    } omit { flip_h, flip_v });
    let coordinate = || Number::from_f64(0.0).unwrap();
    let path = [
        ShapePathCommand::Move {
            x: coordinate(),
            y: coordinate(),
        },
        ShapePathCommand::Line {
            x: coordinate(),
            y: coordinate(),
        },
        ShapePathCommand::Quad {
            cpx: coordinate(),
            cpy: coordinate(),
            x: coordinate(),
            y: coordinate(),
        },
        ShapePathCommand::Cubic {
            cp1x: coordinate(),
            cp1y: coordinate(),
            cp2x: coordinate(),
            cp2y: coordinate(),
            x: coordinate(),
            y: coordinate(),
        },
        ShapePathCommand::Close,
    ];
    let margins = || {
        Some(Some(Margins {
            left: number(),
            right: number(),
            top: number(),
            bottom: number(),
        }))
    };
    let body = record!(TextBodyProperties {
        column_spacing: number(), columns: number(), font_scale: number(), line_spacing_reduction: number(),
        margins: margins(), rotation: number(),
        content: Some(Some(serde_json::from_value(json!([{"runs":[{"width": 0.0}]}])).unwrap()))
    } omit { anchor, anchor_center, auto_fit, from_word_art, horizontal_overflow, preset_text_warp,
        upright, vertical, vertical_overflow, wrap });
    let shape = json!({
        "kind": "shape", "id": "shape", "shapeType": "rect", "width": 1, "height": 1, "children": [],
        "geometryPath": path, "fill": fill, "stroke": stroke, "transform": transform,
        "position": position, "effects": [effect], "textBodyProperties": body
    });

    let point = || ScenePoint {
        x: number(),
        y: number(),
    };
    let size = || {
        Some(Some(SceneSize {
            width: number(),
            height: number(),
        }))
    };
    let axis = || {
        Some(Some(Box::new(record!(Axis {
        offset: number(), pos_offset: number()
    } omit { alignment, relative_to }))))
    };
    let position = record!(Position {
        horizontal: axis(), vertical: axis(), relative_height: number(), simple_pos: Some(Some(point()))
    } omit { behind_doc, hidden, locked, use_simple_pos });
    let wrap = record!(Wrap {
        dist_b: number(), dist_l: number(), dist_r: number(), dist_t: number(), polygon: Some(vec![point()])
    } omit { shape_kind, wrap_text });
    let transform = record!(SceneTransform {
        child_height: number(), child_offset_x: number(), child_offset_y: number(), child_width: number(),
        height: number(), offset_x: number(), offset_y: number(), rotation: number(), width: number()
    } omit { flip_h, flip_v });
    let color = record!(SceneColor {
        transforms: Some(Some(vec![record!(SceneColorTransform { value: number() } omit { kind })])),
        luminance_modulation: number(), luminance_offset: number(), saturation_modulation: number(),
        alpha: number()
    } omit { rgb, theme_color, theme_tint, theme_shade, auto });
    let color = || Some(Some(Box::new(color.clone())));
    let gradient = record!(SceneGradient {
        angle: number(),
        stops: Some(Some(vec![SceneStop { position: number(), color: color() }]))
    } omit { gradient_type });
    let outline = record!(SceneOutline {
        width: number(), color: color(), gradient: Some(Some(Box::new(gradient.clone())))
    } omit { style, cap, join, head_end, tail_end });
    let fill = record!(SceneFill {
        color: color(), gradient: Some(Some(Box::new(gradient))),
        pattern: Some(Some(Box::new(record!(ScenePattern {
            fg: color(), bg: color()
        } omit { preset }))))
    } omit { fill_type });
    let effects = SceneImageEffects {
        brightness: number(),
        contrast: number(),
        saturation: number(),
        ordered: Some(Some(vec![
            record!(SceneImageEffect { amount: number(), threshold: number() } omit { kind, colors, raw_name }),
        ])),
    };
    let image = record!(ScenePicture {
        crop: margins(), effect_extent: margins(), effects: Some(Some(effects)), opacity: number(),
        original_size: size(), outline: Some(Some(Box::new(outline.clone()))), padding: margins(),
        position: Some(Some(Box::new(position.clone()))), rotation_bounds: Some(Some(Box::new(transform.clone()))),
        size: size(), transform: Some(Some(Box::new(transform.clone()))), wrap: Some(Some(Box::new(wrap.clone())))
    } omit { allow_overlap, alt, decorative, filename, hlink_href, horizontal_rule, hyperlink,
        id, layout_in_cell, mime_type, name, no_change_aspect, relationship_id, shape_type, src, title, shape_kind });
    let tile = record!(SceneTile {
        offset_x: number(), offset_y: number(), scale_x: number(), scale_y: number()
    } omit { alignment, flip });
    let effect = record!(SceneEffect {
        color: color(), blur_radius: number(), direction: number(),
        distance: number(), opacity: number(), size: number()
    } omit { kind, raw_name });
    let mut paint = record!(ScenePaint {
        angle: number(), background_color: color(), color: color(), foreground_color: color(),
        focus_rect: margins(), picture_opacity: number(), src_rect: margins(), stretch_rect: margins(),
        stops: Some(vec![SceneStop { color: color(), position: number() }]),
        theme_ref_index: number(), tile: Some(Some(Box::new(tile)))
    } omit { fill_mode, gradient_type, kind, path_shape, pattern_preset, picture,
        rotate_with_shape, theme_color });
    let end = SceneLineEnd {
        length: None,
        end_type: None,
        width: None,
    };
    let stroke = record!(SceneStroke {
        custom_dash: Some(Some(vec![Number::from_f64(0.0).unwrap()])),
        fill: Some(Some(Box::new(paint.clone()))), head_end: Some(Some(end.clone())),
        tail_end: Some(Some(end)), miter_limit: number(), theme_ref_index: number(), width: number()
    } omit { alignment, cap, compound, dash, join });
    let command = SceneCommand {
        cp1x: number(),
        cp1y: number(),
        cp2x: number(),
        cp2y: number(),
        cpx: number(),
        cpy: number(),
        kind: None,
        x: number(),
        y: number(),
    };
    let child = record!(SceneShape {
        effect_extent: margins(), effects: Some(vec![effect.clone()]), fill: Some(Some(Box::new(fill))),
        fill_paint: Some(Some(Box::new(paint.clone()))), geometry_path: Some(vec![command]),
        offset: Some(Some(point())), outline: Some(Some(Box::new(outline))),
        position: Some(Some(Box::new(position))), relative_height: number(), size: size(),
        stroke_paint: Some(Some(Box::new(stroke))), text_body: Some(Some(Box::new(body.clone()))),
        text_body_properties: Some(Some(Box::new(body))), transform: Some(Some(Box::new(transform.clone()))),
        wrap: Some(Some(Box::new(wrap)))
    } omit { children, custom_geometry, decorative, description, drawing_run_xml, drawing_xml,
        hidden, id, name, scene, shape_type, text_box, title, shape_kind });
    paint.picture = Some(Some(Box::new(image)));
    let node = record!(SceneNode {
        effects: Some(vec![effect]), fill: Some(Box::new(paint)), shape: Some(Box::new(child)),
        transform: Some(Box::new(transform))
    } omit { children, id, kind, name, relationship_id });
    let root = record!(SceneNode { children: Some(vec![node]) }
        omit { effects, fill, id, kind, name, relationship_id, shape, transform });
    let scene = record!(DrawingScene {
        root: Some(root), version: number()
    } omit { decorative, description, hidden, title });
    let group = json!({
        "kind": "shape", "id": "group", "shapeType": "group", "width": 1, "height": 1,
        "geometryPath": [], "children": [shape], "scene": scene
    });

    for block in [picture, paragraph, group] {
        let positive = table(block.clone());
        assert!(blocks_have_no_negative_zero(&positive, &positive));
        check(&block, &block, "", &positive);
    }
}

fn table_reuse_package(first_cell: &str) -> Vec<u8> {
    let table = |id: &str, content: &str| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="2100" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2100"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2100" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
            para(id, content)
        )
    };
    let body = format!(
        "{}{}{}{}{}",
        para("0000F101", &run("Before both tables")),
        table("0000F102", first_cell),
        para("0000F103", &run("Between the tables")),
        table("0000F104", &run("Second cell")),
        para("0000F105", &run("After both tables")),
    );
    Package::new(&body)
        .neutral_styles()
        .rel("rIdImage", "image", "media/image1.png")
        .bytes()
}

fn assert_plain_walk_table_reuse(expected: (u64, u64), edit: impl FnOnce()) {
    REGION_FULL_PASSES.with(|passes| passes.set(0));
    PLAIN_WALK_REUSE.with(|reuse| reuse.set((0, 0)));
    PLAIN_WALK_TABLE_COPIES.with(|copies| copies.set(0));
    edit();
    assert_eq!(REGION_FULL_PASSES.with(Cell::get), 0);
    assert_eq!(
        PLAIN_WALK_REUSE.with(Cell::get),
        expected,
        "(copied, moved)"
    );
    assert_eq!(PLAIN_WALK_TABLE_COPIES.with(Cell::get), expected.0);
}

#[test]
fn typing_copies_a_reused_table_with_an_inline_image() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9891;
    let image = lowering_fixture::image("rIdImage", "Cell image");
    let bytes = table_reuse_package(&format!("{}{image}", run("Picture")));
    let engine = seeded_engine(client_id, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(client_id, bytes);
    {
        let pagination = engine.pagination.borrow();
        let block = &pagination.input.as_ref().unwrap().measured[1].block;
        let LayoutBlock::Table(table) = block else {
            panic!("expected a table");
        };
        let LayoutBlock::Paragraph(cell) = &table.rows[0].cells[0].blocks[0] else {
            panic!("expected a cell paragraph");
        };
        assert!(cell.runs.iter().any(|run| matches!(run, Run::Image(_))));
        assert!(!positions_adoptable(block));
    }

    let at = paragraph_end(&engine, 0);
    assert_plain_walk_table_reuse((1, 1), || {
        assert!(host.command("body", at, at, Some("x")));
    });
    host.assert_matches_cold("typing before an image table");
}

#[test]
fn typing_copies_a_reused_table_with_different_relative_run_positions() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9892;
    let bytes = table_reuse_package(&run("First cell"));
    let engine = seeded_engine(client_id, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(client_id, bytes);
    {
        let mut pagination = engine.pagination.borrow_mut();
        let retained = &mut pagination.input.as_mut().unwrap().measured[1];
        let original = retained.block.clone();
        let LayoutBlock::Table(table) = &mut retained.block else {
            panic!("expected a table");
        };
        let LayoutBlock::Paragraph(cell) = &mut table.rows[0].cells[0].blocks[0] else {
            panic!("expected a cell paragraph");
        };
        let Run::Text(run) = &mut cell.runs[0] else {
            panic!("expected a text run");
        };
        run.pm_start = Some(run.pm_start.unwrap() + 1.0);
        assert_eq!(retained.block, original);
        assert!(positions_adoptable(&retained.block));
        assert_ne!(
            relative_run_position_fingerprint(&retained.block),
            relative_run_position_fingerprint(&original)
        );
        let fingerprint = measured_fingerprint(retained).unwrap();
        pagination.block_fingerprints[1] = fingerprint;
    }

    let at = paragraph_end(&engine, 0);
    assert_plain_walk_table_reuse((1, 1), || {
        assert!(host.command("body", at, at, Some("x")));
    });
    host.assert_matches_cold("typing before a table with changed relative run positions");
}

#[test]
fn enter_and_backspace_before_tables_move_the_unchanged_tables() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9893;
    let bytes = table_reuse_package(&run("First cell"));
    let engine = seeded_engine(client_id, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(client_id, bytes);

    let paragraphs = engine.doc().paragraphs("body").unwrap().len();
    let at = paragraph_end(&engine, 0) - 3;
    let split = engine
        .split_resident_paragraph(crate::Position::new("body", at))
        .unwrap();
    assert_eq!(
        engine.doc().paragraphs("body").unwrap().len(),
        paragraphs + 1
    );
    assert_plain_walk_table_reuse((0, 2), || host.relayout(Some("body")));
    host.assert_matches_cold("enter before the tables");

    let ctx = crate::EditCtx::local("", "");
    engine
        .doc()
        .merge_paragraphs(&ctx, &split.second_para_id, crate::MergeDirection::Backward)
        .unwrap();
    assert_eq!(engine.doc().paragraphs("body").unwrap().len(), paragraphs);
    assert_plain_walk_table_reuse((0, 2), || {
        let epoch = engine.display.borrow().binary_frame_epoch;
        let frame = engine.apply_and_layout("body", epoch).unwrap();
        crate::frame_delta::apply_placeholder_test_frame(&frame, &mut host.retained);
    });
    host.assert_matches_cold("backspace at the start of the split paragraph");
}

#[test]
fn successive_keystrokes_keep_moving_tables_on_both_sides_of_the_caret() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9894;
    let bytes = table_reuse_package(&run("First cell"));
    let engine = seeded_engine(client_id, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(client_id, bytes);

    let end = paragraph_end(&engine, 1);
    for (key, start, end, text) in [
        ("x", end, end, Some("x")),
        ("y", end + 1, end + 1, Some("y")),
        ("backspace", end + 1, end + 2, None),
        ("z", end + 1, end + 1, Some("z")),
    ] {
        assert_plain_walk_table_reuse((0, 2), || {
            assert!(host.command("body", start, end, text), "{key}");
        });
        host.assert_matches_cold(key);
    }
}

#[test]
fn a_failed_plain_walk_restores_the_table_for_the_next_layout() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9895;
    let bytes = table_reuse_package(&run("First cell"));
    let engine = seeded_engine(client_id, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(client_id, bytes);

    let before = engine.retained_kernel_inputs_json().unwrap();
    let at = paragraph_end(&engine, 1);
    engine
        .edit_resident_text(crate::StoryRange::new("body", at, at), Some("x"), true)
        .unwrap();
    let env = engine.render.borrow().stories["body"].env.clone();
    let blocks = engine
        .with_lowered_story("body", &env, |blocks| blocks.to_vec())
        .unwrap();
    assert_plain_walk_table_reuse((0, 1), || {
        let error = engine
            .resident_layout_input_from_blocks(
                &blocks,
                true,
                true,
                RelayoutTrigger::Interactive,
                None,
                &mut |index, _, _, _| {
                    assert_eq!(index, 2, "the paragraph after the first table");
                    Err("measurement failed".to_owned())
                },
            )
            .unwrap_err();
        assert_eq!(error, "measurement failed");
    });
    assert_eq!(engine.retained_kernel_inputs_json().unwrap(), before);
    assert!(engine.pagination.borrow().moved_blocks.is_empty());

    assert_plain_walk_table_reuse((0, 2), || host.relayout(Some("body")));
    host.assert_matches_cold("retry after a failed plain walk");
}

/// Filler paragraphs over several small pages around a table and a bookmarked
/// paragraph. The local patch declines edits in either: typing in the
/// bookmarked paragraph re-lowers the whole body, typing in a cell only its
/// table.
fn relowering_package() -> Vec<u8> {
    use super::lowering_fixture::{Package, para, run};
    let filler = |from: u32, count: u32| -> String {
        (from..from + count)
            .map(|index| {
                para(
                    &format!("{:08X}", 0x800 + index),
                    &run(&format!(
                        "Filler paragraph {index} with enough words to wrap over two lines."
                    )),
                )
            })
            .collect()
    };
    let cell = |id: &str, text: &str| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            para(id, &run(text))
        )
    };
    let body = format!(
        r#"{}<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr>{}{}</w:tr></w:tbl>{}{}{}"#,
        filler(0, 8),
        cell("00000901", "Left cell"),
        cell("00000902", "A right cell long enough to wrap"),
        filler(8, 8),
        para(
            "00000903",
            &format!(
                r#"<w:bookmarkStart w:id="0" w:name="mark"/>{}<w:bookmarkEnd w:id="0"/>"#,
                run("A bookmarked paragraph")
            )
        ),
        filler(16, 8),
    );
    Package::new(&body).bytes()
}

#[test]
fn typed_edits_that_re_lower_the_body_keep_the_full_pass() {
    use yrs::{ReadTxn, Transact};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let bytes = relowering_package();
    let engine = seeded_engine(9726, &bytes);
    let mut host =
        CommandHost::open_with(&engine, repeated_final_section_request(font)).seeded(9726, bytes);
    let cell = {
        let txn = engine.doc().yrs_doc().transact();
        let stories = txn.get_map(crate::STORIES).unwrap();
        let mut cells: Vec<String> = crate::live_stories(&stories, &txn)
            .map(|(id, _)| id.to_string())
            .filter(|id| id.starts_with("body:t"))
            .collect();
        cells.sort();
        cells.remove(0)
    };
    let bookmarked = paragraph_start(&engine, "00000903") + 3;
    for (label, story, at) in [
        ("table cell", cell.as_str(), 4),
        ("bookmarked paragraph", "body", bookmarked),
    ] {
        for key in 0..3 {
            let label = format!("{label}: key {key}");
            let pages = page_count(&engine);
            REGION_FULL_PASSES.with(|count| count.set(0));
            let work = keystroke_work(&engine, || {
                assert!(
                    host.command(story, at + key, at + key, Some("x")),
                    "{label}"
                );
            });
            let passes = REGION_FULL_PASSES.with(Cell::get);
            if story == "body" {
                assert!(work.full_lowerings > 0, "{label}: {work:?}");
                assert_eq!(passes, 1, "{label}: the keystroke left the full pass");
            } else {
                // a cell's table patch re-lowers the one table instead of the
                // body, which still lays out as one section
                assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
                if page_count(&engine) == pages {
                    assert_eq!(passes, 0, "{label}: the keystroke ran the full pass");
                }
            }
            host.assert_matches_cold(&label);
        }
    }
}

#[test]
fn paragraph_breaks_stay_on_the_region_fast_path() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for (label, engine, request, seed, paragraph) in [
        (
            "paragraphs",
            paragraphs_engine(9727, 40),
            small_page_request(font),
            None,
            5,
        ),
        (
            "paragraphs, repeated final section",
            paragraphs_engine(9728, 40),
            repeated_final_section_request(font),
            None,
            5,
        ),
        (
            "after a table",
            objects_engine(9729, &["table"]),
            repeated_final_section_request(font),
            Some((9729, objects_package(&["table"]))),
            8,
        ),
    ] {
        let mut host = CommandHost::open_with(&engine, request);
        if let Some((client_id, bytes)) = seed {
            host = host.seeded(client_id, bytes);
        }
        let mut resident_splits = 0;
        let end = paragraph_end(&engine, paragraph);
        for (name, at) in [("middle", end - 6), ("end", end), ("start", end - 6 - 20)] {
            let at = at.max(paragraph_end(&engine, paragraph - 1) + 1);
            let split = stays_resident(
                &mut host,
                &format!("{label}: enter at the {name}"),
                &mut |host| {
                    engine
                        .split_resident_paragraph(crate::Position::new("body", at))
                        .unwrap();
                    host.relayout(Some("body"));
                },
            );
            resident_splits += usize::from(split);
            let typed = format!("{label}: typing after enter at the {name}");
            let work = keystroke_work(&engine, || {
                assert!(host.command("body", at + 1, at + 1, Some("y")), "{typed}");
            });
            assert_eq!(work.full_lowerings, 0, "{typed}: {work:?}");
            host.assert_matches_cold(&typed);
        }
        assert!(resident_splits > 0, "{label}: no split stayed resident");
    }
}

/// Filler over several small pages around a numbered list and a table,
/// optionally with a section break after the list.
fn structured_engine(client_id: u64, section_break: bool) -> (EngineSession, Vec<u8>) {
    use super::lowering_fixture::{NS, Package, para, run};
    let filler = |from: u32, count: u32| -> String {
        (from..from + count)
            .map(|index| {
                para(
                    &format!("{:08X}", 0xA00 + index),
                    &run(&format!(
                        "Filler paragraph {index} with enough words to wrap over two lines."
                    )),
                )
            })
            .collect()
    };
    let item = |index: u32| {
        format!(
            r#"<w:p w14:paraId="{:08X}"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{}</w:p>"#,
            0xB00 + index,
            run(&format!("List item {index} with a few words"))
        )
    };
    let break_after_list = if section_break {
        r#"<w:p w14:paraId="00000C01"><w:pPr><w:sectPr><w:pgSz w:w="4320" w:h="2880"/><w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:pPr></w:p>"#
    } else {
        ""
    };
    let body = format!(
        r#"{}{}{}{}{}<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc><w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>{}"#,
        filler(0, 6),
        item(0),
        item(1),
        item(2),
        break_after_list,
        para("00000D01", &run("Left cell text")),
        para("00000D02", &run("A right cell long enough to wrap")),
        filler(6, 10),
    );
    let numbering = format!(
        r#"<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
    );
    let bytes = Package::new(&body).numbering(&numbering).bytes();
    let engine = EngineSession::new(client_id);
    crate::seed_from_docx(engine.doc(), &bytes).unwrap();
    engine.set_relayout_trigger(RelayoutTrigger::Open);
    (engine, bytes)
}

#[test]
fn paragraph_breaks_in_lists_cells_and_before_section_breaks_lay_out_as_a_full_recompute_does() {
    use yrs::{ReadTxn, Transact};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for section_break in [false, true] {
        let (engine, bytes) = structured_engine(9730 + u64::from(section_break), section_break);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        let client_id = 9730 + u64::from(section_break);
        let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
        let cell = {
            let txn = engine.doc().yrs_doc().transact();
            let stories = txn.get_map(crate::STORIES).unwrap();
            let mut cells: Vec<String> = crate::live_stories(&stories, &txn)
                .map(|(id, _)| id.to_string())
                .filter(|id| id.starts_with("body:t"))
                .collect();
            cells.sort();
            cells.remove(0)
        };
        let span = |id: &str| {
            engine
                .doc()
                .paragraph_index("body")
                .unwrap()
                .para_span(id)
                .unwrap()
        };
        let mut splits = vec![
            ("a list item", "body"),
            ("the end of the last list item", "body"),
            ("a table cell", cell.as_str()),
        ];
        if section_break {
            splits.push(("the section mark paragraph", "body"));
        }
        for (label, story) in splits {
            let at = match label {
                "a list item" => span("00000B01").0 + 4,
                "the end of the last list item" => span("00000B02").1,
                "a table cell" => 4,
                _ => span("00000C01").0,
            };
            let label = format!("{label}, section break {section_break}");
            let mut split = |host: &mut CommandHost<'_>| {
                engine
                    .split_resident_paragraph(crate::Position::new(story, at))
                    .unwrap();
                host.relayout(Some(story));
            };
            if section_break || story != "body" {
                split(&mut host);
                host.assert_matches_cold(&label);
            } else {
                stays_resident(&mut host, &label, &mut split);
            }
            host.command(story, at + 1, at + 1, Some("z"));
            host.assert_matches_cold(&format!("{label}: typing after it"));
        }
    }
}

#[test]
fn undone_repeated_and_remote_paragraph_breaks_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let engine = paragraphs_engine(9733, 40);
    let mut host = CommandHost::open_with(&engine, repeated_final_section_request(font));
    let mut undo = engine.doc().undo_manager();
    let split = |at: u32| {
        engine
            .split_resident_paragraph(crate::Position::new("body", at))
            .unwrap();
    };

    undo.add_undo_barrier();
    let at = paragraph_end(&engine, 6) - 8;
    split(at);
    host.relayout(Some("body"));
    host.assert_matches_cold("enter");
    assert!(undo.undo());
    host.relayout(None);
    host.assert_matches_cold("undo of enter");
    assert!(undo.redo());
    host.relayout(None);
    host.assert_matches_cold("redo of enter");

    undo.add_undo_barrier();
    let at = paragraph_end(&engine, 9) - 5;
    split(at);
    host.relayout(Some("body"));
    host.command("body", at + 1, at + 1, Some("q"));
    host.command("body", at + 2, at + 2, Some("r"));
    host.assert_matches_cold("enter and typing");
    assert!(undo.undo());
    host.relayout(None);
    host.assert_matches_cold("undo of enter and typing");
    assert!(undo.redo());
    host.relayout(None);
    host.assert_matches_cold("redo of enter and typing");

    for key in 0..5 {
        let at = paragraph_end(&engine, 12) - 3;
        stays_resident(&mut host, &format!("enter {key} of five"), &mut |host| {
            split(at);
            host.relayout(Some("body"));
        });
    }
    let at = paragraph_end(&engine, 20) - 3;
    for _ in 0..5 {
        split(at);
    }
    host.relayout(Some("body"));
    host.assert_matches_cold("five splits laid out once");

    let remote = EngineSession::new(9734);
    remote
        .doc()
        .apply_update_v1(&engine.doc().encode_state_as_update_v1())
        .unwrap();
    let at = paragraph_end(&remote, 25) - 4;
    remote
        .doc()
        .split_paragraph(
            &crate::EditCtx::local("", ""),
            crate::Position::new("body", at),
            None,
        )
        .unwrap();
    engine
        .doc()
        .apply_update_v1(&remote.doc().encode_state_as_update_v1())
        .unwrap();
    host.relayout(None);
    host.assert_matches_cold("a remote paragraph break");
    let at = paragraph_end(&remote, 30) - 4;
    remote
        .doc()
        .split_paragraph(
            &crate::EditCtx::local("", ""),
            crate::Position::new("body", at),
            None,
        )
        .unwrap();
    let at = paragraph_end(&engine, 3) - 2;
    split(at);
    engine
        .doc()
        .apply_update_v1(&remote.doc().encode_state_as_update_v1())
        .unwrap();
    host.relayout(Some("body"));
    host.assert_matches_cold("a local paragraph break beside a remote update");
}

/// Filler paragraphs keyed from `base`, each long enough to wrap.
fn filler_paragraphs(base: u32, count: u32) -> String {
    use super::lowering_fixture::{para, run};
    (0..count)
        .map(|index| {
            para(
                &format!("{:08X}", base + index),
                &run(&format!(
                    "Filler paragraph {index} with enough words to wrap over two lines."
                )),
            )
        })
        .collect()
}

#[test]
fn enter_before_a_body_section_break_lays_out_as_a_full_recompute_does() {
    use super::lowering_fixture::{Package, para, run};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = format!(
        r#"{}{}{}"#,
        para(
            "00001101",
            &format!(
                r#"<w:pPr><w:sectPr><w:type w:val="nextPage"/></w:sectPr></w:pPr>{}"#,
                run("Section 1")
            )
        ),
        para("00001102", &run("Section 2")),
        filler_paragraphs(0x1200, 12),
    );
    let bytes = Package::new(&body).bytes();
    let engine = seeded_engine(9742, &bytes);
    let mut host = CommandHost::open_with(&engine, small_page_request(font)).seeded(9742, bytes);
    let end = engine
        .doc()
        .paragraph_index("body")
        .unwrap()
        .para_span("00001101")
        .unwrap()
        .1;
    engine
        .split_resident_paragraph(crate::Position::new("body", end))
        .unwrap();
    host.relayout(Some("body"));
    host.assert_matches_cold("enter at the end of the paragraph holding a section break");
    host.command("body", end + 1, end + 1, Some("x"));
    host.assert_matches_cold("typing into the paragraph holding the section break");
}

#[test]
fn unequal_columns_settle_in_two_passes() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let tail = concat!(
        r#"<w:p w14:paraId="71000003"><w:pPr><w:spacing w:lineRule="exact" w:line="4065"/>"#,
        r#"</w:pPr><w:r><w:t>B</w:t></w:r></w:p>"#,
        r#"<w:p w14:paraId="71000004"><w:pPr><w:keepLines/>"#,
        r#"<w:spacing w:lineRule="exact" w:line="240"/></w:pPr><w:r><w:rPr>"#,
        r#"<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>"#,
        r#"<w:t>MMMMMMMM MMMMMMMM</w:t></w:r></w:p>"#,
        r#"<w:sectPr><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" "#,
        r#"w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/>"#,
        r#"<w:cols w:num="2" w:equalWidth="0"><w:col w:w="3600" w:space="360"/>"#,
        r#"<w:col w:w="1800"/></w:cols></w:sectPr>"#
    );
    let bytes = lowering_pages::without_notes(&page_end_body("", tail));
    let engine = seeded_engine(9909, &bytes);
    let request: RegionLayoutInput =
        serde_json::from_value(lowering_pages::region_request(&engine, &bytes, font)).unwrap();
    let (mut input, regions, _, measurement, env, _) = request.split();
    input.options.document_has_notes = Some(false);
    let mut blocks = engine
        .with_lowered_story("body", &serde_json::from_value(env).unwrap(), |blocks| {
            blocks.to_vec()
        })
        .unwrap();
    apply_section_geometry_to_blocks(&mut blocks, &mut input.options, &regions);
    let (widths, _) = region_measurement_frames(&blocks, &input, &regions);
    assert_eq!(widths, [240.0; 4]);
    let measures =
        docx_layout::measure_blocks::measure_blocks(&mut blocks, widths[0], &measurement).unwrap();
    input.measured = blocks
        .into_iter()
        .zip(measures)
        .map(|(block, measure)| MeasuredBlock { block, measure })
        .collect();
    docx_layout::work_counters::take();
    let changed = stabilize_flow_wrapping(
        &mut input,
        &regions,
        &measurement,
        &mut PictureFrames::new(),
        |input, _| docx_layout::place::layout_document(input),
    )
    .unwrap();
    assert!(changed);
    assert_eq!(docx_layout::work_counters::take().resolved_lines, 2 * 4);
    let (_, recorded) = docx_layout::place::layout_document_with_column_widths(&mut input).unwrap();
    assert_eq!(
        recorded.iter().map(|(_, width)| *width).collect::<Vec<_>>(),
        [240.0, 120.0, 240.0, 240.0]
    );
}

#[test]
fn edits_beside_unequal_columns_lay_out_as_a_full_recompute_does() {
    use super::lowering_fixture::Package;
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = format!(
        r#"{}<w:sectPr><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/><w:cols w:num="2" w:equalWidth="0"><w:col w:w="3600" w:space="300"/><w:col w:w="1860"/></w:cols></w:sectPr>"#,
        filler_paragraphs(0x1300, 30),
    );
    let bytes = Package::new(&body).bytes();
    let engine = seeded_engine(9743, &bytes);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request).seeded(9743, bytes);
    for paragraph in [4, 9] {
        let end = paragraph_end(&engine, paragraph);
        host.command("body", end - 3, end - 3, Some("x"));
        host.assert_matches_cold(&format!("typing in paragraph {paragraph}"));
        engine
            .split_resident_paragraph(crate::Position::new("body", end - 8))
            .unwrap();
        host.relayout(Some("body"));
        host.assert_matches_cold(&format!("enter in paragraph {paragraph}"));
    }
}

#[test]
fn edits_beside_a_shape_placed_by_page_side_lay_out_as_a_full_recompute_does() {
    use super::lowering_fixture::{Package, para, run};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    // Offset from the outside margin into the body, so it has no zone until
    // the page side places it.
    let shape = INSIDE_SHAPE.replace(
        r#"<wp:positionH relativeFrom="margin"><wp:align>inside</wp:align></wp:positionH>"#,
        r#"<wp:positionH relativeFrom="outsideMargin"><wp:posOffset>-3175000</wp:posOffset></wp:positionH>"#,
    );
    assert_ne!(shape, INSIDE_SHAPE);
    let body = format!(
        r#"{}{}<w:sectPr><w:pgSz w:w="5760" w:h="5760"/><w:pgMar w:top="360" w:right="360" w:bottom="360" w:left="360" w:header="200" w:footer="200" w:gutter="0"/></w:sectPr>"#,
        para("00001401", &format!("{}{shape}", run("Anchor "))),
        filler_paragraphs(0x1410, 12),
    );
    let bytes = Package::new(&body).bytes();
    let engine = seeded_engine(9744, &bytes);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request).seeded(9744, bytes);
    let end = paragraph_end(&engine, 1);
    engine
        .split_resident_paragraph(crate::Position::new("body", end - 20))
        .unwrap();
    host.relayout(Some("body"));
    host.assert_matches_cold("enter beside the shape");
    host.command("body", end - 25, end - 25, Some("x"));
    host.assert_matches_cold("typing beside the shape");
}

#[test]
fn typing_ahead_of_pictures_in_continuous_sections_lays_out_as_a_full_recompute_does() {
    use super::lowering_fixture::{Package, para, run};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let section = |kind: &str, side: u32| {
        format!(
            r#"<w:sectPr>{kind}<w:pgSz w:w="5760" w:h="5760"/><w:pgMar w:top="360" w:right="{side}" w:bottom="360" w:left="{side}" w:header="200" w:footer="200" w:gutter="0"/></w:sectPr>"#
        )
    };
    // A picture floated an inch from the page edge, which the text beside it
    // wraps: where it falls in the paragraph depends on the frame.
    let picture = |id: &str| {
        let anchor = preview_pagination_anchor().replace(
            r#"<wp:positionH relativeFrom="margin"><wp:align>left</wp:align>"#,
            r#"<wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset>"#,
        );
        para(
            id,
            &format!(
                "{anchor}{}",
                run("Text beside the picture wraps on its left side")
            ),
        )
    };
    // A first section, then a continuous one with narrower margins. Pictures in
    // the continuous one take its frame only once placed, so each pass measures
    // them in the frames the last one settled them in.
    for in_first in [true, false] {
        let (first, continuous) = if in_first {
            (
                format!("{}{}", picture("00001505"), picture("00001506")),
                String::new(),
            )
        } else {
            (
                String::new(),
                format!("{}{}", picture("00001535"), picture("00001536")),
            )
        };
        let body = format!(
            "{}{first}{}{}{continuous}{}{}",
            filler_paragraphs(0x1500, 4),
            para(
                "00001510",
                &format!(
                    "<w:pPr>{}</w:pPr>{}",
                    section("", 1440),
                    run("First section ends")
                ),
            ),
            filler_paragraphs(0x1520, 8),
            filler_paragraphs(0x1540, 8),
            section(r#"<w:type w:val="continuous"/>"#, 360),
        );
        let bytes = Package::new(&body)
            .rel("image", "image", "media/image1.png")
            .bytes();
        let engine = seeded_engine(9747, &bytes);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        let mut host = CommandHost::open_with(&engine, request).seeded(9747, bytes);
        PICTURE_SETTLES.with(|count| count.set((0, 0)));
        let at = paragraph_end(&engine, 1) - 3;
        for (key, text) in ["a", "b", "c"].into_iter().enumerate() {
            assert!(host.command("body", at + key as u32, at + key as u32, Some(text)));
            host.assert_matches_cold(&format!("typing {text} ahead of the pictures"));
        }
        // Settled pictures are checked against each keystroke's pagination. Those in
        // the continuous section settle ahead of the first keystroke's, which finds
        // them in the frames they settled in at open. Pictures in the first section
        // take no frame from their placement, so nothing settles them.
        let expected = if in_first { (0, 0) } else { (2, 0) };
        assert_eq!(
            PICTURE_SETTLES.with(Cell::get),
            expected,
            "first section {in_first}"
        );
        if !in_first {
            // A pass measuring its pictures in frames they did not settle in finds
            // them placed elsewhere: it settles them and paginates again.
            for (frame, _) in engine
                .pagination
                .borrow_mut()
                .settled_picture_frames
                .values_mut()
            {
                frame.margin_left += 48.0;
                frame.column_x += 48.0;
            }
            PICTURE_SETTLES.with(|count| count.set((0, 0)));
            let index = engine
                .doc()
                .paragraphs("body")
                .unwrap()
                .iter()
                .position(|paragraph| paragraph.para_id == "00001535")
                .unwrap();
            let end = paragraph_end(&engine, index) - 3;
            host.command("body", end, end, Some("d"));
            host.assert_matches_cold("typing beside a picture measured in another frame");
            assert_eq!(PICTURE_SETTLES.with(Cell::get), (0, 1));
            assert!(!engine.pictures_settled.get());
            // The picture's own paragraph measures in the frame it settled in, ahead
            // of the pagination and then checked against it.
            for (offset, text) in ["e", "f"].into_iter().enumerate() {
                let at = end + 1 + offset as u32;
                host.command("body", at, at, Some(text));
                host.assert_matches_cold(&format!("typing {text} beside a settled picture"));
            }
            assert_eq!(PICTURE_SETTLES.with(Cell::get), (1, 1));
        }
        engine
            .split_resident_paragraph(crate::Position::new("body", at))
            .unwrap();
        host.relayout(Some("body"));
        host.assert_matches_cold("enter ahead of the pictures");
        // Enough text to carry the pictures onto other pages.
        let long = "pushes the pictures along ".repeat(40);
        host.command("body", at, at, Some(&long));
        host.assert_matches_cold("a long insert ahead of the pictures");
        host.command("body", at, at + long.len() as u32, None);
        host.assert_matches_cold("deleting the long insert");
    }
}

const PICTURE_LEAD: &str = "0000F001";
const PICTURE_PARA: &str = "0000F002";
const NEXT_PAGE_PARA: &str = "0000F003";
const TWO_COLUMNS: &str = r#"<w:cols w:num="2" w:space="360"/>"#;

fn cold_picture_layout(host: &CommandHost<'_>) -> EngineSession {
    let (client_id, bytes) = host.seed.as_ref().unwrap();
    let cold = cold_session(host.engine, *client_id, Some((*client_id, bytes)));
    cold.set_local_lowering(true);
    cold.layout_regions_for_trigger(&host.request, None, RelayoutTrigger::Open)
        .unwrap();
    cold
}

fn assert_picture_layout_matches_cold(engine: &EngineSession, cold: &EngineSession, label: &str) {
    let layout = |engine: &EngineSession| {
        serde_json::from_str::<serde_json::Value>(&engine.retained_layout_json().unwrap()).unwrap()
    };
    assert!(
        layout(engine) == layout(cold),
        "{label}: retained layout differs from cold open"
    );
}

#[derive(Debug, PartialEq)]
struct PictureParagraphFragment {
    page: usize,
    column: usize,
    opens_page: bool,
    y: f64,
    height: f64,
    lines: usize,
}

fn picture_paragraph_fragment(layout: &Layout, id: &str) -> PictureParagraphFragment {
    use docx_layout::types::Fragment;

    for (page, sheet) in layout.pages.iter().enumerate() {
        for (index, fragment) in sheet.fragments.iter().enumerate() {
            if let Fragment::Paragraph(paragraph) = fragment
                && block_key(&paragraph.block_id) == id
            {
                let column = if paragraph
                    .horizontal_frame
                    .is_some_and(|frame| frame.column_x > frame.margin_left)
                {
                    2
                } else {
                    1
                };
                return PictureParagraphFragment {
                    page: page + 1,
                    column,
                    opens_page: index == 0,
                    y: paragraph.y,
                    height: paragraph.height,
                    lines: paragraph.to_line - paragraph.from_line,
                };
            }
        }
    }
    panic!("paragraph {id} has no fragment");
}

fn retained_picture_paragraph_fragment(
    engine: &EngineSession,
    id: &str,
) -> PictureParagraphFragment {
    picture_paragraph_fragment(engine.pagination.borrow().layout.as_ref().unwrap(), id)
}

fn picture_section(kind: &str, left: u32, right: u32, columns: &str) -> String {
    format!(
        r#"<w:sectPr><w:type w:val="{kind}"/>{PAGE}{}{columns}</w:sectPr>"#,
        margins(left, right)
    )
}

fn fixed_line_paragraph(id: &str, height_px: u32, keep: &str, content: &str) -> String {
    let line = height_px * 15;
    para(
        id,
        &format!(
            r#"<w:pPr>{keep}<w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/></w:pPr>{content}"#
        ),
    )
}

fn picture_lead_paragraph(word_count: usize) -> String {
    fixed_line_paragraph(
        PICTURE_LEAD,
        16,
        "",
        &run(&format!("MMMMM{}", " MMMMM".repeat(word_count - 1))),
    )
}

fn kept_picture_paragraph(text: &str, height: u32) -> String {
    fixed_line_paragraph(
        PICTURE_PARA,
        16,
        "<w:keepLines/>",
        &format!("{}{}", picture(238, 75, height), run(text)),
    )
}

#[test]
fn typing_in_a_square_wrap_picture_paragraph_matches_cold_layout() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let body = format!(
        "{}{}{}{}",
        first_section(1440, 720),
        para(
            PICTURE_PARA,
            &format!("{}{}", picture(270, 30, 60), run(&"a ".repeat(240))),
        ),
        filler_paragraphs(0xF100, 12),
        picture_section("continuous", 720, 1440, ""),
    );
    let bytes = Package::new(&body)
        .rel("image", "image", "media/image1.png")
        .bytes();
    let engine = seeded_engine(261701, &bytes);
    let mut host = opened(&engine, &bytes).seeded(261701, bytes.clone());
    let at = text_end(&engine, PICTURE_PARA);
    assert!(host.command("body", at, at, Some("z")));
    let cold = cold_picture_layout(&host);
    let has_wrap = |engine: &EngineSession| {
        let pagination = engine.pagination.borrow();
        let input = pagination.input.as_ref().unwrap();
        input.measured.iter().any(|measured| {
            matches!(
                (&measured.block, &measured.measure),
                (LayoutBlock::Paragraph(paragraph), BlockExtent::Paragraph(extent))
                    if block_key(&paragraph.id) == PICTURE_PARA
                        && extent.lines.iter().any(|line| line.right_offset.unwrap_or(0.0) > 0.0)
            )
        })
    };
    assert!(
        has_wrap(&cold),
        "cold open must wrap around the framed picture"
    );
    assert_eq!(
        has_wrap(&engine),
        has_wrap(&cold),
        "square wrap after typing"
    );
    assert_picture_layout_matches_cold(&engine, &cold, "after typing in the picture paragraph");
}

#[test]
fn deleting_text_moves_a_keep_lines_picture_back_to_the_first_column() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    for base_words in [26, 24, 28, 30, 22, 32] {
        let body = format!(
            "{}{}{}{}{}",
            first_section(720, 720),
            picture_lead_paragraph(base_words),
            kept_picture_paragraph(&"end ".repeat(24), 180),
            filler_paragraphs(0xF100, 24),
            picture_section("continuous", 360, 360, TWO_COLUMNS),
        );
        let bytes = Package::new(&body)
            .neutral_styles()
            .rel("image", "image", "media/image1.png")
            .bytes();
        let engine = seeded_engine(261702, &bytes);
        let mut host = opened(&engine, &bytes).seeded(261702, bytes.clone());
        let initial = retained_picture_paragraph_fragment(&engine, PICTURE_PARA);
        if (initial.page, initial.column) != (1, 1) {
            continue;
        }
        let at = text_end(&engine, PICTURE_LEAD);
        let insert = " MMMMM".repeat(38 - base_words);
        let end = at + insert.len() as u32;
        assert!(host.command("body", at, at, Some(&insert)));
        let long_cold = cold_picture_layout(&host);
        let tall = retained_picture_paragraph_fragment(&long_cold, PICTURE_PARA);
        if (tall.page, tall.column) != (1, 2) {
            continue;
        }
        let inserted = retained_picture_paragraph_fragment(&engine, PICTURE_PARA);
        assert_eq!(
            (inserted.page, inserted.column),
            (1, 2),
            "after the lead insert"
        );
        assert!(host.command("body", at + " MMMMM MMMMM".len() as u32, end, None));
        let cold = cold_picture_layout(&host);
        let short = retained_picture_paragraph_fragment(&cold, PICTURE_PARA);
        let room = {
            let pagination = cold.pagination.borrow();
            let page = &pagination.layout.as_ref().unwrap().pages[0];
            page.size.h - page.margins.bottom - short.y
        };
        if (short.page, short.column) != (1, 1) || short.height > room || tall.height <= room {
            continue;
        }
        assert_eq!(
            retained_picture_paragraph_fragment(&engine, PICTURE_PARA),
            short,
            "keep-lines paragraph after deleting part of the insert"
        );
        assert_picture_layout_matches_cold(&engine, &cold, "after deleting part of the insert");
        return;
    }
    panic!("no lead length left room for only the short picture paragraph");
}

fn footnote_picture_package(lead_lines: usize, spacer_height: u32) -> Vec<u8> {
    let first = first_section(720, 720).replace(
        "</w:p>",
        r#"<w:r><w:footnoteReference w:id="5"/></w:r></w:p>"#,
    );
    let section_end = para(
        "0000F005",
        &format!(
            "<w:pPr>{}</w:pPr>",
            picture_section("continuous", 360, 360, TWO_COLUMNS)
        ),
    );
    let next_page = fixed_line_paragraph(
        NEXT_PAGE_PARA,
        16,
        "<w:keepLines/>",
        &run(&"end ".repeat(20)),
    );
    let body = format!(
        "{first}{}{}{}{next_page}{}{section_end}{}{}",
        picture_lead_paragraph(lead_lines * 2),
        kept_picture_paragraph("a", 440),
        fixed_line_paragraph("0000F004", spacer_height, "<w:keepLines/>", &run("a")),
        filler_paragraphs(0xF100, 14),
        para("0000F006", &run("Final section")),
        picture_section("nextPage", 720, 720, ""),
    );
    let note = fixed_line_paragraph(
        "0000F007",
        16,
        "",
        r#"<w:r><w:t>First note line</w:t><w:br/><w:t>Second note line</w:t><w:br/><w:t>Third note line</w:t></w:r>"#,
    );
    Package::new(&body)
        .rel("image", "image", "media/image1.png")
        .part(
            "footnotes.xml",
            "footnotes",
            "footnotes",
            "footnotes",
            &format!(
                r#"<w:footnotes {}><w:footnote w:id="5">{note}</w:footnote></w:footnotes>"#,
                lowering_fixture::namespaces(),
            ),
        )
        .bytes()
}

fn page_one_note_reservation(engine: &EngineSession) -> Option<f64> {
    let pagination = engine.pagination.borrow();
    let page = &pagination.layout.as_ref().unwrap().pages[0];
    if page.footnote_ids.as_deref() == Some(&[5.0][..]) {
        page.footnote_reserved_height.filter(|height| *height > 0.0)
    } else {
        None
    }
}

#[test]
fn shrinking_text_before_a_footnote_float_remeasures_the_next_page() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    for lead_lines in 14..=20 {
        for spacer_height in (216..=272).step_by(8) {
            let bytes = footnote_picture_package(lead_lines, spacer_height);
            let engine = seeded_engine(261703, &bytes);
            let mut host = opened(&engine, &bytes).seeded(261703, bytes.clone());
            let picture = retained_picture_paragraph_fragment(&engine, PICTURE_PARA);
            let before = retained_picture_paragraph_fragment(&engine, NEXT_PAGE_PARA);
            let reservation = page_one_note_reservation(&engine);
            if (picture.page, picture.column) != (1, 2)
                || (before.page, before.opens_page) != (2, true)
                || reservation.is_none()
            {
                continue;
            }
            let mut unreserved = engine.pagination.borrow().input.as_ref().unwrap().clone();
            unreserved.options.footnote_reserved_heights = None;
            let unreserved = docx_layout::place::layout_document(&mut unreserved).unwrap();
            let unreserved_picture = picture_paragraph_fragment(&unreserved, PICTURE_PARA);
            if (unreserved_picture.page, unreserved_picture.column) != (1, 1) {
                continue;
            }
            let end = text_end(&engine, PICTURE_LEAD);
            assert!(host.command("body", end - " MMMMM".len() as u32 * 8, end, None));
            let cold = cold_picture_layout(&host);
            let short = retained_picture_paragraph_fragment(&cold, PICTURE_PARA);
            let after = retained_picture_paragraph_fragment(&cold, NEXT_PAGE_PARA);
            if (short.page, short.column) != (1, 1)
                || (after.page, after.opens_page) != (2, true)
                || before.lines == after.lines
                || page_one_note_reservation(&cold) != reservation
            {
                continue;
            }
            assert_eq!(
                retained_picture_paragraph_fragment(&engine, NEXT_PAGE_PARA),
                after,
                "page-two opening paragraph after shrinking the lead"
            );
            assert_picture_layout_matches_cold(&engine, &cold, "after shrinking the lead");
            return;
        }
    }
    panic!("no lead and spacer matched the note, float and page-two transition");
}

/// Body filler, plain, nested, list-holding, SEQ-holding and (with `floating`)
/// floating tables, with list items and SEQ fields around them, seeded as a
/// host opens it.
fn cell_tables_engine(client_id: u64, floating: bool) -> (EngineSession, Vec<u8>) {
    use super::lowering_fixture::{NS, Package, para, run};
    let filler = |from: u32, count: u32| -> String {
        (from..from + count)
            .map(|index| {
                para(
                    &format!("{:08X}", 0xE00 + index),
                    &run(&format!(
                        "Filler paragraph {index} with enough words to wrap over two lines."
                    )),
                )
            })
            .collect()
    };
    let item = |id: u32, text: &str| {
        format!(
            r#"<w:p w14:paraId="{id:08X}"><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>{}</w:p>"#,
            run(text)
        )
    };
    let cell = |content: String| {
        format!(r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{content}</w:tc>"#)
    };
    let table = |properties: &str, rows: &[[String; 2]]| {
        let rows: String = rows
            .iter()
            .map(|[left, right]| {
                format!("<w:tr>{}{}</w:tr>", cell(left.clone()), cell(right.clone()))
            })
            .collect();
        format!(
            r#"<w:tbl><w:tblPr>{properties}<w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>{rows}</w:tbl>"#
        )
    };
    let plain = table(
        "",
        &[
            [
                para("00000F01", &run("Plain cell")),
                format!(
                    "{}{}",
                    para("00000F02", &run("A right cell long enough to wrap")),
                    para("00000F03", &run("Its second paragraph"))
                ),
            ],
            [
                para("00000F04", &run("Lower left")),
                para("00000F05", &run("Lower right")),
            ],
        ],
    );
    let inner = table(
        "",
        &[[
            para("00000F11", &run("Inner cell")),
            para("00000F12", &run("Inner right")),
        ]],
    );
    let nested = table(
        "",
        &[[
            format!("{inner}{}", para("00000F13", &run("After the inner table"))),
            para("00000F14", &run("Outer right")),
        ]],
    );
    let listed = table(
        "",
        &[[
            item(0xF21, "A list item in a cell"),
            para("00000F22", &run("Beside the list item")),
        ]],
    );
    let seq = |text: &str| {
        format!(
            r#"{}<w:fldSimple w:instr=" SEQ Table \* ARABIC "><w:r><w:t>1</w:t></w:r></w:fldSimple>"#,
            run(text)
        )
    };
    let numbered = table(
        "",
        &[[
            para("00000F61", &seq("A numbered caption in a cell ")),
            para("00000F62", &run("Beside the caption")),
        ]],
    );
    let floated = table(
        r#"<w:tblpPr w:leftFromText="180" w:rightFromText="180" w:vertAnchor="text" w:tblpY="1"/>"#,
        &[[
            para("00000F31", &run("Floating cell")),
            para("00000F32", &run("Floating right")),
        ]],
    );
    let body = format!(
        "{}{}{}{}{plain}{}{nested}{}{listed}{}{numbered}{}{}{}{}",
        para("00000F60", &seq("Table ")),
        filler(0, 4),
        item(0xF41, "First list item"),
        item(0xF42, "Second list item"),
        filler(4, 4),
        filler(8, 4),
        item(0xF43, "A list item after the table"),
        para("00000F63", &seq("Table ")),
        if floating { floated } else { String::new() },
        para("00000F51", &run("A body paragraph after the tables")),
        filler(12, 8),
    );
    let numbering = format!(
        r#"<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>"#
    );
    let bytes = Package::new(&body).numbering(&numbering).bytes();
    (seeded_engine(client_id, &bytes), bytes)
}

/// The cell story holding the paragraph keyed `id`.
fn cell_holding(engine: &EngineSession, id: &str) -> String {
    use yrs::{ReadTxn, Transact};
    let cells: Vec<String> = {
        let txn = engine.doc().yrs_doc().transact();
        let stories = txn.get_map(crate::STORIES).unwrap();
        crate::live_stories(&stories, &txn)
            .map(|(story, _)| story.to_string())
            .filter(|story| story.starts_with("body:t"))
            .collect()
    };
    cells
        .into_iter()
        .find(|story| {
            engine
                .doc()
                .paragraph_index(story)
                .is_ok_and(|index| index.para_span(id).is_some())
        })
        .unwrap()
}

/// A resident text command over `range` of the cell story `story`: its work,
/// the full region passes it ran and whether the page count held, as a page
/// count change falls back by design.
fn cell_command(
    host: &mut CommandHost<'_>,
    label: &str,
    story: &str,
    (start, end): (u32, u32),
    text: Option<&str>,
) -> (KeystrokeWork, usize, bool) {
    let engine = host.engine;
    let pages = page_count(engine);
    REGION_FULL_PASSES.with(|count| count.set(0));
    let work = keystroke_work(engine, || {
        assert!(host.command(story, start, end, text), "{label}");
    });
    let passes = REGION_FULL_PASSES.with(Cell::get);
    (work, passes, page_count(engine) == pages)
}

/// [`cell_command`], then checked against a cold full pass.
fn cell_keystroke(
    host: &mut CommandHost<'_>,
    label: &str,
    story: &str,
    range: (u32, u32),
    text: Option<&str>,
) -> (KeystrokeWork, usize, bool) {
    let outcome = cell_command(host, label, story, range, text);
    host.assert_matches_cold(label);
    outcome
}

fn hidden_cell_mark_package() -> Vec<u8> {
    Package::new(&format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
        <w:tr><w:tc><w:tcPr><w:hideMark/></w:tcPr>{}</w:tc></w:tr>
        <w:tr><w:tc>{}</w:tc></w:tr></w:tbl>"#,
        para("00001A01", ""),
        para("00001A02", &run("Next")),
    ))
    .bytes()
}

fn hidden_cell_row_height(engine: &EngineSession) -> f64 {
    let pagination = engine.pagination.borrow();
    let BlockExtent::Table(table) = &pagination.input.as_ref().unwrap().measured[0].measure else {
        panic!("expected table")
    };
    table.rows[0].height
}

#[test]
fn hidden_cell_mark_side_map_edits_match_fresh_layout() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for label in ["comment range", "raw inline"] {
        let bytes = hidden_cell_mark_package();
        let engine = seeded_engine(9744, &bytes);
        let mut host = CommandHost::open(&engine, font).seeded(9744, bytes);
        let story = cell_holding(&engine, "00001A01");
        assert_eq!(hidden_cell_row_height(&engine), 0.0);
        if label == "comment range" {
            engine
                .doc()
                .add_comment(
                    &[crate::StoryRange::new(&story, 0, 1)],
                    "Ann",
                    "2026-01-02T00:00:00Z",
                    Any::from("comment"),
                )
                .unwrap();
        } else {
            engine
                .doc()
                .apply_raw_ops(
                    &story,
                    vec![crate::RawOp::SetRawMark {
                        id: "proof".into(),
                        at: 0,
                        assoc: yrs::Assoc::After,
                        ordinal: 0,
                        xml: r#"<w:proofErr w:type="spellStart"/>"#.into(),
                    }],
                    &crate::EditCtx::local("", ""),
                )
                .unwrap();
        }
        let incremental = engine
            .apply_and_layout_regions_resident(&story, &mut |_| {}, RelayoutTrigger::Interactive)
            .unwrap();
        assert!(incremental, "{label}");
        host.assert_matches_cold(label);
        assert!(hidden_cell_row_height(&engine) > 0.0, "{label}");
    }
}

#[test]
fn hidden_cell_mark_edits_match_fresh_layout() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let bytes = hidden_cell_mark_package();
    let engine = seeded_engine(9742, &bytes);
    let mut host = CommandHost::open(&engine, font).seeded(9742, bytes);
    let mut undo = engine.doc().undo_manager();
    let story = cell_holding(&engine, "00001A01");
    let check = |host: &mut CommandHost<'_>, label: &str, collapsed: bool| {
        host.assert_matches_cold(label);
        assert_eq!(hidden_cell_row_height(&engine) == 0.0, collapsed, "{label}");
    };
    check(&mut host, "empty", true);
    host.command(&story, 0, 0, Some("x"));
    check(&mut host, "type", false);
    undo.add_undo_barrier();
    assert!(undo.undo());
    host.relayout(None);
    check(&mut host, "undo typing", true);
    host.command(&story, 0, 0, Some("y"));
    check(&mut host, "type again", false);
    host.command(&story, 0, 1, None);
    check(&mut host, "delete", true);

    let ctx = crate::EditCtx::local("Ann", "2026-01-02T00:00:00Z");
    let start = || crate::Position::new(story.as_str(), 0);
    let doc = engine.doc();
    let split = doc.split_paragraph(&ctx, start(), None).unwrap();
    host.relayout(Some(&story));
    check(&mut host, "split paragraph", false);
    doc.merge_paragraphs(&ctx, &split.first_para_id, crate::MergeDirection::Forward)
        .unwrap();
    host.relayout(Some(&story));
    check(&mut host, "merge paragraphs", true);

    let next = crate::CellLoc::new("body", 0, 1, 0);
    doc.split_cell_grid(&ctx, &next, Some(2), Some(1)).unwrap();
    host.relayout(None);
    check(&mut host, "split neighbouring row", true);
    let range = crate::TableRange::new(next, crate::CellLoc::new("body", 0, 2, 0));
    doc.merge_cells(&ctx, &range).unwrap();
    host.relayout(None);
    check(&mut host, "merge neighbouring rows", true);

    doc.insert_text(
        &ctx.suggesting(),
        start(),
        "x",
        crate::FormatPolicy::Inherit,
    )
    .unwrap();
    host.relayout(None);
    check(&mut host, "tracked insertion", false);
}

#[test]
fn hidden_cell_mark_has_one_caret_in_split_and_indivisible_rows() {
    use docx_layout::display_list::Primitive;
    use docx_layout::hit::{VerticalDirection, caret_rect, hit_test, vertical_move};

    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let lines = |base: u32, count: u32, height| {
        (0..count)
            .map(|i| fixed_line_paragraph(&format!("{:08X}", base + i), height, "", &run("x")))
            .collect::<String>()
    };
    let adjacent = |id| {
        format!(
            r#"<w:tr><w:tc><w:tcPr><w:gridSpan w:val="3"/></w:tcPr>{}</w:tc></w:tr>"#,
            fixed_line_paragraph(id, 28, "", &run("x"))
        )
    };
    let margin = r#"<w:tcMar><w:top w:w="60" w:type="dxa"/></w:tcMar>"#;
    let border = r#"<w:tcBorders><w:top w:val="single" w:sz="24"/></w:tcBorders>"#;
    let inset =
        r#"<w:tcMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/></w:tcMar>"#;
    let at_cut = r#"<w:tcMar><w:top w:w="240" w:type="dxa"/></w:tcMar>"#;
    for (split, properties, padding) in [
        (false, "", 0.0),
        (true, "", 0.0),
        (true, margin, 4.0),
        (true, border, 0.0),
        (true, inset, 10.0),
        (true, at_cut, 16.0),
    ] {
        for align in ["top", "center", "bottom"] {
            let rule = if split { "" } else { "<w:cantSplit/>" };
            let first_row = properties == border;
            let row = usize::from(!first_row);
            let before = if first_row {
                fixed_line_paragraph("00001A00", 28, "", "")
            } else {
                String::new()
            };
            let label = format!("{align} split={split} {properties}");
            let bytes = Package::new(&format!(
                r#"{before}<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{}</w:tblGrid>{}
                <w:tr><w:trPr>{rule}</w:trPr><w:tc><w:tcPr>{properties}<w:vAlign w:val="{align}"/><w:hideMark/></w:tcPr>{}</w:tc>
                <w:tc>{}</w:tc><w:tc>{}</w:tc></w:tr>{}</w:tbl>"#,
                r#"<w:gridCol w:w="1200"/>"#.repeat(3),
                if first_row {
                    String::new()
                } else {
                    adjacent("00001A00")
                },
                para("00001A10", ""),
                if properties == at_cut {
                    lines(0x1A20, 4, 48)
                } else {
                    lines(0x1A20, if split { 3 } else { 1 }, 56)
                },
                if properties == at_cut {
                    lines(0x1A30, 4, 48)
                } else {
                    lines(0x1A30, if split { 4 } else { 1 }, 43)
                },
                adjacent("00001A40"),
            ))
            .bytes();
            let engine = seeded_engine(9743, &bytes);
            let _host = CommandHost::open(&engine, font);
            assert_eq!(page_count(&engine), if split { 2 } else { 1 }, "{label}");
            let ([above, mark, below], owner) = {
                let pagination = engine.pagination.borrow();
                let input = pagination.input.as_ref().unwrap();
                let BlockExtent::Table(table) = &input.measured[usize::from(first_row)].measure
                else {
                    panic!("expected table")
                };
                assert_eq!(table.rows[row].cells[0].height, padding, "{label}");
                let pages = &pagination.layout.as_ref().unwrap().pages;
                let fragments: Vec<_> = pages
                    .iter()
                    .flat_map(|page| &page.fragments)
                    .filter_map(|fragment| match fragment {
                        Fragment::Table(t) if t.row_start <= row && t.row_end > row => Some(t),
                        _ => None,
                    })
                    .collect();
                assert_eq!(fragments.len(), if split { 2 } else { 1 }, "{label}");
                let owner = if !split {
                    0
                } else if properties == at_cut {
                    let center = (padding + table.rows[row].height) / 2.0;
                    assert_eq!(center, 112.0, "{label}");
                    assert_eq!(fragments[0].clip_bottom, Some(center), "{label}");
                    assert_eq!(fragments[1].clip_top, Some(center), "{label}");
                    usize::from(align != "top")
                } else {
                    let [first, second] = [0, 1].map(|i| {
                        fragments[i]
                            .cell_clips
                            .as_ref()
                            .unwrap()
                            .iter()
                            .find(|clip| clip.row == row && clip.cell == 0)
                            .unwrap()
                    });
                    assert_eq!(first.bottom, second.top, "{label}");
                    let top = if properties.is_empty() { 0.0 } else { 4.0 };
                    if align == "top" && properties != inset {
                        assert_eq!(first.bottom, top, "{label}");
                    }
                    let bottom =
                        table.rows[row].height - if properties == inset { 6.0 } else { 0.0 };
                    let mark_offset = match align {
                        "top" => top,
                        "center" => (top + bottom) / 2.0,
                        _ => bottom,
                    };
                    usize::from(mark_offset >= first.bottom)
                };
                let positions = ["00001A00", "00001A10", "00001A40"]
                    .map(|id| resident_paragraph_position(input, id, 0).unwrap());
                (positions, owner)
            };
            engine
                .with_display_list(|list| {
                    let owners = list
                        .pages
                        .iter()
                        .flat_map(|page| &page.primitives)
                        .filter(|p| {
                            matches!(p, Primitive::Text(t)
                                if t.attrs.doc_start == Some(mark) && t.attrs.doc_end == Some(mark))
                        })
                        .count();
                    assert_eq!(owners, 1, "{label}");
                    let caret = caret_rect(list, mark).unwrap();
                    assert!(caret.height > 0.0, "{label}");
                    assert_eq!(caret.page_index, owner, "{label}");
                    let y = caret.y + caret.height * if align == "top" { 0.85 } else { 0.5 };
                    assert_eq!(
                        hit_test(list, caret.page_index, caret.x + 12.0, y),
                        Some(mark),
                        "{label}"
                    );
                    for (from, direction, to) in [
                        (above, VerticalDirection::Down, mark),
                        (mark, VerticalDirection::Down, below),
                        (below, VerticalDirection::Up, mark),
                        (mark, VerticalDirection::Up, above),
                    ] {
                        let moved = vertical_move(list, from, direction, Some(caret.x)).unwrap();
                        assert_eq!(moved.position, to, "{label}");
                        if to == mark {
                            let landed = caret_rect(list, moved.position).unwrap();
                            assert_eq!(landed, caret, "{label}");
                        }
                    }
                })
                .unwrap();
        }
    }
}

#[test]
fn cell_edits_re_lower_only_their_table_and_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for floating in [false, true] {
        let client_id = 9740 + u64::from(floating);
        let (engine, bytes) = cell_tables_engine(client_id, floating);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
        let mut undo = engine.doc().undo_manager();
        TABLE_PATCHES.with(|patches| patches.set((0, 0)));
        let mut resident = 0;
        let cases = [
            ("a plain cell", "00000F01", true),
            ("a cell's second paragraph", "00000F03", true),
            ("a nested table's cell", "00000F11", true),
            ("a cell after a nested table", "00000F13", true),
            ("a cell beside a list item", "00000F22", false),
            ("a list item in a cell", "00000F21", false),
            ("a cell beside a SEQ field", "00000F62", false),
        ];
        for (label, id, patched) in cases {
            let story = cell_holding(&engine, id);
            let at = engine
                .doc()
                .paragraph_index(&story)
                .unwrap()
                .para_span(id)
                .unwrap()
                .0
                + 2;
            let label = format!("{label}, floating {floating}");
            for (key, text) in ["x", "한", "😀"].into_iter().enumerate() {
                let label = format!("{label}: typing {text}");
                let (work, passes, pages_held) =
                    cell_keystroke(&mut host, &label, &story, (at, at), Some(text));
                if patched {
                    assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
                    // the host repeats the final section; floating tables take the full pass
                    if !floating && pages_held {
                        assert_eq!(passes, 0, "{label}: the keystroke ran the full pass");
                        resident += 1;
                    }
                } else if key == 0 {
                    assert!(work.full_lowerings > 0, "{label}: {work:?}");
                    assert_eq!(passes, 1, "{label}: the keystroke left the full pass");
                }
            }
            for (action, text) in [("type over 한", Some("글")), ("delete 글", None)] {
                let label = format!("{label}: {action}");
                let (work, passes, pages_held) =
                    cell_keystroke(&mut host, &label, &story, (at + 2, at + 3), text);
                if patched {
                    assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
                    if !floating && pages_held {
                        assert_eq!(passes, 0, "{label}: the keystroke ran the full pass");
                        resident += 1;
                    }
                }
            }
        }
        assert_eq!(
            resident,
            if floating { 0 } else { 20 },
            "floating {floating}: patched keystrokes on the region fast path"
        );
        let (placed, copied) = TABLE_PATCHES.with(Cell::get);
        // only a full region pass, which floating tables take, records the lowering it measured
        assert_eq!(
            placed > 0,
            floating,
            "floating {floating}: in-place table patches {placed}"
        );
        assert_eq!(
            placed + copied,
            20,
            "floating {floating}: every patched keystroke patches"
        );
        let after = paragraph_start(&engine, "00000F51") + 3;
        host.command("body", after, after, Some("y"));
        host.assert_matches_cold(&format!(
            "typing in the body after the tables, floating {floating}"
        ));
        let story = cell_holding(&engine, "00000F05");
        host.command(&story, 2, 2, Some("z"));
        host.assert_matches_cold(&format!(
            "a cell after typing in the body, floating {floating}"
        ));
        undo.add_undo_barrier();
        assert!(undo.undo());
        host.relayout(None);
        host.assert_matches_cold(&format!("undo, floating {floating}"));
        host.command(&story, 2, 2, Some("w"));
        host.assert_matches_cold(&format!("a cell after undo, floating {floating}"));
    }
}

#[test]
fn typing_into_a_cell_story_shown_by_two_tables_matches_a_fresh_session() {
    use super::lowering_fixture::{Package, para, run};
    use crate::reading_order::StoryText as _;
    use yrs::{Map, Transact};
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let cell = |id: &str| format!("<w:tc>{}</w:tc>", para(id, &run("Cell text")));
    let table = |cells: String, columns: usize| {
        let grid = r#"<w:gridCol w:w="1500"/>"#.repeat(columns);
        format!("<w:tbl><w:tblPr/><w:tblGrid>{grid}</w:tblGrid><w:tr>{cells}</w:tr></w:tbl>")
    };
    let body = format!(
        "{}{}{}",
        table(cell("00000F71"), 1),
        table(cell("00000F72") + &cell("00000F73"), 2),
        para("00000F74", &run("A body paragraph after the tables")),
    );
    let bytes = Package::new(&body).bytes();
    let client_id = 9761;
    let engine = seeded_engine(client_id, &bytes);
    let shared = cell_holding(&engine, "00000F71");
    let (index, rows) = {
        let txn = engine.doc().yrs_doc().transact();
        let mut index = 0;
        let mut tables = Vec::new();
        for diff in crate::story_ref(&txn, "body")
            .unwrap()
            .diff(&txn, yrs::types::text::YChange::identity)
        {
            if let yrs::Out::YMap(map) = &diff.insert
                && crate::map_string(map, &txn, crate::KIND_KEY).as_deref() == Some("table")
            {
                tables.push((index, map.get(&txn, "rows")));
            }
            index += crate::out_len(&diff.insert);
        }
        let Some((index, Some(yrs::Out::Any(rows)))) = tables.pop() else {
            panic!("the second table has rows");
        };
        (index, rows)
    };
    let mut rows_json = String::new();
    rows.to_json(&mut rows_json);
    let mut rows: serde_json::Value = serde_json::from_str(&rows_json).unwrap();
    rows[0]["cells"][1]["story"] = json!(shared);
    engine
        .doc()
        .apply_raw_ops(
            "body",
            vec![crate::RawOp::SetEmbedAttr {
                index,
                key: "rows".to_owned(),
                value: yrs::Any::from_json(&rows.to_string()).unwrap(),
            }],
            &crate::EditCtx::local("", ""),
        )
        .unwrap();
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
    let label = "typing into a cell story two tables show";
    let (work, passes, _) = cell_keystroke(&mut host, label, &shared, (0, 0), Some("x"));
    // no table patch: the body is lowered again, which the full pass lays out
    assert!(work.full_lowerings > 0, "{label}: {work:?}");
    assert_eq!(passes, 1, "{label}: the keystroke left the full pass");
}

/// The index of the top-level table whose cells hold the paragraph keyed `id`
/// among the blocks pagination measured.
fn measured_table_holding(engine: &EngineSession, id: &str) -> usize {
    fn holds(block: &LayoutBlock, id: &str) -> bool {
        match block {
            LayoutBlock::Paragraph(paragraph) => format!("{:?}", paragraph.id).contains(id),
            LayoutBlock::Table(table) => table.rows.iter().any(|row| {
                row.cells
                    .iter()
                    .any(|cell| cell.blocks.iter().any(|block| holds(block, id)))
            }),
            _ => false,
        }
    }
    let pagination = engine.pagination.borrow();
    pagination
        .input
        .as_ref()
        .unwrap()
        .measured
        .iter()
        .position(|measured| {
            matches!(measured.block, LayoutBlock::Table(_)) && holds(&measured.block, id)
        })
        .unwrap()
}

#[test]
fn tables_after_a_typed_cell_shift_with_their_measurements_and_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    // with a floating table the full pass certifies the float flow; without
    // one the host-shaped request stays on the region fast path
    for floating in [true, false] {
        let client_id = if floating { 9813 } else { 9840 };
        let (engine, bytes) = cell_tables_engine(client_id, floating);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
        let edited = measured_table_holding(&engine, "00000F01");
        let later = ["00000F11", "00000F22"].map(|id| measured_table_holding(&engine, id));
        let cell = cell_holding(&engine, "00000F01");
        for (key, text) in [Some("x"), Some("한"), None].into_iter().enumerate() {
            let label = format!("floating {floating}, key {key}");
            CERTIFIED_FLOAT_WORK.with(|work| *work.borrow_mut() = Default::default());
            BODY_MEASUREMENT_WORK.with(|work| work.borrow_mut().0.clear());
            let range = match text {
                Some(_) => (2, 2),
                None => (2, 3),
            };
            let (work, passes, pages_held) = cell_command(&mut host, &label, &cell, range, text);
            assert_eq!(work.full_lowerings, 0, "{label}");
            let measured = if floating {
                CERTIFIED_FLOAT_WORK.with(|work| work.borrow().0.clone())
            } else {
                assert!(pages_held, "{label}: the page count held");
                assert_eq!(passes, 0, "{label}: the keystroke ran the full pass");
                BODY_MEASUREMENT_WORK.with(|work| work.borrow().0.clone())
            };
            assert!(
                measured.contains(&edited),
                "{label}: the edited table is measured again"
            );
            assert!(
                later.iter().all(|index| !measured.contains(index)),
                "{label}: the later tables {later:?} keep their measurements, but {measured:?} were measured again"
            );
            host.assert_matches_cold(&label);
        }
    }
}

/// A short table, then a table with a repeated header row long enough to
/// break over the next pages, then one-line paragraphs: the pages after the
/// first start inside the long table, where no checkpoint is.
fn split_table_engine(client_id: u64) -> (EngineSession, Vec<u8>) {
    use super::lowering_fixture::{Package, para, run};
    let cell = |id: String, text: &str| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            para(&id, &run(text))
        )
    };
    let table = |base: u32, rows: u32, header: bool| {
        let rows: String = (0..rows)
            .map(|row| {
                let id = |column: u32| format!("{:08X}", base + row * 2 + column);
                let properties = if header && row == 0 {
                    "<w:trPr><w:tblHeader/></w:trPr>"
                } else {
                    ""
                };
                format!(
                    "<w:tr>{properties}{}{}</w:tr>",
                    cell(id(0), &format!("Row {row} left")),
                    cell(id(1), &format!("Row {row} right"))
                )
            })
            .collect();
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>{rows}</w:tbl>"#
        )
    };
    let lines: String = (0..60)
        .map(|index| {
            para(
                &format!("{:08X}", 0x3000 + index),
                &run(&format!("Line {index}")),
            )
        })
        .collect();
    let body = format!(
        "{}{}{}{}{lines}",
        para("00000E01", &run("Before the tables")),
        table(0x1000, 2, false),
        para("00000E02", &run("Between the tables")),
        table(0x2000, 150, true),
    );
    let bytes = Package::new(&body).bytes();
    (seeded_engine(client_id, &bytes), bytes)
}

#[test]
fn pages_a_split_table_carries_over_stay_retained_when_an_edit_above_leaves_them_as_they_were() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9815;
    let (engine, bytes) = split_table_engine(client_id);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
    let pages_of = |engine: &EngineSession, table: usize| {
        let pagination = engine.pagination.borrow();
        let measured = &pagination.input.as_ref().unwrap().measured[table];
        let id = measured.block.block_id().unwrap().clone();
        pagination
            .layout
            .as_ref()
            .unwrap()
            .pages
            .iter()
            .enumerate()
            .filter(|(_, page)| {
                page.fragments.iter().any(|fragment| {
                    matches!(fragment, docx_layout::types::Fragment::Table(table) if table.block_id == id)
                })
            })
            .map(|(index, _)| index)
            .collect::<Vec<_>>()
    };
    let short = measured_table_holding(&engine, "00001000");
    let long = measured_table_holding(&engine, "00002000");
    assert_eq!(
        pages_of(&engine, short),
        [0],
        "the short table sits on the first page"
    );
    assert!(
        pages_of(&engine, long).len() >= 3,
        "the long table breaks over three pages: {:?}",
        pages_of(&engine, long)
    );
    let at = |id: &str| {
        let story = cell_holding(&engine, id);
        let offset = engine
            .doc()
            .paragraph_index(&story)
            .unwrap()
            .para_span(id)
            .unwrap()
            .0
            + 2;
        (story, offset)
    };
    let (short_cell, short_at) = at("00001000");
    for (key, text) in [Some("x"), Some("한"), None].into_iter().enumerate() {
        let (start, end) = match text {
            Some(_) => (short_at + key as u32, short_at + key as u32),
            None => (short_at + 1, short_at + 2),
        };
        let work = keystroke_work(&engine, || {
            assert!(host.command(&short_cell, start, end, text), "key {key}");
        });
        assert_eq!(
            (work.paginated_pages, work.rebuilt_display_pages),
            (1, 1),
            "key {key}: only the edited table's page is placed afresh and rebuilt, {work:?}"
        );
        host.assert_matches_cold(&format!("short table, key {key}"));
    }
    // Edits that change what the later pages show still rebuild them.
    let wide = " that runs long enough to wrap its narrow cell over several lines";
    assert!(host.command(&short_cell, short_at, short_at, Some(wide)));
    host.assert_matches_cold("a short table row grows");
    let (header, header_at) = at("00002000");
    assert!(host.command(&header, header_at, header_at, Some("h")));
    host.assert_matches_cold("the repeated header row");
    let (carried, carried_at) = at(&format!("{:08X}", 0x2000 + 120 * 2));
    assert!(host.command(&carried, carried_at, carried_at, Some("c")));
    host.assert_matches_cold("a row the long table carries over");
    let before = paragraph_start(&engine, "00000E01") + 2;
    assert!(host.command("body", before, before, Some("b")));
    host.assert_matches_cold("the body before the tables");
    let (short_cell, short_at) = at("00001003");
    assert!(host.command(&short_cell, short_at, short_at, Some("y")));
    host.assert_matches_cold("the short table after the others");
}

/// Filler around a table long enough to cross small pages, whose first row
/// repeats as a header, then two short tables with one line between them.
fn long_tables_engine(client_id: u64) -> (EngineSession, Vec<u8>) {
    use super::lowering_fixture::{Package, para, run};
    let filler = |from: u32, count: u32| -> String {
        (from..from + count)
            .map(|index| {
                para(
                    &format!("{:08X}", 0x1400 + index),
                    &run(&format!(
                        "Filler paragraph {index} with enough words to wrap over two lines."
                    )),
                )
            })
            .collect()
    };
    let cell = |id: u32, text: String| {
        format!(
            r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            para(&format!("{id:08X}"), &run(&text))
        )
    };
    let row = |properties: &str, id: u32, text: &str| {
        format!(
            "<w:tr>{properties}{}{}</w:tr>",
            cell(id, format!("{text} left")),
            cell(id + 1, format!("{text} right"))
        )
    };
    let table = |rows: String| {
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>{rows}</w:tbl>"#
        )
    };
    let rows: String = (0..16)
        .map(|index| row("", 0x1510 + 2 * index, &format!("Row {index}")))
        .collect();
    let long = table(format!(
        "{}{rows}",
        row("<w:trPr><w:tblHeader/></w:trPr>", 0x1500, "Header")
    ));
    let first = table(row("", 0x1600, "First"));
    let second = table(row("", 0x1610, "Second"));
    let body = format!(
        r#"{}{long}{}{first}{}{second}{}<w:sectPr><w:pgSz w:w="4320" w:h="2880"/><w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>"#,
        filler(0, 2),
        filler(2, 3),
        para("00001700", &run("Between")),
        filler(5, 6),
    );
    let bytes = Package::new(&body).neutral_styles().bytes();
    (seeded_engine(client_id, &bytes), bytes)
}

/// The table fragments of each laid-out page: their block, first row and
/// repeated header rows.
fn table_fragments_by_page(engine: &EngineSession) -> Vec<Vec<(String, usize, f64)>> {
    let pagination = engine.pagination.borrow();
    pagination
        .layout
        .as_ref()
        .unwrap()
        .pages
        .iter()
        .map(|page| {
            page.fragments
                .iter()
                .filter_map(|fragment| match fragment {
                    docx_layout::types::Fragment::Table(table) => Some((
                        format!("{:?}", table.block_id),
                        table.row_start,
                        table.header_row_count.unwrap_or(0.0),
                    )),
                    _ => None,
                })
                .collect()
        })
        .collect()
}

#[test]
fn cell_edits_across_pages_and_beside_another_table_stay_on_the_region_fast_path() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let client_id = 9841;
    let (engine, bytes) = long_tables_engine(client_id);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
    let pages = table_fragments_by_page(&engine);
    let long = pages
        .iter()
        .flatten()
        .find(|(_, row, _)| *row == 0)
        .map(|(block, ..)| block.clone())
        .unwrap();
    let continued: Vec<_> = pages
        .iter()
        .flatten()
        .filter(|(block, row, _)| *block == long && *row > 0)
        .collect();
    assert!(
        !continued.is_empty(),
        "the long table crosses pages: {pages:?}"
    );
    assert!(
        continued.iter().all(|(.., headers)| *headers == 1.0),
        "each later page repeats the header row: {pages:?}"
    );
    let shared = pages
        .iter()
        .find(|tables| tables.iter().filter(|(block, ..)| *block != long).count() == 2)
        .unwrap_or_else(|| panic!("the two short tables share a page: {pages:?}"));
    assert_eq!(
        shared.len(),
        2,
        "only the short tables on their page: {pages:?}"
    );
    for (label, id) in [
        ("the repeated header row", 0x1500),
        ("the long table's first row", 0x1511),
        ("the long table's last row", 0x152F),
        ("the first of two tables on a page", 0x1600),
        ("the second of two tables on a page", 0x1611),
    ] {
        let id = format!("{id:08X}");
        let story = cell_holding(&engine, &id);
        let at = engine
            .doc()
            .paragraph_index(&story)
            .unwrap()
            .para_span(&id)
            .unwrap()
            .0
            + 2;
        for (text, range) in [
            (Some("x"), (at, at)),
            (Some("한"), (at + 1, at + 1)),
            (None, (at, at + 1)),
        ] {
            let label = format!("{label}: {}", text.unwrap_or("delete"));
            let (work, passes, pages_held) = cell_keystroke(&mut host, &label, &story, range, text);
            assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
            assert!(pages_held, "{label}: the page count held");
            assert_eq!(
                passes, 0,
                "{label}: the keystroke ran the full pass, {work:?}"
            );
        }
    }
}

#[test]
fn cell_edits_reuse_untouched_blocks_with_document_grid_and_line_unit_spacing() {
    cell_edit_reuses_untouched_blocks(
        9861,
        r#"<w:docGrid w:type="lines" w:linePitch="480"/>"#,
        r#"<w:spacing w:beforeLines="50" w:afterLines="75"/>"#,
        "",
    );
}

#[test]
fn cell_edits_reuse_untouched_tables_with_contextual_spacing() {
    cell_edit_reuses_untouched_blocks(
        9862,
        "",
        "",
        r#"<w:spacing w:before="240" w:after="240"/><w:contextualSpacing/>"#,
    );
}

fn cell_edit_reuses_untouched_blocks(
    client_id: u64,
    grid: &str,
    body_properties: &str,
    cell_properties: &str,
) {
    use super::lowering_fixture::{Package, run};

    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let paragraph = |id: u32, properties: &str, text: &str| {
        format!(
            r#"<w:p w14:paraId="{id:08X}"><w:pPr>{properties}</w:pPr>{}</w:p>"#,
            run(text)
        )
    };
    let blocks: String = (0..3)
        .map(|index| {
            let id = 0x1A01 + index * 3;
            let first = paragraph(id, cell_properties, "First cell paragraph");
            let second = paragraph(id + 1, cell_properties, "Second cell paragraph");
            let between = paragraph(id + 2, body_properties, "Body paragraph");
            format!(
                r#"<w:tbl><w:tblPr><w:tblW w:w="3600" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid><w:tr><w:tc>{first}{second}</w:tc></w:tr></w:tbl>{between}"#
            )
        })
        .collect();
    let body = format!(
        r#"{blocks}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>{grid}</w:sectPr>"#
    );
    let bytes = Package::new(&body).bytes();
    let engine = seeded_engine(client_id, &bytes);
    let mut request = lowering_pages::region_request(&engine, &bytes, font);
    let sections = request["regions"]["sections"].as_array_mut().unwrap();
    sections.truncate(1);
    repeat_final_section(&mut request);
    let mut host = CommandHost::open_with(&engine, request.to_string()).seeded(client_id, bytes);
    let story = cell_holding(&engine, "00001A01");
    let label = "typing in the first table";
    BODY_MEASUREMENT_WORK.with(|work| work.borrow_mut().0.clear());
    let (_, passes, pages_held) = cell_command(&mut host, label, &story, (2, 2), Some("x"));
    let measured = BODY_MEASUREMENT_WORK.with(|work| work.borrow().0.len());
    println!("MEASURE-COUNT {client_id} full={passes} measured={measured}");
    assert!(pages_held, "{label}: the page count held");
    assert_eq!(passes, 0, "{label}: full region passes");
    host.assert_matches_cold(label);
    assert_eq!(measured, 1, "{label}: only the edited table is measured");
}

#[test]
fn cell_edits_in_a_body_with_a_section_break_keep_the_full_pass() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    for section_break in [false, true] {
        let client_id = 9842 + u64::from(section_break);
        let (engine, bytes) = structured_engine(client_id, section_break);
        let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
        let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
        let story = cell_holding(&engine, "00000D01");
        for (key, text) in ["x", "y"].into_iter().enumerate() {
            let label = format!("section break {section_break}: key {key}");
            let at = 2 + key as u32;
            let (work, passes, pages_held) =
                cell_keystroke(&mut host, &label, &story, (at, at), Some(text));
            assert_eq!(
                work.full_lowerings, 0,
                "{label}: the table is patched, {work:?}"
            );
            assert!(pages_held, "{label}: the page count held");
            let full = usize::from(section_break);
            assert_eq!(passes, full, "{label}: full region passes");
        }
    }
}

fn table_class_packages() -> [(&'static str, Vec<u8>, &'static str); 7] {
    use super::lowering_fixture::{Package, para, run};

    const SECTION: &str = r#"<w:sectPr><w:pgSz w:w="4320" w:h="2880"/><w:pgMar w:top="300" w:right="300" w:bottom="300" w:left="300" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr>"#;
    let cell = |properties: &str, content: &str| {
        format!("<w:tc><w:tcPr>{properties}</w:tcPr>{content}</w:tc>")
    };
    let text_cell = |id: &str, text: &str| cell("", &para(id, &run(text)));
    let row = |properties: &str, left: &str, right: &str| {
        format!("<w:tr>{properties}{left}{right}</w:tr>")
    };
    let table = |columns: usize, column_width: usize, rows: &str| {
        let width = columns * column_width;
        let grid = format!(r#"<w:gridCol w:w="{column_width}"/>"#).repeat(columns);
        format!(
            r#"<w:tbl><w:tblPr><w:tblW w:w="{width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>"#
        )
    };
    let long_table = |header: bool| {
        let rows: String = (0..28)
            .map(|index| {
                let id = 0x1810 + 2 * index;
                let properties = if header && index == 0 {
                    "<w:trPr><w:tblHeader/></w:trPr>"
                } else {
                    ""
                };
                row(
                    properties,
                    &text_cell(&format!("{id:08X}"), &format!("Row {index}")),
                    &text_cell(&format!("{:08X}", id + 1), "Beside it"),
                )
            })
            .collect();
        table(2, 1500, &rows)
    };

    let target = "00001801";
    let left = text_cell(target, "Editable cell");
    let right = text_cell("00001802", "Beside it");
    let plain = table(2, 1500, &row("", &left, &right));
    let inner = table(1, 1200, &row("", &left, ""));
    let outer_left = cell("", &format!("{inner}{}", para("00001803", "")));
    let nested = table(2, 1500, &row("", &outer_left, &right));
    let floating = cell(
        "",
        &para(target, &format!("{}{ANCHORED_SHAPE}", run("Editable cell"))),
    );
    let anchored = table(2, 1500, &row("", &floating, &right));
    let merge_start = cell(
        r#"<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>"#,
        &para(target, &run("Merged cell")),
    );
    let merge_end = cell(r#"<w:gridSpan w:val="2"/><w:vMerge/>"#, "<w:p/>");
    let merged = table(
        3,
        1200,
        &format!(
            "{}{}",
            row("", &merge_start, &right),
            row("", &merge_end, &text_cell("00001803", "Below it"))
        ),
    );
    let section_break = format!(
        r#"<w:p w14:paraId="00001803"><w:pPr>{SECTION}</w:pPr>{}</w:p>{plain}"#,
        run("Before the section break")
    );
    [
        ("plain", plain, target),
        ("multipage", long_table(false), "00001818"),
        ("repeated-header", long_table(true), "00001818"),
        ("nested", nested, target),
        ("anchored-float", anchored, target),
        ("merged", merged, target),
        ("section-break", section_break, target),
    ]
    .map(|(case, body, id)| (case, Package::new(&format!("{body}{SECTION}")).bytes(), id))
}

#[test]
fn cell_edits_across_table_classes_lay_out_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let cases = table_class_packages();
    let case_count = cases.len();
    let mut steps = 0;
    for (index, (case, bytes, id)) in cases.into_iter().enumerate() {
        let client_id = 9850 + index as u64;
        let engine = seeded_engine(client_id, &bytes);
        let request = repeated_final_section_request(font);
        let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
        let multipage = matches!(case, "multipage" | "repeated-header");
        if multipage {
            assert!(page_count(&engine) >= 3, "{case}");
        } else if case == "plain" {
            assert_eq!(page_count(&engine), 1, "{case}");
        }
        let paste = " more words".repeat(if multipage { 24 } else { 5 });
        let mut edit = |id: &str, step: &str, (start, end): (u32, u32), text: Option<&str>| {
            let story = cell_holding(&engine, id);
            let at = engine
                .doc()
                .paragraph_index(&story)
                .unwrap()
                .para_span(id)
                .unwrap()
                .0
                + 2;
            let label = format!("{case}/{step}");
            let before = page_count(&engine);
            REGION_FULL_PASSES.with(|count| count.set(0));
            BODY_MEASUREMENT_WORK.with(|work| work.borrow_mut().0.clear());
            assert!(host.command(&story, at + start, at + end, text), "{label}");
            let full = REGION_FULL_PASSES.with(Cell::get);
            let measured = BODY_MEASUREMENT_WORK.with(|work| work.borrow().0.len());
            if case == "section-break" {
                assert_eq!(full, 1, "{label}: a section break keeps the full pass");
            } else if page_count(&engine) == before {
                assert_eq!(full, 0, "{label}: the edit ran the full region pass");
            }
            host.assert_matches_cold(&label);

            let pagination = engine.pagination.borrow();
            let pages = &pagination.layout.as_ref().unwrap().pages;
            let bytes = engine
                .with_display_list(|display| serde_json::to_vec(&(pages, display)).unwrap())
                .unwrap();
            let digest = bytes
                .into_iter()
                .fold(0xcbf2_9ce4_8422_2325_u64, |hash, byte| {
                    (hash ^ u64::from(byte)).wrapping_mul(0x0100_0000_01b3)
                });
            println!(
                "LAYOUT-DIGEST {label} {digest:016x} pages={} full={full} measured={measured}",
                pages.len()
            );
            steps += 1;
        };
        edit(id, "key-1", (0, 0), Some("x"));
        edit(id, "key-2", (1, 1), Some("y"));
        edit(id, "key-3", (2, 2), Some("z"));
        edit(id, "delete", (0, 2), None);
        edit(id, "paste", (1, 1), Some(&paste));
        if case == "nested" {
            edit("00001802", "outer-key", (0, 0), Some("x"));
        }
    }
    println!("CASES {case_count} STEPS {steps}");
}

#[test]
fn page_text_headings_are_reused_until_the_body_changes() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let (engine, bytes) = cell_tables_engine(9812, false);
    let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
    let mut host = CommandHost::open_with(&engine, request);
    let pages: Vec<usize> = (0..page_count(&engine)).collect();
    let fresh = |engine: &EngineSession| {
        let cached = engine.page_text_headings.take();
        let texts = engine.page_texts_json(&pages).unwrap();
        engine.page_text_headings.replace(cached);
        texts
    };
    engine.page_texts_json(&pages).unwrap();
    let headings = engine.page_text_headings().unwrap();
    let cell = cell_holding(&engine, "00000F01");
    assert!(host.command(&cell, 1, 1, Some("x")));
    assert_eq!(engine.page_texts_json(&pages).unwrap(), fresh(&engine));
    assert!(
        Rc::ptr_eq(&headings, &engine.page_text_headings().unwrap()),
        "a cell edit keeps the body's headings"
    );
    host.command("body", 1, 1, Some("y"));
    assert_eq!(engine.page_texts_json(&pages).unwrap(), fresh(&engine));
    assert!(
        Rc::ptr_eq(&headings, &engine.page_text_headings().unwrap()),
        "plain text typed into the body keeps its paragraphs"
    );
    host.command("body", 1, 2, None);
    assert_eq!(engine.page_texts_json(&pages).unwrap(), fresh(&engine));
    assert!(
        !Rc::ptr_eq(&headings, &engine.page_text_headings().unwrap()),
        "a body delete reads them again"
    );
}

/// Keys typed with the cursor's formatting on (Ctrl+B with nothing selected)
/// go in as one marked edit each: they lay out on the path the same keys typed
/// plain take, and as a full recompute does, in the body beside tables,
/// floating tables and a floating shape, and in a table cell.
#[test]
fn keys_typed_with_caret_marks_lay_out_as_plain_keys_do_and_as_a_full_recompute_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let deltas = [
        (
            "bold",
            "bold",
            crate::InlineFormatDelta {
                bold: crate::Patch::Set(true),
                ..Default::default()
            },
        ),
        (
            "italic 14pt",
            "italic",
            crate::InlineFormatDelta {
                italic: crate::Patch::Set(true),
                font_size: crate::Patch::Set(14.0),
                ..Default::default()
            },
        ),
    ];
    let fixtures = [
        ("tables", 9770),
        ("floating tables", 9771),
        ("a floating shape", 9772),
    ];
    for (fixture, client_id) in fixtures {
        let open = || match fixture {
            "a floating shape" => {
                let bytes = objects_package(&["table", "anchored"]);
                (seeded_engine(client_id, &bytes), bytes)
            }
            _ => cell_tables_engine(client_id, fixture == "floating tables"),
        };
        for (name, key, delta) in &deltas {
            let marks = crate::format::CaretMarks::new(delta).unwrap();
            let (plain_engine, bytes) = open();
            let (engine, _) = open();
            // as a host does, before the font request lowers the body
            plain_engine.set_local_lowering(true);
            engine.set_local_lowering(true);
            let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
            let mut plain = CommandHost::open_with(&plain_engine, request.clone())
                .seeded(client_id, bytes.clone());
            let mut host = CommandHost::open_with(&engine, request).seeded(client_id, bytes);
            // (place, paragraph, in a cell, whether a plain key there patches the body in place)
            let places: &[(&str, &str, bool, bool)] = match fixture {
                // a plain key in the paragraph a floating shape anchors to lowers the body again
                "a floating shape" => &[
                    (
                        "the paragraph the shape anchors to",
                        "00000215",
                        false,
                        false,
                    ),
                    ("the paragraph after it", "00000216", false, true),
                ],
                _ => &[
                    ("a body paragraph after the tables", "00000F51", false, true),
                    ("a plain cell", "00000F01", true, true),
                ],
            };
            for (place, id, in_cell, patched) in places {
                let story = if *in_cell {
                    cell_holding(&engine, id)
                } else {
                    "body".to_owned()
                };
                let at = engine
                    .doc()
                    .paragraph_index(&story)
                    .unwrap()
                    .para_span(id)
                    .unwrap()
                    .0
                    + 3;
                // two keys, then a Hangul composition's first step and the step typing over it
                let keys = [
                    (at, at, "x"),
                    (at + 1, at + 1, "y"),
                    (at + 2, at + 2, "가"),
                    (at + 2, at + 3, "각"),
                ];
                for (start, end, text) in keys {
                    let label = format!("{fixture}, {name}, {place}: {text:?} over {start}..{end}");
                    let plain_work = keystroke_work(&plain_engine, || {
                        assert!(plain.command(&story, start, end, Some(text)), "{label}");
                    });
                    let work =
                        keystroke_work(&engine, || host.marked(&story, start, end, text, &marks));
                    assert_eq!(
                        (
                            work.full_lowerings,
                            work.full_paginations,
                            work.full_display_builds
                        ),
                        (
                            plain_work.full_lowerings,
                            plain_work.full_paginations,
                            plain_work.full_display_builds
                        ),
                        "{label}: marked {work:?}, plain {plain_work:?}"
                    );
                    // none lowers the whole body again, the first key after Ctrl+B included
                    if *patched {
                        assert_eq!(work.full_lowerings, 0, "{label}: {work:?}");
                    }
                    host.assert_matches_cold(&label);
                }
                let typed = engine
                    .doc()
                    .story_segments(&story)
                    .unwrap()
                    .into_iter()
                    .find(|segment| {
                        matches!(&segment.content, crate::SegmentContent::Text(text) if text == "xy각")
                    });
                assert_eq!(
                    typed.and_then(|segment| segment.attributes.get(*key).cloned()),
                    Some(Any::Bool(true)),
                    "{fixture}, {name}, {place}: the typed text takes the marks"
                );
            }
        }
    }
}

mod equal_column_pictures;
mod equal_columns_as_released;
mod equal_side_margin_shift;
mod resident_matches_fresh;

#[test]
fn edits_after_a_partial_document_completes_lay_out_as_a_full_recompute_does() {
    use super::lowering_fixture::{NS, Package, para, run};

    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = format!(
        concat!(
            "{}",
            r#"<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid><w:tr>"#,
            r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc>"#,
            r#"<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>{}</w:tc></w:tr></w:tbl>"#,
            "{}",
            r#"<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader"/><w:pgSz w:w="7200" w:h="5760"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>"#,
        ),
        para("00001901", &run("Body text")),
        para("00001902", &run("Plain cell")),
        para("00001903", &run("Other cell")),
        para("00001904", &run("After the table")),
    );
    let header = format!(
        "<w:hdr {NS}>{}</w:hdr>",
        para(
            "00001905",
            r#"<w:fldSimple w:instr=" NUMPAGES "><w:r><w:t>9</w:t></w:r></w:fldSimple><w:r><w:t xml:space="preserve"> pages</w:t></w:r>"#,
        )
    );
    let bytes = Package::new(&body)
        .part("header1.xml", "rIdHeader", "header", "header", &header)
        .bytes();

    for (variant, repeated, cell) in [
        ("repeated-cell", true, true),
        ("single-cell", false, true),
        ("repeated-body", true, false),
        ("single-body", false, false),
    ] {
        let client_id = 9860;
        let engine = seeded_engine(client_id, &bytes);
        let mut request = lowering_pages::region_request(&engine, &bytes, font);
        request["regions"]["sections"]
            .as_array_mut()
            .unwrap()
            .truncate(1);
        if repeated {
            repeat_final_section(&mut request);
        }
        request["cachedPageTotals"] = json!(false);
        engine.set_partial_document(true);
        let mut host =
            CommandHost::open_with(&engine, request.to_string()).seeded(client_id, bytes.clone());
        let pages = page_count(&engine);
        assert!(pages > 0);
        let headers = engine.retained_headers_footers_json().unwrap().unwrap();
        let headers: serde_json::Value = serde_json::from_str(&headers).unwrap();
        assert_eq!(
            headers["variants"][0]["fieldWidths"][0]["perPage"],
            json!(vec![0.0; pages]),
            "{variant}: partial NUMPAGES widths"
        );

        let (story, paragraph) = if cell {
            (cell_holding(&engine, "00001902"), "00001902")
        } else {
            ("body".to_owned(), "00001901")
        };
        let at = engine
            .doc()
            .paragraph_index(&story)
            .unwrap()
            .para_span(paragraph)
            .unwrap()
            .0
            + 2;
        engine.set_partial_document(false);
        assert!(
            host.command(&story, at, at, Some("x")),
            "{variant}: the command applied"
        );
        assert_eq!(page_count(&engine), pages, "{variant}: page count");
        host.assert_matches_cold(variant);
    }
}

#[test]
fn shrinking_an_earlier_section_returns_a_keep_lines_picture_to_the_first_column() {
    use equal_column_pictures::{PAGE, first_section, margins, opened, picture};
    use lowering_fixture::{Package, para, run};

    const LEAD: &str = "0000A101";
    const KEPT: &str = "0000A103";
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let fixed_lines = |id: &str, pixels: u32, keep: &str, content: &str| {
        let line = pixels * 15;
        para(
            id,
            &format!(
                r#"<w:pPr>{keep}<w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/></w:pPr>{content}"#
            ),
        )
    };
    let section = format!(
        r#"<w:sectPr><w:type w:val="continuous"/>{PAGE}{}<w:cols w:num="2" w:space="360"/></w:sectPr>"#,
        margins(360, 360),
    );
    let package = |spacer_lines: usize| {
        let body = format!(
            "{}{}{}{}{}{section}",
            fixed_lines(LEAD, 16, "", &run("Start")),
            first_section(720, 720),
            fixed_lines(
                "0000A102",
                16,
                "",
                &format!(
                    "<w:r><w:t>Column lead</w:t>{}</w:r>",
                    "<w:br/><w:t>Column lead</w:t>".repeat(spacer_lines - 1),
                ),
            ),
            fixed_lines(
                KEPT,
                16,
                "<w:keepLines/>",
                &format!("{}{}", picture(238, 75, 180), run(&"end ".repeat(24))),
            ),
            filler_paragraphs(0xA200, 24),
        );
        Package::new(&body)
            .rel("image", "image", "media/image1.png")
            .bytes()
    };
    let placement = |engine: &EngineSession| {
        let pagination = engine.pagination.borrow();
        let layout = pagination.layout.as_ref().unwrap();
        for (page_index, page) in layout.pages.iter().enumerate() {
            for fragment in &page.fragments {
                if let docx_layout::types::Fragment::Paragraph(paragraph) = fragment
                    && block_key(&paragraph.block_id) == KEPT
                {
                    let column = if paragraph
                        .horizontal_frame
                        .is_some_and(|frame| frame.column_x > frame.margin_left)
                    {
                        2
                    } else {
                        1
                    };
                    return (
                        (page_index + 1, column),
                        paragraph.height,
                        page.size.h - page.margins.bottom - paragraph.y,
                        paragraph.pm_start,
                    );
                }
            }
        }
        panic!("keep-lines picture has no fragment");
    };
    let shrink_lead = |engine: &EngineSession, replacement: &str| {
        engine
            .doc()
            .replace_range(
                &crate::EditCtx::local("", ""),
                crate::StoryRange::new(
                    "body",
                    paragraph_start(engine, LEAD),
                    paragraph_end(engine, 0),
                ),
                replacement,
            )
            .unwrap();
    };
    let layout = |engine: &EngineSession| {
        serde_json::from_str::<serde_json::Value>(&engine.retained_layout_json().unwrap()).unwrap()
    };
    let client_id = 261704;
    let candidates = [12, 10, 8, 13]
        .into_iter()
        .flat_map(|lines| (12..=70).step_by(2).map(move |words| (lines, words)));
    for (spacer_lines, words) in candidates {
        let bytes = package(spacer_lines);
        let engine = seeded_engine(client_id, &bytes);
        let mut host = opened(&engine, &bytes);
        if placement(&engine).0 != (1, 1) {
            continue;
        }

        let wide = "MMMMM ".repeat(words);
        let batch: crate::EditRequest = serde_json::from_value(json!({
            "expectVersion": engine.doc().version(),
            "history": "none",
            "steps": [{"op": "replaceText", "text": wide, "target": {
                "kind": "paragraph", "story": "body", "paraId": LEAD
            }}]
        }))
        .unwrap();
        assert!(
            engine
                .doc()
                .apply_edits(&batch, &crate::UndoSession::new())
                .unwrap()
                .unwrap()
                .applied
        );
        assert_eq!(engine.pending_relayout_trigger(), RelayoutTrigger::Bulk);

        let replica = || {
            let cold = cold_session(&engine, client_id, Some((client_id, &bytes)));
            cold.set_local_lowering(true);
            cold
        };
        let request = host.request.clone();
        let open_cold = |cold: &EngineSession| {
            cold.layout_regions_for_trigger(&request, None, RelayoutTrigger::Open)
                .unwrap();
        };
        let grown = replica();
        open_cold(&grown);
        let (column, tall, _, position) = placement(&grown);
        if column != (1, 2) {
            continue;
        }
        for narrower_words in (2..=words.min(28)).step_by(2) {
            let narrow = format!(
                "{}{}",
                "MMMMM ".repeat(words - narrower_words),
                "iiiii ".repeat(narrower_words),
            );
            assert_eq!(narrow.len(), words * "MMMMM ".len());
            let candidate = replica();
            shrink_lead(&candidate, &narrow);
            open_cold(&candidate);
            let (column, short, room, after) = placement(&candidate);
            if column != (1, 1) || short > room || tall <= room {
                continue;
            }
            assert!(position.is_some());
            assert_eq!(
                position, after,
                "shrink must preserve the picture's pm_start"
            );

            host.relayout(None);
            let (column, height, _, grown_position) = placement(&engine);
            assert_eq!((column, height, grown_position), ((1, 2), tall, position));
            shrink_lead(&engine, &narrow);
            assert_eq!(
                engine.pending_relayout_trigger(),
                RelayoutTrigger::Interactive
            );
            host.relayout(None);
            let cold = replica();
            open_cold(&cold);
            assert_eq!(placement(&cold), placement(&candidate));
            let resident = placement(&engine);
            assert_eq!(
                resident.3, position,
                "resident picture's pm_start after shrink"
            );
            assert!(
                layout(&engine) == layout(&cold),
                "retained layout after shrinking section one differs from cold open: picture at {:?}, cold {:?}",
                resident.0,
                placement(&cold).0,
            );
            return;
        }
    }
    panic!(
        "no lead length moved the tall picture to column two and left room for only the short one after shrinking"
    );
}

fn split_table_display_body(rows: u32, lead: &str, between: &str, tail: &str) -> String {
    let rows: String = (0..rows)
        .map(|row| {
            let cell = fixed_line_paragraph(
                &format!("{:08X}", 0xD100 + row),
                13,
                "",
                &run(&format!("Row {row}")),
            );
            format!(
                r#"<w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="225" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>{cell}</w:tc></w:tr>"#
            )
        })
        .collect();
    format!(
        r#"{}{}<w:tbl><w:tblPr><w:tblW w:w="3000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>{between}{}"#,
        fixed_line_paragraph("0000D001", 14, "", lead),
        fixed_line_paragraph("0000D002", 14, "", &run("Spacer")),
        fixed_line_paragraph("0000D005", 14, "<w:pageBreakBefore/>", tail),
    )
}

fn assert_split_table_display_matches_fresh(host: &CommandHost<'_>, cold: &EngineSession) {
    cold.set_local_lowering(true);
    cold.layout_regions_for_trigger(&host.request, None, RelayoutTrigger::Open)
        .unwrap();
    cold.build_display_list_frame(&host.extras, 0).unwrap();
    let placed = |engine: &EngineSession| {
        let pagination = engine.pagination.borrow();
        let pages = serde_json::to_value(&pagination.layout.as_ref().unwrap().pages).unwrap();
        let blocks = serde_json::to_value(&pagination.input.as_ref().unwrap().measured).unwrap();
        (pages, blocks)
    };
    let (pages, blocks) = placed(host.engine);
    let (fresh_pages, fresh_blocks) = placed(cold);
    assert_eq!(pages, fresh_pages, "placed pages");
    assert_eq!(blocks, fresh_blocks, "measured blocks");
    let actual = host.engine.with_display_list(Clone::clone).unwrap();
    let fresh = cold.with_display_list(Clone::clone).unwrap();
    assert_eq!(actual.pages.len(), fresh.pages.len());
    for (index, (page, fresh)) in actual.pages.iter().zip(&fresh.pages).enumerate() {
        assert_eq!(page.unbuilt, fresh.unbuilt, "page {index} build state");
        assert_eq!(page, fresh, "display page {index}");
    }
}

#[test]
fn removing_a_footnote_reservation_repaints_split_table_continuations() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let lead = format!(
        r#"{}<w:r><w:footnoteReference w:id="5"/></w:r>"#,
        run("Lead")
    );
    let tail = r#"<w:r><w:t>After</w:t></w:r><w:r><w:endnoteReference w:id="6"/></w:r>"#;
    let body = split_table_display_body(22, &lead, "", tail);
    let note = fixed_line_paragraph("0000D006", 40, "", &run("Footnote"));
    let bytes = Package::new(&body)
        .part(
            "footnotes.xml",
            "footnotes",
            "footnotes",
            "footnotes",
            &format!(
                r#"<w:footnotes {}><w:footnote w:id="5">{note}</w:footnote></w:footnotes>"#,
                lowering_fixture::namespaces(),
            ),
        )
        .bytes();
    let client = 28041;
    let engine = seeded_engine(client, &bytes);
    let mut request: serde_json::Value = serde_json::from_str(&small_page_request(font)).unwrap();
    request["notes"] = json!({"contents": [{"id": 5, "noteKind": "footnote", "height": 0}]});
    engine.consume_relayout_trigger();
    engine.set_relayout_trigger(RelayoutTrigger::Bulk);
    let mut host = CommandHost::open_with(&engine, request.to_string());
    assert_eq!(page_count(&engine), 4);
    assert!(page_one_note_reservation(&engine).is_some());
    assert!(engine.pagination.borrow().region_placements.len() >= 2);
    let before = table_fragments_by_page(&engine);
    let at = paragraph_start(&engine, "0000D001") + 4;
    {
        let _bulk = crate::batch::HostEditGuard::new(&engine.doc().host_edit_depth);
        engine
            .doc()
            .delete_range(
                &crate::EditCtx::local("", ""),
                crate::StoryRange::new("body", at, at + 1),
            )
            .unwrap();
    }
    assert_eq!(engine.pending_relayout_trigger(), RelayoutTrigger::Bulk);
    host.relayout(None);
    assert_eq!(page_count(&engine), 4);
    assert!(engine.pagination.borrow().last_incremental);
    assert!(page_one_note_reservation(&engine).is_none());
    let after = table_fragments_by_page(&engine);
    assert_ne!(before[1], after[1]);
    assert_ne!(before[2], after[2]);
    let cold = cold_session(&engine, client, Some((client, &bytes)));
    assert_split_table_display_matches_fresh(&host, &cold);
}

#[test]
fn a_windowed_edit_builds_split_table_continuations_for_the_caret() {
    use crate::reading_order::StoryText as _;
    use yrs::{Assoc, Transact};

    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = split_table_display_body(22, &run("Lead"), "", &run("After"));
    let bytes = Package::new(&body).bytes();
    let client = 28042;
    let engine = seeded_engine(client, &bytes);
    let window = |engine: &EngineSession| {
        engine.set_display_window(Some(0..1));
        engine.set_display_retain_built_pages(false);
        engine.set_windowed_incremental_builds(true);
    };
    let unbuilt = |engine: &EngineSession| {
        engine
            .with_display_list(|list| {
                list.pages
                    .iter()
                    .map(|page| page.unbuilt)
                    .collect::<Vec<_>>()
            })
            .unwrap()
    };
    window(&engine);
    let mut host = CommandHost::open(&engine, font);
    assert_eq!(unbuilt(&engine), [false, true, true, true]);
    let story = cell_holding(&engine, "0000D100");
    let head = {
        let txn = engine.doc().yrs_doc().transact();
        crate::story_ref(&txn, &story)
            .unwrap()
            .sticky_index(&txn, 2, Assoc::After)
            .unwrap()
    };
    engine.set_resident_caret_head(Some((story.clone(), head.clone())));
    host.insert(paragraph_start(&engine, "0000D001") + 2, "x");
    assert!(engine.pagination.borrow().last_incremental);
    let cold = cold_session(&engine, client, Some((client, &bytes)));
    window(&cold);
    cold.set_resident_caret_head(Some((story, head)));
    assert_split_table_display_matches_fresh(&host, &cold);
    assert_eq!(unbuilt(&engine), [false, false, false, true]);
}

#[test]
fn a_windowed_split_table_page_refreshes_both_ends_of_its_unbuilt_span() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let hidden = para(
        "0000D003",
        r#"<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden</w:t></w:r>"#,
    );
    let next = fixed_line_paragraph("0000D004", 14, "", &run("Visible"));
    let body =
        split_table_display_body(13, &run("Lead"), &format!("{hidden}{next}"), &run("After"));
    let bytes = Package::new(&body).bytes();
    let client = 28043;
    let engine = seeded_engine(client, &bytes);
    let window = |engine: &EngineSession| {
        engine.set_display_window(Some(0..1));
        engine.set_display_retain_built_pages(false);
        engine.set_windowed_incremental_builds(true);
    };
    let span = |engine: &EngineSession| {
        engine
            .with_display_list(|list| {
                assert_eq!(list.pages.len(), 3);
                assert!(list.pages[1].unbuilt);
                list.pages[1].position_span.unwrap()
            })
            .unwrap()
    };
    window(&engine);
    engine.consume_relayout_trigger();
    engine.set_relayout_trigger(RelayoutTrigger::Bulk);
    let mut host = CommandHost::open(&engine, font);
    let [start, end] = span(&engine);
    let edits = vec![
        crate::RawOp::Insert {
            index: paragraph_start(&engine, "0000D003") + 2,
            text: "abcdefghij".to_owned(),
            attrs: Attrs::from([("hidden".into(), Any::Bool(true))]),
        },
        crate::RawOp::Insert {
            index: paragraph_start(&engine, "0000D001") + 2,
            text: "x".to_owned(),
            attrs: Attrs::new(),
        },
    ];
    {
        let _bulk = crate::batch::HostEditGuard::new(&engine.doc().host_edit_depth);
        engine
            .doc()
            .apply_raw_ops("body", edits, &crate::EditCtx::local("", ""))
            .unwrap();
    }
    assert_eq!(engine.pending_relayout_trigger(), RelayoutTrigger::Bulk);
    host.relayout(None);
    assert!(engine.pagination.borrow().last_incremental);
    let cold = cold_session(&engine, client, Some((client, &bytes)));
    window(&cold);
    assert_split_table_display_matches_fresh(&host, &cold);
    assert_eq!(span(&engine), [start + 1, end + 11]);
}

#[test]
fn setting_a_window_after_split_table_display_reuse_demotes_trailing_pages() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let body = split_table_display_body(22, &run("Lead"), "", &run("After"));
    let bytes = Package::new(&body).bytes();
    let client = 28044;
    let engine = seeded_engine(client, &bytes);
    engine.consume_relayout_trigger();
    engine.set_relayout_trigger(RelayoutTrigger::Bulk);
    let host = CommandHost::open(&engine, font);
    let at = paragraph_start(&engine, "0000D001") + 2;
    {
        let _bulk = crate::batch::HostEditGuard::new(&engine.doc().host_edit_depth);
        engine
            .doc()
            .insert_text(
                &crate::EditCtx::local("", ""),
                crate::Position::new("body", at),
                "x",
                crate::FormatPolicy::Inherit,
            )
            .unwrap();
    }
    engine
        .layout_document_with_regions_after_edit(&host.request, None)
        .unwrap();
    {
        let pagination = engine.pagination.borrow();
        assert!(pagination.last_incremental);
        assert!(pagination.display_reuse_pending);
        assert!(!pagination.display_full_rebuild);
        assert!(!pagination.pending_display_pages().any(|page| page == 1));
    }
    let window = |engine: &EngineSession| {
        engine.set_display_window(Some(0..1));
        engine.set_display_retain_built_pages(false);
        engine.set_windowed_incremental_builds(true);
    };
    window(&engine);
    let epoch = engine.display.borrow().binary_frame_epoch;
    engine
        .build_display_list_frame(&host.extras, epoch)
        .unwrap();
    let cold = cold_session(&engine, client, Some((client, &bytes)));
    window(&cold);
    assert_split_table_display_matches_fresh(&host, &cold);
}
