#![cfg(feature = "raster")]

use betteroffice_agents::docx::{Anchor, LabelLevel, ProposeRequest};
use betteroffice_agents::{
    ChangeView, DocxAgentDocument, GrepOptions, Rect, RenderAround, RenderChange, RenderLabeled,
    RenderedArea, open_docx,
};
use serde_json::{Value, json};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
const REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";

fn open() -> DocxAgentDocument {
    let lines = ["First line", "Second line", "Third line"];
    let lines = lines.iter().enumerate().map(|(index, text)| {
        format!(r#"<w:p w14:paraId="1A00000{index}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
    });
    open_body(&lines.collect::<String>())
}

/// Paragraphs that have no stored id, the last one in a table cell.
fn open_without_ids() -> DocxAgentDocument {
    let [first, second, third, cell] = ["First", "Second line", "Third of the lines", "In a cell"]
        .map(|text| format!("<w:p><w:r><w:t>{text}</w:t></w:r></w:p>"));
    open_body(&format!(
        r#"{first}{second}{third}<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>{cell}</w:tc></w:tr></w:tbl><w:p/>"#
    ))
}

fn open_body(body: &str) -> DocxAgentDocument {
    let parts = [
        (
            "[Content_Types].xml",
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            format!(r#"<Relationships xmlns="{REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#),
        ),
        (
            "word/document.xml",
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body>{body}<w:sectPr><w:pgSz w:w="6000" w:h="4000"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/></w:sectPr></w:body></w:document>"#),
        ),
    ];
    let parts: Vec<_> = parts
        .into_iter()
        .map(|(path, xml)| (path.to_owned(), xml.into_bytes()))
        .collect();
    open_docx(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap()
}

fn target(index: usize) -> Value {
    json!({ "kind": "paragraph", "story": "body", "paraId": format!("1A00000{index}") })
}

fn paragraph(index: usize) -> Anchor {
    serde_json::from_value(target(index)).unwrap()
}

fn propose(document: &mut DocxAgentDocument, edits: Value) -> String {
    let request: ProposeRequest =
        serde_json::from_value(json!({ "author": "Agent", "edits": edits })).unwrap();
    document.propose(request).unwrap().id
}

fn replace(index: usize, text: &str) -> Value {
    json!([{ "op": "replaceText", "target": target(index), "text": text }])
}

fn change(proposal: &str, anchor: Anchor, view: ChangeView) -> RenderChange<RenderAround<Anchor>> {
    RenderChange {
        proposal: proposal.to_owned(),
        around: RenderAround::new(anchor),
        view,
    }
}

fn decode(bytes: &[u8]) -> (usize, usize, Vec<u8>) {
    let mut reader = png::Decoder::new(std::io::Cursor::new(bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    (info.width as usize, info.height as usize, pixels)
}

fn cut(image: &[u8], x: usize, y: usize, width: usize, height: usize) -> Vec<u8> {
    let (full, _, pixels) = decode(image);
    (y..y + height)
        .flat_map(|line| &pixels[(line * full + x) * 4..(line * full + x + width) * 4])
        .copied()
        .collect()
}

fn assert_is_cut_from(area: &RenderedArea, page: &[u8]) {
    let Rect { x, y, .. } = area.bounds;
    let (width, height, pixels) = decode(&area.png);
    assert_eq!((width as u32, height as u32), (area.width, area.height));
    assert_eq!(pixels, cut(page, x as usize, y as usize, width, height));
}

fn assert_holds(changed: &[Rect], anchor: &[Rect]) {
    let ([place], [line]) = (changed, anchor) else {
        panic!("one place and one line, not {changed:?} and {anchor:?}")
    };
    assert!(place.x <= line.x && place.x + place.width >= line.x + line.width);
    assert!((place.y - line.y).abs() <= 1.0 && (place.height - line.height).abs() <= 2.0);
}

#[test]
fn both_states_are_cut_from_the_same_part_of_the_page() {
    let mut document = open();
    let file = document.export(None).unwrap();
    let id = propose(&mut document, replace(1, "Second line, now longer"));
    let request = change(&id, paragraph(1), ChangeView::SideBySide);
    let shown = document.render_change(&request).unwrap();
    let [shown] = &shown[..] else {
        panic!("one page")
    };
    let (before, after) = (
        shown.before.as_ref().unwrap(),
        shown.after.as_ref().unwrap(),
    );
    assert_eq!(before.area.bounds, after.area.bounds);
    assert_is_cut_from(&before.area, &document.render(1, None).unwrap().png);
    assert_is_cut_from(&after.area, &document.render(1, Some(&id)).unwrap().png);

    let [x, y] = before.origin.unwrap().map(|at| at as usize);
    let (width, height) = (before.area.width as usize, before.area.height as usize);
    assert_eq!(
        cut(&shown.png, x, y, width, height),
        decode(&before.area.png).2
    );
    assert!(after.origin.unwrap()[0] as usize >= x + width);
    let [changed] = &shown.changed[..] else {
        panic!("one changed place, not {:?}", shown.changed)
    };
    let old_end = before.area.anchor_bounds[0].x + before.area.anchor_bounds[0].width;
    assert!((changed.x - old_end).abs() <= 8.0);

    assert_eq!(document.export(None).unwrap(), file);
    document.accept(&id, &Default::default()).unwrap();
    assert_is_cut_from(&after.area, &document.render(1, None).unwrap().png);
}

#[test]
fn an_inserted_or_deleted_paragraph_is_in_one_state_only() {
    let mut document = open();
    let edits = json!([{
        "op": "insertParagraphs", "target": { "story": "body", "paraId": "1A000001" },
        "at": "end", "paragraphs": [{ "text": "New line" }]
    }]);
    let request: ProposeRequest =
        serde_json::from_value(json!({ "author": "Agent", "edits": edits })).unwrap();
    let proposal = document.propose(request).unwrap();
    let anchor = json!({
        "kind": "paragraph", "story": "body", "paraId": proposal.changes[0].reference
    });
    let anchor: Anchor = serde_json::from_value(anchor).unwrap();
    let request = change(&proposal.id, anchor.clone(), ChangeView::Stacked);
    let shown = &document.render_change(&request).unwrap()[0];
    assert!(shown.before.is_none());
    let area = &shown.after.as_ref().unwrap().area;
    assert_holds(&shown.changed, &area.anchor_bounds);
    let error = document
        .render_around(&RenderAround::new(anchor))
        .unwrap_err();
    assert_eq!(error.code, "UNKNOWN_REF");

    let id = propose(&mut document, delete("1A000001"));
    let request = change(&id, paragraph(1), ChangeView::Highlight);
    let shown = &document.render_change(&request).unwrap()[0];
    let before = shown.before.as_ref().unwrap();
    assert!(shown.after.is_none());
    assert_eq!(before.origin, Some([0, 0]));
    assert_holds(&shown.changed, &before.area.anchor_bounds);
    assert_ne!(shown.png, before.area.png);
}

#[test]
fn a_paragraph_pushed_to_the_next_page_is_shown_where_it_is() {
    let mut document = open();
    let long = "Many words that need a line of their own. ".repeat(20);
    let id = propose(&mut document, replace(0, &long));
    let mut request = change(&id, paragraph(2), ChangeView::SideBySide);
    request.around.max_width = Some(20);
    let shown = document.render_change(&request).unwrap();
    assert_eq!(shown.len(), 1);
    let (before, after) = (
        &shown[0].before.as_ref().unwrap().area,
        &shown[0].after.as_ref().unwrap().area,
    );
    assert_eq!(before.page, 1);
    assert!(after.page > 1 && after.page_count > before.page_count);
    assert_eq!(before.scale, after.scale);
    assert!(before.width <= 20 && after.width <= 20);
}

fn word(paragraph: &str, [start, end]: [u32; 2]) -> Anchor {
    let range = json!({
        "kind": "range", "story": "body",
        "start": { "paraId": paragraph, "offset": start },
        "end": { "paraId": paragraph, "offset": end },
        "view": "accepted"
    });
    serde_json::from_value(range).unwrap()
}

fn find(document: &DocxAgentDocument, text: &str) -> Anchor {
    let options = GrepOptions {
        query: text.into(),
        ..Default::default()
    };
    document.grep(&options).unwrap().matches.remove(0).anchor
}

fn delete(paragraph: &str) -> Value {
    json!([{
        "op": "deleteParagraphs", "story": "body",
        "firstParaId": paragraph, "lastParaId": paragraph
    }])
}

#[test]
fn paragraphs_without_stored_ids_keep_their_names_through_a_deletion() {
    let mut document = open_without_ids();
    let texts = ["First", "Second line", "Third of the lines", "In a cell"];
    let anchors = texts.map(|text| find(&document, text));
    let places = |document: &DocxAgentDocument| {
        anchors
            .each_ref()
            .map(|anchor| document.locate(anchor).map(|found| found[0].bounds))
    };
    let old = places(&document).map(Result::unwrap);
    let id = propose(&mut document, delete("body:p0"));
    let place = |line: usize| {
        let request = change(&id, anchors[line].clone(), ChangeView::SideBySide);
        let shown = document.render_change(&request).unwrap().remove(0);
        [shown.before, shown.after].map(|state| Some(state?.area.anchor_bounds[0]))
    };
    assert_eq!(place(0), [Some(old[0]), None]);
    let is_up = |new: Rect, line: usize| {
        let moved = (old[line].y - new.y) - (old[1].y - old[0].y);
        moved.abs() < 0.01 && (new.width - old[line].width).abs() < 0.01
    };
    for line in [1, 2, 3] {
        let [before, after] = place(line);
        assert_eq!(before, Some(old[line]));
        assert!(is_up(after.unwrap(), line), "{line}");
    }

    document.accept(&id, &Default::default()).unwrap();
    let [first, second, third, cell] = places(&document);
    assert_eq!(first.unwrap_err().code, "UNKNOWN_REF");
    let [second, third, cell] = [second, third, cell].map(Result::unwrap);
    assert!(is_up(second, 1) && is_up(third, 2) && is_up(cell, 3));

    let labeled = document
        .render_labeled(&RenderLabeled::<LabelLevel>::new(1))
        .unwrap();
    let read = |anchor: &Anchor| {
        let Anchor::Paragraph(target) = anchor else {
            panic!("a paragraph")
        };
        document.read(&target.para_id, &Default::default()).unwrap()
    };
    let named: Vec<_> = labeled
        .regions
        .iter()
        .map(|region| read(&region.anchor).window.text)
        .collect();
    assert_eq!(named[..3], texts[1..]);
    let hit = document.hit_test(1, third.x + 2.0, third.y + third.height / 2.0);
    let Some(Anchor::Range(range)) = hit.unwrap() else {
        panic!("a word")
    };
    assert_eq!(range.start.para_id, "body:p2");
}

#[test]
fn a_word_is_followed_through_a_change_before_it() {
    let mut document = open();
    let id = propose(&mut document, replace(1, "The second line"));
    let shown = document
        .render_change(&change(
            &id,
            word("1A000001", [7, 11]),
            ChangeView::SideBySide,
        ))
        .unwrap()
        .remove(0);
    let after = shown.after.unwrap().area.anchor_bounds[0];
    document.accept(&id, &Default::default()).unwrap();
    let line = document.locate(&word("1A000001", [11, 15])).unwrap();
    assert_eq!(line[0].bounds, after);
}

#[test]
fn a_deleted_word_is_not_mistaken_for_its_twin() {
    let mut document = open();
    let twice = propose(&mut document, replace(1, "cat cat"));
    document.accept(&twice, &Default::default()).unwrap();
    let id = propose(&mut document, replace(1, "cat"));
    let shown = document
        .render_change(&change(
            &id,
            word("1A000001", [0, 3]),
            ChangeView::SideBySide,
        ))
        .unwrap()
        .remove(0);
    assert!(!shown.changed.is_empty());
}

#[test]
fn a_word_with_a_new_twin_shows_its_paragraph() {
    let mut document = open();
    let id = propose(&mut document, replace(1, "Last line line"));
    let show = |anchor| {
        let request = change(&id, anchor, ChangeView::SideBySide);
        let shown = document.render_change(&request).unwrap().remove(0);
        [shown.before, shown.after].map(|state| state.unwrap().area.anchor_bounds)
    };
    let whole = word("1A000001", [0, 11]);
    let before = document.locate(&whole).unwrap()[0].rects.clone();
    let shown = show(word("1A000001", [7, 11]));
    assert_eq!(shown[0], before);
    assert_eq!(shown, show(whole));
}

#[test]
fn a_range_that_lost_an_end_is_only_before() {
    let mut document = open();
    let id = propose(&mut document, delete("1A000001"));
    let across = json!({
        "kind": "range", "story": "body",
        "start": { "paraId": "1A000001", "offset": 0 },
        "end": { "paraId": "1A000002", "offset": 0 },
        "view": "accepted"
    });
    let across = serde_json::from_value(across).unwrap();
    let request = change(&id, across, ChangeView::SideBySide);
    let shown = document.render_change(&request).unwrap();
    assert!(shown.iter().all(|page| page.after.is_none()));
}

#[test]
fn a_range_the_change_cuts_off_shows_its_paragraph() {
    let mut document = open();
    let id = propose(&mut document, replace(1, "Two"));
    let anchor = word("1A000001", [7, 11]);
    let shown = document
        .render_change(&change(&id, anchor, ChangeView::Highlight))
        .unwrap();
    let after = shown[0].after.as_ref().unwrap();
    assert_eq!(after.origin, Some([0, 0]));
    assert!(!after.area.anchor_bounds.is_empty() && !shown[0].changed.is_empty());
    assert_ne!(shown[0].png, after.area.png);
}

#[test]
fn refusals_name_what_is_wrong() {
    let mut document = open();
    let id = propose(&mut document, replace(1, "Two"));
    let code = |document: &DocxAgentDocument, request: &RenderChange<_>| {
        document.render_change(request).unwrap_err().code
    };
    let mut request = change(&id, paragraph(7), ChangeView::SideBySide);
    assert_eq!(code(&document, &request), "UNKNOWN_REF");
    request.around = RenderAround::new(paragraph(1));
    request.around.scale = 0.0;
    assert_eq!(code(&document, &request), "INVALID_SCALE");
    request.around.scale = 1.0;
    let other = propose(&mut document, replace(1, "Deux"));
    document.accept(&other, &Default::default()).unwrap();
    assert_eq!(code(&document, &request), "STALE_TARGET");
    request.proposal = "proposal9".into();
    assert_eq!(code(&document, &request), "UNKNOWN_PROPOSAL");
}
