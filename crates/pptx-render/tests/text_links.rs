#[allow(dead_code)]
#[path = "../../pptx-parse/tests/support/header_footer.rs"]
mod support;

use pptx_edit::{DeckSession, EditCtx, TableInsertPosition, TextStyle, TextStylePatch};
use pptx_render::{Primitive, SlideRenderer, TextLink, TextLinkTarget, TextParagraph};
use yrs::types::Attrs;
use yrs::{Any, Map, ReadTxn, Text, TextRef, Transact};

const FONT: &[u8] = include_bytes!("../../ooxml-text/tests/fonts/LiberationSans-Regular.ttf");
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

fn run(text: &str, attributes: &str) -> String {
    format!(r#"<a:r><a:rPr><a:hlinkClick {attributes}/></a:rPr><a:t>{text}</a:t></a:r>"#)
}

fn shape(paragraphs: &str) -> String {
    support::placeholder(2, "body", paragraphs, false).replace(
        "<p:spPr/>",
        r#"<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="4000000"/></a:xfrm></p:spPr>"#,
    )
}

fn relationship(id: &str, kind: &str, target: &str, external: bool) -> String {
    let mode = if external {
        r#" TargetMode="External""#
    } else {
        ""
    };
    format!(r#"<Relationship Id="{id}" Type="{REL}/{kind}" Target="{target}"{mode}/>"#)
}

fn bytes(paragraphs: &str, relationships: &str) -> Vec<u8> {
    let shape = shape(paragraphs);
    let bytes = support::deck(
        &[(&shape, false), ("", false), ("", false)],
        "",
        "",
        "",
        Some(12),
    );
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    let (_, xml) = parts
        .iter_mut()
        .find(|(path, _)| path == "ppt/slides/_rels/slide1.xml.rels")
        .unwrap();
    *xml = String::from_utf8(xml.clone())
        .unwrap()
        .replace(
            "</Relationships>",
            &format!("{relationships}</Relationships>"),
        )
        .into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn open(paragraphs: &str, relationships: &str) -> DeckSession {
    DeckSession::open(&bytes(paragraphs, relationships), 846).unwrap()
}

fn rendered_at(session: &DeckSession, index: usize) -> Vec<TextParagraph> {
    fn paragraphs(primitive: Primitive) -> Vec<TextParagraph> {
        match primitive {
            Primitive::TextBox { paragraphs, .. } => paragraphs,
            Primitive::Table { primitives, .. } => {
                primitives.into_iter().flat_map(paragraphs).collect()
            }
            _ => Vec::new(),
        }
    }
    let mut renderer = SlideRenderer::new();
    renderer.register_font("Arial", false, false, FONT).unwrap();
    let snapshot = session.snapshot().unwrap();
    let marks = session.slide_links(&snapshot.slides[index]).unwrap();
    let full = renderer
        .layout_slide_with_links(session.package(), &snapshot, index, &marks)
        .unwrap();
    let scoped = renderer
        .layout_scoped_slide_with_links(
            session.package(),
            &session.slide_scope(index).unwrap(),
            &marks,
        )
        .unwrap();
    assert_eq!(full.display_list, scoped.display_list);
    full.display_list
        .primitives
        .into_iter()
        .flat_map(paragraphs)
        .collect()
}

fn rendered(session: &DeckSession) -> TextParagraph {
    rendered_at(session, 0).remove(0)
}

fn url(href: &str) -> TextLinkTarget {
    TextLinkTarget::Url {
        href: href.to_owned(),
    }
}

#[test]
fn adjacent_ids_for_one_address_have_a_plain_boundary() {
    let href = "https://example.test";
    let session = open(
        &format!(
            "<a:p>{}{}</a:p>",
            run("a", r#"r:id="first""#),
            run("b", r#"r:id="second""#),
        ),
        &(relationship("first", "hyperlink", href, true)
            + &relationship("second", "hyperlink", href, true)),
    );
    assert_eq!(rendered(&session).links, [link(0, 2, url(href))]);
    session
        .insert_text(
            &EditCtx::local("test"),
            &story_id(&session),
            1,
            "😀",
            &TextStyle::default(),
        )
        .unwrap();
    let paragraph = rendered(&session);
    assert_eq!(
        paragraph.links,
        [link(0, 1, url(href)), link(3, 4, url(href))]
    );
    assert!(
        !paragraph
            .runs
            .iter()
            .find(|r| r.text == "😀")
            .unwrap()
            .underline
    );
    let saved = DeckSession::open(&session.save().unwrap(), 942).unwrap();
    assert_eq!(rendered(&saved).links, [link(0, 4, url(href))]);
}

fn link(start: u32, end: u32, target: TextLinkTarget) -> TextLink {
    TextLink { start, end, target }
}

#[test]
fn external_relationship_targets_are_emitted_raw() {
    for href in ["https://example.test/docs", "javascript:alert(1)"] {
        let session = open(
            &format!("<a:p>{}</a:p>", run("Read more", r#"r:id="link""#)),
            &relationship("link", "hyperlink", href, true),
        );
        assert!(session.slide_scope(0).unwrap().slide_part_paths.is_empty());
        assert_eq!(rendered(&session).links, [link(0, 9, url(href))]);
    }
}

#[test]
fn internal_slide_relationships_and_slide_jump_actions_resolve_to_deck_indices() {
    for (kind, action) in [
        ("slide", ""),
        ("slide", r#"action="ppaction://hlinksldjump""#),
        ("hyperlink", r#"action="ppaction://hlinksldjump""#),
    ] {
        let session = open(
            &format!(
                "<a:p>{}</a:p>",
                run("Third slide", &format!(r#"r:id="link" {action}"#))
            ),
            &relationship("link", kind, "slide3.xml", false),
        );
        assert_eq!(
            rendered(&session).links,
            [link(0, 11, TextLinkTarget::Slide { index: 2 })]
        );
    }
}

#[test]
fn show_jumps_have_named_navigation_targets() {
    for (action, jump) in [
        ("nextslide", "next"),
        ("previousslide", "previous"),
        ("firstslide", "first"),
        ("lastslide", "last"),
    ] {
        let session = open(
            &format!(
                "<a:p>{}</a:p>",
                run(
                    "Go",
                    &format!(r#"action="ppaction://hlinkshowjump?jump={action}""#)
                )
            ),
            "",
        );
        assert!(session.slide_scope(0).unwrap().slide_part_paths.is_empty());
        let target = TextLinkTarget::Jump {
            jump: jump.to_owned(),
        };
        let expected = [link(0, 2, target)];
        assert_eq!(rendered(&session).links, expected);
        let id = &session.slide_ids().unwrap()[0];
        session
            .duplicate_slide(&EditCtx::local("test"), id, 0)
            .unwrap();
        assert!(session.slide_scope(0).unwrap().slide_part_paths.is_empty());
        assert_links_after_save(&session, &expected);
    }
}

#[test]
fn unresolved_unsupported_and_empty_targets_do_not_become_links() {
    let relationships = [
        relationship("notes", "hyperlink", "../media/image1.png", false),
        relationship("missing", "slide", "slide99.xml", false),
        relationship("empty", "hyperlink", "", true),
        relationship("url", "hyperlink", "https://example.test", true),
    ]
    .concat();
    for attributes in [
        r#"r:id="absent""#,
        r#"r:id="""#,
        r#"r:id="notes""#,
        r#"r:id="missing""#,
        r#"r:id="empty""#,
        r#"r:id="url" action="ppaction://hlinkfile""#,
        r#"action="ppaction://hlinkshowjump?jump=endshow""#,
        "",
    ] {
        let paragraph = rendered(&open(
            &format!("<a:p>{}</a:p>", run("Plain", attributes)),
            &relationships,
        ));
        assert!(paragraph.links.is_empty());
        let json = serde_json::to_value(&paragraph).unwrap();
        assert!(json.get("links").is_none());
        assert!(
            serde_json::from_value::<TextParagraph>(json)
                .unwrap()
                .links
                .is_empty()
        );
    }
}

#[test]
fn utf16_offsets_and_adjacent_equal_targets_survive_coalesced_runs() {
    let session = open(
        &format!(
            r#"<a:p><a:r><a:t>A😀 </a:t></a:r>{}{}<a:r><a:t> end</a:t></a:r></a:p>"#,
            run("Read ", r#"r:id="link""#),
            run("more😀", r#"r:id="alias""#)
        ),
        &[
            relationship("link", "hyperlink", "https://example.test", true),
            relationship("alias", "hyperlink", "https://example.test", true),
        ]
        .concat(),
    );
    assert_eq!(
        rendered(&session).links,
        [link(4, 15, url("https://example.test"))]
    );
}

#[test]
fn changed_paragraphs_shift_live_links() {
    let session = open(
        &format!("<a:p>{}</a:p>", run("Read more", r#"r:id="link""#)),
        &relationship("link", "hyperlink", "https://example.test", true),
    );
    let story = session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone();
    session
        .insert_text(
            &EditCtx::local("test"),
            &story,
            0,
            "New ",
            &TextStyle::default(),
        )
        .unwrap();
    assert!(session.slide_scope(0).unwrap().slide_part_paths.is_empty());
    assert_eq!(
        rendered(&session).links,
        [link(4, 13, url("https://example.test"))]
    );
}

#[test]
fn slide_number_fields_use_the_rendered_number_length() {
    for cached in ["9", ""] {
        let paragraph = format!(
            r#"<a:p><a:fld id="{{00000000-0000-0000-0000-000000000001}}" type="slidenum"><a:rPr><a:hlinkClick r:id="link"/></a:rPr><a:t>{cached}</a:t></a:fld>{}</a:p>"#,
            run(" more", r#"r:id="link""#)
        );
        assert_eq!(
            rendered(&open(
                &paragraph,
                &relationship("link", "hyperlink", "https://example.test", true)
            ))
            .links,
            [link(0, 7, url("https://example.test"))]
        );
    }
}

#[test]
fn slide_targets_follow_live_deck_order() {
    let session = open(
        &format!("<a:p>{}</a:p>", run("Third", r#"r:id="link""#)),
        &relationship("link", "slide", "slide3.xml", false),
    );
    let id = session.snapshot().unwrap().slides[2].id.clone();
    session.move_slide(&EditCtx::local("test"), &id, 0).unwrap();
    assert_eq!(
        rendered_at(&session, 1)[0].links,
        [link(0, 5, TextLinkTarget::Slide { index: 0 })]
    );
}

fn assert_links_after_save(session: &DeckSession, expected: &[TextLink]) {
    let saved = DeckSession::open(&session.save().unwrap(), 947).unwrap();
    assert_eq!(rendered(&saved).links, expected);
    assert_eq!(rendered(session).links, expected);
}

#[test]
fn slide_link_skips_copies_on_either_side_of_the_original() {
    let session = open(
        &format!("<a:p>{}</a:p>", run("Go", r#"r:id="link""#)),
        &relationship("link", "slide", "slide3.xml", false),
    );
    let peer = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 948).unwrap();
    let ctx = EditCtx::local("test");
    let id = &session.slide_ids().unwrap()[2];
    session.duplicate_slide(&ctx, id, 3).unwrap();
    session.duplicate_slide(&ctx, id, 1).unwrap();
    let expected = [link(0, 2, TextLinkTarget::Slide { index: 3 })];
    assert_links_after_save(&session, &expected);
    peer.apply_update_v1(&session.encode_state_as_update_v1())
        .unwrap();
    assert_eq!(rendered(&peer).links, expected);
}

#[test]
fn slide_link_follows_the_first_copy_once_the_original_is_deleted() {
    let session = open(
        &format!("<a:p>{}</a:p>", run("Go", r#"r:id="link""#)),
        &relationship("link", "slide", "slide3.xml", false),
    );
    let ctx = EditCtx::local("test");
    let id = &session.slide_ids().unwrap()[2];
    let copy = session.duplicate_slide(&ctx, id, 1).unwrap().slide_id;
    session.duplicate_slide(&ctx, id, 2).unwrap();
    session.delete_slide(&ctx, id).unwrap();
    let to = |index| [link(0, 2, TextLinkTarget::Slide { index })];
    assert_eq!(rendered(&session).links, to(1));
    session.move_slide(&ctx, &copy, 3).unwrap();
    assert_eq!(rendered(&session).links, to(1));
}

#[test]
fn copied_self_link_still_points_to_the_original() {
    let session = open(
        &format!(
            "<a:p>{}</a:p>",
            run("Go", r#"r:id="link" action="ppaction://hlinksldjump""#)
        ),
        &relationship("link", "slide", "slide1.xml", false),
    );
    let id = &session.slide_ids().unwrap()[0];
    session
        .duplicate_slide(&EditCtx::local("test"), id, 0)
        .unwrap();
    let expected = [link(0, 2, TextLinkTarget::Slide { index: 1 })];
    assert_links_after_save(&session, &expected);
}

#[test]
fn inherited_links_use_the_layout_or_master_relationships() {
    let parent = shape(&format!(
        "<a:p>{}</a:p>",
        run("Inherited", r#"r:id="link""#)
    ))
    .replace(r#"<p:ph type="body"/>"#, "");
    let source = support::deck(&[("", false)], "", "", &parent, None);
    let mut parts = ooxml_opc::unzip_parts(&source).unwrap();
    for (path, xml) in &mut parts {
        let href = if path == "ppt/slideLayouts/_rels/slideLayout1.xml.rels" {
            "https://example.test/layout"
        } else if path == "ppt/slideMasters/_rels/slideMaster1.xml.rels" {
            "https://example.test/master"
        } else {
            continue;
        };
        *xml = String::from_utf8(xml.clone())
            .unwrap()
            .replace(
                "</Relationships>",
                &format!(
                    "{}</Relationships>",
                    relationship("link", "hyperlink", href, true)
                ),
            )
            .into_bytes();
    }
    let session = DeckSession::open(&ooxml_opc::rezip_parts(&parts).unwrap(), 847).unwrap();
    let paragraphs = rendered_at(&session, 0);
    assert_eq!(
        paragraphs
            .iter()
            .flat_map(|paragraph| paragraph.links.clone())
            .collect::<Vec<_>>(),
        [
            link(0, 9, url("https://example.test/master")),
            link(0, 9, url("https://example.test/layout"))
        ]
    );
}

#[test]
fn unchanged_hyperlink_actions_round_trip_without_part_changes() {
    let source = bytes(
        &format!(
            "<a:p>{}</a:p>",
            run("Go", r#"r:id="link" action="ppaction://hlinksldjump""#)
        ),
        &relationship("link", "slide", "slide3.xml", false),
    );
    let session = DeckSession::open(&source, 848).unwrap();
    let original: std::collections::BTreeMap<_, _> = ooxml_opc::unzip_parts(&source)
        .unwrap()
        .into_iter()
        .collect();
    let saved: std::collections::BTreeMap<_, _> = ooxml_opc::unzip_parts(&session.save().unwrap())
        .unwrap()
        .into_iter()
        .collect();
    assert_eq!(original, saved);
}

fn paragraph_text(paragraphs: &[TextParagraph]) -> String {
    paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.runs)
        .map(|run| run.text.as_str())
        .collect()
}

fn href_bytes(paragraphs: &[TextParagraph]) -> usize {
    paragraphs
        .iter()
        .flat_map(|paragraph| &paragraph.links)
        .map(|link| match &link.target {
            TextLinkTarget::Url { href } => href.len(),
            _ => 0,
        })
        .sum()
}

#[test]
fn long_https_paths_and_query_strings_remain_links() {
    let href = format!(
        "https://example.test/shared/{}report.pdf?trackingToken={}",
        "project-reports/".repeat(80),
        "AbCdEf0123456789".repeat(150),
    );
    assert!((3_000..4_000).contains(&href.encode_utf16().count()));
    let session = open(
        &format!("<a:p>{}</a:p>", run("Open report", r#"r:id="link""#)),
        &relationship("link", "hyperlink", &href, true),
    );
    let paragraph = rendered(&session);
    assert_eq!(paragraph.links, [link(0, 11, url(&href))]);
    assert_eq!(paragraph_text(&[paragraph]), "Open report");
}

#[test]
fn oversized_external_hrefs_keep_their_text_without_link_metadata() {
    let prefix = "https://example.test/";
    let over_limit = format!("{prefix}{}", "x".repeat(8_193 - prefix.len()));
    assert_eq!(over_limit.encode_utf16().count(), 8_193);
    for href in [over_limit, format!("{prefix}{}", "😀".repeat(4_096))] {
        assert!(href.encode_utf16().count() > 8_192);
        let session = open(
            &format!("<a:p>{}</a:p>", run("Read more", r#"r:id="link""#)),
            &relationship("link", "hyperlink", &href, true),
        );
        let paragraph = rendered(&session);
        assert!(paragraph.links.is_empty());
        assert_eq!(paragraph_text(&[paragraph]), "Read more");
    }
}

#[test]
fn distinct_links_are_kept_across_paragraphs() {
    let relationships = (0..6)
        .map(|index| {
            relationship(
                &format!("link{index}"),
                "hyperlink",
                &format!("https://example.test/{index}"),
                true,
            )
        })
        .collect::<String>();
    let runs = (0..6)
        .map(|index| run("x", &format!(r#"r:id="link{index}""#)))
        .collect::<Vec<_>>();
    let paragraphs = format!(
        "<a:p>{}</a:p><a:p>{}</a:p>",
        runs[..3].concat(),
        runs[3..].concat(),
    );
    let session = open(&paragraphs, &relationships);
    let paragraphs = rendered_at(&session, 0);
    assert_eq!(paragraph_text(&paragraphs), "x".repeat(6));
    assert_eq!(paragraphs[0].links.len(), 3);
    assert_eq!(paragraphs[1].links.len(), 3);
    assert_eq!(paragraphs[1].links.last().unwrap().end, 3);
    assert_eq!(
        paragraphs[1].links.last().unwrap().target,
        url("https://example.test/5")
    );
}

#[test]
fn href_bytes_are_budgeted_per_slide_and_later_spans_are_omitted() {
    let prefix = "https://example.test/";
    let href_a = format!("{prefix}{}a", "é".repeat(8_192 - prefix.len() - 1));
    let href_b = format!("{prefix}{}b", "é".repeat(8_192 - prefix.len() - 1));
    assert_eq!(href_a.encode_utf16().count(), 8_192);
    assert_eq!(href_a.len(), href_b.len());
    let runs = (0..256)
        .map(|index| {
            run(
                "x",
                if index % 2 == 0 {
                    r#"r:id="a""#
                } else {
                    r#"r:id="b""#
                },
            )
        })
        .collect::<String>();
    let session = open(
        &format!(
            "<a:p>{runs}</a:p><a:p>{}</a:p>",
            run("Later", r#"r:id="short""#)
        ),
        &[
            relationship("a", "hyperlink", &href_a, true),
            relationship("b", "hyperlink", &href_b, true),
            relationship("short", "hyperlink", "https://example.test", true),
        ]
        .concat(),
    );
    let paragraphs = rendered_at(&session, 0);
    let retained = (256 * 1024) / href_a.len();
    assert_eq!(paragraphs[0].links.len(), retained);
    assert!(paragraphs[1].links.is_empty());
    assert_eq!(href_bytes(&paragraphs), retained * href_a.len());
    assert!(href_bytes(&paragraphs) <= 256 * 1024);
    assert_eq!(
        paragraph_text(&paragraphs),
        format!("{}Later", "x".repeat(256))
    );
}

#[test]
fn alternating_maximum_length_hrefs_produce_bounded_metadata() {
    let prefix = "https://example.test/";
    let href_a = format!("{prefix}{}a", "x".repeat(8_192 - prefix.len() - 1));
    let href_b = format!("{prefix}{}b", "x".repeat(8_192 - prefix.len() - 1));
    let runs = (0..40)
        .map(|index| {
            run(
                "x",
                if index % 2 == 0 {
                    r#"r:id="a""#
                } else {
                    r#"r:id="b""#
                },
            )
        })
        .collect::<String>();
    let session = open(
        &format!("<a:p>{runs}</a:p>"),
        &[
            relationship("a", "hyperlink", &href_a, true),
            relationship("b", "hyperlink", &href_b, true),
        ]
        .concat(),
    );
    let paragraphs = rendered_at(&session, 0);
    assert_eq!(paragraphs[0].links.len(), 32);
    assert!(href_bytes(&paragraphs) <= 256 * 1024);
    assert_eq!(href_bytes(&paragraphs), 256 * 1024);
    assert_eq!(paragraph_text(&paragraphs), "x".repeat(40));
}

#[test]
fn adjacent_runs_charge_one_span_and_one_href_after_merging() {
    let prefix = "https://example.test/";
    let href = format!("{prefix}{}", "x".repeat(8_192 - prefix.len()));
    let runs = run("x", r#"r:id="link""#).repeat(8);
    let session = open(
        &format!("<a:p>{runs}</a:p>"),
        &relationship("link", "hyperlink", &href, true),
    );
    let paragraphs = rendered_at(&session, 0);
    assert_eq!(paragraphs[0].links, [link(0, 8, url(&href))]);
    assert_eq!(href_bytes(&paragraphs), 8_192);
    assert_eq!(paragraph_text(&paragraphs), "x".repeat(8));
}

#[test]
fn repeated_links_to_a_megabyte_padded_target_keep_text_without_links() {
    let href = format!("https://example.test/{}", " ".repeat(1024 * 1024));
    let runs = run("x", r#"r:id="link""#).repeat(8);
    let session = open(
        &format!("<a:p>{runs}</a:p>"),
        &relationship("link", "hyperlink", &href, true),
    );
    let paragraph = rendered(&session);
    assert!(paragraph.links.is_empty());
    assert_eq!(paragraph_text(&[paragraph]), "x".repeat(8));
}

#[test]
fn distinct_missing_relationship_ids_keep_text_without_links() {
    let runs = (0..16)
        .map(|index| run("x", &format!(r#"r:id="missing{index}""#)))
        .collect::<String>();
    let session = open(
        &format!("<a:p>{runs}</a:p>"),
        &relationship("present", "hyperlink", "https://example.test", true),
    );
    let paragraph = rendered(&session);
    assert!(paragraph.links.is_empty());
    assert_eq!(paragraph_text(&[paragraph]), "x".repeat(16));
}

#[test]
fn relationship_ids_over_256_bytes_are_omitted() {
    for length in [256, 257] {
        let id = "r".repeat(length);
        let session = open(
            &format!("<a:p>{}</a:p>", run("Read", &format!(r#"r:id="{id}""#))),
            &relationship(&id, "hyperlink", "https://example.test", true),
        );
        let paragraph = rendered(&session);
        if length == 256 {
            assert_eq!(paragraph.links, [link(0, 4, url("https://example.test"))]);
        } else {
            assert!(paragraph.links.is_empty());
        }
        assert_eq!(paragraph_text(&[paragraph]), "Read");
    }
}

#[test]
fn relationship_index_keeps_the_first_occurrence_of_duplicate_ids() {
    let session = open(
        &format!("<a:p>{}</a:p>", run("Read", r#"r:id="link""#)),
        &[
            relationship("link", "hyperlink", "https://example.test/first", true),
            relationship("link", "hyperlink", "https://example.test/second", true),
        ]
        .concat(),
    );
    assert_eq!(
        rendered(&session).links,
        [link(0, 4, url("https://example.test/first"))]
    );
}

#[test]
fn cached_internal_relationships_distinguish_slide_jump_actions() {
    let session = open(
        &format!(
            "<a:p>{}{}</a:p>",
            run("Plain", r#"r:id="link""#),
            run("Jump", r#"r:id="link" action="ppaction://hlinksldjump""#),
        ),
        &relationship("link", "hyperlink", "slide3.xml", false),
    );
    assert_eq!(
        rendered(&session).links,
        [link(5, 9, TextLinkTarget::Slide { index: 2 })]
    );
}

#[test]
fn link_work_exhaustion_preserves_earlier_links_and_all_later_text() {
    let unused = (0..65_600)
        .map(|index| format!(r#"<Relationship Id="u{index}" Type="h" Target="x"/>"#))
        .collect::<String>();
    let relationships = format!(
        "{}{}",
        relationship("link", "hyperlink", "https://example.test", true),
        unused
    );
    let session = open(
        &format!(
            "<a:p>{}</a:p><a:p>{}</a:p><a:p>{}</a:p>",
            run(
                "Early",
                r#"action="ppaction://hlinkshowjump?jump=nextslide""#
            ),
            run("Trigger", r#"r:id="link""#),
            run(
                "Later",
                r#"action="ppaction://hlinkshowjump?jump=nextslide""#
            ),
        ),
        &relationships,
    );
    let paragraphs = rendered_at(&session, 0);
    assert_eq!(
        paragraphs[0].links,
        [link(
            0,
            5,
            TextLinkTarget::Jump {
                jump: "next".to_owned()
            }
        )]
    );
    assert!(paragraphs[1].links.is_empty());
    assert!(paragraphs[2].links.is_empty());
    assert_eq!(paragraph_text(&paragraphs), "EarlyTriggerLater");
    assert!(
        paragraphs
            .iter()
            .flat_map(|p| &p.runs)
            .all(|run| run.underline)
    );
    let saved = DeckSession::open(&session.save().unwrap(), 939).unwrap();
    assert_eq!(rendered_at(&saved, 0), paragraphs);
}

fn styled(text: &str, attributes: &str, fill: &str, link: &str) -> String {
    format!(
        r#"<a:r><a:rPr {attributes}>{fill}<a:hlinkClick r:id="link">{link}</a:hlinkClick>
        </a:rPr><a:t>{text}</a:t></a:r>"#
    )
}

fn color_choice(value: &str) -> String {
    format!(
        r#"<a:extLst><a:ext uri="{{A12FA001-AC4F-418D-AE19-62706E023703}}">
        <ahyp:hlinkClr xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor"
        val="{value}"/></a:ext></a:extLst>"#
    )
}

const RED: &str = r#"<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>"#;

fn open_linked(paragraphs: &str) -> DeckSession {
    open(
        paragraphs,
        &relationship("link", "hyperlink", "https://example.test", true),
    )
}

fn looks(session: &DeckSession) -> Vec<(String, String, bool)> {
    rendered(session)
        .runs
        .into_iter()
        .map(|run| (run.text, run.color, run.underline))
        .collect()
}

fn look(text: &str, color: &str, underline: bool) -> (String, String, bool) {
    (text.to_owned(), color.to_owned(), underline)
}

fn story_id(session: &DeckSession) -> String {
    session.snapshot().unwrap().slides[0].shapes[0].text_stories[0]
        .id
        .clone()
}

fn plain_and_link_colors() -> (String, String) {
    let session = open_linked(&format!(
        "<a:p><a:r><a:t>Plain</a:t></a:r>{}</a:p>",
        styled("Link", "", "", "")
    ));
    let looks = looks(&session);
    assert_ne!(looks[0].1, looks[1].1);
    (looks[0].1.clone(), looks[1].1.clone())
}

#[test]
fn links_take_the_theme_color_and_an_underline_as_in_powerpoint() {
    let (plain, hlink) = plain_and_link_colors();
    let no_line = r#"<a:uFill><a:noFill/></a:uFill>"#;
    for (attributes, fill, choice, color, underline) in [
        ("", "", "", hlink.as_str(), true),
        (r#"u="none""#, "", "", &hlink, true),
        ("", RED, "", &hlink, true),
        ("", RED, "hlink", &hlink, true),
        ("", RED, "tx", "#FF0000", true),
        (r#"u="none""#, "", "tx", &plain, true),
        (r#"u="sng""#, no_line, "", &hlink, false),
    ] {
        let choice = if choice.is_empty() {
            String::new()
        } else {
            color_choice(choice)
        };
        let session = open_linked(&format!(
            "<a:p>{}</a:p>",
            styled("Link", attributes, fill, &choice)
        ));
        assert_eq!(
            looks(&session),
            [look("Link", color, underline)],
            "{attributes} {fill} {choice}"
        );
    }
}

#[test]
fn drawing_a_link_leaves_the_stored_formatting_alone() {
    let session = open_linked(&format!("<a:p>{}</a:p>", styled("Link", "", RED, "")));
    let snapshot = session.snapshot().unwrap();
    let style = &snapshot.slides[0].shapes[0].text_stories[0].paragraphs[0].runs[0].style;
    assert_eq!(style.color.as_deref(), Some("#FF0000"));
    assert_eq!(style.underline, None);
}

#[test]
fn edited_paragraphs_keep_their_links_styled() {
    let (plain, hlink) = plain_and_link_colors();
    let paragraph = format!(
        "<a:p><a:r><a:t>See </a:t></a:r>{}<a:r><a:t> now</a:t></a:r></a:p>",
        styled("docs", "", "", "")
    );
    for (at, typed, expected) in [
        (0, "Oh, ", ["Oh, See ", "docs", " now"]),
        (6, "X", ["See ", "doXcs", " now"]),
        (8, "X", ["See ", "docs", "X now"]),
        (4, "X", ["See X", "docs", " now"]),
        (12, "!", ["See ", "docs", " now!"]),
    ] {
        let session = open_linked(&paragraph);
        session
            .insert_text(
                &EditCtx::local("test"),
                &story_id(&session),
                at,
                typed,
                &TextStyle::default(),
            )
            .unwrap();
        assert_eq!(
            looks(&session),
            [
                look(expected[0], &plain, false),
                look(expected[1], &hlink, true),
                look(expected[2], &plain, false),
            ],
            "typed at {at}"
        );
    }
}

#[test]
fn recolor_whole_link() {
    let sound = r#"<a:snd r:embed="chime"/>"#;
    let other = r#"<a:ext uri="keep"><a:custom/></a:ext>"#;
    for choice in [String::new(), color_choice("hlink"), color_choice("tx")] {
        let extensions = if choice.is_empty() {
            format!("<a:extLst>{other}</a:extLst>")
        } else {
            choice.replace("</a:extLst>", &format!("{other}</a:extLst>"))
        };
        let run = styled("Link", "", "", &format!("{sound}{extensions}"))
            .replace(r#"r:id="link""#, r#"r:id="link" tooltip="keep""#);
        let session = open_linked(&format!("<a:p>{run}</a:p>"));
        choose_green(&session, 0, 4);
        let expected = [look("Link", GREEN, true)];
        assert_eq!(looks(&session), expected);
        let saved = session.save().unwrap();
        assert_eq!(looks(&DeckSession::open(&saved, 847).unwrap()), expected);
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let (_, slide) = parts
            .iter()
            .find(|(path, _)| path == "ppt/slides/slide1.xml")
            .unwrap();
        let xml = std::str::from_utf8(slide).unwrap();
        assert!(xml.contains(r#"tooltip="keep""#));
        assert!(xml.contains(sound));
        assert!(xml.contains(other));
        assert_eq!(xml.matches("<a:extLst>").count(), 1);
        assert_eq!(xml.matches("hlinkClr").count(), 1);
        assert!(xml.contains(r#"val="tx""#));
    }
}

#[test]
fn choosing_the_present_color_keeps_the_empty_slide_number() {
    let field = support::field("slidenum", "");
    let fill = r#"<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill>"#;
    let run = styled("L😀nk", "", fill, "");
    let session = open_linked(&format!("<a:p>{field}{run}</a:p>"));
    let before = session.snapshot().unwrap();
    choose_green(&session, 1, 4);
    assert_eq!(session.snapshot().unwrap(), before);
    let bytes = session.save().unwrap();
    let saved = DeckSession::open(&bytes, 960).unwrap();
    let slide = &saved.package().slides[0];
    let xml = std::str::from_utf8(saved.package().part_bytes(&slide.part_path).unwrap()).unwrap();
    assert!(xml.contains(&field));
    assert_eq!(xml.matches("<a:r>").count(), 3);
    assert_eq!(xml.matches("hlinkClr").count(), 1);
    let paragraph = rendered(&saved);
    assert_eq!(paragraph_text(std::slice::from_ref(&paragraph)), "12L😀nk");
    assert_eq!(paragraph.links, [link(2, 7, url("https://example.test"))]);
    let green: String = paragraph
        .runs
        .iter()
        .filter(|r| r.color == GREEN)
        .map(|r| r.text.as_str())
        .collect();
    assert_eq!(green, "😀n");
    assert_eq!(saved.save().unwrap(), bytes);
}

#[test]
fn choosing_the_present_color_with_hlink_clr_keeps_source_bytes() {
    let run = styled("Link", "", RED, &color_choice("tx"));
    let source = bytes(
        &format!("<a:p>{run}</a:p>"),
        &relationship("link", "hyperlink", "https://example.test", true),
    );
    let session = DeckSession::open(&source, 961).unwrap();
    let patch = TextStylePatch {
        color: Some("#FF0000".into()),
        ..Default::default()
    };
    session
        .format_text(&EditCtx::local("test"), &story_id(&session), 1, 3, &patch)
        .unwrap();
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn recoloring_part_of_a_field_splits_it_only_for_a_new_color() {
    let present = r#"<a:solidFill><a:srgbClr val="00AA00"/></a:solidFill>"#;
    for (fill, new) in [(present, false), (RED, true)] {
        let field = styled("2024", "", fill, "")
            .replace("<a:r>", r#"<a:fld id="{A}" type="datetime1">"#)
            .replace("</a:r>", "</a:fld>");
        let session = open_linked(&format!("<a:p>{field}</a:p>"));
        choose_green(&session, 1, 3);
        let saved = DeckSession::open(&session.save().unwrap(), 962).unwrap();
        let slide = &saved.package().slides[0];
        let xml = saved.package().part_bytes(&slide.part_path).unwrap();
        let xml = std::str::from_utf8(xml).unwrap();
        let marked: Vec<_> = xml.split("hlinkClr ").skip(1).collect();
        assert_eq!(marked.len(), usize::from(new));
        assert!(marked.iter().all(|rest| {
            let text = rest.split("<a:t>").nth(1).unwrap();
            text.starts_with("02<")
        }));
        assert_eq!(xml.matches("<a:fld").count(), usize::from(!new));
        let texts: Vec<_> = xml
            .split("<a:t>")
            .skip(1)
            .map(|rest| rest.split('<').next().unwrap())
            .collect();
        let expected: &[&str] = if new { &["2", "02", "4"] } else { &["2024"] };
        assert_eq!(texts, expected);
    }
}

const GREEN: &str = "#00AA00";
const THEME_LINK: &str = "#0563C1";

fn red_link() -> DeckSession {
    open_linked(&format!("<a:p>{}</a:p>", styled("Link", "", RED, "")))
}

fn choose_green(session: &DeckSession, start: u32, end: u32) {
    session
        .format_text(
            &EditCtx::local("test"),
            &story_id(session),
            start,
            end,
            &TextStylePatch {
                color: Some(GREEN.into()),
                ..Default::default()
            },
        )
        .unwrap();
}

fn check_colors(session: &DeckSession, expected: &[(&str, &str, bool)]) {
    let saved = DeckSession::open(&session.save().unwrap(), 943).unwrap();
    let colors: Vec<_> = expected
        .iter()
        .flat_map(|&(text, color, line)| text.chars().map(move |ch| (ch, color, line)))
        .collect();
    for deck in [session, &saved] {
        let paragraph = rendered(deck);
        let actual: Vec<_> = paragraph
            .runs
            .iter()
            .flat_map(|run| {
                run.text
                    .chars()
                    .map(move |ch| (ch, run.color.as_str(), run.underline))
            })
            .collect();
        assert_eq!(actual, colors);
    }
    let pptx_parse::ShapeNode::Shape(shape) = &saved.package().slides[0].shapes[0] else {
        panic!()
    };
    let flags: Vec<_> = shape.text.as_ref().unwrap().paragraphs[0]
        .runs
        .iter()
        .flat_map(|run| {
            run.text
                .chars()
                .map(move |_| run.properties.hyperlink_text_color)
        })
        .collect();
    let expected_flags: Vec<_> = colors
        .iter()
        .map(|&(_, color, line)| line.then_some(color != THEME_LINK))
        .collect();
    assert_eq!(flags, expected_flags);
}

#[test]
fn recolor_part_undo_redo() {
    let session = red_link();
    choose_green(&session, 1, 3);
    let chosen = [
        ("L", THEME_LINK, true),
        ("in", GREEN, true),
        ("k", THEME_LINK, true),
    ];
    check_colors(&session, &chosen);
    assert!(session.undo());
    check_colors(&session, &[("Link", THEME_LINK, true)]);
    assert!(session.redo());
    check_colors(&session, &chosen);
}

#[test]
fn recolor_link_and_plain_text() {
    let session = open_linked(&format!(
        "<a:p><a:r><a:t>See </a:t></a:r>{}</a:p>",
        styled("Link", "", RED, "")
    ));
    choose_green(&session, 0, 8);
    check_colors(&session, &[("See ", GREEN, false), ("Link", GREEN, true)]);
}

#[test]
fn bold_keeps_theme_link() {
    let session = red_link();
    session
        .format_text(
            &EditCtx::local("test"),
            &story_id(&session),
            0,
            4,
            &TextStylePatch {
                bold: Some(true),
                ..Default::default()
            },
        )
        .unwrap();
    check_colors(&session, &[("Link", THEME_LINK, true)]);
    assert!(rendered(&session).runs[0].bold);
}

#[test]
fn type_inside_recolored_link() {
    let plain = [
        ("Li", GREEN, true),
        ("X", "#000000", true),
        ("nk", GREEN, true),
    ];
    for (color, expected) in [
        (Some(GREEN), &[("LiXnk", GREEN, true)][..]),
        (None, &plain[..]),
    ] {
        let session = red_link();
        choose_green(&session, 0, 4);
        type_colored(&session, 2, "X", color);
        check_colors(&session, expected);
    }
}

fn type_colored(session: &DeckSession, at: u32, text: &str, color: Option<&str>) {
    let style = TextStyle {
        color: color.map(str::to_owned),
        ..Default::default()
    };
    session
        .insert_text(
            &EditCtx::local("test"),
            &story_id(session),
            at,
            text,
            &style,
        )
        .unwrap();
}

#[test]
fn type_at_recolored_link_boundary() {
    for fill in [RED, ""] {
        for (start, left, right) in [(0, GREEN, THEME_LINK), (2, THEME_LINK, GREEN)] {
            for (typed, expected) in [
                (Some(GREEN), GREEN),
                (Some("#FF0000"), THEME_LINK),
                (Some("#000000"), THEME_LINK),
                (None, THEME_LINK),
            ] {
                let run = styled("Link", "", fill, "");
                let session = open_linked(&format!("<a:p>{run}</a:p>"));
                choose_green(&session, start, start + 2);
                type_colored(&session, 2, "X", typed);
                check_colors(
                    &session,
                    &[
                        ("Li", left, true),
                        ("X", expected, true),
                        ("nk", right, true),
                    ],
                );
            }
        }
    }
}

#[test]
fn successive_letters_inherit_the_left_links_colour() {
    let session = red_link();
    for (at, text, color) in [(2, "X", "#FF0000"), (3, "Y", GREEN), (4, "Z", GREEN)] {
        type_colored(&session, at, text, Some(color));
        if at == 2 {
            choose_green(&session, 2, 3);
        }
        assert_eq!(
            rendered(&session).links,
            [link(0, at + 3, url("https://example.test"))]
        );
    }
    check_colors(
        &session,
        &[
            ("Li", THEME_LINK, true),
            ("XYZ", GREEN, true),
            ("nk", THEME_LINK, true),
        ],
    );
}

#[test]
fn rebuilding_a_partly_recoloured_link_uses_the_first_mark() {
    use pptx_edit::{TextParagraphDraft, TextRunDraft};
    for (start, color) in [(0, GREEN), (1, THEME_LINK)] {
        let session = red_link();
        choose_green(&session, start, 3);
        let id = story_id(&session);
        let style = session.story(&id).unwrap().paragraphs[0].runs[0]
            .style
            .clone();
        let draft = TextParagraphDraft {
            alignment: None,
            bullet: None,
            runs: vec![TextRunDraft {
                text: "Help".into(),
                style,
            }],
        };
        session
            .set_story_paragraphs(&EditCtx::local("test"), &id, &[draft])
            .unwrap();
        check_colors(&session, &[("Help", color, true)]);
    }
}

#[test]
fn rebuild_compares_link_colors() {
    use pptx_edit::{TextParagraphDraft, TextRunDraft};
    for (color, expected) in [
        (Some(GREEN), GREEN),
        (Some("#FF0000"), THEME_LINK),
        (None, THEME_LINK),
    ] {
        let session = red_link();
        let draft = TextParagraphDraft {
            alignment: None,
            bullet: None,
            runs: vec![TextRunDraft {
                text: "Link".into(),
                style: TextStyle {
                    bold: Some(true),
                    color: color.map(str::to_owned),
                    ..Default::default()
                },
            }],
        };
        session
            .set_story_paragraphs(&EditCtx::local("test"), &story_id(&session), &[draft])
            .unwrap();
        check_colors(&session, &[("Link", expected, true)]);
    }
}

#[test]
fn replacement_compares_link_colors() {
    use pptx_edit::{ProposalEdit, ProposalRequest};
    for (color, expected) in [(GREEN, GREEN), ("#FF0000", THEME_LINK)] {
        let session = red_link();
        let proposal = session
            .propose(ProposalRequest {
                agent_id: "test".into(),
                note: None,
                edits: vec![ProposalEdit::ReplaceText {
                    story_id: story_id(&session),
                    start: 0,
                    end: 4,
                    text: "More".into(),
                    style: Some(TextStyle {
                        color: Some(color.into()),
                        ..Default::default()
                    }),
                }],
            })
            .unwrap();
        session.accept_proposal(&proposal.id, false).unwrap();
        check_colors(&session, &[("More", expected, true)]);
    }
}

#[test]
fn batch_chooses_existing_text_color() {
    use pptx_edit::{EditRequest, EditStep, StoryTarget, TextTarget};
    let session = red_link();
    let slide = session.slide_scope(0).unwrap().slide;
    let within = StoryTarget {
        slide_id: slide.id,
        shape_id: slide.shapes[0].id.clone(),
        story_id: story_id(&session),
    };
    let request = EditRequest {
        expect_version: session.version(),
        source: Default::default(),
        history: Default::default(),
        steps: vec![EditStep::FormatText {
            target: TextTarget::Search {
                within,
                text: "Link".into(),
            },
            patch: TextStylePatch {
                color: Some("#FF0000".into()),
                ..Default::default()
            },
            expect: None,
        }],
    };
    assert!(session.apply_edits(&request).unwrap().unwrap().applied);
    check_colors(&session, &[("Link", "#FF0000", true)]);
}

#[test]
fn proposal_chooses_existing_text_color() {
    use pptx_edit::{ProposalEdit, ProposalRequest};
    let session = red_link();
    let proposal = session
        .propose(ProposalRequest {
            agent_id: "test".into(),
            note: None,
            edits: vec![ProposalEdit::FormatText {
                story_id: story_id(&session),
                start: 0,
                end: 4,
                patch: TextStylePatch {
                    color: Some("#FF0000".into()),
                    ..Default::default()
                },
            }],
        })
        .unwrap();
    assert!(
        session
            .accept_proposal(&proposal.id, false)
            .unwrap()
            .applied
    );
    check_colors(&session, &[("Link", "#FF0000", true)]);
}

#[test]
fn legacy_text_colour_does_not_override_the_source_link_colour() {
    let (source, update) = legacy_state(true);
    let session = DeckSession::open_from_update_with_source(&update, &source, 944).unwrap();
    assert!(!session.can_undo());
    check_colors(
        &session,
        &[
            ("a", "#000000", false),
            ("a", THEME_LINK, true),
            ("😀", THEME_LINK, true),
        ],
    );
}

#[test]
fn a_bullet_keeps_the_text_color_of_its_link() {
    let paragraph = |fill: &str| {
        let session = open_linked(&format!(
            r#"<a:p><a:pPr><a:buChar char="•"/></a:pPr>{}</a:p>"#,
            styled("Link", "", fill, "")
        ));
        let mut renderer = SlideRenderer::new();
        renderer.register_font("Arial", false, false, FONT).unwrap();
        let scope = session.slide_scope(0).unwrap();
        let slide = renderer
            .layout_scoped_slide_with_links(
                session.package(),
                &scope,
                &session.slide_links(&scope.slide).unwrap(),
            )
            .unwrap();
        let json = serde_json::to_value(slide.display_list).unwrap();
        fn marker(value: &serde_json::Value) -> Option<(String, bool)> {
            match value {
                serde_json::Value::Object(map) => {
                    if map.get("text").and_then(|text| text.as_str()) == Some("•") {
                        return Some((
                            map["color"].as_str().unwrap().to_owned(),
                            map.get("underline").and_then(|line| line.as_bool()) == Some(true),
                        ));
                    }
                    map.values().find_map(marker)
                }
                serde_json::Value::Array(items) => items.iter().find_map(marker),
                _ => None,
            }
        }
        marker(&json).unwrap()
    };
    let (plain, _) = plain_and_link_colors();
    assert_eq!(paragraph(""), (plain, false));
    assert_eq!(paragraph(RED), ("#FF0000".to_owned(), false));
}

#[test]
fn separate_delete_then_insert_leaves_the_replacement_unmarked() {
    let paragraph = format!(
        "<a:p>{}{}{}</a:p>",
        run("See ", ""),
        styled("docs", "", RED, ""),
        run(" now", "")
    );
    let ctx = EditCtx::local("test");
    let session = open_linked(&paragraph);
    let story = story_id(&session);
    session.delete_text(&ctx, &story, 4, 8).unwrap();
    session
        .insert_text(&ctx, &story, 4, "help", &TextStyle::default())
        .unwrap();
    assert!(rendered(&session).links.is_empty());
    let saved = DeckSession::open(&session.save().unwrap(), 847).unwrap();
    assert_eq!(
        rendered(&saved).links,
        [link(4, 8, url("https://example.test"))]
    );
}

#[test]
fn editing_beside_a_link_keeps_its_ignored_fill_in_the_file() {
    let session = open_linked(&format!("<a:p>{}</a:p>", styled("Link", "", RED, "")));
    session
        .insert_text(
            &EditCtx::local("test"),
            &story_id(&session),
            4,
            "s",
            &TextStyle::default(),
        )
        .unwrap();
    let saved = DeckSession::open(&session.save().unwrap(), 847).unwrap();
    let source = serde_json::to_string(saved.package()).unwrap();
    assert!(source.contains("FF0000"));
    assert!(source.contains(r#""hyperlinkTextColor":false"#));
}

const JUMP: &str = r#"action="ppaction://hlinkshowjump?jump=nextslide""#;

fn check_join(session: &DeckSession) {
    let paragraphs = rendered_at(session, 0);
    assert_eq!(paragraph_text(&paragraphs), "FreshSee docs");
    assert!(paragraphs[0].links.is_empty());
    assert!(paragraphs[0].runs.iter().all(|run| !run.underline));
    assert_eq!(
        paragraphs[1].links,
        [link(
            4,
            8,
            TextLinkTarget::Jump {
                jump: "next".into()
            }
        )]
    );
    assert!(paragraphs[1].runs.last().unwrap().underline);
}

fn table_join(attached: bool, column: bool) {
    let cell = support::text("See ") + &format!("<a:p>{}</a:p>", run("docs", JUMP));
    let table = format!(
        r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
<p:xfrm><a:off x="0" y="0"/><a:ext cx="8000000" cy="1200000"/></p:xfrm>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="8000000"/></a:tblGrid>
<a:tr h="1200000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>{cell}</a:txBody><a:tcPr/></a:tc></a:tr>
</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
    );
    let bytes = support::deck(&[(&table, false)], "", "", "", None);
    let mut session = DeckSession::open(&bytes, 920).unwrap();
    if !attached {
        session = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 921).unwrap();
    }
    let ctx = EditCtx::local("test");
    let slide = session.slide_scope(0).unwrap().slide;
    let insert = if column {
        DeckSession::insert_table_column
    } else {
        DeckSession::insert_table_row
    };
    insert(
        &session,
        &ctx,
        &slide.id,
        &slide.shapes[0].id,
        0,
        TableInsertPosition::Before,
        &["Fresh".into()],
    )
    .unwrap();
    let story = &session.slide_scope(0).unwrap().slide.shapes[0].text_stories[1].id;
    session.delete_paragraph_break(&ctx, story, 4).unwrap();
    check_join(&session);
    if !attached {
        assert!(session.save().is_err());
        session = session.attach_source_if_matching(&bytes).unwrap();
    }
    let saved = DeckSession::open(&session.save().unwrap(), 922).unwrap();
    let paragraphs = rendered_at(&saved, 0);
    assert_eq!(paragraph_text(&paragraphs), "FreshSee docs");
    assert!(paragraphs.iter().all(|p| p.links.is_empty()));
}

#[test]
fn inserted_row_then_join() {
    table_join(true, false);
}

#[test]
fn inserted_row_then_join_without_file() {
    table_join(false, false);
}

#[test]
fn inserted_column_then_join() {
    table_join(true, true);
}

fn legacy() -> (Vec<u8>, Vec<u8>) {
    legacy_state(false)
}

fn legacy_state(recolored: bool) -> (Vec<u8>, Vec<u8>) {
    let paragraph = format!("<a:p><a:r><a:t>a</a:t></a:r>{}</a:p>", run("a😀", JUMP));
    let bytes = bytes(&paragraph, "");
    let package = pptx_parse::parse_pptx(&bytes).unwrap();
    let stored = serde_json::to_string(&package)
        .unwrap()
        .replace(r#","hyperlinkTextColor":false"#, "");
    let mut seed = package;
    let pptx_parse::ShapeNode::Shape(shape) = &mut seed.slides[0].shapes[0] else {
        panic!()
    };
    shape.text.as_mut().unwrap().paragraphs[0].runs[1].properties = Default::default();
    let session = DeckSession::from_package_with_source(seed, &bytes, 923).unwrap();
    if recolored {
        choose_green(&session, 1, 2);
    }
    {
        let mut txn = session.yrs_doc().transact_mut();
        let meta = txn.get_map("pptx:meta").unwrap();
        meta.insert(&mut txn, "schemaVersion", 2.4);
        meta.insert(
            &mut txn,
            "packageJson",
            Any::Buffer(stored.into_bytes().into()),
        );
    }
    (bytes, session.encode_state_as_update_v1())
}

#[test]
fn legacy_layout_jump_without_source_uses_link_style() {
    let jump = run("Next", &format!(r#"r:id="" {JUMP}"#));
    let parent = shape(&format!("<a:p>{jump}</a:p>")).replace(r#"<p:ph type="body"/>"#, "");
    let bytes = support::deck(&[("", false)], "", "", &parent, None);
    let session = DeckSession::open(&bytes, 958).unwrap();
    let stored = serde_json::to_string(session.package())
        .unwrap()
        .replace(r#","hyperlinkTextColor":false"#, "");
    {
        let mut txn = session.yrs_doc().transact_mut();
        let meta = txn.get_map("pptx:meta").unwrap();
        meta.insert(&mut txn, "schemaVersion", 2.4);
        meta.insert(
            &mut txn,
            "packageJson",
            Any::Buffer(stored.into_bytes().into()),
        );
    }
    let restored =
        DeckSession::open_from_update(&session.encode_state_as_update_v1(), 959).unwrap();
    let paragraphs = rendered_at(&restored, 0);
    assert_eq!(paragraphs.len(), 2);
    for paragraph in paragraphs {
        assert_eq!(paragraph.runs[0].text, "Next");
        assert_eq!(paragraph.runs[0].color, THEME_LINK);
        assert!(paragraph.runs[0].underline);
    }
}

#[test]
fn legacy_without_file() {
    let (source, update) = legacy();
    let session = DeckSession::open_from_update(&update, 924).unwrap();
    let paragraph = rendered(&session);
    assert_eq!(paragraph_text(std::slice::from_ref(&paragraph)), "aa😀");
    assert!(
        paragraph
            .runs
            .iter()
            .all(|run| !run.underline && run.color == "#000000")
    );
    let links = rendered(&session).links;
    assert_eq!((links[0].start, links[0].end), (1, 4));
    assert!(session.save().is_err());
    session
        .delete_text(&EditCtx::local("test"), &story_id(&session), 0, 1)
        .unwrap();
    assert!(rendered(&session).links.is_empty());
    let session = session.attach_source_if_matching(&source).unwrap();
    let paragraph = rendered(&session);
    assert_eq!(paragraph_text(std::slice::from_ref(&paragraph)), "a😀");
    assert!(
        paragraph
            .runs
            .iter()
            .all(|run| run.underline && run.color == "#0563C1")
    );
    assert_eq!(rendered(&session).links[0].end, 3);
    assert_eq!(
        looks(&DeckSession::open(&session.save().unwrap(), 925).unwrap()),
        looks(&session)
    );
}

#[test]
fn source_less_migration_cannot_hide_filled_links() {
    let (source, update) = legacy();
    for (a, b) in [(950, 951), (951, 950)] {
        for attached in [false, true] {
            let left = DeckSession::open_from_update_with_source(&update, &source, a).unwrap();
            let right = if attached {
                DeckSession::open_from_update_with_source(&update, &source, b).unwrap()
            } else {
                DeckSession::open_from_update(&update, b).unwrap()
            };
            let state = left.encode_state_as_update_v1();
            left.apply_update_v1(&right.encode_state_as_update_v1())
                .unwrap();
            right.apply_update_v1(&state).unwrap();
            for deck in [&left, &right] {
                let slide = deck.slide_scope(0).unwrap().slide;
                assert!(deck.slide_links(&slide).unwrap().known());
                let paragraph = rendered(deck);
                assert_eq!(
                    paragraph.links,
                    [link(
                        1,
                        4,
                        TextLinkTarget::Jump {
                            jump: "next".into()
                        }
                    )]
                );
                let colors: Vec<_> = paragraph
                    .runs
                    .iter()
                    .flat_map(|run| {
                        run.text
                            .chars()
                            .map(move |_| (run.color.as_str(), run.underline))
                    })
                    .collect();
                assert_eq!(
                    colors,
                    [("#000000", false), (THEME_LINK, true), (THEME_LINK, true)]
                );
            }
        }
    }
}

#[test]
fn a_mark_on_a_paragraph_sign_never_links_typing_at_either_edge() {
    let (source, update) = legacy();
    let left = DeckSession::open_from_update_with_source(&update, &source, 952).unwrap();
    let right = DeckSession::open_from_update(&update, 953).unwrap();
    let ctx = EditCtx::local("test");
    let id = story_id(&right);
    right.insert_paragraph_break(&ctx, &id, 2).unwrap();
    let state = left.encode_state_as_update_v1();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    right.apply_update_v1(&state).unwrap();
    let right = right.attach_source_if_matching(&source).unwrap();
    for deck in [&left, &right] {
        for at in [3, 2] {
            deck.insert_text(&ctx, &id, at, "X", &TextStyle::default())
                .unwrap();
        }
        let saved = DeckSession::open(&deck.save().unwrap(), 954).unwrap();
        for (view, live) in [(deck, true), (&saved, false)] {
            let paragraphs = rendered_at(view, 0);
            assert_eq!(paragraph_text(&paragraphs), "aaXX😀");
            let jump = TextLinkTarget::Jump {
                jump: "next".into(),
            };
            if live {
                assert_eq!(paragraphs[0].links, [link(1, 2, jump.clone())]);
            } else {
                assert!(paragraphs[0].links.is_empty());
            }
            assert_eq!(paragraphs[1].links, [link(1, 3, jump)]);
        }
    }
}

#[test]
fn concurrent_split_and_recolour_keep_both_halves_green() {
    let source = bytes(&format!("<a:p>{}</a:p>", run("docs", JUMP)), "");
    for (a, b) in [(955, 956), (956, 955)] {
        let left = DeckSession::open(&source, a).unwrap();
        let right = DeckSession::open_from_update_with_source(
            &left.encode_state_as_update_v1(),
            &source,
            b,
        )
        .unwrap();
        left.insert_paragraph_break(&EditCtx::local("test"), &story_id(&left), 2)
            .unwrap();
        choose_green(&right, 0, 4);
        let state = left.encode_state_as_update_v1();
        left.apply_update_v1(&right.encode_state_as_update_v1())
            .unwrap();
        right.apply_update_v1(&state).unwrap();
        for deck in [&left, &right] {
            let saved = DeckSession::open(&deck.save().unwrap(), 957).unwrap();
            for (view, live) in [(deck, true), (&saved, false)] {
                let paragraphs = rendered_at(view, 0);
                assert_eq!(paragraphs.len(), 2);
                assert_eq!(paragraph_text(&paragraphs), "docs");
                for (i, paragraph) in paragraphs.iter().enumerate() {
                    for run in &paragraph.runs {
                        assert_eq!(run.color, GREEN);
                        assert_eq!(run.underline, live || i == 1);
                    }
                }
            }
        }
    }
}

#[test]
fn concurrent_backfill() {
    let (source, update) = legacy();
    let left = DeckSession::open_from_update_with_source(&update, &source, 926).unwrap();
    let right = DeckSession::open_from_update_with_source(&update, &source, 927).unwrap();
    let a = left.encode_state_as_update_v1();
    let b = right.encode_state_as_update_v1();
    left.apply_update_v1(&b).unwrap();
    right.apply_update_v1(&a).unwrap();
    for session in [&left, &right] {
        assert!(!session.can_undo());
        assert_eq!(session.save().unwrap(), source);
        let link = &rendered(session).links[0];
        assert_eq!((link.start, link.end), (1, 4));
        let state = session.encode_state_as_update_v1();
        let again = DeckSession::open_from_update_with_source(&state, &source, 928).unwrap();
        assert_eq!(again.encode_state_as_update_v1(), state);
    }
    assert_eq!(rendered(&left), rendered(&right));
}

#[test]
fn delete_before_slide_number() {
    for linked in [false, true] {
        let mut field = support::field("slidenum", "9");
        if linked {
            field = field.replace(
                "<a:t>",
                &format!("<a:rPr><a:hlinkClick {JUMP}/></a:rPr><a:t>"),
            );
        }
        let session = open(&format!("<a:p>{}{field}</a:p>", run("gone", JUMP)), "");
        session
            .delete_text(&EditCtx::local("test"), &story_id(&session), 0, 4)
            .unwrap();
        let saved = DeckSession::open(&session.save().unwrap(), 929).unwrap();
        for session in [&session, &saved] {
            let paragraph = rendered(session);
            assert_eq!(paragraph_text(std::slice::from_ref(&paragraph)), "12");
            assert_eq!(paragraph.runs[0].underline, linked);
            assert_eq!(
                paragraph.links.first().map(|link| link.end),
                linked.then_some(2)
            );
        }
    }
}

#[test]
fn east_asian_font_and_rebuild() {
    use pptx_edit::{TextParagraphDraft, TextRunDraft};
    let session = open(
        &format!("<a:p>{}<a:r><a:t>字</a:t></a:r></a:p>", run("漢", JUMP)),
        "",
    );
    let ctx = EditCtx::local("test");
    let id = story_id(&session);
    session
        .format_text(
            &ctx,
            &id,
            0,
            2,
            &TextStylePatch {
                font_family: Some("Meiryo".into()),
                ..Default::default()
            },
        )
        .unwrap();
    let draft = TextParagraphDraft {
        alignment: None,
        bullet: None,
        runs: vec![TextRunDraft {
            text: "漢字".into(),
            style: TextStyle {
                font_family: Some("Meiryo".into()),
                bold: Some(true),
                ..Default::default()
            },
        }],
    };
    session.set_story_paragraphs(&ctx, &id, &[draft]).unwrap();
    let bytes = session.save().unwrap();
    let saved = DeckSession::open(&bytes, 930).unwrap();
    assert_eq!(rendered(&session).links, rendered(&saved).links);
    assert_eq!(rendered(&saved).links[0].end, 1);
    let pptx_parse::ShapeNode::Shape(shape) = &saved.package().slides[0].shapes[0] else {
        panic!()
    };
    for run in &shape.text.as_ref().unwrap().paragraphs[0].runs {
        assert_eq!(
            run.properties.east_asian_font_family.as_deref(),
            Some("Meiryo")
        );
    }
}

#[test]
fn two_hundred_thousand_runs() {
    let pair = run("a", JUMP) + &run("b", r#"action="ppaction://hlinkshowjump?jump=lastslide""#);
    let source = bytes(&format!("<a:p>{}</a:p>", pair.repeat(100_000)), "");
    let session = DeckSession::open(&source, 931).unwrap();
    let paragraph = rendered(&session);
    assert_eq!(
        paragraph_text(std::slice::from_ref(&paragraph)),
        "ab".repeat(100_000)
    );
    assert!(paragraph.runs.iter().all(|run| run.underline));
    assert_eq!(paragraph.links.len(), 1024);
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn tooltip_only_is_plain() {
    let source = bytes(
        &format!("<a:p>{}</a:p>", run("Hint", r#"tooltip="hello""#)),
        "",
    );
    let session = DeckSession::open(&source, 932).unwrap();
    assert_eq!(looks(&session), [look("Hint", "#000000", false)]);
    assert!(rendered(&session).links.is_empty());
    assert_eq!(session.save().unwrap(), source);
}

#[test]
fn concurrent_typing_and_history() {
    let source = bytes(&format!("<a:p>{}</a:p>", run("ab", JUMP)), "");
    let left = DeckSession::open(&source, 933).unwrap();
    let right =
        DeckSession::open_from_update_with_source(&left.encode_state_as_update_v1(), &source, 934)
            .unwrap();
    let id = story_id(&left);
    let ctx = EditCtx::local("test");
    left.insert_text(&ctx, &id, 1, "😀", &TextStyle::default())
        .unwrap();
    right
        .insert_text(&ctx, &id, 2, "!", &TextStyle::default())
        .unwrap();
    let a = left.encode_state_as_update_v1();
    left.apply_update_v1(&right.encode_state_as_update_v1())
        .unwrap();
    right.apply_update_v1(&a).unwrap();
    assert_eq!(rendered(&left), rendered(&right));
    assert_eq!(rendered(&left).links[0].end, 4);
    assert!(left.undo());
    assert_eq!(rendered(&left).links[0].end, 2);
    assert!(left.redo());
    assert_eq!(rendered(&left), rendered(&right));
    let saved = DeckSession::open(&left.save().unwrap(), 935).unwrap();
    assert_eq!(rendered(&saved).links[0].end, 5);
}

#[test]
fn invalid_remote_link_is_atomic() {
    let source = bytes(&support::text("plain"), "");
    let session = DeckSession::open(&source, 936).unwrap();
    let state = session.encode_state_as_update_v1();
    for (at, mark) in [
        (0, Any::Bool(true)),
        (
            0,
            Any::from(format!(r#"["{}",null,false,false]"#, "a".repeat(2049))),
        ),
        (0, Any::from(r#"["https://example.test",null,false,false]"#)),
        (0, Any::from(r#"[null,"https://example.test",false,false]"#)),
        (5, Any::from(r#"[null,null,false,false]"#)),
        (5, Any::from(r#"["",null,false,false]"#)),
    ] {
        let other = DeckSession::open_from_update(&state, 937).unwrap();
        let id = story_id(&other);
        {
            let mut txn = other.yrs_doc().transact_mut();
            let text = txn
                .get_map("pptx:stories")
                .unwrap()
                .get(&txn, id.as_str())
                .unwrap()
                .cast::<TextRef>()
                .unwrap();
            text.format(&mut txn, at, 1, Attrs::from([("link".into(), mark)]));
        }
        assert!(
            session
                .apply_update_v1(&other.encode_state_as_update_v1())
                .is_err()
        );
        assert_eq!(session.encode_state_as_update_v1(), state);
    }
}

#[test]
fn duplicate_keeps_own_relationships() {
    let paragraph = format!("<a:p>{}</a:p>", run("Go", r#"r:id="link" tooltip="keep""#));
    let session = open_linked(&paragraph);
    let ctx = EditCtx::local("test");
    let id = story_id(&session);
    session
        .format_text(
            &ctx,
            &id,
            0,
            1,
            &TextStylePatch {
                bold: Some(true),
                ..Default::default()
            },
        )
        .unwrap();
    session
        .duplicate_slide(&ctx, &session.slide_ids().unwrap()[0], 1)
        .unwrap();
    let bytes = session.save().unwrap();
    let saved = DeckSession::open(&bytes, 938).unwrap();
    for index in 0..2 {
        let expected = [link(0, 2, url("https://example.test"))];
        assert_eq!(rendered_at(&session, index)[0].links, expected);
        assert_eq!(rendered_at(&saved, index)[0].links, expected);
    }
    let parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    assert!(
        parts
            .iter()
            .filter(|(path, _)| path.starts_with("ppt/slides/slide"))
            .filter(|(_, bytes)| String::from_utf8_lossy(bytes).contains("tooltip=\"keep\""))
            .count()
            >= 2
    );
}

fn replace_docs(session: &DeckSession, replacement: &str) {
    use pptx_edit::{EditRequest, EditStep, StoryTarget, TextTarget};
    let slide = session.slide_scope(0).unwrap().slide;
    let within = StoryTarget {
        slide_id: slide.id,
        shape_id: slide.shapes[0].id.clone(),
        story_id: story_id(session),
    };
    let request = EditRequest {
        expect_version: session.version(),
        source: Default::default(),
        history: Default::default(),
        steps: vec![EditStep::ReplaceText {
            target: TextTarget::Search {
                within,
                text: "docs".into(),
            },
            text: replacement.into(),
            expect: None,
        }],
    };
    assert!(session.apply_edits(&request).unwrap().unwrap().applied);
}

#[test]
fn typing_continues_a_replaced_link_until_another_insertion() {
    let session = open_linked(&format!(
        "<a:p>{}<a:r><a:t>!</a:t></a:r></a:p>",
        styled("docs", "", "", "")
    ));
    let id = story_id(&session);
    replace_docs(&session, "h");
    let ctx = EditCtx::local("test");
    let type_at = |at, text: &str| {
        session
            .insert_text(&ctx, &id, at, text, &TextStyle::default())
            .unwrap();
    };
    type_at(1, "e");
    type_at(2, "q");
    session.delete_text(&ctx, &id, 2, 3).unwrap();
    type_at(2, "l");
    type_at(3, "p");
    assert_eq!(
        looks(&session),
        [look("help", THEME_LINK, true), look("!", "#000000", false)]
    );
    type_at(5, "x");
    type_at(4, "s");
    assert_eq!(
        looks(&session),
        [
            look("help", THEME_LINK, true),
            look("s!x", "#000000", false)
        ]
    );
}

#[test]
fn whole_link_replacement() {
    let session = open_linked(&format!("<a:p>{}</a:p>", styled("docs", "", "", "")));
    replace_docs(&session, "help😀");
    let saved = DeckSession::open(&session.save().unwrap(), 940).unwrap();
    for deck in [&session, &saved] {
        let paragraph = rendered(deck);
        assert_eq!(paragraph.links, [link(0, 6, url("https://example.test"))]);
        assert!(paragraph.runs.iter().all(|run| run.underline));
    }
}

#[test]
fn same_text_without_mark_preserves_source_bytes() {
    let source = bytes(&format!("<a:p>{}</a:p>", run("docs", JUMP)), "");
    let ctx = EditCtx::local("test");
    for (start, text) in [(0, "docs"), (2, "cs")] {
        let session = DeckSession::open(&source, 941).unwrap();
        let id = story_id(&session);
        session.delete_text(&ctx, &id, start, 4).unwrap();
        session
            .insert_text(&ctx, &id, start, text, &TextStyle::default())
            .unwrap();
        assert_eq!(looks(&session).last(), Some(&look(text, "#000000", false)));
        assert_eq!(session.save().unwrap(), source);
    }
}
