use docx_edit::bridge::{RenderEnv, yrs_doc_to_layout_blocks};
use docx_edit::session::{EditSessionCore, Host};
use docx_edit::{
    EditCtx, EngineSession, ParaSelector, Position, StyleResolver, seed_docx_preview,
    seed_from_docx,
};
use docx_layout::paragraph_spacing::resolve_line_unit_spacing;
use docx_layout::types::{LayoutBlock, ParagraphAttrs, TableBlock};
use serde_json::json;
use std::sync::Arc;

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

const NORMAL: &str = r#"<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>"#;
const OTHER: &str = r#"<w:style w:type="paragraph" w:styleId="Other"><w:name w:val="Other"/><w:pPr><w:contextualSpacing/></w:pPr></w:style>"#;
const ON: &str = "<w:contextualSpacing/>";
const OFF: &str = r#"<w:contextualSpacing w:val="0"/>"#;
const ALLOW: &str = "<w:allowSpaceOfSameStyleInTable/>";
const KEPT: (f64, f64) = (4.0, 8.0);
const TRIMMED: (f64, f64) = (0.0, 0.0);

fn paragraph(properties: &str) -> String {
    format!(
        r#"<w:p><w:pPr>{properties}<w:spacing w:before="60" w:after="120"/></w:pPr><w:r><w:t>X</w:t></w:r></w:p>"#
    )
}

fn table(cells: &[String]) -> String {
    let rows: String = cells
        .iter()
        .map(|cell| format!("<w:tr><w:tc>{cell}</w:tc></w:tr>"))
        .collect();
    format!(r#"<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>{rows}</w:tbl>"#)
}

fn without_settings(styles: &str, body: &str) -> fixture::Package {
    fixture::Package::new(body).styles(&format!("<w:styles {}>{styles}</w:styles>", fixture::NS))
}

fn settings(mode: u8, flag: &str) -> String {
    format!(
        r#"<w:settings {}><w:compat>{flag}<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"/></w:compat></w:settings>"#,
        fixture::NS
    )
}

fn with_settings(styles: &str, body: &str, name: &str, xml: &str) -> fixture::Package {
    without_settings(styles, body).part(name, "rIdSettings", "settings", "settings", xml)
}

fn package(styles: &str, body: &str) -> fixture::Package {
    with_settings(styles, body, "settings.xml", &settings(15, ""))
}

fn unlinked_settings(body: &str) -> fixture::Package {
    without_settings(NORMAL, body).part("settings.xml", "", "", "settings", &settings(15, ""))
}

fn relocated_main(body: &str, settings_target: &str) -> Vec<u8> {
    let styles = format!("<w:styles {}>{NORMAL}</w:styles>", fixture::NS);
    let mut parts = fixture::Package::new(body)
        .part("styles.xml", "", "", "styles", &styles)
        .rel("rIdStyles", "styles", "/word/styles.xml")
        .part("settings.xml", "", "", "settings", &settings(15, ""))
        .part("other.xml", "", "", "settings", &settings(15, ""))
        .rel("rIdSettings", "settings", settings_target)
        .parts();
    for (name, bytes) in &mut parts {
        match name.as_str() {
            "word/document.xml" => *name = "word2/document.xml".to_owned(),
            "word/_rels/document.xml.rels" => *name = "word2/_rels/document.xml.rels".to_owned(),
            "word/other.xml" => *name = "word2/settings.xml".to_owned(),
            "[Content_Types].xml" | "_rels/.rels" => {
                *bytes = std::str::from_utf8(bytes)
                    .unwrap()
                    .replace("word/document.xml", "word2/document.xml")
                    .replace("word/other.xml", "word2/settings.xml")
                    .into_bytes();
            }
            _ => {}
        }
    }
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn with_table_spacing(body: &str, allow: bool) -> Vec<u8> {
    let flag = if allow {
        ALLOW
    } else {
        r#"<w:allowSpaceOfSameStyleInTable w:val="0"/>"#
    };
    with_settings(NORMAL, body, "settings.xml", &settings(15, flag)).bytes()
}

fn open(bytes: &[u8]) -> EngineSession {
    let engine = EngineSession::new(76402);
    seed_from_docx(engine.doc(), bytes).unwrap();
    engine
}

fn lower(engine: &EngineSession, env: &RenderEnv) -> TableBlock {
    let mut blocks = yrs_doc_to_layout_blocks(engine.doc(), "body", env).unwrap();
    resolve_line_unit_spacing(&mut blocks[0], 24.0);
    let LayoutBlock::Table(table) = blocks.remove(0) else {
        panic!("expected table");
    };
    table
}

fn attrs(table: &TableBlock, row: usize, index: usize) -> &ParagraphAttrs {
    let LayoutBlock::Paragraph(paragraph) = &table.rows[row].cells[0].blocks[index] else {
        panic!("expected paragraph");
    };
    paragraph.attrs.as_ref().unwrap()
}

fn edges(table: &TableBlock, row: usize, index: usize) -> (f64, f64) {
    let spacing = attrs(table, row, index).spacing.as_ref().unwrap();
    (spacing.before.unwrap(), spacing.after.unwrap())
}

#[test]
fn trims_only_cell_edges() {
    let body = table(&[paragraph(ON).repeat(3), paragraph(ON)]);
    let engine = open(&package(NORMAL, &body).bytes());
    for mode in [12, 15] {
        let mut env = RenderEnv::default();
        env.compatibility_flags.compatibility_mode = mode;
        let table = lower(&engine, &env);
        assert_eq!(edges(&table, 0, 0), (0.0, 8.0));
        assert_eq!(edges(&table, 0, 1), KEPT);
        assert_eq!(edges(&table, 0, 2), (4.0, 0.0));
        assert_eq!(edges(&table, 1, 0), TRIMMED);
    }
}

#[test]
fn trims_nested_line_spacing() {
    let lines = paragraph(ON).replace(
        r#"w:before="60" w:after="120""#,
        r#"w:beforeLines="100" w:afterLines="50""#,
    );
    let nested = table(&[lines.repeat(2)]);
    let body = table(&[nested + &paragraph(OFF)]);
    let engine = open(&package(NORMAL, &body).bytes());
    let outer = lower(&engine, &RenderEnv::default());
    let LayoutBlock::Table(inner) = &outer.rows[0].cells[0].blocks[0] else {
        panic!("expected nested table");
    };
    assert_eq!(edges(inner, 0, 0), (0.0, 12.0));
    assert_eq!(edges(inner, 0, 1), (24.0, 0.0));
    assert_eq!(edges(&outer, 0, 1), KEPT);
}

#[test]
fn honors_table_compatibility_flag() {
    let auto = paragraph(ON).replace("w:spacing", r#"w:spacing w:beforeAutospacing="1""#);
    let body = table(&[paragraph(ON), auto]);
    let env = RenderEnv::default();
    let trimmed = lower(&open(&with_table_spacing(&body, false)), &env);
    assert_eq!(edges(&trimmed, 1, 0), TRIMMED);
    let table = lower(&open(&with_table_spacing(&body, true)), &env);
    assert_eq!(edges(&table, 0, 0), KEPT);
    assert_eq!(edges(&table, 1, 0), (0.0, 8.0));
}

#[test]
fn keeps_spacing_without_the_exact_settings_part() {
    let body = table(&[paragraph(ON)]);
    let no_mode = format!("<w:settings {}><w:compat/></w:settings>", fixture::NS);
    for package in [
        with_settings(NORMAL, &body, "custom/prefs.xml", &settings(15, ALLOW)),
        without_settings(NORMAL, &body),
        without_settings(NORMAL, &body).rel("rIdSettings", "settings", "settings.xml"),
        with_settings(NORMAL, &body, "Settings.xml", &no_mode),
    ] {
        let engine = open(&package.bytes());
        let table = lower(&engine, &RenderEnv::default());
        assert_eq!(edges(&table, 0, 0), KEPT);
    }
}

#[test]
fn trims_with_resolved_settings_targets() {
    let body = table(&[paragraph(ON)]);
    for (mode, target) in [
        (11, "./settings.xml"),
        (14, "/WORD/Settings.XML"),
        (15, "Settings.xml"),
    ] {
        let bytes = without_settings(NORMAL, &body)
            .part("Settings.xml", "", "", "settings", &settings(mode, ""))
            .rel("rIdSettings", "settings", target)
            .bytes();
        let table = lower(&open(&bytes), &RenderEnv::default());
        assert_eq!(edges(&table, 0, 0), TRIMMED, "{mode} {target}");
    }
}

#[test]
fn keeps_spacing_with_fallback_compatibility_mode() {
    let body = table(&[paragraph(ON)]);
    let utf16: Vec<u8> = std::iter::once(0xfeff)
        .chain(settings(15, ALLOW).encode_utf16())
        .flat_map(u16::to_le_bytes)
        .collect();
    let mut nul = settings(15, "").into_bytes();
    nul.push(0);
    let no_mode = format!("<w:settings {}><w:compat/></w:settings>", fixture::NS);
    let mut env = RenderEnv::default();
    env.compatibility_flags.compatibility_mode = 15;
    for (case, xml) in [
        ("UTF-16", utf16),
        ("NUL", nul),
        ("rootless", b"<!-- no root -->".to_vec()),
        ("empty", Vec::new()),
        ("explicit 12", settings(12, "").into_bytes()),
        ("no compatSetting", no_mode.into_bytes()),
    ] {
        let mut parts = package(NORMAL, &body).parts();
        let (_, bytes) = parts
            .iter_mut()
            .find(|(name, _)| name == "word/settings.xml")
            .unwrap();
        *bytes = xml;
        let engine = open(&ooxml_opc::rezip_parts(&parts).unwrap());
        assert_eq!(edges(&lower(&engine, &env), 0, 0), KEPT, "{case}");
    }
}

#[test]
fn keeps_spacing_without_an_internal_settings_target() {
    let body = table(&[paragraph(ON)]);
    let orphan = unlinked_settings(&body).part(
        "other-settings.xml",
        "rIdSettings",
        "settings",
        "settings",
        &settings(15, ALLOW),
    );
    let mut external = package(NORMAL, &body).parts();
    let (_, rels) = external
        .iter_mut()
        .find(|(name, _)| name == "word/_rels/document.xml.rels")
        .unwrap();
    *rels = std::str::from_utf8(rels)
        .unwrap()
        .replace(
            r#"Target="settings.xml""#,
            r#"Target="settings.xml" TargetMode="External""#,
        )
        .into_bytes();
    for bytes in [
        unlinked_settings(&body).bytes(),
        orphan.bytes(),
        ooxml_opc::rezip_parts(&external).unwrap(),
    ] {
        let table = lower(&open(&bytes), &RenderEnv::default());
        assert_eq!(edges(&table, 0, 0), KEPT);
    }
}

#[test]
fn keeps_spacing_with_orphan_default_normal() {
    let body = table(&[paragraph(r#"<w:pStyle w:val="N"/><w:contextualSpacing/>"#)]);
    let normal = NORMAL.replace(r#"w:styleId="Normal""#, r#"w:styleId="N""#);
    let styles = format!("<w:styles {}>{normal}</w:styles>", fixture::NS);
    let custom = styles.replace(r#" w:default="1""#, "");
    let bytes = fixture::Package::new(&body)
        .part("styles.xml", "", "", "styles", &styles)
        .part("custom.xml", "rIdStyles", "styles", "styles", &custom)
        .part(
            "settings.xml",
            "rIdSettings",
            "settings",
            "settings",
            &settings(15, ""),
        )
        .bytes();
    let table = lower(&open(&bytes), &RenderEnv::default());
    assert_eq!(attrs(&table, 0, 0).style_id.as_deref(), Some("N"));
    assert_eq!(edges(&table, 0, 0), KEPT);
}

#[test]
fn story_json_honors_table_compatibility_flag() {
    let body = table(&[paragraph(ON)]);
    for (allow, expected) in [(true, KEPT), (false, TRIMMED)] {
        let bytes = with_table_spacing(&body, allow);
        let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
        let session = EditSessionCore::new(7, host);
        session.open_docx(&bytes, true, None, None).unwrap();
        let blocks = session.yrs_blocks_for_story("body", "{}").unwrap();
        let blocks: Vec<LayoutBlock> = serde_json::from_str(&blocks).unwrap();
        let LayoutBlock::Table(table) = &blocks[0] else {
            panic!("expected table");
        };
        assert_eq!(edges(table, 0, 0), expected);
    }
}

#[test]
fn requires_unique_default_normal() {
    let body = table(&[paragraph(ON)]);
    for styles in [
        NORMAL.replace(r#" w:default="1""#, ""),
        NORMAL.replace(r#"w:val="Normal""#, r#"w:val="normal""#),
        format!(r#"{NORMAL}<w:style w:type="paragraph" w:default="1" w:styleId="Second"/>"#),
    ] {
        let engine = open(&package(&styles, &body).bytes());
        let lowered = lower(&engine, &RenderEnv::default());
        assert_eq!(edges(&lowered, 0, 0), KEPT, "{styles}");
    }

    let standard = NORMAL.replace(r#"w:styleId="Normal""#, r#"w:styleId="Standard""#);
    let alias = NORMAL.replace(r#" w:default="1""#, "");
    let body = table(&[
        paragraph(r#"<w:pStyle w:val="Standard"/><w:contextualSpacing/>"#),
        paragraph(r#"<w:pStyle w:val="Normal"/><w:contextualSpacing/>"#),
        paragraph(ON),
    ]);
    let engine = open(&package(&format!("{standard}{alias}"), &body).bytes());
    let table = lower(&engine, &RenderEnv::default());
    assert_eq!(edges(&table, 0, 0), TRIMMED);
    assert_eq!(edges(&table, 1, 0), KEPT);
    assert_eq!(edges(&table, 2, 0), TRIMMED);
    let env = RenderEnv {
        default_paragraph_style_id: Some("Normal".to_owned()),
        ..RenderEnv::default()
    };
    assert_eq!(edges(&lower(&engine, &env), 2, 0), KEPT);
}

#[cfg(not(target_arch = "wasm32"))]
mod style_memory {
    use super::*;
    use std::alloc::{GlobalAlloc, Layout, System};
    use std::cell::Cell;

    const ID_LEN: usize = 65_537;

    thread_local! {
        static ALLOCATED_ID: Cell<bool> = const { Cell::new(false) };
    }

    struct TrackStyleId;

    unsafe impl GlobalAlloc for TrackStyleId {
        unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
            if layout.size() == ID_LEN {
                let _ = ALLOCATED_ID.try_with(|allocated| allocated.set(true));
            }
            unsafe { System.alloc(layout) }
        }

        unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
            unsafe { System.dealloc(ptr, layout) }
        }
    }

    #[global_allocator]
    static ALLOCATOR: TrackStyleId = TrackStyleId;

    #[test]
    fn lowering_borrows_the_default_style_id() {
        let id = "N".repeat(ID_LEN);
        let styles = NORMAL.replace(r#"w:styleId="Normal""#, &format!(r#"w:styleId="{id}""#));
        let engine = open(&package(&styles, &table(&[paragraph(ON)])).bytes());
        ALLOCATED_ID.set(false);
        let table = lower(&engine, &RenderEnv::default());
        assert!(!ALLOCATED_ID.get());
        assert_eq!(edges(&table, 0, 0), TRIMMED);
    }
}

#[test]
fn requires_direct_contextual_spacing() {
    let styles = NORMAL.replace(
        "</w:style>",
        "<w:pPr><w:contextualSpacing/></w:pPr></w:style>",
    );
    let body = table(&[paragraph(""), paragraph(OFF), paragraph(ON)]);
    let engine = open(&package(&styles, &body).bytes());
    let table = lower(&engine, &RenderEnv::default());
    assert_eq!(attrs(&table, 0, 0).contextual_spacing, Some(true));
    assert_eq!(edges(&table, 0, 0), KEPT);
    assert_eq!(edges(&table, 1, 0), KEPT);
    assert_eq!(edges(&table, 2, 0), TRIMMED);
}

#[test]
fn uses_live_style_after_restyling() {
    let cell = |id: &str, properties: &str| {
        paragraph(properties).replacen("<w:p>", &format!(r#"<w:p w14:paraId="{id}">"#), 1)
    };
    let body = table(&[
        cell(
            "00000A01",
            r#"<w:pStyle w:val="Normal"/><w:contextualSpacing/>"#,
        ),
        cell("00000A02", r#"<w:pStyle w:val="Other"/>"#),
        cell(
            "00000A03",
            r#"<w:pStyle w:val="Other"/><w:contextualSpacing/>"#,
        ),
    ]);
    let package = package(&format!("{NORMAL}{OTHER}"), &body);
    let engine = open(&package.bytes());
    let styles = StyleResolver::from_parts(&package.parts()).unwrap();
    let env = RenderEnv::default();
    let before = lower(&engine, &env);
    assert_eq!(edges(&before, 0, 0), TRIMMED);
    assert_eq!(edges(&before, 2, 0), KEPT);
    for (id, style) in [
        ("00000A01", "Other"),
        ("00000A02", "Normal"),
        ("00000A03", "Normal"),
    ] {
        engine
            .doc()
            .restyle_paragraphs(
                &EditCtx::local("", ""),
                &ParaSelector::One(id.to_owned()),
                style,
                &styles,
            )
            .unwrap();
    }
    let table = lower(&engine, &env);
    assert_eq!(attrs(&table, 0, 0).style_id.as_deref(), Some("Other"));
    assert_eq!(edges(&table, 0, 0), KEPT);
    assert_eq!(attrs(&table, 1, 0).style_id.as_deref(), Some("Normal"));
    assert_eq!(attrs(&table, 1, 0).contextual_spacing, Some(true));
    assert_eq!(edges(&table, 1, 0), KEPT);
    assert_eq!(edges(&table, 2, 0), TRIMMED);
}

#[test]
fn header_with_a_cell_like_name_keeps_spacing() {
    let header = format!("<w:hdr {}>{}</w:hdr>", fixture::NS, paragraph(ON));
    let bytes = package(NORMAL, "<w:p/>")
        .part("header1.xml", "r0c0", "header", "header", &header)
        .bytes();
    let engine = open(&bytes);
    let blocks = yrs_doc_to_layout_blocks(engine.doc(), "hf:r0c0", &RenderEnv::default()).unwrap();
    let LayoutBlock::Paragraph(paragraph) = &blocks[0] else {
        panic!("expected header paragraph");
    };
    let spacing = paragraph.attrs.as_ref().unwrap().spacing.as_ref().unwrap();
    assert_eq!((spacing.before.unwrap(), spacing.after.unwrap()), KEPT);
}

#[test]
fn unstyled_inserted_fragment_trims_contextual_spacing() {
    let engine = open(&package(NORMAL, "<w:p/>").bytes());
    let properties = json!({
        "spaceBefore": 60, "spaceAfter": 120, "contextualSpacing": true
    });
    let fragment = json!({"tblPr": {}, "grid": [3000], "rows": [
        {"trPr": {}, "cells": [{"tcPr": {}, "content": [
            {"kind": "text", "text": "X", "attributes": {}},
            {"kind": "pilcrow", "properties": properties, "attributes": {}}
        ]}]}
    ]});
    engine
        .doc()
        .insert_table_fragment(&EditCtx::local("", ""), Position::new("body", 0), &fragment)
        .unwrap();
    let table = lower(&engine, &RenderEnv::default());
    assert_eq!(attrs(&table, 0, 0).contextual_spacing, Some(true));
    assert_eq!(edges(&table, 0, 0), TRIMMED);
}

#[test]
fn styled_fragments_trim_direct_but_keep_inherited_contextual_spacing() {
    let styles = format!(
        r#"{NORMAL}<w:style w:type="table" w:styleId="Grid"><w:pPr><w:contextualSpacing/></w:pPr></w:style>"#
    );
    let engine = open(&package(&styles, "<w:p/>").bytes());
    let row = |original: serde_json::Value| {
        json!({"trPr": {}, "cells": [{"tcPr": {}, "content": [
            {"kind": "text", "text": "X", "attributes": {}},
            {"kind": "pilcrow", "properties": {"_originalFormatting": original}, "attributes": {}}
        ]}]})
    };
    let direct = row(json!({"spaceBefore": 60, "spaceAfter": 120, "contextualSpacing": true}));
    let inherited = row(json!({"spaceBefore": 60, "spaceAfter": 120}));
    engine
        .doc()
        .insert_table_fragment(
            &EditCtx::local("", ""),
            Position::new("body", 0),
            &json!({"tblPr": {"styleId": "Grid"}, "grid": [3000], "rows": [direct, inherited]}),
        )
        .unwrap();
    let table = lower(&engine, &RenderEnv::default());
    assert_eq!(attrs(&table, 0, 0).contextual_spacing, Some(true));
    assert_eq!(edges(&table, 0, 0), TRIMMED);
    assert_eq!(attrs(&table, 1, 0).contextual_spacing, Some(true));
    assert_eq!(edges(&table, 1, 0), KEPT);
}

#[test]
fn preview_matches_full_open() {
    let body = table(&[paragraph(ON), paragraph(OFF)]) + &paragraph("").repeat(4);
    let env = RenderEnv::default();
    for (allow, expected) in [(false, TRIMMED), (true, KEPT)] {
        let bytes = with_table_spacing(&body, allow);
        let engine = open(&bytes);
        let preview = EngineSession::new(76403);
        assert!(seed_docx_preview(preview.doc(), &bytes, 2).unwrap());
        let full = lower(&engine, &env);
        let partial = lower(&preview, &env);
        assert_eq!(edges(&full, 0, 0), expected);
        assert_eq!(edges(&partial, 0, 0), edges(&full, 0, 0));
        assert_eq!(edges(&partial, 1, 0), edges(&full, 1, 0));
    }
}

#[test]
fn preview_and_peer_match_full_table_layout() {
    let cell = paragraph(ON).replacen("<w:p>", r#"<w:p w14:paraId="00000A01">"#, 1);
    let body = table(&[cell]) + &paragraph("").repeat(4);
    let env = RenderEnv::default();
    let mode_12 = with_settings(NORMAL, &body, "settings.xml", &settings(12, ""));
    for (bytes, expected) in [
        (package(NORMAL, &body).bytes(), TRIMMED),
        (unlinked_settings(&body).bytes(), KEPT),
        (mode_12.bytes(), KEPT),
        (relocated_main(&body, "settings.xml"), KEPT),
        (relocated_main(&body, "/word/settings.xml"), KEPT),
    ] {
        let engine = open(&bytes);
        let full = lower(&engine, &env);
        assert_eq!(edges(&full, 0, 0), expected);

        let preview = EngineSession::new(76403);
        assert!(seed_docx_preview(preview.doc(), &bytes, 2).unwrap());
        assert_eq!(json!(lower(&preview, &env)), json!(full));

        let peer = EngineSession::new(76404);
        let state = engine.doc().encode_state_as_update_v1();
        let metadata = engine.doc().encode_peer_metadata().unwrap();
        let prepared = peer
            .doc()
            .prepare_peer_bootstrap(&state, &metadata, Some(bytes.into()))
            .unwrap();
        peer.doc().install_peer_bootstrap(prepared, 17).unwrap();
        peer.doc().apply_update_v1(&state).unwrap();
        assert_eq!(json!(lower(&peer, &env)), json!(full));
    }
}

mod cell_spacing_round_trip {
    use super::*;
    use docx_edit::{EditingDoc, PeerMetadataError, ResolvedStyleProjection};
    use serde_json::Value;
    use yrs::Any;

    const CELL: &str = "body:t0:r0c0";
    const FIRST: &str = "00000A01";
    const EMPTY: &str = "<w:docDefaults><w:pPrDefault/></w:docDefaults>";
    const SPACING: &str = r#"<w:spacing w:before="240" w:after="240"/><w:contextualSpacing/>"#;

    fn body() -> String {
        let p = |id, text| {
            fixture::para(
                id,
                &format!(
                    r#"<w:pPr><w:pStyle w:val="Normal"/>{SPACING}</w:pPr>{}"#,
                    fixture::run(text)
                ),
            )
        };
        table(&[p(FIRST, "A") + &p("00000A02", "B")])
    }

    fn source(defaults: &str) -> Vec<u8> {
        let styles = format!(
            r#"{defaults}
               <w:style w:type="paragraph" w:default="1" w:styleId="Normal">
                 <w:name w:val="Normal"/><w:pPr>{SPACING}</w:pPr>
               </w:style>
               <w:style w:type="paragraph" w:styleId="Other">
                 <w:name w:val="Other"/><w:pPr>{SPACING}</w:pPr>
               </w:style>"#
        );
        package(&styles, &body()).bytes()
    }

    fn session(bytes: &[u8], seed: bool) -> EditSessionCore {
        let host = Host::new(Arc::new(|| 0), Arc::new(|| 7), Arc::new(|| 0.0));
        let session = EditSessionCore::new(7, host);
        session.open_docx(bytes, seed, None, None).unwrap();
        session
    }

    fn layout(blocks: &str) -> TableBlock {
        let mut blocks: Vec<LayoutBlock> = serde_json::from_str(blocks).unwrap();
        let LayoutBlock::Table(table) = blocks.remove(0) else {
            panic!("expected table");
        };
        table
    }

    fn live(session: &EditSessionCore) -> TableBlock {
        layout(&session.yrs_blocks_for_story("body", "{}").unwrap())
    }

    fn export(bytes: &[u8], paragraphs: &str, plan: &str) -> Vec<u8> {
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
        let mut document = json!(package.document);
        document.as_object_mut().unwrap().remove("sections");
        let cell = &mut document["content"][0]["rows"][0]["cells"][0]["content"];
        let paragraphs: Vec<Value> = serde_json::from_str(paragraphs).unwrap();
        assert_eq!(paragraphs.len(), 2);
        for (index, paragraph) in paragraphs.iter().enumerate() {
            let properties = &paragraph["properties"];
            let mut formatting = properties["_originalFormatting"].clone();
            formatting["styleId"] = properties["pStyle"].clone();
            cell[index]["formatting"] = formatting;
        }
        let mut plan: Value = serde_json::from_str(plan).unwrap();
        for part in plan["splicedParts"].as_array_mut().unwrap() {
            part.as_object_mut().unwrap().remove("sectionOnly");
            for entry in part["paragraphs"].as_array_mut().unwrap() {
                *entry = entry[0].take();
            }
        }
        let request = serde_json::from_value(json!({
            "determinism": {"seed": "0".repeat(64), "now": "2026-01-01T00:00:00.000Z"},
            "document": document,
            "relationshipEntries": package.relationship_entries,
            "options": {"updateModifiedDate": false},
            "paragraphIds": {
                "assignments": plan["assignments"],
                "patchedParts": plan["patchedParts"],
                "splicedParts": plan["splicedParts"]
            }
        }))
        .unwrap();
        docx_parse::write_docx_s13(request, bytes).unwrap()
    }

    fn initial(table: &TableBlock, defaults: &str) {
        assert_eq!(edges(table, 0, 0), (0.0, 16.0));
        assert_eq!(edges(table, 0, 1), (16.0, 0.0));
        if defaults.is_empty() {
            let spacing = attrs(table, 0, 0).spacing.as_ref().unwrap();
            assert!((spacing.line.unwrap() - 278.0 / 240.0).abs() < 1e-9);
            assert_eq!(spacing.line_rule.as_deref(), Some("auto"));
        }
    }

    fn check(style: &str, table: TableBlock, saved: &[u8], normal_before: f64) {
        let reopened = live(&session(saved, true));
        if style == "Other" {
            assert_eq!(edges(&table, 0, 0).0, 16.0, "Other must keep 240 twips");
        } else {
            assert_eq!(edges(&table, 0, 0).0, normal_before);
        }
        assert_eq!(attrs(&table, 0, 0).style_id.as_deref(), Some(style));
        assert_eq!(attrs(&table, 0, 1).style_id.as_deref(), Some("Normal"));
        assert_eq!(json!(table), json!(reopened), "live vs reopened {style}");
    }

    fn check_session(
        bytes: &[u8],
        editor: &EditSessionCore,
        style: &str,
        table: TableBlock,
        normal_before: f64,
    ) {
        let saved = export(
            bytes,
            &editor.paragraphs(CELL).unwrap(),
            &editor.paragraph_save_plan().unwrap(),
        );
        check(style, table, &saved, normal_before);
    }

    fn via_session(normal_before: f64, change: impl Fn(&EditSessionCore, &str)) {
        for defaults in [EMPTY, ""] {
            let bytes = source(defaults);
            let editor = session(&bytes, true);
            initial(&live(&editor), defaults);
            for style in ["Other", "Normal"] {
                change(&editor, style);
                check_session(&bytes, &editor, style, live(&editor), normal_before);
            }
        }
    }

    #[test]
    fn restyle_via_session_matches_reopen() {
        via_session(0.0, |editor, style| {
            editor
                .apply_paragraph_style(CELL, FIRST, 0, FIRST, 1, style, None, None)
                .unwrap();
        });
    }

    #[test]
    fn restyle_via_session_batch_matches_reopen() {
        via_session(16.0, |editor, style| {
            let request = json!({
                "expectVersion": editor.version(),
                "steps": [{"op": "setParagraphStyle", "target": {"story": CELL, "paraId": FIRST},
                           "styleId": style}]
            });
            let reply = editor.apply_edits_json(&request.to_string()).unwrap();
            let result: Value = serde_json::from_str(&reply).unwrap();
            assert_eq!(result["applied"], true, "{result}");
        });
    }

    fn delta(attributes: impl Fn(&str) -> Value) {
        via_session(0.0, |editor, style| {
            let json = attributes(style).to_string();
            editor
                .set_paragraph_attrs(CELL, FIRST, 0, FIRST, 1, &json, None, None)
                .unwrap();
        });
    }

    #[test]
    fn restyle_via_paragraph_attrs_p_style_matches_reopen() {
        delta(|style| json!({"pStyle": style}));
    }

    #[test]
    fn restyle_via_paragraph_attrs_other_p_style_matches_reopen() {
        delta(|style| json!({"other": {"pStyle": style}}));
    }

    #[test]
    fn restyle_via_paragraph_attr_p_style_matches_reopen() {
        via_session(0.0, |editor, style| {
            editor
                .set_paragraph_attr(FIRST, "pStyle", &json!(style).to_string())
                .unwrap();
        });
    }

    #[test]
    fn restyle_via_raw_p_style_matches_reopen() {
        via_session(0.0, |editor, style| {
            let ops = json!([{"op": "setEmbedAttr", "index": 1, "key": "pStyle", "value": style}]);
            editor.apply_raw_ops(CELL, &ops.to_string()).unwrap();
        });
    }

    fn via_engine(
        cases: &[&str],
        normal_before: f64,
        change: impl Fn(&EditingDoc, &ParaSelector, &str, &StyleResolver),
    ) {
        for defaults in cases {
            let bytes = source(defaults);
            let engine = open(&bytes);
            let parts = ooxml_opc::unzip_parts(&bytes).unwrap();
            let styles = StyleResolver::from_parts(&parts).unwrap();
            let selector = ParaSelector::One(FIRST.to_owned());
            let env = RenderEnv::default();
            let current = || layout(&engine.lower_story_json("body", &env).unwrap());
            initial(&current(), defaults);
            for style in ["Other", "Normal"] {
                change(engine.doc(), &selector, style, &styles);
                let table = current();
                let exporter = session(&bytes, false);
                exporter
                    .load(&engine.doc().encode_state_as_update_v1())
                    .unwrap();
                check_session(&bytes, &exporter, style, table, normal_before);
            }
        }
    }

    #[test]
    fn restyle_via_engine_batch_matches_reopen() {
        use docx_edit::{EditOperation, EditRequest, EditStep, ParagraphTarget, UndoSession};

        for defaults in [EMPTY, ""] {
            let undo = UndoSession::new();
            via_engine(&[defaults], 16.0, |doc, _, style, _| {
                let request = EditRequest {
                    expect_version: doc.version(),
                    source: docx_edit::EditSource::Host,
                    history: docx_edit::EditHistory::Separate,
                    steps: vec![EditStep::new(EditOperation::SetParagraphStyle {
                        target: ParagraphTarget {
                            story: CELL.to_owned(),
                            para_id: FIRST.to_owned(),
                        },
                        style_id: style.to_owned(),
                    })],
                };
                assert!(doc.apply_edits(&request, &undo).unwrap().unwrap().applied);
            });
        }
    }

    #[test]
    fn restyle_paragraphs_matches_reopen() {
        via_engine(&[EMPTY, ""], 0.0, |doc, selector, style, styles| {
            doc.restyle_paragraphs(&EditCtx::local("", ""), selector, style, styles)
                .unwrap();
        });
    }

    #[test]
    fn restyle_via_resolved_style_projection_matches_reopen() {
        via_engine(&[EMPTY], 0.0, |doc, selector, style, _| {
            let projection = ResolvedStyleProjection {
                style_id: style.to_owned(),
                known: true,
                paragraph_attrs: [
                    ("spaceBefore".into(), Any::Number(240.0)),
                    ("spaceAfter".into(), Any::Number(240.0)),
                    ("contextualSpacing".into(), Any::Bool(true)),
                ]
                .into(),
                ..Default::default()
            };
            doc.apply_paragraph_style(&EditCtx::local("", ""), selector, &projection)
                .unwrap();
        });
    }

    #[test]
    fn preview_and_peer_match_full_open_with_relocated_main_part() {
        let bytes = relocated_main(&(body() + &paragraph("").repeat(4)), "settings.xml");
        let env = RenderEnv::default();
        let engine = open(&bytes);
        let full = lower(&engine, &env);
        for index in 0..2 {
            assert_eq!(edges(&full, 0, index), (16.0, 16.0));
        }
        let preview = EngineSession::new(76403);
        assert!(seed_docx_preview(preview.doc(), &bytes, 2).unwrap());
        let partial = lower(&preview, &env);
        assert_eq!(edges(&partial, 0, 0).0, 16.0);
        assert_eq!(json!(partial), json!(full));
        assert!(matches!(
            preview.doc().encode_peer_metadata(),
            Err(PeerMetadataError::MissingSource)
        ));

        let peer = EngineSession::new(76404);
        let state = engine.doc().encode_state_as_update_v1();
        let metadata = engine.doc().encode_peer_metadata().unwrap();
        let prepared = peer
            .doc()
            .prepare_peer_bootstrap(&state, &metadata, Some(bytes.into()))
            .unwrap();
        peer.doc().install_peer_bootstrap(prepared, 17).unwrap();
        peer.doc().apply_update_v1(&state).unwrap();
        assert_eq!(json!(lower(&peer, &env)), json!(full));
    }
}
