//! A right aligned floating table in balanced columns, whose wrapping narrows
//! the text that decides which column the table lands in.

use super::equal_column_pictures::{assert_input_matches_fresh, measured_body};
use super::lowering_pages::{p, r, with_body, with_body_and_note};
use super::*;

const WRAPPED: &str = "20000000";
const NOTE_REFERENCE: &str = r#"<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="1"/></w:r>"#;

fn section(columns: &str) -> String {
    format!(
        r#"<w:sectPr><w:type w:val="continuous"/><w:pgSz w:w="12240" w:h="8000"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="300" w:footer="300" w:gutter="0"/>{columns}</w:sectPr>"#
    )
}

/// `before` lines, the table `width` twips wide, a paragraph of 30 words that
/// ends in `reference` and three lines in a section of `columns`, then another
/// section.
fn body(before: usize, width: u32, columns: &str, reference: &str) -> String {
    let lines = |base: u32, count: usize, text: &str| {
        (0..count)
            .map(|index| p(&format!("{:08X}", base + index as u32), &r(text)))
            .collect::<String>()
    };
    format!(
        r#"{}<w:tbl><w:tblPr><w:tblpPr w:leftFromText="141" w:rightFromText="141" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="100" w:tblpY="1"/><w:tblW w:w="{width}" w:type="dxa"/><w:jc w:val="right"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="800" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr><w:p/></w:tc></w:tr></w:tbl>{}{}<w:p><w:pPr>{}</w:pPr></w:p>{}{}"#,
        lines(0x1000_0000, before, "Short line."),
        p(WRAPPED, &format!("{}{reference}", r(&"word ".repeat(30)))),
        lines(0x3000_0000, 3, "After text line."),
        section(columns),
        p("40000000", &r("Next section.")),
        section(""),
    )
}

const TWO_COLUMNS: &str = r#"<w:cols w:num="2" w:space="360"/>"#;

#[test]
fn a_right_margin_table_between_balanced_columns_always_lays_out() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    let font = docx_layout::register_measure_font_bytes(lowering_pages::FONT).unwrap();
    let mut failed = Vec::new();
    for before in 9..16 {
        for width in [2000, 3000] {
            let bytes = with_body(&body(before, width, TWO_COLUMNS, ""));
            let engine = seeded_engine(9820, &bytes);
            let request = lowering_pages::region_request(&engine, &bytes, font).to_string();
            engine.set_local_lowering(true);
            if let Err(error) = engine.layout_document_with_regions_retained(&request) {
                failed.push((before, width, error));
            }
        }
    }
    assert!(failed.is_empty(), "{failed:?}");
}

#[test]
fn a_cycling_right_margin_table_settles_where_its_text_wraps() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    for width in [2000, 3000] {
        let bytes = with_body(&body(13, width, TWO_COLUMNS, ""));
        let engine = seeded_engine(9821, &bytes);
        let mut prepared = measured_body(&engine, &bytes);
        let mut settle = || {
            crate::engine::stabilize_flow_wrapping(
                &mut prepared.input,
                &prepared.regions,
                &prepared.measurement,
                &mut Default::default(),
                |input, _| docx_layout::place::layout_document(input),
            )
            .unwrap();
            let measures = prepared
                .input
                .measured
                .iter()
                .map(|measured| serde_json::to_value(&measured.measure).unwrap())
                .collect::<Vec<_>>();
            (measures[14]["lines"][0]["rightOffset"].as_f64(), measures)
        };
        let settled = settle();
        assert!(settled.0.is_some_and(|offset| offset > 0.0), "{settled:?}");
        assert_eq!(settle(), settled, "settling again");
    }
}

#[test]
fn edits_beside_a_right_margin_table_lay_out_as_a_fresh_open_does() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    for (client_id, columns, reference) in [
        (9822, TWO_COLUMNS, ""),
        (9823, TWO_COLUMNS, NOTE_REFERENCE),
        (9824, "", ""),
    ] {
        let body = body(13, 3000, columns, reference);
        let bytes = with_body_and_note(&body, &p("50000000", &r("Note text.")));
        let engine = seeded_engine(client_id, &bytes);
        let mut host = opened(&engine, &bytes).seeded(client_id, bytes.clone());
        let check = |host: &mut CommandHost<'_>, label: &str| {
            assert_input_matches_fresh(host, client_id, &bytes, &format!("{client_id}: {label}"));
        };
        check(&mut host, "open");
        let at = paragraph_start(&engine, WRAPPED);
        host.command("body", at, at, Some("x"));
        check(&mut host, "typing beside the table");
        host.command("body", at, at + 1, None);
        check(&mut host, "deleting it again");
        let typed = "more words ".repeat(12);
        host.command("body", at, at, Some(&typed));
        check(&mut host, "growing the paragraph");
        host.command("body", at, at + typed.len() as u32, None);
        check(&mut host, "shrinking it again");
        engine
            .split_resident_paragraph(crate::Position::new("body", 5))
            .unwrap();
        host.relayout(Some("body"));
        check(&mut host, "enter above the table");
    }
}

#[test]
fn only_right_margin_tables_in_columns_can_remeasure_the_flow() {
    let fonts = docx_layout::MeasureFonts::default();
    let _scope = fonts.enter();
    for (columns, remeasures) in [(TWO_COLUMNS, true), ("", false)] {
        let bytes = with_body(&body(1, 3000, columns, ""));
        let engine = seeded_engine(9825, &bytes);
        let prepared = measured_body(&engine, &bytes);
        assert_eq!(
            crate::engine::flow_wrapping_remeasures(
                prepared
                    .input
                    .measured
                    .iter()
                    .map(|measured| &measured.block),
                &prepared.input.options,
                &prepared.regions,
            ),
            remeasures
        );
    }
}
