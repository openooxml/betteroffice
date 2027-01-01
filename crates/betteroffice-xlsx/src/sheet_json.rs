//! bounded readers for the per-sheet JSON a peer can put in the shared
//! document. every cap is charged while the payload streams, so an oversized
//! graph is refused instead of being materialized first and rejected after.

use xlsx_model::old_text::{TextReader, read_whole, to_text};
use xlsx_model::{ChartRef, Hyperlink, MAX_COLS, MAX_ROWS, SheetChart, old_text_fields};

pub(crate) const MAX_CHARTS_PER_SHEET: usize = 4_096;
/// upper bound on the anchor index a chart may claim, matching the parser's
/// per-drawing anchor cap.
pub(crate) const MAX_CHART_ANCHORS_PER_DRAWING: usize = 4_096;
pub(crate) const MAX_CHART_REFS_PER_CHART: usize = 16_384;
pub(crate) const MAX_CHART_FIELD_BYTES: usize = 32_767;
/// upper bound on one sheet's encoded chart state: [`MAX_CHARTS_PER_SHEET`] at
/// a realistic 2 KiB per chart. a charted workbook needs three orders of
/// magnitude less.
pub(crate) const MAX_CHART_STATE_BYTES: usize = 8 * 1024 * 1024;
pub(crate) const MAX_HYPERLINKS_PER_SHEET: usize = 65_536;
pub(crate) const MAX_HYPERLINK_FIELD_BYTES: usize = 32_767;
pub(crate) const MAX_HYPERLINK_VALUE_BYTES: usize = 4 * MAX_HYPERLINK_FIELD_BYTES * 6 + 512;
/// upper bound on one sheet's encoded hyperlink state, sized the same way:
/// [`MAX_HYPERLINKS_PER_SHEET`] at a realistic 256 bytes per link.
pub(crate) const MAX_HYPERLINK_STATE_BYTES: usize = 16 * 1024 * 1024;

const TOO_MANY_CHARTS: &str = "sheet has too many charts";
const CHART_UNNAMED: &str = "sheet chart does not name its part and drawing";
const CHART_TOO_LARGE: &str = "sheet chart exceeds its size limit";
const CHART_REF_TOO_LONG: &str = "sheet chart reference exceeds its length limit";
const TOO_MANY_HYPERLINKS: &str = "sheet has too many hyperlinks";
const HYPERLINK_OUT_OF_BOUNDS: &str = "sheet hyperlink range is out of bounds";
const HYPERLINK_NO_DESTINATION: &str = "sheet hyperlink has no destination";
const HYPERLINK_FIELD_TOO_LONG: &str = "sheet hyperlink field exceeds its length limit";

pub(crate) fn check_chart_state_size(json: &str) -> Result<(), String> {
    if json.len() > MAX_CHART_STATE_BYTES {
        return Err("sheet chart state exceeds its size limit".to_string());
    }
    Ok(())
}

pub(crate) fn check_hyperlink_state_size(json: &str) -> Result<(), String> {
    if json.len() > MAX_HYPERLINK_STATE_BYTES {
        return Err("sheet hyperlink state exceeds its size limit".to_string());
    }
    Ok(())
}

/// read a sheet's charts, refusing the payload the moment it outgrows a cap.
pub(crate) fn decode_charts(json: &str) -> Result<Vec<SheetChart>, String> {
    check_chart_state_size(json)?;
    read_whole(json, |r| {
        bounded_list(r, MAX_CHARTS_PER_SHEET, TOO_MANY_CHARTS, read_chart)
    })
    .map_err(|error| format!("sheet charts are invalid: {error}"))
}

/// read a sheet's hyperlinks under the same discipline as [`decode_charts`].
pub(crate) fn decode_hyperlinks(json: &str) -> Result<Vec<Hyperlink>, String> {
    check_hyperlink_state_size(json)?;
    let hyperlinks = read_whole(json, |r| {
        bounded_list(
            r,
            MAX_HYPERLINKS_PER_SHEET,
            TOO_MANY_HYPERLINKS,
            read_hyperlink,
        )
    })
    .map_err(|error| format!("sheet hyperlinks are invalid: {error}"))?;
    if to_text(&hyperlinks) != json {
        return Err("sheet hyperlinks are not canonical JSON".to_string());
    }
    Ok(hyperlinks)
}

fn bounded_list<T>(
    r: &mut TextReader<'_>,
    limit: usize,
    message: &str,
    read: impl Fn(&mut TextReader<'_>) -> Result<T, String>,
) -> Result<Vec<T>, String> {
    let mut values = Vec::new();
    r.list(|r| {
        if values.len() >= limit {
            return Err(message.to_string());
        }
        values.push(read(r)?);
        Ok(())
    })?;
    Ok(values)
}

fn bounded_text(r: &mut TextReader<'_>, limit: usize, message: &str) -> Result<String, String> {
    let text = r.str()?;
    if text.len() > limit {
        return Err(message.to_string());
    }
    Ok(text)
}

fn bounded_option(
    r: &mut TextReader<'_>,
    limit: usize,
    message: &str,
) -> Result<Option<String>, String> {
    if r.null() {
        return Ok(None);
    }
    bounded_text(r, limit, message).map(Some)
}

fn read_chart(r: &mut TextReader<'_>) -> Result<SheetChart, String> {
    let text = |r: &mut TextReader<'_>| bounded_text(r, MAX_CHART_FIELD_BYTES, CHART_TOO_LARGE);
    let references = |r: &mut TextReader<'_>| {
        bounded_list(r, MAX_CHART_REFS_PER_CHART, CHART_TOO_LARGE, read_chart_ref)
    };
    let xml =
        |r: &mut TextReader<'_>| bounded_option(r, xlsx_parse::MAX_TREE_BYTES, CHART_TOO_LARGE);
    let chart = old_text_fields!(r => SheetChart {
        part "part" = text, drawing "drawing" = text, anchor_index "anchorIndex",
        anchor "anchor", refs "refs" = references, raw_xml "rawXml" = xml default,
    });
    if chart.part.is_empty() || chart.drawing.is_empty() {
        return Err(CHART_UNNAMED.to_string());
    }
    Ok(chart)
}

fn read_chart_ref(r: &mut TextReader<'_>) -> Result<ChartRef, String> {
    let text = |r: &mut TextReader<'_>| bounded_text(r, MAX_CHART_FIELD_BYTES, CHART_REF_TOO_LONG);
    Ok(old_text_fields!(r => ChartRef { kind "kind", formula "formula" = text }))
}

fn read_hyperlink(r: &mut TextReader<'_>) -> Result<Hyperlink, String> {
    let field = |r: &mut TextReader<'_>| {
        bounded_option(r, MAX_HYPERLINK_FIELD_BYTES, HYPERLINK_FIELD_TOO_LONG)
    };
    let hyperlink = old_text_fields!(r => Hyperlink {
        range "range", external_target "external_target" = field default,
        location "location" = field default, tooltip "tooltip" = field default,
        display "display" = field default,
    });
    let range = hyperlink.range;
    if range.start.row > range.end.row
        || range.start.col > range.end.col
        || range.end.row >= MAX_ROWS
        || range.end.col >= MAX_COLS
    {
        return Err(HYPERLINK_OUT_OF_BOUNDS.to_string());
    }
    if [&hyperlink.external_target, &hyperlink.location]
        .into_iter()
        .all(|target| target.as_deref().is_none_or(str::is_empty))
    {
        return Err(HYPERLINK_NO_DESTINATION.to_string());
    }
    Ok(hyperlink)
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::alloc::{GlobalAlloc, Layout, System};
    use std::cell::Cell;
    use xlsx_model::{
        AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, CellRange, CellRef, ChartAnchor,
        ChartRefKind,
    };

    thread_local! {
        static LIVE: Cell<usize> = const { Cell::new(0) };
        static PEAK: Cell<usize> = const { Cell::new(0) };
    }

    /// `System`, plus a per-thread high-water mark so a test can assert what a
    /// payload actually costs before it is refused.
    struct PeakAlloc;

    unsafe impl GlobalAlloc for PeakAlloc {
        unsafe fn alloc(&self, layout: Layout) -> *mut u8 {
            let _ = LIVE.try_with(|live| {
                let value = live.get().saturating_add(layout.size());
                live.set(value);
                let _ = PEAK.try_with(|peak| peak.set(peak.get().max(value)));
            });
            unsafe { System.alloc(layout) }
        }

        unsafe fn dealloc(&self, ptr: *mut u8, layout: Layout) {
            let _ = LIVE.try_with(|live| live.set(live.get().saturating_sub(layout.size())));
            unsafe { System.dealloc(ptr, layout) }
        }
    }

    #[global_allocator]
    static ALLOCATOR: PeakAlloc = PeakAlloc;

    fn peak_bytes<T>(body: impl FnOnce() -> T) -> usize {
        LIVE.with(|live| live.set(0));
        PEAK.with(|peak| peak.set(0));
        let value = body();
        let peak = PEAK.with(Cell::get);
        drop(value);
        peak
    }

    fn hostile_charts(count: usize) -> String {
        const ELEMENT: &str = r#"{"part":"a","drawing":"b","anchorIndex":0,"anchor":{"kind":"absolute","pos":{"x":0,"y":0},"extent":{"cx":0,"cy":0}},"refs":[]}"#;
        let mut json = String::with_capacity(count * (ELEMENT.len() + 1) + 2);
        json.push('[');
        for index in 0..count {
            if index > 0 {
                json.push(',');
            }
            json.push_str(ELEMENT);
        }
        json.push(']');
        json
    }

    fn chart(refs: usize) -> SheetChart {
        SheetChart {
            raw_xml: None,
            part: "xl/charts/chart1.xml".to_string(),
            drawing: "xl/drawings/drawing1.xml".to_string(),
            anchor_index: 0,
            anchor: ChartAnchor::TwoCell {
                from: AnchorCell {
                    col: 1,
                    col_off: 2,
                    row: 3,
                    row_off: 4,
                },
                to: AnchorCell {
                    col: 9,
                    col_off: 8,
                    row: 7,
                    row_off: 6,
                },
                edit_as: AnchorEditAs::OneCell,
            },
            refs: (0..refs)
                .map(|index| ChartRef {
                    kind: ChartRefKind::Values,
                    formula: format!("Sheet1!$B${index}"),
                })
                .collect(),
        }
    }

    fn hyperlink() -> Hyperlink {
        Hyperlink {
            range: CellRange::new(CellRef::new(0, 0), CellRef::new(3, 3)),
            external_target: Some("https://example.com".to_string()),
            location: None,
            tooltip: Some("go".to_string()),
            display: None,
        }
    }

    #[test]
    fn every_anchor_and_reference_kind_round_trips_through_the_bounded_reader() {
        let anchors = [
            ChartAnchor::TwoCell {
                from: AnchorCell::default(),
                to: AnchorCell::default(),
                edit_as: AnchorEditAs::TwoCell,
            },
            ChartAnchor::TwoCell {
                from: AnchorCell::default(),
                to: AnchorCell::default(),
                edit_as: AnchorEditAs::OneCell,
            },
            ChartAnchor::TwoCell {
                from: AnchorCell::default(),
                to: AnchorCell::default(),
                edit_as: AnchorEditAs::Absolute,
            },
            ChartAnchor::OneCell {
                from: AnchorCell::default(),
                extent: AnchorExtent { cx: 5, cy: 6 },
            },
            ChartAnchor::Absolute {
                pos: AnchorPos { x: 7, y: 8 },
                extent: AnchorExtent { cx: 9, cy: 10 },
            },
        ];
        let kinds = [
            ChartRefKind::SeriesName,
            ChartRefKind::Categories,
            ChartRefKind::Values,
            ChartRefKind::BubbleSize,
            ChartRefKind::Title,
            ChartRefKind::DataLabels,
            ChartRefKind::Other,
        ];
        let charts = anchors
            .into_iter()
            .enumerate()
            .map(|(index, anchor)| SheetChart {
                raw_xml: None,
                anchor,
                anchor_index: index,
                refs: kinds
                    .iter()
                    .map(|&kind| ChartRef {
                        kind,
                        formula: "Sheet1!$A$1".to_string(),
                    })
                    .collect(),
                ..chart(0)
            })
            .collect::<Vec<_>>();
        let json = serde_json::to_string(&charts).unwrap();
        assert_eq!(decode_charts(&json).unwrap(), charts);
        assert_eq!(decode_charts("[]").unwrap(), Vec::<SheetChart>::new());
    }

    #[test]
    fn hyperlinks_round_trip_through_the_bounded_reader() {
        let hyperlinks = vec![
            hyperlink(),
            Hyperlink {
                external_target: None,
                location: Some("Sheet2!A1".to_string()),
                display: Some("jump".to_string()),
                ..hyperlink()
            },
        ];
        let json = serde_json::to_string(&hyperlinks).unwrap();
        assert_eq!(decode_hyperlinks(&json).unwrap(), hyperlinks);
    }

    #[test]
    fn hyperlink_reader_accepts_legacy_fields_and_anchors_but_refuses_noncanonical_json() {
        for field in 0..4 {
            let mut link = hyperlink();
            link.location = Some("Sheet2!A1".into());
            match field {
                0 => link.external_target = Some(String::new()),
                1 => link.location = Some(String::new()),
                2 => link.tooltip = Some(String::new()),
                _ => link.display = Some(String::new()),
            }
            assert_eq!(
                decode_hyperlinks(&serde_json::to_string(std::slice::from_ref(&link)).unwrap())
                    .unwrap(),
                vec![link]
            );
        }
        let mut link = hyperlink();
        link.range = CellRange::parse_a1("$A$1").unwrap();
        assert_eq!(
            decode_hyperlinks(&serde_json::to_string(std::slice::from_ref(&link)).unwrap())
                .unwrap(),
            vec![link]
        );
        let canonical = serde_json::to_string(&[hyperlink()]).unwrap();
        for json in [format!(" {canonical}"), canonical.replace("null", " null")] {
            assert!(decode_hyperlinks(&json).is_err());
        }
    }

    #[test]
    fn oversized_collections_are_refused_before_the_graph_is_built() {
        let charts = vec![chart(0); MAX_CHARTS_PER_SHEET + 1];
        let json = serde_json::to_string(&charts).unwrap();
        assert!(json.len() < MAX_CHART_STATE_BYTES);
        assert!(decode_charts(&json).unwrap_err().contains(TOO_MANY_CHARTS));

        let refs = vec![chart(MAX_CHART_REFS_PER_CHART + 1)];
        let json = serde_json::to_string(&refs).unwrap();
        assert!(json.len() < MAX_CHART_STATE_BYTES);
        assert!(decode_charts(&json).unwrap_err().contains(CHART_TOO_LARGE));

        let hyperlinks = vec![hyperlink(); MAX_HYPERLINKS_PER_SHEET + 1];
        let json = serde_json::to_string(&hyperlinks).unwrap();
        assert!(json.len() < MAX_HYPERLINK_STATE_BYTES);
        assert!(
            decode_hyperlinks(&json)
                .unwrap_err()
                .contains(TOO_MANY_HYPERLINKS)
        );
    }

    #[test]
    fn oversized_state_is_refused_without_parsing() {
        let json = " ".repeat(MAX_CHART_STATE_BYTES + 1);
        assert_eq!(
            decode_charts(&json).unwrap_err(),
            "sheet chart state exceeds its size limit"
        );
        let json = " ".repeat(MAX_HYPERLINK_STATE_BYTES + 1);
        assert_eq!(
            decode_hyperlinks(&json).unwrap_err(),
            "sheet hyperlink state exceeds its size limit"
        );
    }

    #[test]
    fn oversized_fields_are_refused() {
        let long = "a".repeat(MAX_CHART_FIELD_BYTES + 1);
        let charts = vec![SheetChart {
            raw_xml: None,
            part: long.clone(),
            ..chart(0)
        }];
        let json = serde_json::to_string(&charts).unwrap();
        assert!(decode_charts(&json).unwrap_err().contains(CHART_TOO_LARGE));

        let charts = vec![SheetChart {
            raw_xml: None,
            refs: vec![ChartRef {
                kind: ChartRefKind::Values,
                formula: long.clone(),
            }],
            ..chart(0)
        }];
        let json = serde_json::to_string(&charts).unwrap();
        assert!(
            decode_charts(&json)
                .unwrap_err()
                .contains(CHART_REF_TOO_LONG)
        );

        let hyperlinks = vec![Hyperlink {
            tooltip: Some("a".repeat(MAX_HYPERLINK_FIELD_BYTES + 1)),
            ..hyperlink()
        }];
        let json = serde_json::to_string(&hyperlinks).unwrap();
        assert!(
            decode_hyperlinks(&json)
                .unwrap_err()
                .contains(HYPERLINK_FIELD_TOO_LONG)
        );
    }

    #[test]
    fn malformed_and_semantically_invalid_payloads_are_refused() {
        let charts = vec![SheetChart {
            raw_xml: None,
            part: String::new(),
            ..chart(0)
        }];
        assert!(
            decode_charts(&serde_json::to_string(&charts).unwrap())
                .unwrap_err()
                .contains(CHART_UNNAMED)
        );
        assert!(decode_charts("[{}]").is_err());
        assert!(decode_charts("[] []").is_err());
        assert!(decode_charts("{}").is_err());
        assert!(
            decode_charts(
                r#"[{"part":"p","drawing":"d","anchorIndex":0,"anchor":{"kind":"nope"},"refs":[]}]"#
            )
            .is_err()
        );

        let hyperlinks = vec![Hyperlink {
            external_target: None,
            location: None,
            ..hyperlink()
        }];
        assert!(
            decode_hyperlinks(&serde_json::to_string(&hyperlinks).unwrap())
                .unwrap_err()
                .contains(HYPERLINK_NO_DESTINATION)
        );
        let hyperlinks = vec![Hyperlink {
            range: CellRange {
                start: CellRef::new(0, 0),
                end: CellRef::new(MAX_ROWS, 0),
            },
            ..hyperlink()
        }];
        assert!(
            decode_hyperlinks(&serde_json::to_string(&hyperlinks).unwrap())
                .unwrap_err()
                .contains(HYPERLINK_OUT_OF_BOUNDS)
        );
    }

    #[test]
    fn a_hostile_payload_costs_the_cap_not_the_payload() {
        let count = (MAX_CHART_STATE_BYTES - 2) / 132;
        let json = hostile_charts(count);
        assert!(json.len() <= MAX_CHART_STATE_BYTES);
        assert!(count > MAX_CHARTS_PER_SHEET * 10);

        let bounded = peak_bytes(|| {
            let error = decode_charts(&json).unwrap_err();
            assert!(error.contains(TOO_MANY_CHARTS), "{error}");
        });
        let unbounded = peak_bytes(|| serde_json::from_str::<Vec<SheetChart>>(&json).unwrap());

        assert!(bounded < 2 * 1024 * 1024, "bounded peak {bounded} bytes");
        assert!(
            bounded * 4 < unbounded,
            "bounded {bounded} bytes, unbounded {unbounded} bytes"
        );
    }

    #[test]
    fn unknown_fields_are_ignored_without_buffering() {
        let json = r#"[{"part":"p","drawing":"d","anchorIndex":0,"anchor":{"kind":"absolute","pos":{"x":0,"y":0},"extent":{"cx":0,"cy":0},"junk":[1,2,3]},"refs":[{"kind":"other","formula":"f","junk":{"a":1}}],"junk":"x"}]"#;
        let charts = decode_charts(json).unwrap();
        assert_eq!(charts.len(), 1);
        assert_eq!(charts[0].refs[0].formula, "f");

        let junk = "0,".repeat(512 * 1024);
        let json = format!(
            r#"[{{"part":"p","drawing":"d","anchorIndex":0,"anchor":{{"kind":"absolute","pos":{{"x":0,"y":0}},"extent":{{"cx":0,"cy":0}},"junk":[{junk}0]}},"refs":[]}}]"#
        );
        let bounded = peak_bytes(|| decode_charts(&json).unwrap());
        let unbounded = peak_bytes(|| serde_json::from_str::<Vec<SheetChart>>(&json).unwrap());
        assert!(bounded < 64 * 1024, "bounded peak {bounded} bytes");
        assert!(
            bounded * 16 < unbounded,
            "bounded {bounded} bytes, unbounded {unbounded} bytes"
        );
    }
}
