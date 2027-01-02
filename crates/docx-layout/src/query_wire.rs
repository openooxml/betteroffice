//! The messages of the query engine: pages in, answers out, as Hyperfly envelopes. The Rust types
//! are the source of both schemas; `wire_schemas_are_current` writes what TypeScript loads.

use hyperfly_core::Limits;
use hyperfly_core::typed::{Typed, TypedCodec};

#[cfg(any(test, feature = "test-support"))]
use crate::display_list::DisplayList;
use crate::display_list::DisplayPage;
use crate::hit::{RangeRect, RegionHit, VerticalMove};
use crate::session::{self, DisplayListUpdate, ShiftEntry};

/// The next pages of a stored list: kept, replaced or moved ones, see [`DisplayListUpdate`].
#[derive(Typed)]
#[serde(rename_all = "camelCase")]
struct PagesUpdate {
    total: usize,
    #[serde(default)]
    contract_version: Option<u32>,
    #[serde(default)]
    keep: bool,
    #[serde(default)]
    reuse: Vec<Reuse>,
    #[serde(default)]
    replace: Vec<Replace>,
    #[serde(default)]
    shift: Vec<Shift>,
}

#[derive(Typed)]
struct Reuse {
    index: usize,
    from: usize,
}

#[derive(Typed)]
struct Replace {
    index: usize,
    page: DisplayPage,
}

#[derive(Typed)]
struct Shift {
    index: usize,
    from: usize,
    runs: Vec<Vec<Run>>,
    #[serde(default)]
    anchors: Vec<Vec<Anchor>>,
}

#[derive(Typed)]
struct Run {
    start: usize,
    count: usize,
    mask: u8,
    delta: i64,
}

#[derive(Typed)]
struct Anchor {
    area: usize,
    note: usize,
    #[serde(default)]
    start: Option<i64>,
    #[serde(default)]
    end: Option<i64>,
}

impl From<PagesUpdate> for DisplayListUpdate {
    fn from(update: PagesUpdate) -> Self {
        let runs = |steps: Vec<Vec<Run>>| {
            let step = |runs: Vec<Run>| {
                let run = |run: Run| (run.start, run.count, run.mask, run.delta);
                runs.into_iter().map(run).collect()
            };
            steps.into_iter().map(step).collect()
        };
        let anchors = |steps: Vec<Vec<Anchor>>| {
            let step = |anchors: Vec<Anchor>| {
                let anchor = |at: Anchor| (at.area, at.note, at.start, at.end);
                anchors.into_iter().map(anchor).collect()
            };
            steps.into_iter().map(step).collect()
        };
        Self {
            total: update.total,
            contract_version: update.contract_version,
            keep: update.keep,
            reuse: update
                .reuse
                .into_iter()
                .map(|r| (r.index, r.from))
                .collect(),
            replace: update
                .replace
                .into_iter()
                .map(|r| (r.index, r.page))
                .collect(),
            shift: update
                .shift
                .into_iter()
                .map(|s| ShiftEntry(s.index, s.from, runs(s.runs), anchors(s.anchors)))
                .collect(),
        }
    }
}

include!("query_wire/fingerprints.rs");

/// Both ends are ours, so a message holds as much as its length can carry, and a text may repeat
/// as often as a page repeats it.
fn limits() -> Limits {
    let mut limits = Limits::default();
    let unbounded = 1 << 52;
    limits.max_items = unbounded;
    limits.max_total_items = unbounded;
    limits.max_byte_length = unbounded;
    limits.max_total_bytes = unbounded;
    limits.max_byte_amplification = 1 << 20;
    // Each of the 32 groups a drawing may nest is two levels deep.
    limits.max_depth = 128;
    limits
}

/// The pages as the browser's engine gets them, without the fields its message leaves out.
#[cfg(any(test, feature = "test-support"))]
pub(crate) fn as_sent(list: &DisplayList) -> DisplayList {
    resend(list)
}

/// An update as the browser's engine gets it.
#[cfg(any(test, feature = "test-support"))]
pub(crate) fn update_as_sent(update: DisplayListUpdate) -> DisplayListUpdate {
    fn lists<A, B>(steps: Vec<Vec<A>>, each: impl Fn(A) -> B) -> Vec<Vec<B>> {
        let step = |step: Vec<A>| step.into_iter().map(&each).collect();
        steps.into_iter().map(step).collect()
    }
    let message = PagesUpdate {
        total: update.total,
        contract_version: update.contract_version,
        keep: update.keep,
        reuse: (update.reuse.into_iter())
            .map(|(index, from)| Reuse { index, from })
            .collect(),
        replace: (update.replace.into_iter())
            .map(|(index, page)| Replace { index, page })
            .collect(),
        shift: (update.shift.into_iter())
            .map(|ShiftEntry(index, from, runs, anchors)| Shift {
                index,
                from,
                runs: lists(runs, |(start, count, mask, delta)| Run {
                    start,
                    count,
                    mask,
                    delta,
                }),
                anchors: lists(anchors, |(area, note, start, end)| Anchor {
                    area,
                    note,
                    start,
                    end,
                }),
            })
            .collect(),
    };
    resend(&message).into()
}

#[cfg(any(test, feature = "test-support"))]
fn resend<T: Typed>(value: &T) -> T {
    let codec = TypedCodec::with_fingerprint([0; 16], limits());
    codec.decode(&codec.encode(value).unwrap()).unwrap()
}

fn read_update(message: &[u8]) -> Result<DisplayListUpdate, String> {
    TypedCodec::<PagesUpdate>::with_fingerprint(UPDATE, limits())
        .decode(message)
        .map(DisplayListUpdate::from)
        .map_err(|error| format!("parse: {error}"))
}

fn write<T: Typed>(fingerprint: [u8; 16], answer: &T) -> Result<Vec<u8>, String> {
    TypedCodec::with_fingerprint(fingerprint, limits())
        .encode(answer)
        .map_err(|error| format!("serialize: {error}"))
}

pub fn open(pages: &[u8], apart: bool) -> Result<u32, String> {
    session::open_with(read_update(pages)?, apart)
}

pub fn update(handle: u32, message: &[u8]) -> Result<(), String> {
    session::update_with(handle, read_update(message))
}

pub fn hit(handle: u32, page_index: usize, x: f64, y: f64) -> Result<Vec<u8>, String> {
    let hit: Option<RegionHit> = session::hit_test_regions_on(handle, page_index, x, y)?;
    write(HIT, &hit)
}

pub fn vertical_move(
    handle: u32,
    position: i64,
    direction: &str,
    goal_x: f64,
) -> Result<Vec<u8>, String> {
    let to: Option<VerticalMove> = session::vertical_move_on(handle, position, direction, goal_x)?;
    write(MOVE, &to)
}

pub fn rects(rects: Vec<RangeRect>) -> Result<Vec<u8>, String> {
    write(RECTS, &rects)
}

#[cfg(target_arch = "wasm32")]
mod exports {
    use wasm_bindgen::prelude::*;

    use crate::{hit, js_error, session};

    /// Stores the pages of a message and returns the handle the queries take. A list stored `apart`
    /// evicts no other; its caller closes it.
    #[wasm_bindgen]
    pub fn open_display_list_message(pages: &[u8], apart: bool) -> Result<u32, JsValue> {
        super::open(pages, apart).map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn close_display_list(handle: u32) {
        session::close_display_list(handle);
    }

    /// Applies the next pages to a stored list. `Err` closes the handle first.
    #[wasm_bindgen]
    pub fn update_display_list_message(handle: u32, update: &[u8]) -> Result<(), JsValue> {
        super::update(handle, update).map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn hit_test_regions_message(
        handle: u32,
        page_index: u32,
        x: f64,
        y: f64,
    ) -> Result<Vec<u8>, JsValue> {
        super::hit(handle, page_index as usize, x, y).map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn vertical_move_message(
        handle: u32,
        position: f64,
        direction: &str,
        goal_x: f64,
    ) -> Result<Vec<u8>, JsValue> {
        super::vertical_move(handle, position as i64, direction, goal_x).map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn range_rects_message(handle: u32, from: f64, to: f64) -> Result<Vec<u8>, JsValue> {
        session::range_rects_on(handle, from as i64, to as i64)
            .and_then(super::rects)
            .map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn range_rects_on_pages_message(
        handle: u32,
        from: f64,
        to: f64,
        first_page: f64,
        last_page: f64,
    ) -> Result<Vec<u8>, JsValue> {
        let rects = match hit::page_window(first_page, last_page) {
            Some((first, last)) => {
                session::range_rects_on_pages_on(handle, from as i64, to as i64, first, last)
            }
            None => Ok(Vec::new()),
        };
        rects.and_then(super::rects).map_err(js_error)
    }

    #[wasm_bindgen]
    pub fn range_rects_region_message(
        handle: u32,
        region: &str,
        part_id: &str,
        from: f64,
        to: f64,
    ) -> Result<Vec<u8>, JsValue> {
        session::range_rects_region_on(handle, region, part_id, from as i64, to as i64)
            .and_then(super::rects)
            .map_err(js_error)
    }
}

#[cfg(test)]
mod tests {
    use hyperfly_core::{Node, Plan, fingerprint_of, serialize_artifact, serialize_node};

    use super::*;

    #[test]
    fn drawing_attributes_reach_hit_testing() {
        use crate::display_list::DocAttrs;
        use serde_json::json;

        let input = json!({
            "drawingScene":{"root":{"children":[{"children":[{"shape":{"shapeType":"bentConnector3"}}]}]}},
            "fillPaint":{"kind":"picture","pictureSrc":"media:1","pictureSrcRect":{"top":null,"left":0.1}},
            "strokePaint":{"color":"red","customDash":[2.0,1.0],"headEnd":{"type":"arrow","width":null}}
        });
        let attrs: DocAttrs = serde_json::from_value(input.clone()).unwrap();
        let sent = resend(&attrs);
        assert_eq!(json!(sent.drawing_scene), input["drawingScene"]);
        assert_eq!(json!(sent.fill_paint), input["fillPaint"]);
        assert_eq!(json!(sent.stroke_paint), input["strokePaint"]);
    }

    #[test]
    fn modern_text_fill_reaches_hit_testing() {
        use crate::display_list::DocAttrs;
        use serde_json::json;

        for fill in [
            json!(null),
            json!({}),
            json!({"kind": null}),
            json!({"kind": "none"}),
        ] {
            let input = json!({"modernEffects": {"glow": {}, "textFill": fill}});
            let attrs: DocAttrs = serde_json::from_value(input).unwrap();
            let sent = resend(&attrs);
            let effects = serde_json::to_value(sent.modern_effects).unwrap();
            assert_eq!(effects, json!({"textFill": fill}));
        }
    }

    fn schema(name: &str, node: Node) -> (String, String) {
        let mut ir = String::new();
        serialize_node(&node, &mut ir);
        let fingerprint = fingerprint_of(&serialize_artifact(&node, Plan::Pooled, None));
        let hex: String = fingerprint.iter().map(|b| format!("{b:02x}")).collect();
        (
            format!(
                r#""{}":{{"ir":{ir},"fingerprint":"{hex}"}}"#,
                name.to_lowercase()
            ),
            format!("const {name}: [u8; 16] = {fingerprint:?};\n"),
        )
    }

    /// `WRITE_QUERY_WIRE=1` writes both files anew.
    #[test]
    fn wire_schemas_are_current() {
        let all = [
            schema("UPDATE", TypedCodec::<PagesUpdate>::schema()),
            schema("HIT", TypedCodec::<Option<RegionHit>>::schema()),
            schema("MOVE", TypedCodec::<Option<VerticalMove>>::schema()),
            schema("RECTS", TypedCodec::<Vec<RangeRect>>::schema()),
        ];
        let json = all
            .iter()
            .map(|(json, _)| json.as_str())
            .collect::<Vec<_>>();
        let json = format!("{{{}}}\n", json.join(","));
        let rust: String = all.iter().map(|(_, rust)| rust.as_str()).collect();
        let root = env!("CARGO_MANIFEST_DIR");
        for (path, text) in [
            (format!("{root}/src/query_wire/fingerprints.rs"), rust),
            (
                format!("{root}/../../packages/docx/src/wasm/queryWire.json"),
                json,
            ),
        ] {
            if std::env::var_os("WRITE_QUERY_WIRE").is_some() {
                std::fs::write(&path, &text).unwrap();
            }
            assert!(
                std::fs::read_to_string(&path).is_ok_and(|now| now == text),
                "{path} is stale"
            );
        }
    }

    /// The fields of a page that its message leaves out, by type.
    fn unsent() -> Vec<(&'static str, &'static str)> {
        let mut unsent = Vec::new();
        for (_, rest) in split_each(include_str!("display_list.rs"), "hyperfly(only(") {
            let (sent, rest) = rest.split_once("))").unwrap();
            let sent: Vec<_> = sent.split(',').map(str::trim).collect();
            let (_, rest) = rest.split_once("pub struct ").unwrap();
            let (name, rest) = rest.split_once(" {\n").unwrap();
            let (body, _) = rest.split_once("\n}").unwrap();
            for line in body.lines().filter_map(|line| line.strip_prefix("    pub")) {
                let (field, _) = line.split_once(": ").unwrap();
                let field = field.rsplit([' ', '#']).next().unwrap();
                if !sent.contains(&field) {
                    unsent.push((name, field));
                }
            }
        }
        unsent
    }

    fn split_each<'a>(
        text: &'a str,
        mark: &'a str,
    ) -> impl Iterator<Item = (&'a str, &'a str)> + 'a {
        text.match_indices(mark)
            .map(move |(at, _)| (&text[..at], &text[at + mark.len()..]))
    }

    /// A new field of a page: if a query reads it, send it in `only(...)`; either way
    /// `WRITE_QUERY_WIRE=1` writes the list anew.
    #[test]
    fn every_field_is_sent_or_listed() {
        let mut list = String::new();
        for (name, field) in unsent() {
            list += &format!("{name}.{field}\n");
        }
        let path = concat!(env!("CARGO_MANIFEST_DIR"), "/src/query_wire/unsent.txt");
        if std::env::var_os("WRITE_QUERY_WIRE").is_some() {
            std::fs::write(path, &list).unwrap();
        }
        assert_eq!(std::fs::read_to_string(path).unwrap(), list);
    }

    /// A field that is not sent arrives empty, so a query that reads one answers wrongly.
    #[test]
    fn no_query_reads_a_field_that_is_not_sent() {
        // The queries read these names of other types only.
        const NAMESAKES: [&str; 21] = [
            "TextFill.color",
            "TextFill.stops",
            "TextRunPrimitive.color",
            "GlyphRunPrimitive.color",
            "LinePrimitive.color",
            "LinePrimitive.dash",
            "DecorationPrimitive.color",
            "ClipGroupMetadata.id",
            "InlineSdtWidgetAttrs.kind",
            "InlineSdtWidgetAttrs.group_id",
            "PlacedGlyph.id",
            "RectPrimitive.x",
            "RectPrimitive.y",
            "RectPrimitive.w",
            "RectPrimitive.h",
            "RectPrimitive.fill",
            "LinePrimitive.opacity",
            "DecorationPrimitive.x",
            "DecorationPrimitive.y",
            "DecorationPrimitive.w",
            "DecorationPrimitive.h",
        ];
        let sources = [
            include_str!("hit.rs"),
            include_str!("hit_connector.rs"),
            include_str!("session.rs"),
        ];
        let code = sources.map(|source| source.split("#[cfg(test)]\nmod ").next().unwrap());
        for (name, field) in unsent() {
            let read = code.iter().any(|code| {
                split_each(code, &format!(".{field}")).any(|(_, rest)| {
                    !rest.starts_with(|next: char| {
                        next.is_alphanumeric() || next == '_' || next == '('
                    })
                })
            });
            let name = format!("{name}.{field}");
            assert!(
                !read || NAMESAKES.contains(&name.as_str()),
                "a query reads {name}"
            );
        }
    }
}
