mod docx;

use std::collections::{BTreeMap, HashMap, HashSet};
use std::fs;
use std::path::Path;

use docx::Result;
use docx_layout::display_list::{DocAttrs, Primitive};
use docx_raster::{GlyphCache, ImageCache, ImageMap, RenderResources};
use serde_json::{Number, Value, json};

const SCALE: f64 = 150.0 / 96.0;
const PRIORITY: [u8; 11] = [3, 4, 10, 9, 6, 2, 8, 7, 5, 1, 0];

fn prefer(a: u8, b: u8) -> u8 {
    PRIORITY
        .into_iter()
        .find(|code| *code == a || *code == b)
        .unwrap_or(0)
}

#[derive(Default)]
struct Blocks {
    ids: HashMap<(u8, String), usize>,
    categories: Vec<u8>,
    breaks: HashMap<usize, u8>,
}

impl Blocks {
    fn index(&mut self, region: u8, key: String) -> usize {
        *self.ids.entry((region, key)).or_insert_with(|| {
            let index = self.categories.len();
            self.categories.push(0);
            index
        })
    }

    fn record(
        &mut self,
        block: &Value,
        headings: &HashSet<String>,
        inherited: u8,
        pending: &mut u8,
    ) -> u8 {
        let kind = block["kind"].as_str().unwrap_or_default();
        let attrs = &block["attrs"];
        let floating = block["floating"].is_object()
            || block["anchor"].is_object()
            || block["position"].is_object()
            || block["wrapType"].as_str().is_some_and(|wrap| wrap != "inline");
        let floating_run = entries(&block["runs"]).any(|run| {
            run["kind"] == "image"
                && (run["position"].is_object()
                    || run["displayMode"] == "float"
                    || run["wrapType"].as_str().is_some_and(|wrap| wrap != "inline"))
        });
        match kind {
            "pageBreak" | "columnBreak" => *pending = prefer(*pending, 3),
            "sectionBreak" => *pending = prefer(*pending, 4),
            "paragraph" if attrs["pageBreakBefore"] == true || attrs["pageBreakBeforeRun"] == true => {
                *pending = prefer(*pending, 3);
            }
            _ => {}
        }
        let category = prefer(inherited, match kind {
            _ if floating || floating_run => 6,
            "table" => 2,
            "paragraph" if attrs["keepNext"] == true || attrs["keepLines"] == true
                || block["paraId"].as_str().is_some_and(|id| headings.contains(id)) => 8,
            "paragraph" if attrs["numPr"]["numId"].as_f64().is_some_and(|id| id > 0.0)
                || attrs["listMarker"].is_string() => 7,
            "paragraph" => 1,
            _ => 0,
        });
        if let Some(key) = block["id"].as_str().map(str::to_owned)
            .or_else(|| block["id"].as_f64().map(|id| id.to_string()))
        {
            let index = self.index(0, key);
            self.categories[index] = category;
            let has_text = entries(&block["runs"]).any(|run| match run["kind"].as_str() {
                Some("text") => run["text"].as_str().is_some_and(|text| !text.trim().is_empty()),
                Some("field") => true,
                _ => false,
            });
            if kind == "paragraph" && (has_text || attrs["listMarker"].is_string()) && *pending != 0 {
                self.breaks.insert(index, std::mem::take(pending));
            }
        }
        if kind == "table" {
            for row in entries(&block["rows"]) {
                for cell in entries(&row["cells"]) {
                    let mut anchor = 0;
                    for child in entries(&cell["blocks"]) {
                        anchor = self.record(child, headings, prefer(category, anchor), pending);
                    }
                }
            }
        }
        if kind == "textBox" {
            let mut inside = 0;
            for child in entries(&block["content"]) {
                let mut paragraph = child.clone();
                paragraph["kind"] = json!("paragraph");
                self.record(&paragraph, headings, category, &mut inside);
            }
        }
        if floating && matches!(kind, "image" | "shape" | "chart" | "textBox") { 6 } else { 0 }
    }
}

fn entries(value: &Value) -> impl Iterator<Item = &Value> {
    value.as_array().into_iter().flatten()
}

fn script_mask(text: &str) -> u8 {
    text.chars().filter(|ch| ch.is_alphabetic() && !ch.is_numeric()).fold(0, |mask, ch| {
        mask | match ch as u32 {
            0x0041..=0x007a | 0x00c0..=0x00ff | 0x0100..=0x02af | 0x1d00..=0x1dbf
            | 0x1e00..=0x1eff | 0x2c60..=0x2c7f | 0xa720..=0xa7ff | 0xab30..=0xab6f
            | 0xff21..=0xff5a | 0x10780..=0x107bf | 0x1df00..=0x1dfff => 1,
            0x1100..=0x11ff | 0x3040..=0x30ff | 0x3130..=0x318f | 0x31a0..=0x31bf
            | 0x31f0..=0x31ff | 0x3400..=0x4dbf | 0x4e00..=0x9fff | 0xa960..=0xa97f
            | 0xac00..=0xd7ff | 0xf900..=0xfaff | 0xff66..=0xffdc | 0x1aff0..=0x1b16f
            | 0x20000..=0x3ffff => 2,
            0x0590..=0x08ff | 0xfb1d..=0xfdff | 0xfe70..=0xfefc | 0x10800..=0x10fff
            | 0x1e800..=0x1e95f | 0x1ee00..=0x1eeff => 4,
            _ => 0,
        }
    })
}

fn number(value: &Number) -> f64 {
    value.as_f64().unwrap_or_default()
}

struct Line {
    top: f64,
    bottom: f64,
    left: f64,
    right: f64,
    category: u8,
    script: u8,
    block: usize,
}

fn page_lines<'a>(
    regions: impl IntoIterator<Item = (u8, &'a [Primitive])>,
    blocks: &mut Blocks,
) -> Vec<(f64, f64, f64, f64, u8, u8, usize)> {
    let mut lines = BTreeMap::new();
    for (region, primitives) in regions {
        for primitive in primitives {
            let (attrs, text, baseline, size, left, right): (&DocAttrs, &str, _, _, _, _) =
                match primitive {
                    Primitive::GlyphRun(run) if !run.hidden && !run.glyphs.is_empty() => {
                        let left = run.glyphs.iter().map(|g| g.x.min(g.x + g.advance)).fold(f64::INFINITY, f64::min);
                        let right = run.glyphs.iter().map(|g| g.x.max(g.x + g.advance)).fold(f64::NEG_INFINITY, f64::max);
                        (&run.attrs, &run.text, run.glyphs[0].y, run.size, left, right)
                    }
                    Primitive::Text(run) if !run.hidden => {
                        let size = run.font.split_whitespace().find_map(|part| part.strip_suffix("px")?.parse().ok()).unwrap_or(14.0);
                        let left = number(&run.x);
                        (&run.attrs, &run.text, number(&run.baseline_y), size, left, left + number(&run.width))
                    }
                    _ => continue,
                };
            if text.trim().is_empty() || attrs.leader_glyphs.is_some() {
                continue;
            }
            let key = attrs.block_key.clone()
                .or_else(|| attrs.block_id.as_ref().map(ToString::to_string))
                .or_else(|| attrs.para_id.clone())
                .unwrap_or_else(|| format!(":{}", attrs.fragment_doc_start.unwrap_or_default()));
            let block = blocks.index(region, key);
            let mut category = prefer(region, blocks.categories[block]);
            if attrs.cell.is_some() {
                category = prefer(category, 2);
            }
            if attrs.list_marker == Some(true) {
                category = prefer(category, 7);
            }
            if attrs.field.is_some() {
                category = prefer(category, 5);
            }
            let cell = attrs.cell.as_ref().map(|cell| (cell.row, cell.col));
            let slot = attrs.line_index.map(|index| (true, index as i64))
                .unwrap_or((false, (baseline * 10.0).round() as i64));
            let top = baseline - size * 0.85;
            let bottom = baseline + size * 0.25;
            let script = if attrs.list_marker == Some(true) { 0 } else { script_mask(text) };
            let line = lines.entry((block, cell, slot)).or_insert(Line {
                top, bottom, left, right, category, script, block,
            });
            line.top = line.top.min(top);
            line.bottom = line.bottom.max(bottom);
            line.left = line.left.min(left);
            line.right = line.right.max(right);
            line.category = prefer(line.category, category);
            line.script |= script;
        }
    }
    let mut lines: Vec<_> = lines.into_values().collect();
    lines.sort_by(|a, b| a.top.total_cmp(&b.top).then(a.left.total_cmp(&b.left)));
    lines.into_iter().map(|line| {
        let category = prefer(line.category, blocks.breaks.remove(&line.block).unwrap_or(0));
        let script = match line.script { 0..=2 => line.script, 4 => 3, _ => 4 };
        (line.top * SCALE, line.bottom * SCALE, line.left * SCALE, line.right * SCALE, category, script, line.block)
    }).collect()
}

fn run() -> Result<()> {
    let args: Vec<_> = std::env::args_os().skip(1).collect();
    if args.len() != 3 && args.len() != 4 {
        return Err("invalid arguments".into());
    }
    let output = Path::new(&args[1]);
    let input = fs::read(&args[0])?;
    let (engine, fonts, _) = docx::layout(&input, Path::new(&args[2]), args.get(3).map(Path::new))?;
    let inputs: Value = serde_json::from_str(&engine.retained_kernel_inputs_json()?)?;
    let headings = engine.doc().paragraph_headings("body")?
        .into_iter().map(|(id, _)| id).collect();
    let mut blocks = Blocks::default();
    let mut pending = 0;
    let mut anchor = 0;
    for entry in entries(&inputs["measured"]) {
        anchor = blocks.record(&entry["block"], &headings, anchor, &mut pending);
    }
    let (mut display, _) = engine.retained_pages_display_list(&fonts.ids, &|_| true)?;
    if display.pages.is_empty() {
        return Err("missing pages".into());
    }
    for page in &mut display.pages {
        page.background = None;
    }
    fs::create_dir_all(output)?;
    let images = ImageMap::new();
    let resources = RenderResources::new(&fonts.store, &fonts.chains, &images);
    let mut glyph_cache = GlyphCache::default();
    let mut image_cache = ImageCache::default();
    let mut pages = Vec::new();
    for (index, page) in display.pages.iter().enumerate() {
        let render = docx_raster::render_page_cached_scaled(
            &display, index, &resources, &mut glyph_cache, &mut image_cache, SCALE as f32,
        )?;
        fs::write(output.join(format!("page_{:04}.png", index + 1)), &render.bytes)?;
        let bands = page.header.iter().chain(&page.footer)
            .map(|band| (10, band.primitives.as_slice()));
        let notes = page.note_areas.iter().flat_map(|area| [
            (9, area.separator_primitives.as_slice()),
            (9, area.primitives.as_slice()),
        ]);
        let watermark = page.watermark_primitive_count.unwrap_or(0).min(page.primitives.len());
        let regions = [(0, &page.primitives[watermark..])].into_iter().chain(bands).chain(notes);
        pages.push(json!({
            "width_px": (number(&page.width) * SCALE).ceil() as u32,
            "height_px": (number(&page.height) * SCALE).ceil() as u32,
            "lines": page_lines(regions, &mut blocks),
        }));
    }
    fs::write(output.join("lines.json"), serde_json::to_vec(&json!({"pages": pages}))?)?;
    Ok(())
}

fn main() {
    std::panic::set_hook(Box::new(|_| {}));
    if !matches!(std::panic::catch_unwind(run), Ok(Ok(()))) {
        eprintln!("DOCX line probe failed");
        std::process::exit(1);
    }
}
