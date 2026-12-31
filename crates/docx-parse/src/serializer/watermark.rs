//! S10 legacy VML watermark serializer.

use std::collections::BTreeMap;
use std::ops::Range;

use crate::paragraph_identity::{paragraph_occurrences, tags};
use crate::vml::{Watermark, extract_watermark};
use crate::xml::{ParseBudget, ParseLimits, parse_xml};

use super::context::RecordedParagraphs;
use super::paragraph_ids::S13SplicedPart;
use super::paragraph_settings::opened;
use super::splice::{paragraph_elements, paragraph_span};
use super::xml_writer::{XmlWriter, js_number};

const EMU_PER_PT: f64 = 12_700.0;

/// `content`, the blocks of a header, with the `watermark` its model names. A text watermark that a
/// drawing in the blocks shows is not written again. Where the header `had` another text watermark,
/// the drawing of that one goes when it is named as a watermark. Every other drawing stays.
pub(super) fn with_watermark(
    watermark: Option<&Watermark>,
    had: Option<&Watermark>,
    mut content: String,
    part: impl Fn(&str) -> String,
) -> String {
    let (gone, place, is_shown) = {
        let elements = Elements::of(&content);
        let shown: Vec<(usize, Watermark)> = elements
            .shapes()
            .filter_map(|shape| {
                let mark = text_watermark_of(&part(&content[elements.range(shape)]))?;
                Some((shape, mark))
            })
            .collect();
        let gone: Vec<usize> = shown
            .iter()
            .filter(|(_, mark)| Some(mark) == had && Some(mark) != watermark)
            .map(|(shape, _)| *shape)
            .filter(|&shape| elements.is_named_watermark(&content, shape))
            .collect();
        let place = gone.first().map(|&shape| elements.drawing_start(shape));
        let is_shown = shown.iter().any(|(_, mark)| Some(mark) == watermark);
        (elements.emptied(&gone), place, is_shown)
    };
    for range in gone.into_iter().rev() {
        content.replace_range(range, "");
    }
    if let Some(mark) = watermark.filter(|_| !is_shown) {
        let own = serialize_watermark(mark);
        match place.filter(|_| is_text(mark)) {
            Some(start) => content.insert_str(start, drawing_of(&own)),
            None => content.insert_str(0, &own),
        }
    }
    content
}

/// The watermark a reader finds in a header part, when it is a text.
pub(super) fn text_watermark_of(part: &str) -> Option<Watermark> {
    if !part.contains("textpath") {
        return None;
    }
    let limits = ParseLimits::default();
    let document = parse_xml(part.as_bytes(), "header", &mut ParseBudget::new(&limits)).ok()?;
    extract_watermark(document.root(), None, None).filter(is_text)
}

/// Whether `named`, the watermark of a header's model, is the picture its source `part` shows.
pub(super) fn names_picture_of(named: Option<&Watermark>, part: &str) -> bool {
    let picture = |mark: Watermark| match mark {
        Watermark::Picture {
            relationship_id,
            scale,
            washout,
            width_emu,
            height_emu,
            ..
        } => Some((relationship_id, scale, washout, width_emu, height_emu)),
        Watermark::Text { .. } => None,
    };
    let Some(named) = named.cloned().and_then(picture) else {
        return false;
    };
    let limits = ParseLimits::default();
    let document = parse_xml(part.as_bytes(), "header", &mut ParseBudget::new(&limits)).ok();
    let shown = document.and_then(|document| extract_watermark(document.root(), None, None));
    shown.and_then(picture) == Some(named)
}

/// Puts the picture `source`, a header, holds only as its watermark back into the paragraph a save
/// writes from the model, at the start: it lies behind the page's text, wherever in the paragraph
/// it stands. That of a paragraph that is gone goes to the nearest one that is written, in its
/// exact patch too. A paragraph of which only the formatting changed is kept as its source where
/// it would lose anything, so nothing is added to it.
pub(super) fn keep(
    source: &str,
    part: &S13SplicedPart,
    recorded: &mut RecordedParagraphs,
    patched: &mut BTreeMap<u32, String>,
) {
    let elements = Elements::of(source);
    let Some(picture) = only_watermark(source, &elements) else {
        return;
    };
    let occurrences = paragraph_occurrences(source).unwrap_or_default();
    let start = elements.range(picture).start;
    let home = occurrences.iter().find(|occurrence| {
        paragraph_span(source, occurrence).is_some_and(|span| span.contains(&start))
    });
    let Some(ordinal) = home.map(|home| home.ordinal) else {
        return;
    };
    // Word writes the text of a control, such as a title, anew: only its own gallery keeps one.
    let is_in_control = |ordinal: u32| {
        let of_ordinal = occurrences.iter().filter(|other| other.ordinal == ordinal);
        let mut spans = of_ordinal.filter_map(|other| paragraph_span(source, other));
        spans.any(|span| {
            let starts = |index: &usize| elements.range(*index).start == span.start;
            let paragraph = (0..elements.0.len()).find(starts).unwrap_or_default();
            elements.ancestors(paragraph).any(|outer| {
                elements.0[outer].name == "w:sdt"
                    && !source[elements.range(outer)]
                        .contains(r#"<w:docPartGallery w:val="Watermarks""#)
            })
        })
    };
    let is_gone = part.removed.contains(&ordinal);
    let is_edited = part.changed.contains(&ordinal) && !part.format_only.contains(&ordinal);
    let into = if is_gone {
        let written = part.changed.iter().filter(|&at| {
            recorded.written.contains_key(at)
                && !part.format_only.contains(at)
                && !is_in_control(*at)
        });
        written.min_by_key(|at| at.abs_diff(ordinal)).copied()
    } else {
        is_edited.then_some(ordinal)
    };
    let Some(into) = into else {
        return;
    };
    let run = elements.run_of(source, picture);
    let patch = patched.get_mut(&into).filter(|_| is_gone);
    for written in recorded.written.get_mut(&into).into_iter().chain(patch) {
        if let Some(kept) = beginning_with(written, &run) {
            *written = kept;
        }
    }
}

/// The picture of the header `part`, made of `elements`, that no run of its model holds: its one
/// watermark, without a text box and alone in a `w:pict` directly in a run of a paragraph.
fn only_watermark(part: &str, elements: &Elements) -> Option<usize> {
    let root = &part[elements.0.first()?.tag.clone()];
    let read = |index: usize| {
        let limits = ParseLimits::default();
        let alone = format!("{root}{}</w:hdr>", &part[elements.range(index)]);
        parse_xml(alone.as_bytes(), "header", &mut ParseBudget::new(&limits)).ok()
    };
    let is_mark = |&shape: &usize| {
        read(shape).is_some_and(|shape| extract_watermark(shape.root(), None, None).is_some())
    };
    let mut marks = elements.shapes().filter(is_mark);
    let (mark, None) = (marks.next()?, marks.next()) else {
        return None;
    };
    let mut around = elements.ancestors(mark);
    let picture = around.next()?;
    let mut names = around.map(|outer| elements.0[outer].name);
    let is_plain = elements.0[picture].name == "w:pict"
        && !part[elements.range(picture)].contains("textbox")
        && names.next() == Some("w:r")
        && names.next() == Some("w:p")
        && names.all(|name| {
            matches!(
                name,
                "w:hdr" | "w:tbl" | "w:tr" | "w:tc" | "w:sdt" | "w:sdtContent"
            )
        });
    let document = read(picture).filter(|_| is_plain)?;
    let read = document.root()?.child_elements().next()?;
    crate::paragraph::is_only_watermark(read).then_some(picture)
}

/// `paragraph` with `run` at its start, in the place of an empty one that stands there.
fn beginning_with(paragraph: &str, run: &str) -> Option<String> {
    let mut paragraph = opened(paragraph)?.into_owned();
    let range = {
        let tags = tags(&paragraph)?;
        let (inner, elements) = paragraph_elements(&tags)?;
        let mut elements = elements.iter().map(|element| &inner[element.clone()]);
        let mut first = elements.next();
        let mut start = tags.first()?.range.end;
        if let Some(properties) = first.filter(|first| first[0].name == "w:pPr") {
            start = properties.last()?.range.end;
            first = elements.next();
        }
        let empty = first.filter(|run| {
            let mut content = run.iter().filter(|tag| tag.name != "w:r");
            run[0].name == "w:r" && content.next().is_none()
        });
        match empty {
            Some(run) => run.first()?.range.start..run.last()?.range.end,
            None => start..start,
        }
    };
    paragraph.replace_range(range, run);
    Some(paragraph)
}

pub(super) fn is_text(mark: &Watermark) -> bool {
    matches!(mark, Watermark::Text { .. })
}

struct Element<'a> {
    name: &'a str,
    /// Its start tag.
    tag: Range<usize>,
    /// The prefixes it declares, as `xmlns:` names, with their values.
    declared: Vec<(&'a str, Range<usize>)>,
    range: Range<usize>,
    id: Option<Range<usize>>,
    parent: Option<usize>,
}

/// The elements of the blocks of a part, in document order.
struct Elements<'a>(Vec<Element<'a>>);

impl<'a> Elements<'a> {
    fn of(content: &'a str) -> Self {
        let mut elements: Vec<Element<'a>> = Vec::new();
        let mut open: Vec<usize> = Vec::new();
        for tag in tags(content).unwrap_or_default() {
            if tag.end {
                let Some(index) = open.pop() else {
                    return Self(Vec::new());
                };
                elements[index].range.end = tag.range.end;
                continue;
            }
            let id = tag.attributes.iter().find(|(name, _)| *name == "id");
            let declared = tag.attributes.iter();
            let declared = declared.filter(|(name, _)| name.starts_with("xmlns:"));
            elements.push(Element {
                name: tag.name,
                id: id.map(|(_, value)| value.clone()),
                parent: open.last().copied(),
                tag: tag.range.clone(),
                declared: declared.cloned().collect(),
                range: tag.range,
            });
            if !tag.empty {
                open.push(elements.len() - 1);
            }
        }
        if open.is_empty() {
            Self(elements)
        } else {
            Self(Vec::new())
        }
    }

    fn shapes(&self) -> impl Iterator<Item = usize> + '_ {
        (0..self.0.len()).filter(|&index| self.0[index].name == "v:shape")
    }

    fn range(&self, index: usize) -> Range<usize> {
        self.0[index].range.clone()
    }

    fn is_named_watermark(&self, content: &str, shape: usize) -> bool {
        let id = self.0[shape].id.clone().map(|id| &content[id]);
        id.is_some_and(|id| id.to_ascii_lowercase().contains("watermark"))
    }

    fn ancestors(&self, index: usize) -> impl Iterator<Item = usize> + '_ {
        std::iter::successors(self.0[index].parent, |&index| self.0[index].parent)
    }

    fn children(&self, index: usize) -> impl Iterator<Item = usize> + '_ {
        let end = self.0[index].range.end;
        (index + 1..self.0.len())
            .take_while(move |&child| self.0[child].range.start < end)
            .filter(move |&child| self.0[child].parent == Some(index))
    }

    /// `picture` of the header `part` in a run of its own: with the properties of the run it stands
    /// in, and with what the elements around it declare.
    fn run_of(&self, part: &str, picture: usize) -> String {
        let mut declared = String::new();
        for outer in self.ancestors(picture).filter(|&outer| outer > 0) {
            for (name, value) in &self.0[outer].declared {
                if !declared.contains(&format!(" {name}=")) {
                    // With its own quotes, as it can hold the others.
                    let value = &part[value.start - 1..value.end + 1];
                    declared.push_str(&format!(" {name}={value}"));
                }
            }
        }
        let properties = self.0[picture]
            .parent
            .and_then(|run| self.children(run).next())
            .filter(|&first| self.0[first].name == "w:rPr")
            .map(|properties| {
                let range = self.range(properties);
                let mut inner = self.children(properties);
                // The picture is written as it is now, without what its formatting was.
                match inner.find(|&inner| self.0[inner].name == "w:rPrChange") {
                    Some(change) => {
                        let change = self.range(change);
                        [
                            &part[range.start..change.start],
                            &part[change.end..range.end],
                        ]
                        .concat()
                    }
                    None => part[range].to_owned(),
                }
            })
            .unwrap_or_default();
        let picture = &part[self.range(picture)];
        format!("<w:r{declared}>{properties}{picture}</w:r>")
    }

    /// Where the drawing that holds `shape` starts, with the alternatives it stands in.
    fn drawing_start(&self, shape: usize) -> usize {
        let drawing = self
            .ancestors(shape)
            .take_while(|&index| self.0[index].name != "w:r")
            .last();
        self.0[drawing.unwrap_or(shape)].range.start
    }

    /// What goes with the `gone` shapes: the drawing around them too where it holds nothing else.
    fn emptied(&self, gone: &[usize]) -> Vec<Range<usize>> {
        let mut gone = gone.to_vec();
        for (index, element) in self.0.iter().enumerate().rev() {
            let mut children = self
                .children(index)
                .filter(|&child| !matches!(self.0[child].name, "v:shapetype" | "mc:Fallback"))
                .peekable();
            if matches!(element.name, "w:pict" | "mc:Choice" | "mc:AlternateContent")
                && children.peek().is_some()
                && children.all(|child| gone.contains(&child))
            {
                gone.push(index);
            }
        }
        let inside = |index: usize| self.ancestors(index).any(|outer| gone.contains(&outer));
        let mut ranges: Vec<_> = gone
            .iter()
            .filter(|&&index| !inside(index))
            .map(|&index| self.range(index))
            .collect();
        ranges.sort_by_key(|range| range.start);
        ranges
    }
}

/// The `w:pict` of a watermark's own paragraph.
fn drawing_of(paragraph: &str) -> &str {
    let end = "</w:pict>";
    match (paragraph.find("<w:pict"), paragraph.find(end)) {
        (Some(start), Some(at)) => &paragraph[start..at + end.len()],
        _ => "",
    }
}

/// Serialize a text or resolved picture watermark as the header paragraph Word
/// expects. An unresolved picture relationship intentionally emits nothing.
pub fn serialize_watermark(watermark: &Watermark) -> String {
    match watermark {
        Watermark::Text {
            text,
            font,
            color,
            semitransparent,
            layout,
            font_size,
        } => serialize_text_watermark(text, font, color, *semitransparent, layout, *font_size),
        Watermark::Picture {
            relationship_id,
            scale,
            washout,
            width_emu,
            height_emu,
            ..
        } => serialize_picture_watermark(
            relationship_id.as_deref(),
            *scale,
            *washout,
            *width_emu,
            *height_emu,
        ),
    }
}

fn serialize_text_watermark(
    text: &str,
    font: &str,
    color: &str,
    semitransparent: bool,
    layout: &str,
    font_size: Option<f64>,
) -> String {
    let characters = javascript_trim(text).encode_utf16().count().max(1);
    let width = (characters * 26).clamp(120, 468) as f64;
    let height = width / 2.0;
    let rotation = if layout == "diagonal" {
        ";rotation:315"
    } else {
        ""
    };
    let style = format!(
        "position:absolute;margin-left:0;margin-top:0;width:{}pt;height:{}pt{};z-index:-251658240;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin",
        js_number(width),
        js_number(height),
        rotation
    );
    let text_path_style = format!(
        "font-family:\"{font}\";font-size:{}pt",
        js_number(font_size.unwrap_or(1.0))
    );

    let mut writer = XmlWriter::with_capacity(1_600);
    write_watermark_prefix(&mut writer);
    write_text_shapetype(&mut writer);
    writer
        .start_element("v:shape")
        .attribute("id", "PowerPlusWaterMarkObject1")
        .attribute("o:spid", "_x0000_s2049")
        .attribute("type", "#_x0000_t136")
        .attribute("style", &style)
        .attribute("o:allowincell", "f")
        .attribute("fillcolor", color)
        .attribute("stroked", "f");
    if semitransparent {
        writer
            .start_element("v:fill")
            .attribute("opacity", ".5")
            .end_element();
    }
    writer
        .start_element("v:textpath")
        .attribute("style", &text_path_style)
        .attribute("string", text)
        .end_element()
        .end_element();
    write_watermark_suffix(&mut writer);
    writer.finish()
}

fn serialize_picture_watermark(
    relationship_id: Option<&str>,
    scale: f64,
    washout: bool,
    width_emu: Option<f64>,
    height_emu: Option<f64>,
) -> String {
    let Some(relationship_id) = relationship_id.filter(|value| !value.is_empty()) else {
        return String::new();
    };
    let width = width_emu.map(|value| value / EMU_PER_PT).unwrap_or(311.4);
    let height = height_emu.map(|value| value / EMU_PER_PT).unwrap_or(width);
    let scale = if scale == 0.0 { 1.0 } else { scale };
    let style = format!(
        "position:absolute;margin-left:0;margin-top:0;width:{}pt;height:{}pt;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin",
        js_number(width * scale),
        js_number(height * scale)
    );

    let mut writer = XmlWriter::with_capacity(1_400);
    write_watermark_prefix(&mut writer);
    write_picture_shapetype(&mut writer);
    writer
        .start_element("v:shape")
        .attribute("id", "WordPictureWatermark1")
        .attribute("o:spid", "_x0000_s2050")
        .attribute("type", "#_x0000_t75")
        .attribute("style", &style)
        .attribute("o:allowincell", "f")
        .start_element("v:imagedata")
        .attribute("r:id", relationship_id)
        .attribute("o:title", "watermark");
    if washout {
        writer
            .attribute("gain", "19661f")
            .attribute("blacklevel", "22938f");
    }
    writer.end_element().end_element();
    write_watermark_suffix(&mut writer);
    writer.finish()
}

fn write_watermark_prefix(writer: &mut XmlWriter) {
    writer
        .start_element("w:p")
        .start_element("w:r")
        .start_element("w:rPr")
        .start_element("w:noProof")
        .end_element()
        .end_element()
        .start_element("w:pict");
}

fn write_watermark_suffix(writer: &mut XmlWriter) {
    writer.end_element().end_element().end_element();
}

fn write_text_shapetype(writer: &mut XmlWriter) {
    writer
        .start_element("v:shapetype")
        .attribute("id", "_x0000_t136")
        .attribute("coordsize", "21600,21600")
        .attribute("o:spt", "136")
        .attribute("adj", "10800")
        .attribute("path", "m@7,l@8,m@5,21600l@6,21600e")
        .start_element("v:formulas");
    for equation in [
        "sum #0 0 10800",
        "prod #0 2 1",
        "sum 21600 0 @1",
        "sum 0 0 @2",
        "sum 21600 0 @3",
        "if @0 @3 0",
        "if @0 21600 @1",
        "if @0 0 @2",
        "if @0 @4 21600",
        "mid @5 @6",
        "mid @8 @5",
        "mid @7 @8",
        "mid @6 @7",
        "sum @6 0 @5",
    ] {
        writer
            .start_element("v:f")
            .attribute("eqn", equation)
            .end_element();
    }
    writer
        .end_element()
        .start_element("v:path")
        .attribute("textpathok", "t")
        .attribute("o:connecttype", "custom")
        .attribute("o:connectlocs", "@9,0;@10,10800;@9,21600;@11,10800")
        .attribute("o:connectangles", "270,180,90,0")
        .end_element()
        .start_element("v:textpath")
        .attribute("on", "t")
        .attribute("fitshape", "t")
        .end_element()
        .start_element("v:handles")
        .start_element("v:h")
        .attribute("position", "#0,bottomRight")
        .attribute("xrange", "6629,14971")
        .end_element()
        .end_element()
        .start_element("o:lock")
        .attribute("v:ext", "edit")
        .attribute("text", "t")
        .attribute("shapetype", "t")
        .end_element()
        .end_element();
}

fn write_picture_shapetype(writer: &mut XmlWriter) {
    writer
        .start_element("v:shapetype")
        .attribute("id", "_x0000_t75")
        .attribute("coordsize", "21600,21600")
        .attribute("o:spt", "75")
        .attribute("o:preferrelative", "t")
        .attribute("path", "m@4@5l@4@11@9@11@9@5xe")
        .attribute("filled", "f")
        .attribute("stroked", "f")
        .start_element("v:stroke")
        .attribute("joinstyle", "miter")
        .end_element()
        .start_element("v:formulas");
    for equation in [
        "if lineDrawn pixelLineWidth 0",
        "sum @0 1 0",
        "sum 0 0 @1",
        "prod @2 1 2",
        "prod @3 21600 pixelWidth",
        "prod @3 21600 pixelHeight",
        "sum @0 0 1",
        "prod @6 1 2",
        "prod @7 21600 pixelWidth",
        "sum @8 21600 0",
        "prod @7 21600 pixelHeight",
        "sum @10 21600 0",
    ] {
        writer
            .start_element("v:f")
            .attribute("eqn", equation)
            .end_element();
    }
    writer
        .end_element()
        .start_element("v:path")
        .attribute("o:extrusionok", "f")
        .attribute("gradientshapeok", "t")
        .attribute("o:connecttype", "rect")
        .end_element()
        .start_element("o:lock")
        .attribute("v:ext", "edit")
        .attribute("aspectratio", "t")
        .end_element()
        .end_element();
}

fn javascript_trim(value: &str) -> &str {
    value.trim_matches(is_ecmascript_whitespace)
}

fn is_ecmascript_whitespace(character: char) -> bool {
    matches!(
        character,
        '\u{0009}'
            ..='\u{000D}'
                | '\u{0020}'
                | '\u{00A0}'
                | '\u{1680}'
                | '\u{2000}'..='\u{200A}'
                | '\u{2028}'
                | '\u{2029}'
                | '\u{202F}'
                | '\u{205F}'
                | '\u{3000}'
                | '\u{FEFF}'
    )
}

#[cfg(test)]
mod tests {
    use crate::xml::{ParseBudget, ParseLimits, parse_xml};
    use sha2::{Digest, Sha256};

    use super::*;

    fn header(content: &str) -> String {
        format!(
            r#"<w:hdr xmlns:w="w" xmlns:v="v" xmlns:o="o" xmlns:mc="mc" xmlns:r="r">{content}</w:hdr>"#
        )
    }

    fn shape(id: &str, text: &str) -> String {
        format!(
            r##"<w:pict><v:shape id="{id}" style="rotation:315" fillcolor="silver"><v:textpath style="font-family:Arial" string="{text}"/></v:shape></w:pict>"##
        )
    }

    #[test]
    fn a_header_holds_the_watermark_of_its_model_once() {
        let run =
            |drawing: &str| format!("<w:p><w:r>{drawing}</w:r><w:r><w:t>Text</w:t></w:r></w:p>");
        let write = |mark: Option<&Watermark>, had: Option<&Watermark>, content: &str| {
            with_watermark(mark, had, content.to_owned(), header)
        };
        let text = |text: &str| text_watermark_of(&header(&shape("", text))).unwrap();
        let (draft, last, art) = (text("DRAFT"), text("FINAL"), text("Letterhead"));
        let own = serialize_watermark(&last);
        let drawn = drawing_of(&own);
        let mark = shape("PowerPlusWaterMarkObject7", "DRAFT");
        let word_art = shape("WordArt 1", "Letterhead");
        let choice = format!(
            "<mc:AlternateContent><mc:Choice>{mark}</mc:Choice><mc:Fallback><w:t>DRAFT</w:t></mc:Fallback></mc:AlternateContent>"
        );
        for drawing in [&mark, &choice] {
            let content = run(drawing);
            assert_eq!(write(Some(&draft), Some(&draft), &content), content);
            assert_eq!(write(Some(&draft), None, &content), content);
            assert_eq!(write(Some(&last), Some(&draft), &content), run(drawn));
            assert_eq!(write(None, Some(&draft), &content), run(""));
            assert_eq!(write(None, None, &content), content);
            assert_eq!(write(Some(&last), None, &content), own.clone() + &content);
        }
        let both = mark.replace("</w:pict>", "") + word_art.strip_prefix("<w:pict>").unwrap();
        assert_eq!(write(None, Some(&draft), &run(&both)), run(&word_art));
        let beside = run(&(drawn.to_owned() + &word_art));
        assert_eq!(write(Some(&last), Some(&draft), &run(&both)), beside);
        assert_eq!(
            write(None, Some(&draft), &run(&(mark.clone() + &mark))),
            run("")
        );
        for content in [run(&word_art), run(&(word_art.clone() + &mark))] {
            assert_eq!(write(Some(&art), Some(&art), &content), content);
            assert_eq!(write(None, Some(&art), &content), content);
            assert_eq!(
                write(Some(&last), Some(&art), &content),
                own.clone() + &content
            );
        }
        // A picture always stands in front of the blocks, whatever they hold.
        let picture = Watermark::Picture {
            relationship_id: Some("rId5".to_owned()),
            media_path: None,
            content_type: None,
            data_url: None,
            scale: 1.0,
            washout: true,
            width_emu: None,
            height_emu: None,
        };
        let front = serialize_watermark(&picture);
        let drawn = r#"<w:pict><v:shape id="WordPictureWatermark9"><v:imagedata r:id="rId5" gain="1"/></v:shape></w:pict>"#;
        for content in [run(&mark), run(&word_art), run(drawn), String::new()] {
            assert_eq!(
                write(Some(&picture), None, &content),
                front.clone() + &content
            );
        }
        assert_eq!(
            write(Some(&picture), Some(&draft), &run(&mark)),
            front + &run("")
        );
        assert_eq!(write(None, None, &run(drawn)), run(drawn));
        assert_eq!(
            text_watermark_of(&header(&(drawn.to_owned() + &mark))),
            None
        );
    }

    #[test]
    fn text_watermark_has_pinned_geometry_and_order() {
        let watermark = Watermark::Text {
            text: "DRAFT".to_owned(),
            font: "Calibri".to_owned(),
            color: "#C0C0C0".to_owned(),
            semitransparent: true,
            layout: "diagonal".to_owned(),
            font_size: Some(42.5),
        };
        let xml = serialize_watermark(&watermark);
        assert_eq!(xml.len(), 1_335);
        assert_eq!(
            format!("{:x}", Sha256::digest(xml.as_bytes())),
            "d90d90638898524669dc4c4705f5743396b482d825fd23de2e82b98ca634a8e9"
        );
        assert!(xml.starts_with(
            "<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:pict><v:shapetype id=\"_x0000_t136\""
        ));
        assert!(xml.contains("width:130pt;height:65pt;rotation:315"));
        assert!(xml.contains("<v:fill opacity=\".5\"/>"));
        assert!(xml.contains(
            "<v:textpath style=\"font-family:&quot;Calibri&quot;;font-size:42.5pt\" string=\"DRAFT\"/>"
        ));
        assert!(xml.ends_with("</v:shape></w:pict></w:r></w:p>"));
    }

    #[test]
    fn text_size_counts_utf16_units_after_unicode_trim() {
        let watermark = Watermark::Text {
            text: "\u{FEFF}😀😀😀😀😀\u{3000}".to_owned(),
            font: "Calibri".to_owned(),
            color: "black".to_owned(),
            semitransparent: false,
            layout: "horizontal".to_owned(),
            font_size: None,
        };
        let xml = serialize_watermark(&watermark);
        assert!(xml.contains("width:260pt;height:130pt;z-index"));
    }

    #[test]
    fn picture_watermark_matches_scaling_washout_and_unresolved_omission() {
        let unresolved = Watermark::Picture {
            relationship_id: None,
            media_path: None,
            content_type: None,
            data_url: None,
            scale: 1.0,
            washout: false,
            width_emu: None,
            height_emu: None,
        };
        assert_eq!(serialize_watermark(&unresolved), "");

        let watermark = Watermark::Picture {
            relationship_id: Some("rId7".to_owned()),
            media_path: None,
            content_type: None,
            data_url: None,
            scale: 0.5,
            washout: true,
            width_emu: Some(3_954_780.0),
            height_emu: Some(1_977_390.0),
        };
        let xml = serialize_watermark(&watermark);
        assert_eq!(xml.len(), 1_166);
        assert_eq!(
            format!("{:x}", Sha256::digest(xml.as_bytes())),
            "b8cbeb6d07e256a41ee355bcf6bad629b3c04c736d435cac21feb22c83c2d58d"
        );
        assert!(xml.contains("width:155.7pt;height:77.85pt;z-index"));
        assert!(xml.contains(
            "<v:imagedata r:id=\"rId7\" o:title=\"watermark\" gain=\"19661f\" blacklevel=\"22938f\"/>"
        ));
    }

    #[test]
    fn escapes_every_watermark_string_without_double_escaping() {
        let attack = "\"/><evil attr='&";
        let watermark = Watermark::Text {
            text: attack.to_owned(),
            font: attack.to_owned(),
            color: attack.to_owned(),
            semitransparent: false,
            layout: "horizontal".to_owned(),
            font_size: None,
        };
        let xml = serialize_watermark(&watermark);
        assert!(!xml.contains("<evil"));
        assert!(!xml.contains("attr='"));
        assert_eq!(
            xml.matches("&quot;/&gt;&lt;evil attr=&apos;&amp;").count(),
            3
        );
        assert!(xml.contains("font-family:&quot;&quot;/&gt;&lt;evil"));

        let picture = Watermark::Picture {
            relationship_id: Some(attack.to_owned()),
            media_path: None,
            content_type: None,
            data_url: None,
            scale: 1.0,
            washout: false,
            width_emu: None,
            height_emu: None,
        };
        assert!(!serialize_watermark(&picture).contains("<evil"));
    }

    #[test]
    fn emitted_text_watermark_parses_back() {
        let original = Watermark::Text {
            text: "CONFIDENTIAL".to_owned(),
            font: "Aptos".to_owned(),
            color: "#D8D8D8".to_owned(),
            semitransparent: true,
            layout: "diagonal".to_owned(),
            font_size: None,
        };
        let fragment = serialize_watermark(&original);
        let xml = format!(
            "<w:hdr xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">{fragment}</w:hdr>"
        );
        let limits = ParseLimits::default();
        let parsed = parse_xml(
            xml.as_bytes(),
            "word/header1.xml",
            &mut ParseBudget::new(&limits),
        )
        .unwrap();
        assert_eq!(
            crate::vml::extract_watermark(parsed.root(), None, None),
            Some(original)
        );
    }

    const PICTURE: &str = r#"<w:pict><v:shape id="WordPictureWatermark9" style="width:200pt"><v:imagedata r:id="rId5"/></v:shape></w:pict>"#;

    /// What a save writes of the changed paragraphs, and of the first as an exact patch.
    fn kept(source: &str, changed: &[(u32, &str)], removed: &[u32]) -> (Vec<String>, String) {
        kept_beside(source, changed, removed, &[])
    }

    /// As [`kept`], with paragraphs of which only the formatting changed.
    fn kept_beside(
        source: &str,
        changed: &[(u32, &str)],
        removed: &[u32],
        format_only: &[u32],
    ) -> (Vec<String>, String) {
        let source = format!(
            r#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">{source}</w:hdr>"#
        );
        let changed: BTreeMap<u32, String> = changed
            .iter()
            .map(|(ordinal, xml)| (*ordinal, (*xml).to_owned()))
            .collect();
        let part = S13SplicedPart {
            changed: changed.keys().copied().collect(),
            removed: removed.to_vec(),
            format_only: format_only.to_vec(),
            ..S13SplicedPart::default()
        };
        let mut patched = changed.clone();
        let mut recorded = RecordedParagraphs {
            written: changed.into_iter().collect(),
            ..RecordedParagraphs::default()
        };
        keep(&source, &part, &mut recorded, &mut patched);
        let written = part.changed.iter().map(|at| recorded.written[at].clone());
        (written.collect(), patched[&part.changed[0]].clone())
    }

    #[test]
    fn a_paragraph_written_anew_keeps_the_picture_of_the_watermark_in_it() {
        let words = "<w:r><w:t>Text</w:t></w:r>";
        let line = format!("<w:p><w:r>{PICTURE}</w:r>{words}</w:p>");
        let after = format!("<w:r>{PICTURE}</w:r>");
        for (written, expected) in [
            (
                format!("<w:p>{words}</w:p>"),
                format!("<w:p>{after}{words}</w:p>"),
            ),
            ("<w:p/>".to_owned(), format!("<w:p>{after}</w:p>")),
            (
                format!("<w:p><w:pPr><w:jc/></w:pPr><w:r/>{words}</w:p>"),
                format!("<w:p><w:pPr><w:jc/></w:pPr>{after}{words}</w:p>"),
            ),
        ] {
            // Its own exact patch has the picture already.
            let kept = kept(&line, &[(0, &written)], &[]);
            assert_eq!(kept, (vec![expected], written));
        }
    }

    #[test]
    fn only_the_one_plain_picture_of_a_header_is_put_back() {
        let run = format!("<w:r>{PICTURE}</w:r>");
        let line = |content: &str| format!("<w:p>{content}</w:p>");
        let around = |name: &str| line(&format!("<{name}>{run}</{name}>"));
        let shape_of = |name: &str| PICTURE.replace("WordPictureWatermark9", name);
        let logo = PICTURE.replace(
            "</w:pict>",
            r#"<v:shape id="Logo"><v:imagedata r:id="rId6"/></v:shape></w:pict>"#,
        );
        let bookmarked = PICTURE.replace(
            "</v:shape>",
            r#"<v:textbox><w:txbxContent><w:p><w:bookmarkStart w:id="1" w:name="a"/></w:p></w:txbxContent></v:textbox></v:shape>"#,
        );
        let boxed = PICTURE.replace(
            "</v:shape>",
            "<v:textbox><w:txbxContent><w:p/></w:txbxContent></v:textbox></v:shape>",
        );
        let group = PICTURE
            .replace("<v:shape ", "<v:group><v:shape ")
            .replace("</w:pict>", "</v:group></w:pict>");
        for source in [
            line(&format!("<w:r>{}</w:r>", shape_of("Logo"))),
            line(&format!("<w:r>{logo}</w:r>")),
            line(&format!("<w:r>{bookmarked}</w:r>")),
            line(&format!("<w:r>{boxed}</w:r>")),
            line(&format!("<w:r>{group}</w:r>")),
            line(&format!(
                "<w:r>{}</w:r>",
                shape("PowerPlusWaterMark", "DRAFT")
            )),
            line(&format!("{run}{run}")),
            line(&run) + &line(&format!("<w:r>{}</w:r>", shape("WordArt", "Letterhead"))),
            line(&format!(
                "<w:r><mc:AlternateContent><mc:Choice>{PICTURE}</mc:Choice><mc:Fallback/></mc:AlternateContent></w:r>"
            )),
            around("ve:AlternateContent"),
            around("w:ins"),
            around("w:del"),
            around("w:moveTo"),
            around("w:smartTag"),
            around("w:hyperlink"),
            around("w:customXml"),
            around("m:oMath"),
            format!(
                "<w:p><w:r><w:pict><v:shape><v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox></v:shape></w:pict></w:r></w:p>",
                line(&run)
            ),
        ] {
            let written = kept(&source, &[(0, "<w:p/>")], &[]).0;
            assert_eq!(written, ["<w:p/>"], "{source}");
        }
    }

    #[test]
    fn the_picture_of_a_paragraph_that_is_gone_goes_to_one_that_is_written() {
        let line = format!("<w:p><w:r>{PICTURE}</w:r></w:p>");
        let empty = "<w:p/>";
        let gone = kept(&format!("{empty}{line}"), &[(0, empty)], &[1]);
        assert_eq!(gone, (vec![line.clone()], line.clone()));
        let formatted = [(0, empty)];
        assert_eq!(kept_beside(&line, &formatted, &[], &[0]).0, [empty]);
        let beside = format!("{empty}{line}");
        assert_eq!(kept_beside(&beside, &formatted, &[1], &[0]).0, [empty]);
        assert_eq!(kept(&beside, &[(0, empty)], &[]).0, [empty]);
        let control = |kind: &str| {
            format!("<w:sdt><w:sdtPr>{kind}</w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt>")
        };
        let title = control("<w:text/>");
        let gallery =
            control(r#"<w:docPartObj><w:docPartGallery w:val="Watermarks"/></w:docPartObj>"#);
        let beside = format!("{title}{line}{empty}{empty}");
        let written = kept(&beside, &[(0, empty), (3, empty)], &[1]).0;
        assert_eq!(written, [empty, &line]);
        assert_eq!(kept(&beside, &[(0, empty)], &[1]).0, [empty]);
        let written = kept(&format!("{gallery}{line}"), &[(0, empty)], &[1]).0;
        assert_eq!(written, [line]);
    }

    #[test]
    fn a_kept_picture_has_the_prefixes_and_the_properties_of_its_run() {
        let office = r#"xmlns:office="urn:schemas-microsoft-com:office:office""#;
        let drawing = PICTURE.replace("<v:shape ", r#"<v:shape office:spid="_x0000_s1" "#);
        let line = format!("<w:p><w:r {office}>{drawing}</w:r></w:p>");
        let bare = format!("<w:p><w:r>{drawing}</w:r></w:p>");
        let around = |name: &str| format!("<{name} {office}>{bare}</{name}>");
        let cell = format!("<w:tbl><w:tr>{}</w:tr></w:tbl>", around("w:tc"));
        let own = bare.replace("<w:p>", &format!("<w:p {office}>"));
        for source in [line.clone(), own, around("w:sdtContent"), cell] {
            assert_eq!(kept(&source, &[(0, "<w:p/>")], &[]).0, [line.as_str()]);
        }
        let quoted = line.replace(office, r#"xmlns:office='a"b'"#);
        let written = kept(&quoted, &[(0, "<w:p/>")], &[]).0;
        assert_eq!(written, [quoted]);

        let run = format!("<w:r><w:rPr><w:vanish/></w:rPr>{PICTURE}<w:t>Text</w:t></w:r>");
        let hidden = format!("<w:p>{}</w:p>", run.replace("<w:t>Text</w:t>", ""));
        let changed = "<w:vanish/><w:rPrChange><w:rPr><w:b/></w:rPr></w:rPrChange></w:rPr>";
        for run in [run.clone(), run.replace("<w:vanish/></w:rPr>", changed)] {
            let written = kept(&format!("<w:p>{run}</w:p>"), &[(0, "<w:p/>")], &[]).0;
            assert_eq!(written, [hidden.as_str()]);
        }
    }

    #[test]
    fn only_the_picture_a_header_was_opened_with_is_named() {
        let part = header(&format!("<w:p><w:r>{PICTURE}</w:r></w:p>"));
        let mark = |part: &str| {
            let limits = ParseLimits::default();
            let part = parse_xml(part.as_bytes(), "header", &mut ParseBudget::new(&limits));
            extract_watermark(part.unwrap().root(), None, None)
        };
        assert!(names_picture_of(mark(&part).as_ref(), &part));
        let other = header(&PICTURE.replace("rId5", "rId6"));
        let resized = header(&PICTURE.replace("200pt", "100pt"));
        let text = header(&shape("PowerPlusWaterMark", "DRAFT"));
        for part_of_other in [other, resized, text] {
            assert!(!names_picture_of(mark(&part_of_other).as_ref(), &part));
        }
        assert!(!names_picture_of(None, &part));
    }
}
