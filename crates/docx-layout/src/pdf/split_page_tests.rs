//! A table row that goes over two pages, painted from a display list: what each page writes.

use std::collections::BTreeSet;

use ooxml_pdf::{Document, ElementId, Kid, Op, Page};
use ooxml_text::{FontId, FontStore, PathCmd};
use serde_json::{Value, json};

use super::tests::display_page;
use super::{PdfPainter, with_doubled_lines};

/// The row is cut at this height on the first page and goes on at `TOP` on the next one.
const CUT: f64 = 50.0;
const TOP: f64 = 10.0;

#[derive(Clone, Copy, PartialEq)]
enum Kind {
    Text,
    /// A part of a chart that has the text as its name.
    Chart,
    /// A text in a chart. The chart has its capital as the name.
    Label,
}

#[derive(Clone, Copy, PartialEq)]
enum Place {
    Cell,
    /// A table in the cell.
    Nested,
    /// A cell that began in the row before.
    Merged,
    /// A table in such a cell.
    NestedMerged,
}

#[derive(Clone)]
struct Word {
    text: String,
    kind: Kind,
    place: Place,
    href: Option<String>,
    column: u64,
    paragraph: u64,
    /// Its line in the paragraph.
    line: u64,
    x: f64,
    baseline: f64,
}

fn word(text: &str, paragraph: u64, x: f64, baseline: f64) -> Word {
    Word {
        text: text.into(),
        kind: Kind::Text,
        place: Place::Cell,
        href: None,
        column: 0,
        paragraph,
        line: 0,
        x,
        baseline,
    }
}

impl Word {
    fn linked(mut self, href: &str) -> Self {
        self.href = Some(href.into());
        self
    }

    fn in_column(mut self, column: u64) -> Self {
        self.column = column;
        self
    }

    fn of(mut self, kind: Kind) -> Self {
        self.kind = kind;
        self
    }

    fn at(mut self, place: Place) -> Self {
        self.place = place;
        self
    }

    /// The same word on the next page.
    fn next(&self) -> Self {
        let baseline = self.baseline - CUT + TOP;
        Self {
            baseline,
            ..self.clone()
        }
    }
}

fn next(words: &[Word]) -> Vec<Word> {
    words.iter().map(Word::next).collect()
}

struct Cell {
    fonts: FontStore,
    font: FontId,
}

impl Cell {
    fn new() -> Self {
        let mut fonts = FontStore::default();
        let face = ooxml_text::base_latin_face(false, false).to_vec();
        let font = fonts.register(face).unwrap();
        Self { fonts, font }
    }

    fn shape(&self, text: &str) -> Vec<ooxml_text::ShapedGlyph> {
        ooxml_text::shape(&self.fonts, self.font, text, 12.0, &[]).unwrap()
    }

    fn width(&self, text: &str) -> f64 {
        let glyphs = self.shape(text);
        glyphs.iter().map(|glyph| f64::from(glyph.x_advance)).sum()
    }

    /// Whether any ink of the word is inside the cell, or touches its edge.
    fn is_shown(&self, word: &Word) -> bool {
        if word.kind == Kind::Chart {
            return false;
        }
        self.shape(&word.text).iter().any(|glyph| {
            let id = u16::try_from(glyph.glyph_id).unwrap();
            let outline = self.fonts.outline_glyph(self.font, id).unwrap();
            let heights = outline.cmds.iter().filter_map(|command| match command {
                PathCmd::MoveTo { y, .. } | PathCmd::LineTo { y, .. } => Some(*y),
                PathCmd::QuadTo { y, .. } | PathCmd::CubicTo { y, .. } => Some(*y),
                PathCmd::Close => None,
            });
            let at = |height| word.baseline - f64::from(height) * 12.0 / f64::from(outline.upem);
            let edges: Vec<f64> = heights.map(at).collect();
            edges.iter().any(|y| *y < CUT + 0.1) && edges.iter().any(|y| *y > TOP - 0.1)
        })
    }

    fn page(
        &self,
        words: &[Word],
        change: impl Fn(&mut Value),
    ) -> crate::display_list::DisplayPage {
        let mut start = 0;
        let words = words.iter().map(|word| {
            let mut x = word.x;
            let glyphs: Vec<Value> = self
                .shape(&word.text)
                .iter()
                .map(|glyph| {
                    let left = x;
                    x += f64::from(glyph.x_advance);
                    json!({"id": glyph.glyph_id, "x": left, "y": word.baseline,
                        "cluster": glyph.cluster, "advance": glyph.x_advance})
                })
                .collect();
            let end = start + word.text.chars().count();
            let mut run = match word.kind {
                Kind::Chart => json!({
                    "kind": "rect", "x": word.x, "y": word.baseline - 8.0, "w": 6, "h": 8,
                    "fill": "#808080", "chart": {"label": word.text},
                    "blockKey": format!("chart-{}", word.text),
                }),
                Kind::Text | Kind::Label => json!({
                    "kind": "glyphRun", "fontId": self.font.to_u32(), "size": 12,
                    "color": "#000000", "text": word.text, "glyphs": glyphs,
                    "blockKey": format!("block-{}", word.paragraph), "lineIndex": word.line,
                }),
            };
            if word.kind == Kind::Label {
                run["chart"] = json!({"label": word.text.to_uppercase()});
                run["blockKey"] = json!(format!("chart-{}", word.text));
            }
            let (row, span) = match word.place {
                Place::Merged | Place::NestedMerged => (0, 2),
                Place::Cell | Place::Nested => (1, 1),
            };
            let mut place = json!({
                "docStart": start, "docEnd": end,
                "table": {"tableId": "t", "rowStart": 0, "rowEnd": 2, "rowCount": 2, "columnCount": 2},
                "cell": {"row": row, "col": word.column, "rowSpan": span, "colSpan": 1},
                "clipGroup": {"id": format!("clip-t-r{row}-c{}", word.column),
                    "clip": {"x": 0, "y": TOP, "w": 96, "h": CUT - TOP}},
            });
            if matches!(word.place, Place::Nested | Place::NestedMerged) {
                place["table"] = json!({"tableId": "n", "parentTableId": "t", "rowStart": 0,
                    "rowEnd": 1, "rowCount": 1, "columnCount": 1});
                place["cell"] = json!({"row": 0, "col": 0, "rowSpan": 1, "colSpan": 1});
            }
            let place = place.as_object().unwrap().clone();
            run.as_object_mut().unwrap().extend(place);
            if word.kind == Kind::Label {
                // it has the place of its chart, and is in no line
                run.as_object_mut().unwrap().remove("lineIndex");
            }
            if let Some(href) = &word.href {
                run["href"] = json!(href);
            }
            start = end;
            change(&mut run);
            run
        });
        display_page(words.collect())
    }

    /// The pages written one after the other, and the text counts of each.
    fn write(&self, pages: &[&[Word]], change: impl Fn(&mut Value)) -> (Document, Vec<[usize; 4]>) {
        let mut painter = PdfPainter::new(None, None, None);
        for (index, words) in pages.iter().enumerate() {
            let page = self.page(words, &change);
            let chains = Default::default();
            painter
                .paint_page(&page, index as u32, &self.fonts, &chains)
                .unwrap();
        }
        let counts = painter.text_counts().to_vec();
        (painter.finish().0, counts)
    }
}

fn texts(page: &Page) -> Vec<&str> {
    let runs = page.ops.iter().filter_map(|op| match op {
        Op::GlyphRun(run) => Some(run.text.as_str()),
        _ => None,
    });
    runs.collect()
}

/// The text as a reader that goes by the structure of the document gets it.
fn read(document: &Document) -> String {
    fn walk(document: &Document, ElementId(id): ElementId, text: &mut String) {
        let element = &document.structure.as_ref().unwrap().elements[id as usize];
        if let Some(words) = element.words.as_ref().or(element.alt.as_ref()) {
            text.push_str(words);
            return;
        }
        for kid in &element.kids {
            match kid {
                Kid::Element(id) => walk(document, *id, text),
                Kid::Content { page, ops } => {
                    for op in &document.pages[*page as usize].ops[ops.clone()] {
                        if let Op::GlyphRun(run) = op {
                            text.push_str(&run.text);
                        }
                    }
                }
                Kid::Link { .. } => {}
            }
        }
    }
    let mut text = String::new();
    for id in &document.structure.as_ref().unwrap().kids {
        walk(document, *id, &mut text);
    }
    text
}

fn links(page: &Page) -> BTreeSet<String> {
    let links = page.ops.iter().filter_map(|op| match op {
        Op::Link { target, .. } => Some(format!("{target:?}")),
        _ => None,
    });
    links.collect()
}

#[test]
fn a_line_at_the_cut_is_written_where_it_is_seen() {
    let words = [word("up", 0, 5.0, 45.0), word("low", 1, 5.0, 62.0)];
    let (document, counts) = Cell::new().write(&[&words, &next(&words)], |_| {});
    assert_eq!(texts(&document.pages[0]), ["up"]);
    assert_eq!(texts(&document.pages[1]), ["low"]);
    assert_eq!(counts, [[2, 2, 0, 0], [3, 3, 0, 0]]);
}

#[test]
fn a_painting_that_lacks_a_letter_is_written_beside_the_whole_one() {
    let words = [word("ab", 0, 5.0, 62.0)];
    let beside = next(&words);
    for lacks in [0, 1] {
        let page = std::cell::Cell::new(0);
        let (document, counts) = Cell::new().write(&[&words, &beside], |word| {
            if page.replace(page.get() + 1) == lacks {
                word["glyphs"].as_array_mut().unwrap().remove(0);
            }
        });
        let all: String = document.pages.iter().flat_map(texts).collect();
        assert!(all.contains("ab"), "{lacks}: {all}");
        assert_eq!(counts[lacks], [2, 1, 0, 1]);
    }
}

#[test]
fn letters_that_are_shown_stay_when_they_are_written_with_hidden_ones() {
    let cell = Cell::new();
    // the accent reaches over the cut, the x does not
    let accent = word("\u{c9}", 1, 5.0 + cell.width("x"), 57.0);
    let words = [word("x", 0, 5.0, 57.0), accent];
    assert!(!cell.is_shown(&words[0]) && cell.is_shown(&words[1]));
    let (document, _) = cell.write(&[&words, &next(&words)], |_| {});
    assert_eq!(texts(&document.pages[0]), ["x\u{c9}"]);
}

#[test]
fn a_blank_that_can_be_clicked_keeps_its_link() {
    let blank = word("\u{a0}", 0, 5.0, 45.0).linked("https://example.com/");
    let words = [blank, word("word", 0, 20.0, 62.0)];
    let (document, _) = Cell::new().write(&[&words, &next(&words[1..])], |_| {});
    assert_eq!(links(&document.pages[0]).len(), 1);
}

#[test]
fn a_link_at_the_cut_is_written_where_it_is_seen() {
    let link = word("low", 1, 5.0, 62.0).linked("https://example.com/");
    let words = [word("up", 0, 5.0, 45.0), link];
    let (document, _) = Cell::new().write(&[&words, &next(&words)], |_| {});
    assert_eq!(texts(&document.pages[0]), ["up"]);
    assert_eq!(texts(&document.pages[1]), ["low"]);
    let links = document.pages.iter().map(|page| links(page).len());
    assert!(links.eq([0, 1]));
}

#[test]
fn a_link_stays_when_the_next_page_has_another_one_of_the_same_text() {
    // the next page does not reach up to the first blank
    let blank = |x, baseline, href| word("\u{a0}", 0, x, baseline).linked(href);
    let first = blank(5.0, 45.0, "https://example.com/1");
    let second = blank(10.0, 62.0, "https://example.com/2");
    let words = [first, second, word("word", 0, 20.0, 62.0)];
    let mut beside = next(&words[1..]);
    beside.push(word("\u{a0}", 0, 60.0, 22.0));
    let (document, _) = Cell::new().write(&[&words, &beside], |_| {});
    let kept = links(&document.pages[0]);
    assert!(
        kept.iter().any(|link| link.contains("example.com/1")),
        "{kept:?}"
    );
}

#[test]
fn lines_shown_in_another_order_than_they_are_read_stay_on_both_pages() {
    let words = [word("low", 0, 5.0, 62.0), word("up", 1, 5.0, 45.0)];
    let (document, _) = Cell::new().write(&[&words, &next(&words)], |_| {});
    for page in &document.pages {
        assert_eq!(texts(page), ["low", "up"]);
    }
}

#[test]
fn cells_of_which_one_has_to_stay_are_read_in_order() {
    let (left, right) = (
        word("a", 0, 5.0, 62.0),
        word("b", 1, 50.0, 62.0).in_column(1),
    );
    // the next page does not reach up to the blank
    let blank = word("\u{a0}", 1, 60.0, 45.0).in_column(1);
    let words = [left, right, blank];
    let (document, _) = Cell::new().write(&[&words, &next(&words[..2])], |_| {});
    assert_eq!(texts(&document.pages[0])[..2], ["a", "b"]);
}

#[test]
fn a_chart_between_two_lines_is_read_between_them() {
    for with_blank in [false, true] {
        let mut words = vec![word("a", 0, 5.0, 62.0)];
        if with_blank {
            // the next page does not reach up to it
            words.push(word("\u{a0}", 0, 40.0, 45.0));
        }
        words.push(word("B", 1, 20.0, 62.0).of(Kind::Chart));
        let mut last = word("c", 0, 5.0, 64.0);
        last.line = 1;
        words.push(last);
        let mut beside = next(&words);
        beside.retain(|word| word.baseline > TOP);
        let (document, _) = Cell::new().write(&[&words, &beside], |_| {});
        let read = read(&document);
        assert!(
            ["a", "B", "c"].iter().all(|name| read.contains(name)),
            "{read}"
        );
        assert_eq!(out_of_order(names(&read)), 0, "{read}");
    }
}

/// Hidden lines in front of something that is hidden too and cannot leave.
#[test]
fn what_stands_in_a_cell_over_two_rows_keeps_the_lines_beside_it() {
    let cell = Cell::new();
    let line = word("b", 1, 50.0, 62.0).in_column(1);
    let table = word("a", 0, 5.0, 62.0).at(Place::NestedMerged);
    let chart = word("a", 0, 5.0, 30.0).of(Kind::Chart).at(Place::Merged);
    for beside in [table, chart] {
        let words = [beside, line.clone()];
        let (document, _) = cell.write(&[&words, &next(&words)], without_cell);
        for page in &document.pages {
            assert!(texts(page).contains(&"b"));
        }
    }
}

#[test]
fn a_blank_that_one_painting_lacks_stays_on_the_other_page() {
    let blank = |text: &str| word(text, 0, 12.0, 62.0);
    let words = [
        word("a", 0, 5.0, 62.0),
        blank("\u{a0}"),
        word("b", 0, 19.0, 62.0),
    ];
    let hyphen = [words[0].clone(), words[2].clone(), blank("\u{ad}")];
    for (beside, lacks) in [(next(&words), 1), (next(&words), 4), (next(&hyphen), 1)] {
        let painted = std::cell::Cell::new(0);
        let (document, _) = Cell::new().write(&[&words, &beside], |word| {
            if painted.replace(painted.get() + 1) == lacks {
                word["glyphs"] = json!([]);
            }
        });
        let first = texts(&document.pages[0]).concat();
        assert!(first.starts_with('a') && first.ends_with('b'), "{first:?}");
    }
}

#[test]
fn a_word_with_a_raised_letter_over_two_lines_is_read_as_one() {
    let cell = Cell::new();
    let after = |text: &str| 5.0 + cell.width(text);
    let mut words = [
        word("car", 0, 5.0, 47.0),
        word("t", 0, after("car"), 40.0),
        word("on", 0, 5.0, 62.0),
    ];
    words[2].line = 1;
    // the next page does not reach up to the raised letter
    let beside = [words[0].next(), words[2].next()];
    let (document, _) = cell.write(&[&words, &beside], |_| {});
    assert!(read(&document).contains("carton"), "{}", read(&document));
}

#[test]
fn a_line_stays_beside_one_of_the_same_letters_in_another_order() {
    // each page paints what is near it: one the raised letter, the other the lowered two
    let y = word("y", 0, 5.0, 62.0);
    let words = [word("x", 0, -20.0, 40.0), y.clone()];
    let beside = [y.next(), word("ax", 0, 12.0, 30.0)];
    let (document, _) = Cell::new().write(&[&words, &beside], |word| {
        if word["text"] == "ax" {
            word["glyphs"].as_array_mut().unwrap().remove(0);
        }
    });
    assert_eq!(texts(&document.pages[0]).concat(), "xy");
}

#[test]
fn a_row_with_more_than_plain_lines_is_written_as_it_is_painted() {
    let cell = Cell::new();
    let first = word("a", 0, 5.0, 62.0);
    // the next page does not reach up to the blank
    let blank = word("\u{a0}", 1, 60.0, 45.0).in_column(1);
    let right = |text: &str, baseline| word(text, 1, 50.0, baseline).in_column(1);
    for words in [
        vec![first.clone(), right("x\u{c9}", 57.0)],
        vec![first.clone(), word("b", 1, 5.0, 64.0).at(Place::Nested)],
        vec![first.clone(), right("x", 57.0).of(Kind::Label)],
        vec![first.clone().at(Place::Merged), right("b", 62.0), blank],
        // the last letter is behind the right edge of the cell
        vec![first.clone(), word("bc", 1, 88.0, 45.0).in_column(1)],
    ] {
        let mut beside = next(&words);
        beside.retain(|word| word.baseline > TOP);
        let (document, _) = cell.write(&[&words, &beside], |_| {});
        assert!(
            texts(&document.pages[0]).contains(&"a"),
            "{:?}",
            words[1].text
        );
        assert_eq!(misread(&cell, &document, &[words, beside]), 0);
        assert_eq!(out_of_order(names(&read(&document))), 0);
    }
}

/// The letters, and the names of charts in small ones.
fn names(text: &str) -> impl Iterator<Item = char> {
    let all = text.chars().filter(char::is_ascii_alphabetic);
    all.map(|letter| letter.to_ascii_lowercase())
}

fn letters(text: &str) -> impl Iterator<Item = char> {
    text.chars().filter(char::is_ascii_lowercase)
}

/// How many pairs of letters the pages write in another order than that of the alphabet, by where
/// each is first met. What a page shows of the second cell comes before what only the next one
/// shows of the first.
fn misread(cell: &Cell, document: &Document, painted: &[Vec<Word>; 2]) -> usize {
    let mut met: Vec<(char, u64, bool)> = Vec::new();
    for (page, words) in document.pages.iter().zip(painted) {
        for letter in letters(&texts(page).concat()) {
            if met.iter().all(|(other, ..)| *other != letter) {
                let mut words = words.iter();
                let word = words.find(|word| word.text.contains(letter)).unwrap();
                let mut alone = word.clone();
                alone.text = letter.into();
                met.push((letter, word.column, cell.is_shown(&alone)));
            }
        }
    }
    let pairs = met.iter().enumerate();
    pairs
        .map(|(index, (letter, column, is_shown))| {
            let behind = met[index + 1..].iter();
            let early =
                behind.filter(|(next, other, _)| next < letter && (column == other || !is_shown));
            early.count()
        })
        .sum()
}

/// How many pairs are first met in another order than that of the alphabet.
fn out_of_order(letters: impl Iterator<Item = char>) -> usize {
    let mut read: Vec<char> = Vec::new();
    for letter in letters {
        if !read.contains(&letter) {
            read.push(letter);
        }
    }
    let pairs = read.iter().enumerate();
    pairs
        .map(|(index, letter)| {
            read[index + 1..]
                .iter()
                .filter(|next| *next < letter)
                .count()
        })
        .sum()
}

/// One or two cells with lines around the cut: words, blanks, links, charts and their texts in them,
/// whole lines and single words raised or lowered, letters of two paragraphs that are written as
/// one, nested tables, and a cell that began in the row before.
fn words_at_random(cell: &Cell, seed: u64) -> Vec<Word> {
    let mut state = seed * 7919 + 1;
    let mut dice = |end: u64| {
        state = state
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        (state >> 33) % end
    };
    let (mut words, mut letters) = (Vec::new(), 'a'..='z');
    // every other row holds nothing but plain lines, some of them raised or lowered as a whole
    let is_plain = dice(2) == 0;
    let (mut paragraph, mut line) = (0, 0);
    for column in 0..1 + dice(2) {
        let mut baseline = 30.0 + dice(25) as f64;
        let is_merged = !is_plain && column == 0 && dice(8) == 0;
        for row in 0..1 + dice(3) {
            if row + column > 0 {
                (paragraph, line) = match dice(2) {
                    1 if row > 0 => (paragraph, line + 1),
                    _ => (paragraph + 1, 0),
                };
            }
            let raised = match dice(3) {
                0 => dice(41) as f64 - 20.0,
                _ => 0.0,
            };
            let place = match dice(10) {
                0 if !is_plain => Place::Nested,
                _ if is_merged && dice(3) == 0 => Place::NestedMerged,
                _ if is_merged => Place::Merged,
                _ => Place::Cell,
            };
            // now and then over the right edge of the cell
            let mut x = if dice(12) == 0 { 86.0 } else { 5.0 };
            for _ in 0..1 + dice(3) {
                let mut text: String = match dice(10) {
                    0 | 1 => String::new(),
                    2 => letters.by_ref().take(2).collect(),
                    _ => letters.by_ref().take(1).collect(),
                };
                if text.is_empty() {
                    text.push(if dice(4) == 0 { '\u{ad}' } else { '\u{a0}' });
                }
                if dice(6) == 0 {
                    (paragraph, line) = (paragraph + 1, 0);
                }
                let lifted = match dice(4) {
                    0 if !is_plain => dice(41) as f64 - 20.0,
                    _ => 0.0,
                };
                let mut word = word(&text, paragraph, x, baseline + raised + lifted);
                (word.line, word.column, word.place) = (line, column, place);
                x += cell.width(&text);
                if dice(4) == 0 {
                    word = word.linked(&format!("https://example.com/{}", words.len()));
                }
                match dice(24) {
                    _ if is_plain => {}
                    0 | 1 if text.len() == 1 => {
                        word.text = text.to_uppercase();
                        word = word.of(Kind::Chart);
                    }
                    2 if text.len() == 1 => word = word.of(Kind::Label),
                    _ => {}
                }
                words.push(word);
            }
            baseline += 6.0 + dice(12) as f64;
        }
    }
    words
}

/// A part of a chart that does not know its cell.
fn without_cell(run: &mut Value) {
    if run.get("chart").is_some() {
        run.as_object_mut().unwrap().remove("cell");
    }
}

/// Takes the first letter out of a few of the runs that have two, a few blanks, and the cell from a
/// few charts.
fn lacking(seed: u64) -> impl Fn(&mut Value) {
    let painted = std::cell::Cell::new(seed);
    move |run| {
        let is_blank = run.get("text").is_some_and(|text| text == "\u{a0}");
        let glyphs = run.get_mut("glyphs").and_then(Value::as_array_mut);
        if painted.replace(painted.get() + 7) % 13 == 0
            && let Some(glyphs) = glyphs.filter(|glyphs| is_blank || glyphs.len() > 1)
        {
            glyphs.remove(0);
        } else if painted.get() % 3 == 0 {
            without_cell(run);
        }
    }
}

#[test]
fn nothing_that_is_shown_or_read_is_lost_at_random_cuts() {
    let (first, count) = (0, 2000);
    let cell = Cell::new();
    let mut shorter = 0;
    for seed in first..first + count {
        let words = words_at_random(&cell, seed);
        // a page paints what is not far outside of it
        let near = |words: &[Word]| -> Vec<Word> {
            let words = words.iter();
            let near = words.filter(|word| (TOP - 8.0..CUT + 18.0).contains(&word.baseline));
            near.cloned().collect()
        };
        let pages = [near(&words), near(&next(&words))];
        let (document, counts) = cell.write(&[&pages[0], &pages[1]], lacking(seed));
        let doubled = with_doubled_lines(|| cell.write(&[&pages[0], &pages[1]], lacking(seed)).0);
        let written = |document: &Document| -> Vec<String> {
            let pages = document.pages.iter();
            pages.map(|page| texts(page).concat()).collect()
        };
        let (now, before) = (written(&document), written(&doubled));
        for (index, words) in pages.iter().enumerate() {
            for word in words.iter().filter(|word| cell.is_shown(word)) {
                let is_written = before[index].contains(&word.text);
                assert!(
                    !is_written || now[index].contains(&word.text),
                    "{seed}: {} {now:?}",
                    word.text
                );
            }
            let letters = letters(&now[index]).count();
            let [source, written, soft, unmapped] = counts.get(index).copied().unwrap_or_default();
            assert_eq!(written, letters, "{seed}");
            assert_eq!(source, written + soft + unmapped, "{seed}");
        }
        for letter in before.concat().chars() {
            assert!(now.concat().contains(letter), "{seed}: {letter} {now:?}");
        }
        // what leaves a page is on the other one, the letters in the same order
        for index in 0..before.len() {
            let (mut kept, mut beside) =
                (letters(&now[index]).peekable(), letters(&now[1 - index]));
            for letter in letters(&before[index]) {
                let is_there =
                    kept.next_if_eq(&letter).is_some() || beside.any(|other| other == letter);
                assert!(is_there, "{seed}: {letter} {now:?} {before:?}");
            }
            for blank in ['\u{a0}', '\u{ad}'] {
                let count = |text: &str| text.chars().filter(|one| *one == blank).count();
                let gone = count(&before[index]) - count(&now[index]);
                assert!(gone <= count(&now[1 - index]), "{seed}: {now:?} {before:?}");
            }
        }
        let clicked = |document: &Document| -> BTreeSet<String> {
            document.pages.iter().flat_map(links).collect()
        };
        assert_eq!(clicked(&document), clicked(&doubled), "{seed}");
        assert!(
            misread(&cell, &document, &pages) <= misread(&cell, &doubled, &pages),
            "{seed}: {now:?} {before:?}"
        );
        // the structure, in which both pages are one text
        let (read, read_before) = (read(&document), read(&doubled));
        let sorted = |text: &str| {
            let mut letters: Vec<char> = letters(text).collect();
            letters.sort_unstable();
            letters
        };
        // the text in a chart is told by the name of that
        let labels = words.iter().filter(|word| word.kind == Kind::Label);
        let labels: String = labels.map(|word| word.text.as_str()).collect();
        let told: String = now
            .concat()
            .chars()
            .filter(|letter| !labels.contains(*letter))
            .collect();
        assert_eq!(sorted(&read), sorted(&told), "{seed}");
        assert!(
            out_of_order(names(&read)) <= out_of_order(names(&read_before)),
            "{seed}: {read:?} {read_before:?}"
        );
        shorter += u64::from(now != before);
    }
    println!("lines left a page in {shorter} of {count}");
    assert!(shorter > count / 10, "{shorter} of {count}");
}
