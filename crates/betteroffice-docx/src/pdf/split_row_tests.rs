use std::collections::HashMap;

use ooxml_pdf::{ElementId, Kid, Op, Page};

use super::PdfOptions;
use super::tests::{document_with_parts, model, runs};
use crate::Document;

const HEAD: &str = r#"<w:headerReference w:type="default" r:id="head"/>"#;
const NO_MARGINS: &str = r#"<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>"#;

fn words(count: usize, letter: char) -> String {
    let words: Vec<String> = (0..count)
        .map(|index| format!("{letter}{index:03}"))
        .collect();
    words.join(" ")
}

fn run(text: &str, properties: &str) -> String {
    format!(
        r#"<w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>{properties}</w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>"#
    )
}

fn para(content: &str, properties: &str) -> String {
    format!("<w:p><w:pPr>{properties}</w:pPr>{content}</w:p>")
}

fn exact(height: u32, after: u32) -> String {
    format!(r#"<w:spacing w:before="0" w:after="{after}" w:line="{height}" w:lineRule="exact"/>"#)
}

fn cell(content: &str, width: u32, properties: &str) -> String {
    format!(
        r#"<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/>{properties}</w:tcPr>{content}</w:tc>"#
    )
}

fn row(cells: &[String], properties: &str) -> String {
    let width = 7200 / cells.len() as u32;
    let cells: String = cells
        .iter()
        .map(|content| cell(content, width, ""))
        .collect();
    format!("<w:tr><w:trPr>{properties}</w:trPr>{cells}</w:tr>")
}

fn table(rows: &str, columns: u32, properties: &str) -> String {
    let grid = format!(r#"<w:gridCol w:w="{}"/>"#, 7200 / columns).repeat(columns as usize);
    format!(
        r#"<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/>{properties}</w:tblPr><w:tblGrid>{grid}</w:tblGrid>{rows}</w:tbl>"#
    )
}

/// A page is 10,800 high; the table begins `after` and a line of 240 further down.
fn document(after: u32, table: &str) -> Document {
    let start = para(&run("Start", ""), &exact(240, after));
    let end = para(&run("End", ""), "");
    document_with_parts(&format!("{start}{table}{end}"), HEAD, &[])
}

/// What the page writes in its header, and the words of the rest. Some lines are written letter by
/// letter; those that touch are one word.
fn page_text(page: &Page) -> (String, Vec<String>) {
    let (mut header, mut body) = (String::new(), String::new());
    let mut end = (0.0, 0.0);
    for (index, op) in page.ops.iter().enumerate() {
        let Op::GlyphRun(run) = op else { continue };
        let is_header = |artifact: &ooxml_pdf::Artifact| artifact.ops.contains(&index);
        if page.artifacts.iter().any(is_header) {
            header.push_str(&run.text);
        } else {
            let (x, y) = (run.origin.x, run.origin.y);
            if y != end.1 || (x - end.0).abs() > 0.5 {
                body.push(' ');
            }
            body.push_str(&run.text);
            let last = run.glyphs.last().unwrap();
            end = (x + last.x + last.advance, y);
        }
    }
    let words = body.split_whitespace().map(str::to_owned).collect();
    (header, words)
}

fn page_words(page: &Page) -> Vec<String> {
    let (header, words) = page_text(page);
    assert_eq!(header.trim(), "Header text");
    words
}

/// The words as a reader that goes by the structure of the document gets them.
fn structure_words(document: &ooxml_pdf::Document) -> Vec<String> {
    fn read(document: &ooxml_pdf::Document, ElementId(id): ElementId, text: &mut String) {
        let element = &document.structure.as_ref().unwrap().elements[id as usize];
        if let Some(words) = &element.words {
            text.push_str(words);
            return;
        }
        for kid in &element.kids {
            match kid {
                Kid::Element(id) => read(document, *id, text),
                Kid::Content { page, ops } => {
                    for run in runs(&document.pages[*page as usize].ops[ops.clone()]) {
                        *text += &format!(" {} ", run.text);
                    }
                }
                Kid::Link { .. } => {}
            }
        }
        text.push(' ');
    }
    let mut text = String::new();
    for id in &document.structure.as_ref().unwrap().kids {
        read(document, *id, &mut text);
    }
    text.split_whitespace().map(str::to_owned).collect()
}

fn links(page: &Page) -> usize {
    let ops = page.ops.iter();
    ops.filter(|op| matches!(op, Op::Link { .. })).count()
}

/// The places that the links of some pages lead to.
fn targets(pages: &[Page]) -> Vec<String> {
    let ops = pages.iter().flat_map(|page| &page.ops);
    let mut targets: Vec<String> = ops
        .filter_map(|op| match op {
            Op::Link { target, .. } => Some(format!("{target:?}")),
            _ => None,
        })
        .collect();
    targets.sort_unstable();
    targets.dedup();
    targets
}

/// How many pairs of `words` are first read in another order than that of their numbers.
fn out_of_order(words: &[&str]) -> usize {
    let mut read: Vec<&str> = Vec::new();
    for word in words {
        if !read.contains(word) {
            read.push(word);
        }
    }
    let pairs = read.iter().enumerate();
    pairs
        .map(|(index, word)| read[index + 1..].iter().filter(|next| *next < word).count())
        .sum()
}

fn counted<'a>(pages: impl IntoIterator<Item = &'a Vec<String>>) -> HashMap<&'a str, usize> {
    let mut counts = HashMap::new();
    for word in pages.into_iter().flatten() {
        *counts.entry(word.as_str()).or_default() += 1;
    }
    counts
}

/// The words of each page, and those with every line on each page that paints it. No word and no
/// link is lost, and everything but letters is drawn alike.
fn exported(document: &Document) -> (Vec<Vec<String>>, Vec<Vec<String>>) {
    let whole = model(document, &PdfOptions::default());
    let doubled = docx_layout::pdf::with_doubled_lines(|| model(document, &PdfOptions::default()));
    let rest = |page: &Page| -> Vec<Op> {
        let ops = page.ops.iter();
        ops.filter(|op| !matches!(op, Op::GlyphRun(_) | Op::Link { .. }))
            .cloned()
            .collect()
    };
    assert_eq!(whole.pages.len(), doubled.pages.len());
    for (page, doubled) in whole.pages.iter().zip(&doubled.pages) {
        assert_eq!(rest(page), rest(doubled));
    }
    let count = |pages: &[Page]| pages.iter().map(links).sum::<usize>();
    assert!(count(&whole.pages) <= count(&doubled.pages));
    assert_eq!(targets(&whole.pages), targets(&doubled.pages));
    document.export_pdf(&PdfOptions::default()).unwrap();
    let (read, read_before) = (structure_words(&whole), structure_words(&doubled));
    let whole: Vec<_> = whole.pages.iter().map(page_words).collect();
    let doubled: Vec<_> = doubled.pages.iter().map(page_words).collect();
    let (left, all) = (counted(&whole), counted(&doubled));
    for (word, count) in &all {
        let left = left.get(word).copied().unwrap_or(0);
        assert!((1..=*count).contains(&left), "{word}: {left} of {count}");
    }
    // a heading row that repeats stands in the structure once
    let letters = |words: &[String]| {
        let text = words.concat().replace("HEADING", "");
        let mut letters: Vec<char> = text.chars().collect();
        letters.sort_unstable();
        letters
    };
    assert_eq!(letters(&read), letters(&whole.concat()), "in the structure");
    for letter in 'a'..='z' {
        // some words are written in parts
        let whole = |words| -> Vec<&str> {
            let words = only(words, letter).into_iter();
            words.filter(|word| word.len() == 4).collect()
        };
        let (now, before) = (whole(&read), whole(&read_before));
        assert!(
            out_of_order(&now) <= out_of_order(&before),
            "{now:?} {before:?}"
        );
    }
    (whole, doubled)
}

fn only(words: &[String], letter: char) -> Vec<&str> {
    let words = words.iter().map(String::as_str);
    words.filter(|word| word.starts_with(letter)).collect()
}

#[test]
fn a_row_over_two_pages_holds_every_word_once_and_in_order() {
    let wanted = words(170, 'w');
    let wanted: Vec<&str> = wanted.split(' ').collect();
    let mut doubled = 0;
    for step in 0..7 {
        let content = para(&run(&words(170, 'w'), ""), "");
        let document = document(8600 + step * 47, &table(&row(&[content], ""), 1, ""));
        let (pages, painted) = exported(&document);
        assert_eq!(pages.len(), 2);
        let read: Vec<&str> = pages.iter().flat_map(|page| only(page, 'w')).collect();
        assert_eq!(read, wanted, "{step}");
        let whole = model(&document, &PdfOptions::default());
        assert_eq!(only(&structure_words(&whole), 'w'), wanted, "{step}");
        doubled += counted(&painted)
            .values()
            .filter(|count| **count > 1)
            .count();
    }
    assert!(doubled > 40, "{doubled}");
}

#[test]
fn cells_with_the_same_words_keep_them_both() {
    for step in 0..7 {
        let content = para(&run(&words(80, 'w'), ""), "");
        let cells = [content.clone(), content];
        let (pages, _) = exported(&document(8600 + step * 47, &table(&row(&cells, ""), 2, "")));
        let counts = counted(&pages);
        for word in words(80, 'w').split(' ') {
            assert_eq!(counts[word], 2, "{step} {word}");
        }
    }
}

#[test]
fn a_raised_word_and_its_link_stay_where_they_are_seen() {
    for step in 0..7 {
        let raised = run("RAISED ", r#"<w:position w:val="27"/><w:sz w:val="24"/>"#);
        let link = format!(r#"<w:hyperlink r:id="link">{raised}</w:hyperlink>"#);
        for first in [raised, link] {
            let content = para(
                &format!("{first}{}", run(&words(170, 'w'), "")),
                &exact(300, 0),
            );
            let table = table(&row(&[content], ""), 1, NO_MARGINS);
            exported(&document(8600 + step * 47, &table));
        }
    }
}

/// A cell merged over two rows of 300 each, of which the second is on the next page.
fn merged(content: &str) -> String {
    let height = r#"<w:trHeight w:val="300" w:hRule="exact"/>"#;
    let other = |text: &str| cell(&para(&run(text, ""), &exact(300, 0)), 3600, "");
    let first = cell(content, 3600, r#"<w:vMerge w:val="restart"/>"#);
    let second = cell(&para("", ""), 3600, "<w:vMerge/>");
    let rows = format!(
        "<w:tr><w:trPr>{height}</w:trPr>{first}{}</w:tr><w:tr><w:trPr>{height}</w:trPr>{second}{}</w:tr>",
        other("one"),
        other("two")
    );
    table(&rows, 2, NO_MARGINS)
}

#[test]
fn a_line_that_no_other_page_shows_stays() {
    for step in 0..7 {
        let lines = ["alpha", "beta", "gamma"].map(|text| run(text, ""));
        let content = para(&lines.join("<w:r><w:br/></w:r>"), &exact(300, 0));
        let (pages, _) = exported(&document(9970 + step * 45, &merged(&content)));
        let counts = counted(&pages);
        for line in ["alpha", "beta", "gamma"] {
            assert!(counts.contains_key(line), "{step} {line}: {pages:?}");
        }
    }
}

#[test]
fn letters_of_one_line_on_both_sides_of_the_cut_stay_together() {
    for step in 0..7 {
        let raised = r#"<w:position w:val="22"/><w:sz w:val="16"/>"#;
        let formula = [
            run("H", raised),
            run("2", r#"<w:sz w:val="16"/>"#),
            run("O", raised),
        ];
        let content = para(&formula.concat(), &exact(600, 0));
        let (pages, painted) = exported(&document(9970 + step * 45, &merged(&content)));
        assert_eq!(pages, painted, "{step}");
    }
}

#[test]
fn headings_and_headers_repeat_on_every_page() {
    for step in 0..7 {
        let heading = row(&[para(&run("HEADING", ""), "")], "<w:tblHeader/>");
        let rows: String = ('a'..='c')
            .map(|letter| row(&[para(&run(&words(170, letter), ""), "")], ""))
            .collect();
        let (pages, _) = exported(&document(
            6000 + step * 47,
            &table(&format!("{heading}{rows}"), 1, ""),
        ));
        assert!(pages.len() > 1);
        for page in &pages {
            let count = |word: &str| page.iter().filter(|other| *other == word).count();
            let in_table = ('a'..='c').any(|letter| !only(page, letter).is_empty());
            assert_eq!(count("HEADING"), usize::from(in_table));
        }
    }
}

/// Three lines in two cells of other heights, which one cut goes through.
#[test]
fn shared_row_cuts_emit_only_the_visible_paragraph_lines() {
    let mut doubled = 0;
    for step in 0..7 {
        let lines = |words: [&str; 3]| {
            let lines = words.map(|word| run(word, ""));
            let properties = format!(r#"<w:widowControl w:val="0"/>{}"#, exact(240, 0));
            para(&lines.join("<w:r><w:br/></w:r>"), &properties)
        };
        let cells = [
            lines(["Alpha", "Beta", "Gamma"]),
            lines(["Delta", "Epsilon", "Zeta"]) + &para(&run("below", ""), ""),
        ];
        let (pages, painted) = exported(&document(
            10800 - 240 - 500 + step * 35,
            &table(&row(&cells, ""), 2, ""),
        ));
        doubled += counted(&painted)
            .values()
            .filter(|count| **count > 1)
            .count();
        let counts = counted(&pages);
        for word in [
            "Alpha", "Beta", "Gamma", "Delta", "Epsilon", "Zeta", "below",
        ] {
            assert_eq!(counts.get(word), Some(&1), "{step} {word}: {pages:?}");
        }
    }
    assert!(doubled > 0, "no line stands at the cut");
}

/// A word raised over the line that the break is right in front of. Where the break goes through
/// it, the row is written as it is painted.
#[test]
fn raised_text_right_behind_the_break_is_written_once_or_as_it_is_painted() {
    for step in 0..14 {
        let lines: Vec<String> = (0..12)
            .map(|line| {
                let raised = run(&format!("up{line:02} "), r#"<w:position w:val="12"/>"#);
                para(
                    &format!("{raised}{}", run(&format!("line{line:02}"), "")),
                    &exact(300, 0),
                )
            })
            .collect();
        let table = table(&row(&[lines.concat()], ""), 1, NO_MARGINS);
        let (pages, painted) = exported(&document(8600 + step * 23, &table));
        let read: Vec<&String> = pages
            .iter()
            .flatten()
            .filter(|word| word.starts_with("line"))
            .collect();
        assert!(pages == painted || read.is_sorted(), "{step}: {read:?}");
    }
}

/// Numbers that look random and are the same in every run.
struct Dice {
    state: u64,
    /// Whether it makes nothing but plain lines.
    is_plain: bool,
}

impl Dice {
    fn below(&mut self, end: u64) -> u64 {
        self.state = self
            .state
            .wrapping_mul(6_364_136_223_846_793_005)
            .wrapping_add(1_442_695_040_888_963_407);
        (self.state >> 33) % end
    }

    fn one_in(&mut self, many: u64) -> bool {
        self.below(many) == 0
    }

    /// A word or a hard blank, now and then larger, raised, lowered or a link. `height` is how far
    /// its paragraph is raised.
    fn word(&mut self, text: &str, height: i64, links: &mut Vec<&str>) -> String {
        let text = if self.one_in(12) { "\u{a0}" } else { text };
        let mut properties = String::new();
        let height = match self.below(4) {
            0 if !self.is_plain => self.below(81) as i64 - 40,
            _ => height,
        };
        if height != 0 {
            properties += &format!(r#"<w:position w:val="{height}"/>"#);
        }
        if !self.is_plain && self.one_in(6) {
            properties += &format!(r#"<w:sz w:val="{}"/>"#, 10 + self.below(50));
        }
        if self.one_in(8) {
            properties += r#"<w:u w:val="single"/>"#;
        }
        let word = run(text, &properties) + &run(" ", "");
        match links.last() {
            Some(link) if self.one_in(30) => {
                let linked = format!(r#"<w:hyperlink r:id="{link}">{word}</w:hyperlink>"#);
                links.pop();
                linked
            }
            _ => word,
        }
    }

    fn cell(&mut self, letter: char, links: &mut Vec<&str>) -> String {
        let (mut paragraphs, mut number) = (String::new(), 0);
        let height = [240, 300, 360][self.below(3) as usize];
        while number < 110 {
            let mut content = String::new();
            let raised = match self.below(3) {
                0 if !self.is_plain => self.below(61) as i64 - 30,
                _ => 0,
            };
            for _ in 0..=self.below(12) {
                content += &self.word(&format!("{letter}{number:03}"), raised, links);
                number += 1;
            }
            let spacing = match self.below(4) {
                0 => String::new(),
                _ => exact(height, 0),
            };
            paragraphs += &para(
                &content,
                &format!(r#"<w:widowControl w:val="0"/>{spacing}"#),
            );
        }
        paragraphs
    }
}

/// Rows that a page break cuts, with lines that reach over the cut from both sides.
#[test]
fn rows_made_at_random_lose_nothing_and_are_read_in_order() {
    let (first, count) = (0, 40);
    let (mut left, mut shorter) = (0, 0);
    for seed in first..first + count {
        let mut dice = Dice {
            state: seed * 7919 + 1,
            is_plain: seed % 2 == 0,
        };
        let mut links = vec!["link", "lines"];
        let columns = 1 + dice.below(2) as u32;
        let cells: Vec<String> = ('a'..)
            .take(columns as usize)
            .map(|letter| dice.cell(letter, &mut links))
            .collect();
        let table = table(&row(&cells, ""), columns, NO_MARGINS);
        let after = 7000 + dice.below(2600) as u32;
        let result = std::panic::catch_unwind(|| exported(&document(after, &table)));
        let (pages, painted) = result.unwrap_or_else(|_| panic!("seed {seed}"));
        let words = |pages: &[Vec<String>]| pages.iter().map(Vec::len).sum::<usize>();
        left += words(&painted) - words(&pages);
        shorter += u64::from(pages != painted);
    }
    println!("{left} words left a page, in {shorter} of {count}");
    assert!(shorter > count / 10, "{shorter} of {count}");
}
