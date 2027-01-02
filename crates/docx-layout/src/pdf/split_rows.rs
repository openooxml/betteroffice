//! A table row that runs over two pages is painted on both, so the line at the cut is written
//! twice, on one page outside of what is shown there. Its letters leave that page before the
//! structure of the document takes them in.

use std::collections::{HashMap, HashSet};
use std::ops::Range;

use ooxml_pdf::{Affine, GlyphRun, Language, Op, Page, TextMode};
use ooxml_text::{FontId, FontStore, PathCmd};

use super::adapter::Resources;
use super::geometry::BoxPx;
use super::tags::{Between, LinkAt, LinkPart, Piece};
use super::{PdfWarning, PdfWarningKind};
use crate::display_list::DocAttrs;

/// How far ink has to be from the edge of what is shown to be surely inside or outside, in points.
const EDGE: f32 = 0.1;

/// Left, top, right and bottom.
pub(super) type Ink = [f32; 4];

#[derive(Clone, Copy, Debug, PartialEq)]
pub(super) enum Sight {
    /// The letters are surely shown from top to bottom. At the sides both pages show the same.
    Seen,
    /// No letter is shown, not even in part.
    Unseen,
    /// The edge of what is shown goes through the letters.
    Cut,
    /// There are no letters.
    Blank,
    /// The letters are drawn in a way that their place is not known.
    Unknown,
}

#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct LineKey {
    block: String,
    line: u64,
    cell: (u64, u64),
}

impl LineKey {
    /// The line of a cut table cell. A heading row repeats on purpose and has none.
    pub(super) fn of(attrs: &DocAttrs) -> Option<Self> {
        let cell = attrs.cell.as_deref()?;
        attrs.clip_group.as_deref()?.clip.as_ref()?;
        if cell.repeated_header == Some(true) {
            return None;
        }
        let number = || attrs.block_id.as_ref().map(ToString::to_string);
        Some(Self {
            block: attrs.block_key.clone().or_else(number)?,
            line: attrs.line_index?,
            cell: (cell.row, cell.col),
        })
    }
}

pub(super) struct LinePiece {
    /// The text that it stands for.
    pub source: String,
    /// What its page writes of that.
    pub written: String,
    pub sight: Sight,
    /// Where a click on it leads here.
    pub link: Option<String>,
    /// The operation that writes it.
    pub op: Option<usize>,
    /// Whether that writes something else too.
    pub is_shared: bool,
    /// Its place in the order of reading.
    pub rank: usize,
    /// What it added to the text counts of its page.
    pub counts: [usize; 4],
    /// Its place among the texts the page is expected to hold.
    pub expected: Option<usize>,
}

/// A row of an outermost table: the name of the table and its number there.
pub(super) type Row = (String, u64);

#[derive(Default)]
struct Line {
    /// The cell of the row that it stands in.
    column: u64,
    pieces: Vec<LinePiece>,
}

impl Line {
    fn letters(&self) -> impl Iterator<Item = Sight> {
        let sights = self.pieces.iter().map(|piece| piece.sight);
        sights.filter(|sight| *sight != Sight::Blank)
    }

    /// Whether it has letters, and all of them are in `sight`.
    fn is_all(&self, sight: Sight) -> bool {
        self.letters().next().is_some() && self.letters().all(|letters| letters == sight)
    }

    /// Whether it has the pieces of `other` in the same order, written with the same letters, and
    /// every click that `other` takes leads to the same place here.
    fn stands_for(&self, other: &Self) -> bool {
        let mut pairs = self.pieces.iter().zip(&other.pieces);
        self.pieces.len() == other.pieces.len()
            && pairs.all(|(one, other)| {
                one.source == other.source
                    && one.written == other.written
                    && (other.link.is_none() || one.link == other.link)
            })
    }

    /// Whether nobody would miss it on a page that shows nothing of it, with `beside` on the next
    /// one or on the one before.
    fn stands_alone(&self, beside: &Self) -> bool {
        let is_shared = self.pieces.iter().any(|piece| piece.is_shared);
        !is_shared && beside.is_all(Sight::Seen) && beside.stands_for(self)
    }
}

/// What a page holds of a cut table row.
#[derive(Default)]
struct CutRow {
    lines: HashMap<LineKey, Line>,
    /// Whether it holds more than plain lines of text.
    is_kept: bool,
}

impl CutRow {
    /// The lines that the page paints and does not show, if all of them can leave it: each stands
    /// alone, and in its cell it is read behind all that stays, or on the page behind the cut
    /// (`is_end` is false) in front of it.
    fn hidden(&self, beside: &Self, is_end: bool) -> Option<Vec<LineKey>> {
        let place = |rank: usize| if is_end { rank } else { usize::MAX - rank };
        let mut keys = Vec::new();
        // by cell: the first place that is hidden, and the last one that stays
        let mut first: HashMap<u64, usize> = HashMap::new();
        let mut last: HashMap<u64, usize> = HashMap::new();
        for (key, line) in &self.lines {
            let places = line.pieces.iter().map(|piece| place(piece.rank));
            if line.is_all(Sight::Unseen) {
                let there = beside.lines.get(key)?;
                if !line.stands_alone(there) {
                    return None;
                }
                keys.push(key.clone());
                let first = first.entry(line.column).or_insert(usize::MAX);
                *first = places.fold(*first, usize::min);
            } else if line.letters().all(|letters| letters == Sight::Seen) {
                let last = last.entry(line.column).or_insert(0);
                *last = places.fold(*last, usize::max);
            } else {
                return None;
            }
        }
        let is_last = |(column, first): (&u64, &usize)| {
            let last = last.get(column);
            last.is_none_or(|last| last < first)
        };
        first.iter().all(is_last).then_some(keys)
    }
}

/// What the cut table rows of a page hold.
#[derive(Default)]
pub(super) struct PageLines {
    rows: HashMap<Row, CutRow>,
    /// The cells that go over several rows: the table, the first row and the one behind the last.
    merged: HashSet<(String, u64, u64)>,
}

impl PageLines {
    pub(super) fn push(&mut self, (row, column): (Row, u64), key: LineKey, piece: LinePiece) {
        let row = self.rows.entry(row).or_default();
        row.is_kept |= matches!(piece.sight, Sight::Cut | Sight::Unknown);
        let line = row.lines.entry(key).or_default();
        line.column = column;
        line.pieces.push(piece);
    }

    /// Notes that `rows` of a table hold more than plain lines of text.
    pub(super) fn keep(&mut self, table: &str, rows: Range<u64>) {
        if rows.end - rows.start > 1 {
            self.merged.insert((table.into(), rows.start, rows.end));
        } else {
            let row = self.rows.entry((table.into(), rows.start)).or_default();
            row.is_kept = true;
        }
    }

    fn is_kept(&self, row: &Row) -> bool {
        let mut merged = self.merged.iter();
        self.rows.get(row).is_some_and(|row| row.is_kept)
            || merged.any(|(table, first, end)| *table == row.0 && (*first..*end).contains(&row.1))
    }

    fn lines(&mut self) -> impl Iterator<Item = &mut Line> {
        self.rows
            .values_mut()
            .flat_map(|row| row.lines.values_mut())
    }

    /// Each of `runs` is the operations of letters that are written as one now.
    pub(super) fn join(&mut self, runs: &[Vec<usize>]) {
        let run_of: HashMap<usize, usize> = runs
            .iter()
            .enumerate()
            .flat_map(|(run, ops)| ops.iter().map(move |op| (*op, run)))
            .collect();
        for line in self.lines() {
            let mut own: HashMap<usize, usize> = HashMap::new();
            let run = |piece: &LinePiece| piece.op.and_then(|op| run_of.get(&op)).copied();
            for run in line.pieces.iter().filter_map(run) {
                *own.entry(run).or_default() += 1;
            }
            for piece in &mut line.pieces {
                piece.is_shared = run(piece).is_some_and(|run| own[&run] != runs[run].len());
            }
        }
    }

    /// Follows the operations to where they are `now`.
    pub(super) fn follow(&mut self, now: impl Fn(usize) -> usize) {
        for piece in self.lines().flat_map(|line| &mut line.pieces) {
            piece.op = piece.op.map(&now);
        }
    }

    /// The lines that leave this page and the one behind it. Only of rows that hold nothing but plain
    /// lines of text on both, and there all that is hidden on either page, or nothing: what stays on
    /// one of them would be read between the lines of the other.
    fn leaving(&self, behind: &Self) -> [Vec<(Row, LineKey)>; 2] {
        let mut leaving = [Vec::new(), Vec::new()];
        for (row, here) in &self.rows {
            let there = behind.rows.get(row);
            let there = there.filter(|_| !self.is_kept(row) && !behind.is_kept(row));
            let hidden = there
                .and_then(|there| Some([here.hidden(there, true)?, there.hidden(here, false)?]));
            for (lines, keys) in leaving.iter_mut().zip(hidden.into_iter().flatten()) {
                lines.extend(keys.into_iter().map(|key| (row.clone(), key)));
            }
        }
        leaving
    }
}

/// What a painted page still has to give to the structure of the document.
pub(super) struct Held {
    pub index: u32,
    /// Its place in the document.
    pub place: usize,
    pub pieces: Vec<Piece>,
    pub languages: Vec<Language>,
    pub lines: PageLines,
    /// How many warnings there were when it was painted.
    pub warnings: usize,
}

impl Held {
    /// Takes operations out of the page, with the pieces they write and their links. Returns the
    /// links that `Navigation` would add at the end.
    fn take_out(&mut self, page: &mut Page, mut gone: HashSet<usize>) -> Vec<usize> {
        let mut later = Vec::new();
        for piece in &mut self.pieces {
            if piece.ops.clone().any(|op| gone.contains(&op)) {
                match piece.leave().map(|link| link.at) {
                    Some(LinkAt::Op(op)) => {
                        gone.insert(op);
                    }
                    Some(LinkAt::Later(link)) => later.push(link),
                    None => {}
                }
            }
        }
        let mut now = Vec::with_capacity(page.ops.len() + 1);
        let mut kept = 0;
        for op in 0..page.ops.len() {
            now.push(kept);
            kept += usize::from(!gone.contains(&op));
        }
        now.push(kept);
        let mut op = 0;
        page.ops.retain(|_| {
            op += 1;
            !gone.contains(&(op - 1))
        });
        page.artifacts.retain_mut(|artifact| {
            artifact.ops = now[artifact.ops.start]..now[artifact.ops.end];
            !artifact.ops.is_empty()
        });
        for piece in &mut self.pieces {
            piece.ops = now[piece.ops.start]..now[piece.ops.end];
            if let Some(LinkPart {
                at: LinkAt::Op(op), ..
            }) = &mut piece.link
            {
                *op = now[*op];
            }
        }
        self.languages.retain(|part| !gone.contains(&part.op));
        for part in &mut self.languages {
            part.op = now[part.op];
        }
        self.lines.follow(|op| now[op]);
        later
    }
}

#[cfg(any(test, feature = "test-support"))]
thread_local! {
    static SWITCHED_OFF: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// Runs `write` with every line written on each page that paints it, as the pages are painted.
#[cfg(any(test, feature = "test-support"))]
pub fn with_doubled_lines<T>(write: impl FnOnce() -> T) -> T {
    SWITCHED_OFF.set(true);
    let written = write();
    SWITCHED_OFF.set(false);
    written
}

#[cfg(any(test, feature = "test-support"))]
fn is_switched_off() -> bool {
    SWITCHED_OFF.get()
}

#[cfg(not(any(test, feature = "test-support")))]
fn is_switched_off() -> bool {
    false
}

const EMPTY: Page = Page {
    width: 0.0,
    height: 0.0,
    label: None,
    ops: Vec::new(),
    artifacts: Vec::new(),
};

impl Resources<'_> {
    /// Keeps the page just painted until the next one is, and gives the one before it to the
    /// structure.
    pub(super) fn hold(&mut self, mut held: Held) {
        if let Some(mut before) = self.held.take() {
            if before.index + 1 == held.index && !is_switched_off() {
                let [from_before, from_this] = before.lines.leaving(&held.lines);
                self.leave_out(&mut before, &from_before);
                self.leave_out(&mut held, &from_this);
            }
            held.warnings += self.give_to_structure(before);
        }
        self.held = Some(held);
    }

    /// Gives the last page to the structure.
    pub(super) fn release(&mut self) {
        if let Some(held) = self.held.take() {
            self.give_to_structure(held);
        }
    }

    fn give_to_structure(&mut self, held: Held) -> usize {
        let place = held.place;
        let page = std::mem::replace(&mut self.document.pages[place], EMPTY);
        let named = self.add_to_structure(&page, held);
        self.document.pages[place] = page;
        named
    }

    /// Gives what a page holds to the structure and names the pictures without a text. Returns how
    /// many those are.
    pub(super) fn add_to_structure(&mut self, page: &Page, mut held: Held) -> usize {
        let Some(tree) = &mut self.tree else {
            return 0;
        };
        let place = held.place as u32;
        for part in &mut held.languages {
            part.page = place;
        }
        tree.add_languages(&mut held.languages);
        let artifacts = page.artifacts.iter().map(|artifact| &artifact.ops);
        let taken = held.pieces.iter().map(|piece| &piece.ops).chain(artifacts);
        let between = Between::new(&page.ops, taken);
        let unnamed = tree.page(place, held.pieces, &self.navigation, &between);
        let warning = PdfWarning {
            page: Some(held.index),
            kind: PdfWarningKind::AltTextMissing,
        };
        let at = held.warnings..held.warnings;
        self.warnings
            .splice(at, std::iter::repeat_n(warning, unnamed));
        unnamed
    }

    fn leave_out(&mut self, held: &mut Held, keys: &[(Row, LineKey)]) {
        let mut gone = HashSet::new();
        let rows = &mut held.lines.rows;
        let lines = keys
            .iter()
            .filter_map(|(row, key)| rows.get_mut(row)?.lines.remove(key));
        for piece in lines.flat_map(|line| line.pieces) {
            gone.extend(piece.op);
            if let Some(counts) = self.text_counts.get_mut(held.index as usize) {
                for (count, own) in counts.iter_mut().zip(piece.counts) {
                    *count -= own;
                }
            }
            let expected = self.agreement.get_mut(held.index as usize);
            if let Some(run) = expected
                .zip(piece.expected)
                .and_then(|(runs, at)| runs.get_mut(at))
            {
                run.text.clear();
                run.ink = None;
            }
        }
        if !gone.is_empty() {
            for link in held.take_out(&mut self.document.pages[held.place], gone) {
                self.navigation.leave_out(link);
            }
        }
    }

    /// What a page shows of a run of letters inside `visible`. `context` is what was set before it.
    pub(super) fn sight(
        &mut self,
        fonts: &FontStore,
        font: FontId,
        run: &GlyphRun,
        context: &[Op],
        visible: BoxPx,
    ) -> Sight {
        let (mut scale, mut offset) = (1.0, 0.0);
        for op in context {
            match op {
                Op::Transform(Affine([x, 0.0, 0.0, 1.0, by, 0.0])) => {
                    offset += scale * by;
                    scale *= x;
                }
                Op::Transform(_) => return Sight::Unknown,
                _ => {}
            }
        }
        if run.mode != TextMode::Fill || run.glyphs.iter().any(|glyph| glyph.id == 0) {
            return Sight::Unknown;
        }
        let shown = visible.rect();
        let (right, bottom) = (shown.x + shown.width, shown.y + shown.height);
        let (mut inked, mut wide, mut inside, mut outside) = (false, true, true, true);
        let mut inkless = 0;
        for glyph in &run.glyphs {
            let ink = *self
                .ink
                .entry((font, glyph.id))
                .or_insert_with(|| ink_of(fonts, font, glyph.id));
            let Some(ink) = ink else {
                inkless += 1;
                continue;
            };
            let x = |ink: f32| scale * (run.origin.x + glyph.x + ink * run.size) + offset;
            let y = |ink: f32| run.origin.y + glyph.y - ink * run.size;
            let (x0, x1) = (x(ink[0]).min(x(ink[2])), x(ink[0]).max(x(ink[2])));
            let (y0, y1) = (y(ink[3]), y(ink[1]));
            inked = true;
            wide &= (x1.min(right) - x0.max(shown.x)) * 2.0 >= x1 - x0;
            inside &= y0 - EDGE >= shown.y && y1 + EDGE <= bottom;
            outside &= x1 + EDGE <= shown.x
                || x0 - EDGE >= right
                || y1 + EDGE <= shown.y
                || y0 - EDGE >= bottom;
        }
        // more than the blanks: a letter that is drawn without an outline, such as an emoji
        let is_known = inked && inkless <= super::text::blanks(&run.text);
        match (is_known, outside, inside && wide) {
            (false, ..) => Sight::Unknown,
            (_, true, _) => Sight::Unseen,
            (_, _, true) => Sight::Seen,
            _ => Sight::Cut,
        }
    }
}

/// The box around a letter for a size of one, `None` for one without an outline.
fn ink_of(fonts: &FontStore, font: FontId, glyph: u16) -> Option<Ink> {
    let outline = fonts.outline_glyph(font, glyph).ok()?;
    // The outline is as wide as its advance was measured; the operations widen it themselves.
    let (upem, widened) = (f32::from(outline.upem), fonts.advance_scale(font).ok()?);
    let mut ink: Option<Ink> = None;
    let mut reach = |x: f32, y: f32| {
        let (x, y) = (x / widened / upem, y / upem);
        ink = Some(ink.map_or([x, y, x, y], |ink| {
            [ink[0].min(x), ink[1].min(y), ink[2].max(x), ink[3].max(y)]
        }));
    };
    for command in outline.cmds {
        match command {
            PathCmd::MoveTo { x, y } | PathCmd::LineTo { x, y } => reach(x, y),
            PathCmd::QuadTo { cx, cy, x, y } => {
                reach(cx, cy);
                reach(x, y);
            }
            PathCmd::CubicTo {
                c1x,
                c1y,
                c2x,
                c2y,
                x,
                y,
            } => {
                reach(c1x, c1y);
                reach(c2x, c2y);
                reach(x, y);
            }
            PathCmd::Close => {}
        }
    }
    ink.filter(|ink| ink.iter().all(|edge| edge.is_finite()))
}

#[cfg(test)]
mod tests {
    use ooxml_pdf::{Artifact, ArtifactKind, Color, Glyph, Paint, Point};

    use super::*;

    use Sight::{Blank, Cut, Seen, Unknown, Unseen};

    fn key(line: u64) -> LineKey {
        LineKey {
            block: "block-1".into(),
            line,
            cell: (0, 0),
        }
    }

    fn piece(text: &str, sight: Sight, rank: usize) -> LinePiece {
        LinePiece {
            source: text.into(),
            written: text.into(),
            sight,
            link: None,
            op: Some(rank),
            is_shared: false,
            rank,
            counts: [0; 4],
            expected: None,
        }
    }

    fn cell(column: u64) -> (Row, u64) {
        (("table".into(), 0), column)
    }

    fn lines(pieces: &[(&str, Sight)]) -> PageLines {
        let mut lines = PageLines::default();
        for (rank, (text, sight)) in pieces.iter().enumerate() {
            lines.push(cell(0), key(2), piece(text, *sight, rank));
        }
        lines
    }

    #[test]
    fn a_line_leaves_whole_and_only_for_one_that_is_seen_whole() {
        let leaves = |here: &[(&str, Sight)], beside: &[(&str, Sight)]| {
            !lines(here).leaving(&lines(beside))[0].is_empty()
        };
        assert!(leaves(&[("one", Unseen)], &[("one", Seen)]));
        assert!(leaves(
            &[("two", Unseen), (" ", Blank), ("one", Unseen)],
            &[("two", Seen), (" ", Blank), ("one", Seen)]
        ));
        for (here, beside) in [
            (vec![("one", Unseen)], vec![]),
            (vec![("one", Unseen)], vec![("one", Unseen)]),
            (vec![("one", Unseen)], vec![("one", Cut)]),
            (vec![("one", Unseen)], vec![("one", Unknown)]),
            (vec![("one", Unseen)], vec![("other", Seen)]),
            (vec![("one", Cut)], vec![("one", Seen)]),
            (vec![("one", Unknown)], vec![("one", Seen)]),
            (vec![("one", Seen)], vec![("one", Seen)]),
            (vec![(" ", Blank)], vec![(" ", Blank)]),
            (vec![("one", Unseen), (" ", Blank)], vec![("one", Seen)]),
            (vec![("one", Unseen)], vec![("one", Seen), (" ", Blank)]),
            (
                vec![("one", Unseen), ("two", Unseen)],
                vec![("two", Seen), ("one", Seen)],
            ),
            (vec![("a", Unseen), ("a", Unseen)], vec![("a", Seen)]),
            (
                vec![("H", Seen), ("2", Unseen), ("O", Seen)],
                vec![("H", Unseen), ("2", Seen), ("O", Unseen)],
            ),
            (
                vec![("H", Unseen), ("2", Unseen)],
                vec![("H", Unseen), ("2", Seen)],
            ),
        ] {
            assert!(!leaves(&here, &beside), "{here:?} beside {beside:?}");
        }
    }

    #[test]
    fn a_link_leaves_only_for_one_to_the_same_place() {
        let page = |sight, link: Option<&str>| {
            let mut lines = lines(&[("one", sight), ("\u{a0}", Blank)]);
            let line = lines.lines().next().unwrap();
            line.pieces[1].link = link.map(str::to_owned);
            lines
        };
        let leaves = |here, there| {
            let (here, there) = (page(Unseen, here), page(Seen, there));
            !here.leaving(&there)[0].is_empty()
        };
        let (a, b) = (Some("a"), Some("b"));
        assert!(leaves(a, a) && leaves(None, a) && leaves(None, None));
        assert!(!leaves(a, None) && !leaves(a, b));
    }

    /// The lines that leave a page and the next one. `shown` are those of a row in the order of
    /// reading: the cell, and how each page shows it.
    fn leaving(shown: &[(u64, Sight, Sight)]) -> (Vec<u64>, Vec<u64>) {
        let (here, next) = both(shown);
        numbers(&here, &next)
    }

    fn both(shown: &[(u64, Sight, Sight)]) -> (PageLines, PageLines) {
        let (mut here, mut next) = (PageLines::default(), PageLines::default());
        for (line, (column, upper, lower)) in shown.iter().enumerate() {
            for (page, sight) in [(&mut here, upper), (&mut next, lower)] {
                let text = piece(&line.to_string(), *sight, line * 2);
                page.push(cell(*column), key(line as u64), text);
            }
        }
        (here, next)
    }

    fn numbers(here: &PageLines, next: &PageLines) -> (Vec<u64>, Vec<u64>) {
        let [from_here, from_next] = here.leaving(next).map(|lines| {
            let mut lines: Vec<u64> = lines.iter().map(|(_, key)| key.line).collect();
            lines.sort_unstable();
            lines
        });
        (from_here, from_next)
    }

    #[test]
    fn the_hidden_lines_of_a_row_leave_together_or_not_at_all() {
        let (upper, lower) = ((0, Seen, Unseen), (0, Unseen, Seen));
        let (right_upper, right_lower) = ((1, Seen, Unseen), (1, Unseen, Seen));
        let none = (vec![], vec![]);
        assert_eq!(
            leaving(&[upper, upper, lower, lower]),
            (vec![2, 3], vec![0, 1])
        );
        assert_eq!(
            leaving(&[upper, lower, right_upper, right_lower]),
            (vec![1, 3], vec![0, 2])
        );
        // shown in another order than they are read
        assert_eq!(leaving(&[lower, upper]), none);
        assert_eq!(leaving(&[upper, lower, upper, lower]), none);
        // one that the cut goes through, or whose letters have no known place, in either cell
        for other in [Cut, Unknown] {
            for column in [0, 1] {
                assert_eq!(leaving(&[upper, (column, other, other), lower]), none);
                assert_eq!(leaving(&[upper, lower, (column, other, Seen)]), none);
                assert_eq!(leaving(&[upper, lower, (column, Seen, other)]), none);
            }
        }
        // one that no page shows
        assert_eq!(leaving(&[upper, lower, (1, Unseen, Unseen)]), none);
        // a blank behind a line that is hidden on the first page, and one in front of a line that
        // is hidden on the next one: what stays on one page would be read between the others
        let blank = (0, Blank, Blank);
        assert_eq!(leaving(&[upper, lower, blank]), none);
        assert_eq!(leaving(&[blank, upper, lower]), none);
    }

    #[test]
    fn a_row_with_more_than_plain_lines_on_either_page_keeps_them() {
        let shown = [(0, Seen, Unseen), (0, Unseen, Seen)];
        // itself, and with the row behind it or the one in front
        for (rows, on_first) in [(0..1, true), (0..1, false), (0..2, true), (0..3, false)] {
            let on_next = !on_first;
            let (mut here, mut next) = both(&shown);
            assert_eq!(numbers(&here, &next), (vec![1], vec![0]));
            if on_first {
                here.keep("table", rows.clone());
            }
            if on_next {
                next.keep("table", rows.clone());
            }
            assert_eq!(numbers(&here, &next), (vec![], vec![]));
        }
    }

    #[test]
    fn letters_written_as_one_with_another_line_keep_the_row() {
        let page = |sight| {
            let mut page = PageLines::default();
            page.push(cell(0), key(0), piece("a", sight, 0));
            page.push(cell(0), key(0), piece("b", sight, 1));
            page.push(cell(0), key(1), piece("c", sight, 2));
            page
        };
        let leaving = |runs: &[Vec<usize>]| {
            let mut here = page(Unseen);
            here.join(runs);
            here.leaving(&page(Seen))[0].len()
        };
        assert_eq!(leaving(&[]), 2);
        assert_eq!(leaving(&[vec![0, 1]]), 2);
        assert_eq!(leaving(&[vec![1, 2]]), 0);
        assert_eq!(leaving(&[vec![0, 1, 7]]), 0);
    }

    /// Either would take minutes if every piece or every line were compared with every other one.
    #[test]
    fn a_line_of_many_pieces_and_a_cell_of_many_lines_are_compared_in_one_pass() {
        let many = 100_000;
        let line = |sight| {
            let mut page = PageLines::default();
            for rank in 0..many {
                let mut piece = piece("same", sight, rank);
                piece.link = Some("a".into());
                page.push(cell(0), key(0), piece);
            }
            page
        };
        assert_eq!(line(Unseen).leaving(&line(Seen))[0].len(), 1);
        let lines = |sight| {
            let mut page = PageLines::default();
            for rank in 0..many {
                page.push(cell(0), key(rank as u64), piece("same", sight, rank));
            }
            page
        };
        assert_eq!(lines(Unseen).leaving(&lines(Seen))[0].len(), many);
    }

    #[test]
    fn artifacts_and_operations_stay_together_when_one_leaves() {
        let mark = |x: f32| Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, x, 0.0]));
        let artifact = |ops| Artifact {
            ops,
            kind: ArtifactKind::Other,
        };
        let mut page = Page {
            ops: (0..6).map(|index| mark(index as f32)).collect(),
            artifacts: vec![artifact(0..2), artifact(2..3), artifact(3..6)],
            ..EMPTY
        };
        let language = |op| Language {
            page: 0,
            op,
            text: 0..1,
            lang: "de".into(),
        };
        let mut held = Held {
            index: 0,
            place: 0,
            pieces: Vec::new(),
            languages: vec![language(2), language(5)],
            lines: lines(&[("one", Seen), ("two", Seen)]),
            warnings: 0,
        };
        held.take_out(&mut page, HashSet::from([2, 4]));
        assert_eq!(page.ops, [mark(0.0), mark(1.0), mark(3.0), mark(5.0)]);
        assert_eq!(page.artifacts, [artifact(0..2), artifact(2..4)]);
        assert_eq!(held.languages, [language(3)]);
        let line = held.lines.lines().next().unwrap();
        let ops: Vec<_> = line.pieces.iter().map(|piece| piece.op).collect();
        assert_eq!(ops, [Some(0), Some(1)]);
    }

    #[cfg(feature = "base-latin")]
    #[test]
    fn ink_decides_what_is_seen() {
        let mut fonts = FontStore::default();
        let font = fonts
            .register(ooxml_text::base_latin_face(false, false).to_vec())
            .unwrap();
        let letter = |text: &str| {
            let shaped = ooxml_text::shape(&fonts, font, text, 10.0, &[]).unwrap();
            u16::try_from(shaped[0].glyph_id).unwrap()
        };
        let (x, blank) = (letter("x"), letter(" "));
        let ink = ink_of(&fonts, font, x).unwrap();
        assert!(ink_of(&fonts, font, blank).is_none());
        let run = |id: u16| GlyphRun {
            font: ooxml_pdf::FontId(0),
            size: 10.0,
            origin: Point { x: 20.0, y: 100.0 },
            glyphs: vec![Glyph {
                id,
                x: 0.0,
                y: 0.0,
                advance: 5.0,
            }],
            clusters: Vec::new(),
            text: "x".into(),
            level: 0,
            paint: Paint::Solid(Color {
                r: 0,
                g: 0,
                b: 0,
                a: 255,
            }),
            mode: TextMode::Fill,
            reading_index: 0,
        };
        let with_blank = |text: &str| {
            let mut run = run(x);
            run.glyphs.push(Glyph {
                id: blank,
                x: 5.0,
                y: 0.0,
                advance: 5.0,
            });
            run.text = text.into();
            run
        };
        let mut resources = Resources::new(None, None, None);
        let top = 100.0 - ink[3] * 10.0;
        let mut sight = |id: u16, context: &[Op], end: f32| {
            let shown = BoxPx::new(0.0, 0.0, 200.0, end * 96.0 / 72.0).unwrap();
            resources.sight(&fonts, font, &run(id), context, shown)
        };
        assert_eq!(sight(x, &[], 120.0), Sight::Seen);
        assert_eq!(sight(x, &[], top - 1.0), Sight::Unseen);
        let beside = |by: f32| Op::Transform(Affine([1.0, 0.0, 0.0, 1.0, by, 0.0]));
        assert_eq!(
            sight(x, &[beside(-20.0 - ink[0] * 10.0 - 0.1)], 120.0),
            Sight::Seen
        );
        assert_eq!(
            sight(x, &[beside(-20.0 - ink[2] * 10.0 + 0.2)], 120.0),
            Sight::Cut
        );
        assert_eq!(sight(x, &[], top - 0.05), Sight::Cut);
        assert_eq!(sight(x, &[], top + 1.0), Sight::Cut);
        assert_eq!(sight(blank, &[], 50.0), Sight::Unknown);
        assert_eq!(sight(0, &[], 50.0), Sight::Unknown);
        for (text, wanted) in [("x ", Sight::Unseen), ("xy", Sight::Unknown)] {
            let shown = BoxPx::new(0.0, 0.0, 200.0, 50.0 * 96.0 / 72.0).unwrap();
            let sight = resources.sight(&fonts, font, &with_blank(text), &[], shown);
            assert_eq!(sight, wanted, "{text}");
        }
        let mut sight = |id: u16, context: &[Op], end: f32| {
            let shown = BoxPx::new(0.0, 0.0, 200.0, end * 96.0 / 72.0).unwrap();
            resources.sight(&fonts, font, &run(id), context, shown)
        };
        let moved = Op::Transform(Affine([2.0, 0.0, 0.0, 1.0, 200.0, 0.0]));
        assert_eq!(sight(x, &[moved], 120.0), Sight::Unseen);
        let turned = Op::Transform(Affine([0.0, 1.0, -1.0, 0.0, 0.0, 0.0]));
        assert_eq!(sight(x, &[turned], 50.0), Sight::Unknown);
    }
}
