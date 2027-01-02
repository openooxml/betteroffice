//! The structure of an exported document: which painted pieces make up a paragraph, a heading, a
//! table or a picture, and in which order they read.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;

use ooxml_pdf::{Element, ElementId, GlyphRun, Kid, Language, Op, Role, Structure};

use super::adapter::ScopeKey;
use super::navigation::Navigation;
use crate::display_list::{DocAttrs, Primitive, TableCellRef};

/// The paragraph or other block a primitive belongs to.
#[derive(Clone, PartialEq, Eq, Hash)]
pub(super) struct Owner {
    scope: ScopeKey,
    block: String,
}

impl Owner {
    fn of(attrs: &DocAttrs, scope: &ScopeKey) -> Option<Self> {
        let block = attrs
            .block_key
            .clone()
            .or_else(|| attrs.block_id.as_ref().map(ToString::to_string))?;
        Some(Self {
            scope: scope.clone(),
            block,
        })
    }

    /// Names the paragraph instead of the part of it, unless the part's own key is that of one.
    fn name_paragraph(&mut self, navigation: &Navigation) {
        if !navigation.has_paragraph(&self.block) {
            self.block.truncate(paragraph_key(&self.block).len());
        }
    }
}

/// The key of the paragraph a block belongs to. One that drawings in its text split has a block for
/// each part.
fn paragraph_key(block: &str) -> &str {
    match block.rsplit_once(":part") {
        Some((key, part)) if !part.is_empty() && part.bytes().all(|byte| byte.is_ascii_digit()) => {
            key
        }
        _ => block,
    }
}

/// A table on the pages of one scope.
#[derive(Clone, PartialEq, Eq, Hash)]
struct TableKey {
    scope: ScopeKey,
    id: String,
}

/// The table cell a primitive stands in. A cell that goes on on the next page is the same one.
#[derive(Clone, PartialEq)]
struct CellPlace {
    table: TableKey,
    /// The cell around a nested table: its table, row and column.
    outer: Option<(TableKey, u64, u64)>,
    columns: u64,
    row: u64,
    column: u64,
    row_span: u64,
    col_span: u64,
    role: Role,
    /// Whether this is the rest of a merged cell that began in a row before.
    is_continued: bool,
}

/// Where in its tables a primitive stands.
#[derive(Default)]
pub(super) struct Stand {
    cell: Option<Box<CellPlace>>,
    /// How often the header rows of the outermost table were begun before. Later pages paint them
    /// again.
    copy: u32,
}

/// The paintings of the header rows of one table.
#[derive(Default)]
struct HeaderCopies {
    last: u32,
    rows: u64,
    /// Whether another row was painted since.
    is_over: bool,
    /// Whether the last painting was the one in the header rows' own place.
    is_own: bool,
}

/// Where a link leads. The parts of a paragraph that lead to one place are one link.
#[derive(Clone, PartialEq)]
pub(super) enum LinkTo {
    Uri(String),
    Bookmark(usize),
}

/// The operation that makes a link.
#[derive(Clone, Copy)]
pub(super) enum LinkAt {
    /// One on the page of the piece.
    Op(usize),
    /// One that `Navigation` adds at the end, by its number there.
    Later(usize),
}

pub(super) struct LinkPart {
    pub(super) to: LinkTo,
    pub(super) at: LinkAt,
}

impl CellPlace {
    fn of(attrs: &DocAttrs, scope: &ScopeKey) -> Option<Self> {
        let (table, cell) = (attrs.table.as_ref()?, attrs.cell.as_ref()?);
        let key = |id: &str| TableKey {
            scope: scope.clone(),
            id: id.to_owned(),
        };
        let clip = attrs
            .clip_group
            .as_ref()
            .and_then(|group| group.id.as_deref());
        let outer = clip
            .and_then(cell_of_clip)
            .filter(|&(id, _, _)| table.parent_table_id.is_some() && id != table.table_id);
        Some(Self {
            table: key(&table.table_id),
            outer: outer.map(|(id, row, column)| (key(id), row, column)),
            columns: table.column_count,
            row: cell.row,
            column: cell.col,
            row_span: cell.row_span,
            col_span: cell.col_span,
            role: cell_role(cell),
            is_continued: cell.continuation == Some(true),
        })
        .filter(|place| place.outer.is_some() || table.parent_table_id.is_none())
    }
}

/// The table, row and column in the name of the clip of an outermost cell.
pub(super) fn cell_of_clip(id: &str) -> Option<(&str, u64, u64)> {
    let (rest, column) = id.strip_prefix("clip-")?.rsplit_once("-c")?;
    let (table, row) = rest.rsplit_once("-r")?;
    Some((table, row.parse().ok()?, column.parse().ok()?))
}

fn cell_role(cell: &TableCellRef) -> Role {
    if cell.is_header == Some(true) {
        Role::ColumnHeader
    } else if cell.is_row_header == Some(true) {
        Role::RowHeader
    } else {
        Role::Cell
    }
}

#[derive(Clone, PartialEq)]
enum Content {
    /// Nothing that is read: only the cell is there.
    Cell,
    Text {
        lang: Option<String>,
        is_neutral: bool,
    },
    Figure {
        alt: Option<String>,
    },
    /// Any primitive of a chart, which is one figure.
    Chart {
        alt: Option<String>,
    },
}

/// The operations of one primitive that has a meaning, and its place in the order of reading.
pub(super) struct Piece {
    pub(super) ops: Range<usize>,
    pub(super) rank: usize,
    owner: Option<Owner>,
    stand: Stand,
    pub(super) link: Option<LinkPart>,
    content: Content,
    place: TextPlace,
}

/// Where a text stands among those around it, and the breaks and tabs beside it, which paint nothing.
#[derive(Clone, Default, PartialEq)]
struct TextPlace {
    before: Option<String>,
    after: Option<String>,
    start: Option<i64>,
    end: Option<i64>,
    fragment: Option<i64>,
    line: Option<u64>,
    /// Whether it is the number or bullet of its paragraph.
    is_marker: bool,
}

impl TextPlace {
    fn of(attrs: &DocAttrs) -> Self {
        Self {
            before: attrs.separator_before.as_deref().cloned(),
            after: attrs.separator_after.as_deref().cloned(),
            start: attrs.doc_start,
            end: attrs.doc_end,
            fragment: attrs.fragment_doc_start,
            line: attrs.line_index,
            is_marker: attrs.list_marker == Some(true),
        }
    }

    /// What is read between this text and the next one: their breaks and tabs, the blank at which a
    /// line was wrapped, or one after a number. `pictures` is the length of those between them.
    fn gap(&self, next: &Self, is_same_page: bool, is_reversed: bool, pictures: i64) -> String {
        let marks = [&self.after, &next.before].into_iter().flatten();
        let mut gap: String = marks.map(|mark| mark.as_str()).collect();
        let is_same_line = is_same_page && self.fragment == next.fragment && self.line == next.line;
        let is_wrapped = || match self.end.zip(next.start) {
            Some((end, start)) => end.saturating_add(pictures) < start,
            None => is_reversed,
        };
        let is_after_marker = self.is_marker && !next.is_marker;
        if gap.is_empty() && (is_after_marker || !is_same_line && is_wrapped()) {
            gap.push(' ');
        }
        gap
    }
}

impl Piece {
    /// The cell a primitive shows that has nothing to read, such as a border.
    pub(super) fn of_cell(stand: Stand, rank: usize) -> Option<Self> {
        stand.cell.is_some().then_some(Self {
            ops: 0..0,
            rank,
            owner: None,
            stand,
            link: None,
            content: Content::Cell,
            place: TextPlace::default(),
        })
    }

    /// Takes the text out of the piece, which leaves the cell it stands in.
    pub(super) fn leave(&mut self) -> Option<LinkPart> {
        self.ops = 0..0;
        self.owner = None;
        self.content = Content::Cell;
        self.place = TextPlace::default();
        self.link.take()
    }

    /// The cell of the outermost table that the piece stands in.
    fn outermost_cell(&self) -> Option<(TableKey, u64, u64)> {
        let cell = self.stand.cell.as_ref()?;
        let own = || (cell.table.clone(), cell.row, cell.column);
        Some(cell.outer.clone().unwrap_or_else(own))
    }

    /// Takes in the piece after this one, whose text became part of the same run.
    pub(super) fn absorb(&mut self, next: Self) {
        self.ops.end = next.ops.end;
        self.rank = self.rank.min(next.rank);
        if let Content::Text {
            is_neutral: true, ..
        } = self.content
            && matches!(next.content, Content::Text { .. })
        {
            self.content = next.content;
        }
        let (own, next) = (&mut self.place, next.place);
        own.before = own.before.take().or(next.before);
        own.after = own.after.take().or(next.after);
        own.start = own.start.min(next.start);
        own.end = own.end.max(next.end);
    }

    pub(super) fn is_same_cell(&self, other: &Self) -> bool {
        self.stand.cell == other.stand.cell && self.stand.copy == other.stand.copy
    }

    /// The piece `primitive` makes, or `None` for decoration such as a border or an underline.
    pub(super) fn new(
        primitive: &Primitive,
        attrs: &DocAttrs,
        scope: &ScopeKey,
        stand: Stand,
        ops: Range<usize>,
        rank: usize,
    ) -> Result<Self, Stand> {
        match Content::of(primitive, attrs) {
            Some(content) if !ops.is_empty() && attrs.decorative != Some(true) => Ok(Self {
                ops,
                rank,
                owner: Owner::of(attrs, scope),
                stand,
                link: None,
                content,
                place: TextPlace::of(attrs),
            }),
            _ => Err(stand),
        }
    }
}

/// Whether a text is made of blanks, digits and signs, which are read in the language around them.
pub(super) fn is_neutral(text: &str) -> bool {
    !text.chars().any(char::is_alphabetic)
}

impl Content {
    fn text(text: &str, attrs: &DocAttrs) -> Self {
        let is_neutral = is_neutral(text);
        Self::Text {
            lang: attrs.lang.clone().filter(|_| !is_neutral),
            is_neutral,
        }
    }

    fn of(primitive: &Primitive, attrs: &DocAttrs) -> Option<Self> {
        let content = if let Some(chart) = &attrs.chart {
            Content::Chart {
                alt: said([&attrs.aria_description, &attrs.aria_label])
                    .or_else(|| said([&Some(chart.label.clone())])),
            }
        } else {
            match primitive {
                Primitive::Text(text) => Content::text(&text.text, attrs),
                Primitive::GlyphRun(run) => Content::text(&run.text, attrs),
                Primitive::Image(image) if !image.decorative => Content::Figure {
                    alt: said([&image.alt_text, &attrs.aria_description, &attrs.aria_label]),
                },
                Primitive::Shape(shape) => {
                    let alt = said([&attrs.aria_description, &attrs.aria_label]);
                    let is_told = alt.is_some() && !shape.decorative;
                    if !is_told && (alt.is_some() || !is_picture(attrs)) {
                        return None;
                    }
                    Content::Figure { alt }
                }
                _ => return None,
            }
        };
        Some(content)
    }
}

/// Whether a shape is filled with a picture, as those of a group are.
fn is_picture(attrs: &DocAttrs) -> bool {
    let fill = attrs.fill_paint.as_ref();
    fill.is_some_and(|fill| fill.get("kind").and_then(|kind| kind.as_str()) == Some("picture"))
}

/// Whether a primitive belongs to a header row that is painted again on a later page.
fn is_repeated(attrs: &DocAttrs) -> bool {
    let cell = attrs.cell.as_ref();
    cell.is_some_and(|cell| cell.repeated_header == Some(true))
}

/// The first of `texts` that says something.
fn said<const N: usize>(texts: [&Option<String>; N]) -> Option<String> {
    let mut texts = texts.into_iter().flatten();
    texts.find(|text| !text.trim().is_empty()).cloned()
}

struct Cell {
    element: u32,
    /// The row after its last one.
    end: u64,
    col_span: u64,
    is_continued: bool,
}

struct Table {
    element: u32,
    columns: u64,
    rows: BTreeMap<u64, BTreeMap<u64, Cell>>,
}

/// Builds the structure page by page. A paragraph, a row or a cell that goes on on the next page
/// stays one element.
#[derive(Default)]
pub(super) struct Tree {
    structure: Structure,
    /// The paragraphs by the cell that holds them and their owner.
    blocks: HashMap<(Option<u32>, Owner), u32>,
    tables: HashMap<TableKey, Table>,
    charts: HashMap<Owner, u32>,
    /// The paragraphs that hold no text so far, so that their language is open.
    silent: HashSet<u32>,
    copies: HashMap<TableKey, HeaderCopies>,
    /// The painting of each cell of a header row that is read: the first one of this file.
    read_copies: HashMap<(TableKey, u64, u64), u32>,
    links: HashMap<u32, LinkTo>,
    /// The links by element, which are added at the end: an element may have one for each letter.
    placed: Vec<(u32, u32, usize)>,
    /// Those whose operation is added at the end.
    later: Vec<(u32, usize)>,
    last_texts: HashMap<u32, LastText>,
    /// The paragraphs that hold a picture or chart on a page so far.
    pictured: HashSet<Owner>,
}

/// The text of a paragraph that was read last.
struct LastText {
    page: u32,
    place: TextPlace,
    /// The element that carries its words, if one does.
    words: Option<u32>,
    /// The element that holds it, and where among its kids.
    at: (u32, usize),
    /// Where the pictures read after it begin in the document, and their length.
    pictures: Option<(i64, i64)>,
    /// Whether they end here, so that text drawn as it is read does not go on in it.
    is_closed: bool,
    ends_blank: bool,
    /// Whether it is ordinary text: see `Tree::plain_words`.
    is_plain: bool,
    /// What its kid says, where it is plain and no element carries its words.
    said: String,
    /// Whether an element is to carry its words if what follows is not plain.
    is_owed: bool,
}

/// How many operations may stand between two parts of a text that are one.
const MAX_BETWEEN: usize = 64;

/// What a page paints beside its pieces.
#[derive(Default)]
pub(super) struct Between<'a> {
    ops: &'a [Op],
    /// Whether an operation belongs to a piece or an artifact.
    is_taken: Vec<bool>,
}

impl<'a> Between<'a> {
    pub(super) fn new<'r>(ops: &'a [Op], taken: impl Iterator<Item = &'r Range<usize>>) -> Self {
        let mut is_taken = vec![false; ops.len()];
        for range in taken {
            is_taken[range.clone()].fill(true);
        }
        Self { ops, is_taken }
    }

    /// Whether only links and lines, such as an underline, stand between two operations. A link and
    /// an underline cut a text into its letters, which a reader could spell out.
    fn is_free(&self, start: usize, end: usize) -> bool {
        if start > end || end - start > MAX_BETWEEN {
            return false;
        }
        let mut depth = 0usize;
        for at in start..end {
            match self.ops.get(at) {
                _ if self.is_taken.get(at) != Some(&false) => return false,
                Some(Op::Link { .. } | Op::FillPath { .. } | Op::StrokePath { .. }) => {}
                Some(Op::PushState) => depth += 1,
                Some(Op::PopState) if depth > 0 => depth -= 1,
                Some(Op::Transform(_) | Op::Clip { .. }) if depth > 0 => {}
                _ => return false,
            }
        }
        depth == 0
    }

    /// What operations say.
    fn text(&self, ops: Range<usize>) -> PieceText<'a> {
        fn add<'r>(ops: &'r [Op], runs: &mut Vec<&'r GlyphRun>) {
            for op in ops {
                match op {
                    Op::GlyphRun(run) => runs.push(run),
                    Op::Group { ops, .. } => add(ops, runs),
                    _ => {}
                }
            }
        }
        let mut runs = Vec::new();
        add(self.ops.get(ops).unwrap_or_default(), &mut runs);
        runs.sort_by_key(|run| run.reading_index);
        PieceText(runs)
    }
}

/// The runs of a text as they are read.
struct PieceText<'a>(Vec<&'a GlyphRun>);

impl PieceText<'_> {
    /// Whether some of it runs from right to left: a reader that takes the letters as they are drawn
    /// gets those from the wrong end.
    fn is_reversed(&self) -> bool {
        self.0.iter().any(|run| run.level & 1 == 1)
    }

    fn begins_blank(&self) -> bool {
        let first = self.0.first();
        first.is_some_and(|run| run.text.starts_with(char::is_whitespace))
    }

    fn ends_blank(&self) -> bool {
        let last = self.0.last();
        last.is_some_and(|run| run.text.ends_with(char::is_whitespace))
    }

    fn words(&self) -> String {
        self.0.iter().map(|run| run.text.as_str()).collect()
    }

    fn len(&self) -> usize {
        self.0.iter().map(|run| run.text.len()).sum()
    }
}

impl Tree {
    /// Adds the pieces of a page and returns how many figures of it have no text.
    pub(super) fn page(
        &mut self,
        page: u32,
        mut pieces: Vec<Piece>,
        navigation: &Navigation,
        between: &Between<'_>,
    ) -> usize {
        pieces.sort_by_key(|piece| piece.rank);
        for owner in pieces.iter_mut().filter_map(|piece| piece.owner.as_mut()) {
            owner.name_paragraph(navigation);
        }
        self.leave_out_copies(&mut pieces);
        let languages = self.structure.languages.iter().rev();
        let foreign: BTreeSet<usize> = languages
            .take_while(|part| part.page == page)
            .map(|part| part.op)
            .collect();
        let mut undescribed = 0;
        let in_text = stand_in_text(&pieces);
        self.pictured.extend(pictured(&pieces, &in_text));
        let mut last_block = None;
        for (piece, in_text) in pieces.into_iter().zip(in_text) {
            let Piece {
                ops,
                owner,
                stand,
                link,
                content,
                place,
                ..
            } = piece;
            let home = stand.cell.map(|cell| self.cell(&cell));
            match content {
                Content::Cell => {}
                Content::Text { lang, is_neutral } => {
                    let next = self.structure.elements.len();
                    let is_alone = owner
                        .as_ref()
                        .is_some_and(|owner| !self.pictured.contains(owner));
                    let block = self.block(home, owner, lang.as_deref(), navigation);
                    if is_neutral {
                        if block as usize == next {
                            self.silent.insert(block);
                        }
                    } else if self.silent.remove(&block) {
                        self.structure.elements[block as usize].lang = lang.clone();
                    }
                    last_block = Some(block);
                    let around = match &link {
                        Some(link) => self.link(block, &link.to),
                        None => block,
                    };
                    let holder =
                        if same_language(&self.structure.elements[block as usize].lang, &lang) {
                            let last = self.last_element(around).filter(|&last| {
                                let last = &self.structure.elements[last as usize];
                                last.role == Role::Span && last.lang.is_some()
                            });
                            last.filter(|_| is_neutral).unwrap_or(around)
                        } else {
                            self.span(around, lang)
                        };
                    let text = between.text(ops.clone());
                    let gap = self.gap(block, page, &place, &text);
                    let is_foreign = foreign.range(ops.clone()).next().is_some();
                    let mut is_plain = is_alone
                        && link.is_none()
                        && !place.is_marker
                        && place.start.is_some()
                        && place.end.is_some()
                        && !is_foreign
                        && !text.is_reversed();
                    let is_after_plain = self
                        .last_texts
                        .get(&block)
                        .is_some_and(|last| last.is_plain);
                    let (words, is_owed) = if is_plain && is_after_plain {
                        self.plain_words(block, holder, &gap, &text)
                    } else {
                        self.settle(block);
                        let gap = self.end_before_pictures(block, page, gap, &foreign, between);
                        let last = self.last_texts.get(&block);
                        let goes_on = last.is_some_and(|last| {
                            !last.is_closed
                                && last.words.is_some()
                                && last.words == self.last_element(holder)
                        });
                        let is_after_marker =
                            last.is_some_and(|last| last.place.is_marker && last.words.is_some());
                        let is_told = place.is_marker && !text.ends_blank()
                            || text.is_reversed()
                            || (!is_foreign && (goes_on || !gap.is_empty() && !is_after_marker));
                        let words = if is_told {
                            Some(self.words(holder, &gap, &text.words()))
                        } else {
                            self.end_words(block, &gap);
                            None
                        };
                        (words, false)
                    };
                    let holder = words.unwrap_or(holder);
                    self.content(holder, page, ops, between);
                    let kids = self.structure.elements[holder as usize].kids.len();
                    let at = (holder, kids - 1);
                    let joined = self.last_texts.remove(&block);
                    let joined = joined.filter(|last| last.at == at && words.is_none());
                    is_plain &= joined.as_ref().is_none_or(|last| last.is_plain);
                    let mut said = joined.map_or_else(String::new, |last| last.said);
                    if is_plain && words.is_none() {
                        said.push_str(&text.words());
                    }
                    let last = LastText {
                        page,
                        words,
                        at,
                        is_plain,
                        said,
                        is_owed,
                        pictures: None,
                        is_closed: text.is_reversed() || place.is_marker,
                        ends_blank: text.ends_blank(),
                        place,
                    };
                    self.last_texts.insert(block, last);
                    self.link_place(around, page, link);
                }
                Content::Figure { alt } => {
                    undescribed += usize::from(alt.is_none());
                    let around = last_block.filter(|_| in_text);
                    self.picture_after(around, &place);
                    let mut holder = around.or_else(|| self.holder(home, owner, navigation));
                    if let Some(link) = &link {
                        let block =
                            holder.unwrap_or_else(|| self.block(home, None, None, navigation));
                        holder = Some(self.link(block, &link.to));
                    }
                    let figure = self.element(Role::Figure);
                    self.structure.elements[figure as usize].alt = alt;
                    self.add(holder.or(home), figure);
                    self.content(figure, page, ops, between);
                    if let Some(holder) = holder {
                        self.link_place(holder, page, link);
                    }
                }
                Content::Chart { alt } => {
                    self.picture_after(last_block.filter(|_| in_text), &place);
                    let known = owner.as_ref().and_then(|owner| self.charts.get(owner));
                    let figure = known.copied().unwrap_or_else(|| {
                        undescribed += usize::from(alt.is_none());
                        let figure = self.element(Role::Figure);
                        self.structure.elements[figure as usize].alt = alt;
                        self.add(last_block.filter(|_| in_text).or(home), figure);
                        if let Some(owner) = owner {
                            self.charts.insert(owner, figure);
                        }
                        figure
                    });
                    self.content(figure, page, ops, between);
                }
            }
        }
        undescribed
    }

    pub(super) fn add_languages(&mut self, languages: &mut Vec<Language>) {
        self.structure.languages.append(languages);
    }

    /// `places` are the pages and operations of the links `Navigation` added.
    pub(super) fn finish(mut self, places: &[Option<(u32, usize)>]) -> Structure {
        let later = std::mem::take(&mut self.later).into_iter();
        let later = later.filter_map(|(link, index)| {
            let (page, op) = places.get(index).copied().flatten()?;
            Some((link, page, op))
        });
        for (link, page, op) in std::mem::take(&mut self.placed).into_iter().chain(later) {
            let kids = &mut self.structure.elements[link as usize].kids;
            kids.push(Kid::Link { page, op });
        }
        for &link in self.links.keys() {
            let element = &mut self.structure.elements[link as usize];
            if !element
                .kids
                .iter()
                .any(|kid| matches!(kid, Kid::Link { .. }))
            {
                element.role = Role::Span;
            }
        }
        if self.tables.is_empty() {
            return self.structure;
        }
        for (key, table) in std::mem::take(&mut self.tables) {
            let header_rows = self.copies.get(&key).map_or(0, |copies| copies.rows);
            self.rows(table, header_rows);
        }
        in_order(self.structure)
    }

    /// Where a primitive stands. Asked for each in the order of painting.
    pub(super) fn stand(&mut self, attrs: &DocAttrs, scope: &ScopeKey) -> Stand {
        let cell = CellPlace::of(attrs, scope).map(Box::new);
        let copy = cell.as_ref().map_or(0, |cell| self.copy(cell, attrs));
        Stand { cell, copy }
    }

    fn copy(&mut self, cell: &CellPlace, attrs: &DocAttrs) -> u32 {
        let (table, row) = match &cell.outer {
            Some((table, row, _)) => (table, *row),
            None => (&cell.table, cell.row),
        };
        let copies = self.copies.entry(table.clone()).or_default();
        if cell.outer.is_none() {
            let table = attrs.table.as_ref();
            let rows = table.and_then(|table| table.header_row_count);
            copies.rows = copies.rows.max(rows.unwrap_or_default());
            if is_repeated(attrs) {
                copies.rows = copies.rows.max(row.saturating_add(1));
            }
        }
        let is_again = cell.outer.is_none() && is_repeated(attrs);
        if row >= copies.rows {
            copies.is_over |= cell.outer.is_none() || copies.rows != 0;
            return copies.last;
        }
        let is_after_own = is_again && std::mem::take(&mut copies.is_own);
        if std::mem::take(&mut copies.is_over) || is_after_own {
            copies.last += 1;
        }
        copies.is_own |= cell.outer.is_none() && !is_again;
        copies.last
    }

    /// Keeps of each cell of a header row the first painting that this file has.
    fn leave_out_copies(&mut self, pieces: &mut Vec<Piece>) {
        let copies = &self.copies;
        let header_cell = |piece: &Piece| {
            let is_header = |(table, row, _): &(TableKey, u64, u64)| {
                copies.get(table).is_some_and(|copies| *row < copies.rows)
            };
            piece.outermost_cell().filter(is_header)
        };
        let mut first = HashMap::new();
        for piece in pieces.iter() {
            if let Some(cell) = header_cell(piece) {
                let known = first.entry(cell).or_insert(piece.stand.copy);
                *known = piece.stand.copy.min(*known);
            }
        }
        for (cell, copy) in first {
            self.read_copies.entry(cell).or_insert(copy);
        }
        pieces.retain(|piece| {
            header_cell(piece)
                .is_none_or(|cell| self.read_copies.get(&cell) == Some(&piece.stand.copy))
        });
    }

    /// The element of a link in `block`, which the piece before may have begun.
    fn link(&mut self, block: u32, to: &LinkTo) -> u32 {
        if let Some(&Kid::Element(ElementId(last))) =
            self.structure.elements[block as usize].kids.last()
            && self.links.get(&last) == Some(to)
        {
            return last;
        }
        let link = self.element(Role::Link);
        self.add(Some(block), link);
        self.links.insert(link, to.clone());
        link
    }

    fn link_place(&mut self, element: u32, page: u32, link: Option<LinkPart>) {
        match link.map(|link| link.at) {
            Some(LinkAt::Op(op)) => self.placed.push((element, page, op)),
            Some(LinkAt::Later(index)) => self.later.push((element, index)),
            None => {}
        }
    }

    /// Adds an element to the cell `home`, or to the document.
    fn add(&mut self, home: Option<u32>, element: u32) {
        match home {
            Some(home) => self.structure.elements[home as usize]
                .kids
                .push(Kid::Element(ElementId(element))),
            None => self.structure.kids.push(ElementId(element)),
        }
    }

    /// The element of a cell. Its table comes to stand where its first piece is read.
    fn cell(&mut self, place: &CellPlace) -> u32 {
        if !self.tables.contains_key(&place.table) {
            let home = place.outer.as_ref().map(|(table, row, column)| {
                self.cell(&CellPlace {
                    table: table.clone(),
                    outer: None,
                    columns: 0,
                    row: *row,
                    column: *column,
                    row_span: 1,
                    col_span: 1,
                    role: Role::Cell,
                    is_continued: true,
                })
            });
            let element = self.element(Role::Table);
            self.add(home, element);
            let table = Table {
                element,
                columns: 0,
                rows: BTreeMap::new(),
            };
            self.tables.insert(place.table.clone(), table);
        }
        let new = self.structure.elements.len() as u32;
        let Some(table) = self.tables.get_mut(&place.table) else {
            return new;
        };
        table.columns = table.columns.max(place.columns);
        let row = table.rows.entry(place.row).or_default();
        let cell = row.entry(place.column).or_insert(Cell {
            element: new,
            end: 0,
            col_span: 1,
            is_continued: true,
        });
        cell.end = cell
            .end
            .max(place.row.saturating_add(place.row_span.max(1)));
        cell.is_continued &= place.is_continued;
        cell.col_span = cell.col_span.max(place.col_span);
        let element = cell.element;
        if element == new {
            self.element(place.role);
        } else if place.role != Role::Cell {
            self.structure.elements[element as usize].role = place.role;
        }
        element
    }

    /// Puts the cells of a table into rows. Each row reaches over all columns: what no cell covers
    /// becomes an empty one. A broken table may have cells that overlap or reach past its columns.
    fn rows(&mut self, mut table: Table, header_rows: u64) {
        move_rests(&mut table.rows);
        let present: Vec<u64> = table.rows.keys().copied().collect();
        let mut from_above: Vec<(u64, u64, u64)> = Vec::new();
        for (row, cells) in table.rows {
            from_above.retain(|&(_, _, end)| end > row);
            let mut taken: Vec<(u64, u64, Option<u32>)> = from_above
                .iter()
                .map(|&(start, end, _)| (start, end, None))
                .collect();
            for (column, cell) in cells {
                let end = column.saturating_add(cell.col_span.max(1));
                let reached = present.partition_point(|&other| other < cell.end)
                    - present.partition_point(|&other| other < row);
                let element = &mut self.structure.elements[cell.element as usize];
                element.row_span = reached.max(1) as u32;
                element.col_span = u32::try_from(end - column).unwrap_or(u32::MAX).max(1);
                if row < header_rows {
                    element.role = Role::ColumnHeader;
                }
                taken.push((column, end, Some(cell.element)));
                if reached > 1 {
                    from_above.push((column, end, cell.end));
                }
            }
            taken.sort_unstable();
            let line = self.element(Role::Row);
            self.add(Some(table.element), line);
            let mut at = 0;
            for (start, end, cell) in taken {
                self.empty_cell(line, start.saturating_sub(at));
                at = at.max(end);
                if let Some(cell) = cell {
                    self.add(Some(line), cell);
                }
            }
            self.empty_cell(line, table.columns.saturating_sub(at));
        }
    }

    fn empty_cell(&mut self, row: u32, columns: u64) {
        if columns != 0 {
            let cell = self.element(Role::Cell);
            self.structure.elements[cell as usize].col_span =
                u32::try_from(columns).unwrap_or(u32::MAX);
            self.add(Some(row), cell);
        }
    }

    fn element(&mut self, role: Role) -> u32 {
        let id = self.structure.elements.len() as u32;
        self.structure.elements.push(Element::new(role));
        id
    }

    /// The element of the paragraph `owner` names, made at its first piece in the language of that.
    fn block(
        &mut self,
        home: Option<u32>,
        owner: Option<Owner>,
        lang: Option<&str>,
        navigation: &Navigation,
    ) -> u32 {
        let owner = owner.map(|owner| (home, owner));
        if let Some(&known) = owner.as_ref().and_then(|owner| self.blocks.get(owner)) {
            return known;
        }
        let level = owner
            .as_ref()
            .filter(|(_, owner)| owner.scope == ScopeKey::Body)
            .and_then(|(_, owner)| navigation.level(&owner.block));
        let id = self.element(level.map_or(Role::Paragraph, |level| Role::Heading(level + 1)));
        self.structure.elements[id as usize].lang = lang.map(str::to_owned);
        self.add(home, id);
        if let Some(owner) = owner {
            self.blocks.insert(owner, id);
        }
        id
    }

    /// The paragraph a figure stands in, which it may be the first to show.
    fn holder(
        &mut self,
        home: Option<u32>,
        owner: Option<Owner>,
        navigation: &Navigation,
    ) -> Option<u32> {
        let place = (home, owner?);
        if let Some(&known) = self.blocks.get(&place) {
            return Some(known);
        }
        let (_, owner) = place;
        if !navigation.has_paragraph(&owner.block) {
            return None;
        }
        let block = self.block(home, Some(owner), None, navigation);
        self.silent.insert(block);
        Some(block)
    }

    /// The last thing an element holds, where that is an element.
    fn last_element(&self, element: u32) -> Option<u32> {
        match self.structure.elements[element as usize].kids.last() {
            Some(&Kid::Element(ElementId(last))) => Some(last),
            _ => None,
        }
    }

    /// What is read between the last text of a paragraph and the next one, and not drawn. Without
    /// it a reader that goes by the structure takes the words around it for one.
    fn gap(&self, block: u32, page: u32, place: &TextPlace, text: &PieceText<'_>) -> String {
        let Some(last) = self.last_texts.get(&block) else {
            return String::new();
        };
        let pictures = last.pictures.map_or(0, |(_, length)| length);
        let is_same_page = last.page == page;
        let gap = last
            .place
            .gap(place, is_same_page, text.is_reversed(), pictures);
        if gap == " " && (last.ends_blank || text.begins_blank()) {
            return String::new();
        }
        gap
    }

    /// Adds `gap` to the words of the last text, if it has any.
    fn end_words(&mut self, block: u32, gap: &str) {
        if let Some(last) = self.last_texts.get(&block)
            && let Some(last) = last.words
            && let Some(words) = &mut self.structure.elements[last as usize].words
        {
            words.push_str(gap);
        }
    }

    /// Notes a picture that is read after the last text of a paragraph.
    fn picture_after(&mut self, block: Option<u32>, place: &TextPlace) {
        if let Some(last) = block.and_then(|block| self.last_texts.get_mut(&block))
            && let Some((start, end)) = place.start.zip(place.end)
        {
            let (_, length) = last.pictures.get_or_insert((start, 0));
            *length = length.saturating_add(end.saturating_sub(start).max(0));
        }
    }

    /// Adds what of `gap` stands before the pictures after the last text to the words of that, and
    /// returns the rest. Each break, tab and blank takes one place in the document.
    fn end_before_pictures(
        &mut self,
        block: u32,
        page: u32,
        gap: String,
        foreign: &BTreeSet<usize>,
        between: &Between<'_>,
    ) -> String {
        let last = self.last_texts.get(&block);
        let places =
            last.and_then(|last| last.pictures.map(|(start, _)| start).zip(last.place.end));
        let length = places.map_or(0, |(start, end)| start.saturating_sub(end).max(0));
        let end = gap.char_indices().nth(length as usize);
        let end = end.map_or(gap.len(), |(end, _)| end);
        if end == 0 || !self.tell_last(block, page, foreign, between) {
            return gap;
        }
        self.end_words(block, &gap[..end]);
        gap[end..].to_owned()
    }

    /// Lets an element carry the words of the last text of a paragraph, unless a part of it is in
    /// another language or stands on an earlier page. Whether one does.
    fn tell_last(
        &mut self,
        block: u32,
        page: u32,
        foreign: &BTreeSet<usize>,
        between: &Between<'_>,
    ) -> bool {
        let Some(last) = self.last_texts.get(&block) else {
            return false;
        };
        if last.words.is_some() {
            return true;
        }
        let (holder, at) = last.at;
        let ops = match self.structure.elements[holder as usize].kids.get(at) {
            Some(Kid::Content { page: own, ops }) if *own == page => ops.clone(),
            _ => return false,
        };
        if foreign.range(ops.clone()).next().is_some() {
            return false;
        }
        self.carry_last(block, between.text(ops).words());
        true
    }

    /// Lets an element carry `words`, which the last text of a paragraph draws.
    fn carry_last(&mut self, block: u32, words: String) {
        let span = self.element(Role::Span);
        let Some(last) = self.last_texts.get_mut(&block) else {
            return;
        };
        last.words = Some(span);
        last.is_owed = false;
        let (holder, at) = last.at;
        let elements = &mut self.structure.elements;
        let drawn = std::mem::replace(
            &mut elements[holder as usize].kids[at],
            Kid::Element(ElementId(span)),
        );
        let element = &mut elements[span as usize];
        element.words = Some(words);
        element.kids.push(drawn);
    }

    /// Lets an element carry the words it is to carry before text that is not plain.
    fn settle(&mut self, block: u32) {
        if let Some(last) = self.last_texts.get_mut(&block)
            && last.is_owed
        {
            let words = std::mem::take(&mut last.said);
            self.carry_last(block, words);
        }
    }

    /// The element that carries the words of a plain text behind a plain one, if one does, and
    /// whether one is to do so if what follows is not plain. Plain is text with a place in the
    /// document, in one language and from left to right, that stands in no link and in a paragraph
    /// without pictures. Words that an element carries stand twice in the file, so the shorter of
    /// two texts tells the gap between them, and not all that follows it.
    fn plain_words(
        &mut self,
        block: u32,
        holder: u32,
        gap: &str,
        text: &PieceText<'_>,
    ) -> (Option<u32>, bool) {
        let Some(last) = self.last_texts.get_mut(&block) else {
            return (None, false);
        };
        let kids = &self.structure.elements[holder as usize].kids;
        let is_next = match last.words {
            Some(words) => matches!(kids.last(), Some(Kid::Element(ElementId(id))) if *id == words),
            None => last.at == (holder, kids.len().wrapping_sub(1)),
        };
        if gap.is_empty() {
            let is_cut = !last.ends_blank && !text.begins_blank();
            if is_next && is_cut && last.words.is_some() {
                return (Some(self.words(holder, gap, &text.words())), false);
            }
            return (None, is_next && (last.is_owed || last.words.is_some()));
        }
        if last.words.is_none() && last.said.len() > text.len() {
            return (Some(self.words(holder, gap, &text.words())), false);
        }
        if last.words.is_none() {
            let words = std::mem::take(&mut last.said);
            self.carry_last(block, words);
        }
        self.end_words(block, gap);
        (None, true)
    }

    /// The element that carries words as they are read: the last one of `around` while they go on.
    fn words(&mut self, around: u32, gap: &str, words: &str) -> u32 {
        if let Some(last) = self.last_element(around)
            && let Some(before) = &mut self.structure.elements[last as usize].words
        {
            before.push_str(gap);
            before.push_str(words);
            return last;
        }
        let span = self.element(Role::Span);
        self.structure.elements[span as usize].words = Some(format!("{gap}{words}"));
        self.structure.elements[around as usize]
            .kids
            .push(Kid::Element(ElementId(span)));
        span
    }

    /// The part of `block` in another language, which the piece before may have begun.
    fn span(&mut self, block: u32, lang: Option<String>) -> u32 {
        let elements = &self.structure.elements;
        if let Some(last) = self.last_element(block)
            && elements[last as usize].role == Role::Span
            && same_language(&elements[last as usize].lang, &lang)
        {
            return last;
        }
        let span = self.element(Role::Span);
        self.structure.elements[span as usize].lang = lang;
        self.structure.elements[block as usize]
            .kids
            .push(Kid::Element(ElementId(span)));
        span
    }

    /// Adds operations to an element, to its last ones where nothing else stands between them.
    fn content(&mut self, element: u32, page: u32, ops: Range<usize>, between: &Between<'_>) {
        let kids = &mut self.structure.elements[element as usize].kids;
        if let Some(Kid::Content {
            page: last_page,
            ops: last,
        }) = kids.last_mut()
            && *last_page == page
            && between.is_free(last.end, ops.start)
        {
            last.end = ops.end;
            return;
        }
        kids.push(Kid::Content { page, ops });
    }
}

/// Moves the rest of a merged cell whose first row the file does not show to the next one it does.
fn move_rests(rows: &mut BTreeMap<u64, BTreeMap<u64, Cell>>) {
    let is_shown = |cells: &BTreeMap<u64, Cell>| cells.values().any(|cell| !cell.is_continued);
    let (shown, hidden): (BTreeSet<u64>, BTreeSet<u64>) =
        rows.keys().partition(|&row| is_shown(&rows[row]));
    for row in hidden {
        for (column, cell) in rows.remove(&row).unwrap_or_default() {
            let end = cell.end.max(row.saturating_add(1));
            let is_free = |next: &u64| !rows.get(next).is_some_and(|row| row.contains_key(&column));
            let next = shown.range(row..end).next().copied().filter(is_free);
            let cells = rows.entry(next.unwrap_or(row)).or_default();
            cells.insert(column, cell);
        }
    }
}

/// The paragraphs that hold a picture or chart.
fn pictured(pieces: &[Piece], in_text: &[bool]) -> Vec<Owner> {
    let mut found = Vec::new();
    let mut text = None;
    for (piece, &in_text) in pieces.iter().zip(in_text) {
        match piece.content {
            Content::Text { .. } => text = piece.owner.as_ref(),
            Content::Figure { .. } | Content::Chart { .. } => {
                let around = text.filter(|_| in_text);
                found.extend(piece.owner.iter().chain(around).cloned());
            }
            Content::Cell => {}
        }
    }
    found
}

/// Which pieces stand between two texts of one paragraph, such as a chart in its line.
fn stand_in_text(pieces: &[Piece]) -> Vec<bool> {
    let mut found = vec![false; pieces.len()];
    let mut last: Option<usize> = None;
    for (index, piece) in pieces.iter().enumerate() {
        if !matches!(piece.content, Content::Text { .. }) {
            continue;
        }
        if let Some(last) = last
            && piece.owner.is_some()
            && pieces[last].owner == piece.owner
            && pieces[last].is_same_cell(piece)
        {
            found[last + 1..index].fill(true);
        }
        last = Some(index);
    }
    found
}

/// The same tree with each element before those it holds.
fn in_order(mut structure: Structure) -> Structure {
    let mut place = vec![0; structure.elements.len()];
    let mut order = Vec::with_capacity(structure.elements.len());
    let mut open: Vec<_> = structure.kids.iter().rev().copied().collect();
    while let Some(id) = open.pop() {
        place[id.0 as usize] = order.len() as u32;
        order.push(id);
        let kids = structure.elements[id.0 as usize].kids.iter().rev();
        open.extend(kids.filter_map(|kid| match kid {
            Kid::Element(id) => Some(*id),
            Kid::Content { .. } | Kid::Link { .. } => None,
        }));
    }
    let moved = |ElementId(id): &mut ElementId| *id = place[*id as usize];
    structure.kids.iter_mut().for_each(moved);
    let mut elements: Vec<_> = structure.elements.into_iter().map(Some).collect();
    structure.elements = order
        .into_iter()
        .filter_map(|ElementId(id)| elements[id as usize].take())
        .collect();
    for element in &mut structure.elements {
        for kid in &mut element.kids {
            if let Kid::Element(id) = kid {
                moved(id);
            }
        }
    }
    structure
}

/// Whether two pieces are in one language. A piece without one goes with those around it.
fn same_language(around: &Option<String>, piece: &Option<String>) -> bool {
    match (around, piece) {
        (Some(around), Some(piece)) => around.eq_ignore_ascii_case(piece),
        (_, None) => true,
        (None, Some(_)) => false,
    }
}

#[cfg(test)]
mod tests {
    use serde_json::{Value, json};

    use super::super::adapter::{Resources, paint_page};
    use super::super::tests::{display_page, inline_picture, png_pixel, shape};
    use super::*;

    fn piece(block: &str, rank: usize, ops: Range<usize>, content: Content) -> Piece {
        let attrs = DocAttrs {
            block_key: Some(block.to_owned()),
            ..DocAttrs::default()
        };
        Piece {
            ops,
            rank,
            owner: Owner::of(&attrs, &ScopeKey::Body),
            stand: Stand::default(),
            link: None,
            content,
            place: TextPlace::default(),
        }
    }

    /// `piece` in the cell that `table` and `cell` add to those of a table of two columns.
    fn in_cell(mut piece: Piece, row: u64, column: u64, more: Value) -> Piece {
        let mut attrs = json!({
            "table": {
                "tableId": "t", "rowStart": 0, "rowEnd": 9, "rowCount": 9, "columnCount": 2,
            },
            "cell": {"row": row, "col": column, "rowSpan": 1, "colSpan": 1},
        });
        for (part, more) in more.as_object().unwrap() {
            for (key, value) in more.as_object().unwrap() {
                attrs[part][key] = value.clone();
            }
        }
        let attrs = serde_json::from_value(attrs).unwrap();
        piece.stand.cell = CellPlace::of(&attrs, &ScopeKey::Body).map(Box::new);
        assert!(piece.stand.cell.is_some());
        piece
    }

    fn text(block: &str, rank: usize, ops: Range<usize>, lang: &str) -> Piece {
        let lang = (!lang.is_empty()).then(|| lang.to_owned());
        let content = Content::Text {
            lang,
            is_neutral: false,
        };
        piece(block, rank, ops, content)
    }

    fn figure(block: &str, rank: usize, ops: Range<usize>, alt: Option<&str>) -> Piece {
        let alt = alt.map(str::to_owned);
        piece(block, rank, ops, Content::Figure { alt })
    }

    fn written(structure: &Structure, ElementId(id): ElementId) -> String {
        let element = &structure.elements[id as usize];
        let kids: Vec<_> = element
            .kids
            .iter()
            .map(|kid| match kid {
                Kid::Element(kid) => {
                    assert!(kid.0 > id, "an element comes before those it holds");
                    written(structure, *kid)
                }
                Kid::Content { page, ops } => format!("{page}:{}-{}", ops.start, ops.end),
                Kid::Link { page, op } => format!("at {page}:{op}"),
            })
            .collect();
        let said = [&element.lang, &element.alt, &element.words];
        let said = said.into_iter().flatten();
        let said: String = said.map(|text| format!(" {text}")).collect();
        let spans = [element.row_span, element.col_span];
        let spans = (spans != [1, 1]).then(|| format!(" {}x{}", spans[0], spans[1]));
        let spans = spans.unwrap_or_default();
        format!("{:?}{spans}{said} [{}]", element.role, kids.join(", "))
    }

    /// The structure of `pages` as text: roles with languages and texts, and content as page:range.
    fn read(pages: Vec<Vec<Piece>>, navigation: &Navigation) -> Vec<String> {
        let mut tree = Tree::default();
        for (page, pieces) in pages.into_iter().enumerate() {
            tree.page(page as u32, pieces, navigation, &Between::default());
        }
        let structure = tree.finish(&[Some((0, 90)), None]);
        let kids = structure.kids.iter();
        kids.map(|&id| written(&structure, id)).collect()
    }

    #[test]
    fn a_paragraph_over_two_pages_is_one_element() {
        let pages = vec![
            vec![text("a", 0, 1..4, "en"), text("b", 1, 4..7, "en")],
            vec![text("b", 0, 1..4, "en"), text("c", 1, 9..12, "en")],
        ];
        assert_eq!(
            read(pages, &Navigation::default()),
            [
                "Paragraph en [0:1-4]",
                "Paragraph en [0:4-7, 1:1-4]",
                "Paragraph en [1:9-12]"
            ]
        );
    }

    #[test]
    fn letters_with_only_links_and_lines_between_them_are_one_piece() {
        let line = || Op::FillPath {
            path: ooxml_pdf::Path(Vec::new()),
            rule: ooxml_pdf::FillRule::NonZero,
            paint: ooxml_pdf::Paint::Solid(ooxml_pdf::Color {
                r: 0,
                g: 0,
                b: 0,
                a: 255,
            }),
        };
        let link = || Op::Link {
            rects: Vec::new(),
            target: ooxml_pdf::LinkTarget::Uri("https://example.com/".into()),
        };
        let parts = |between: Vec<Op>, other: Option<Range<usize>>| {
            let (first, second) = (0..2, 2 + between.len()..4 + between.len());
            let mut ops = vec![Op::PushState, Op::PopState];
            ops.extend(between);
            ops.extend([Op::PushState, Op::PopState]);
            let mut pieces = vec![text("a", 0, first, ""), text("a", 1, second, "")];
            pieces.extend(other.map(|ops| figure("b", 2, ops, None)));
            let taken: Vec<_> = pieces.iter().map(|piece| piece.ops.clone()).collect();
            let mut tree = Tree::default();
            let between = Between::new(&ops, taken.iter());
            tree.page(0, pieces, &Navigation::default(), &between);
            let structure = tree.finish(&[]);
            let content = |kid: &&Kid| matches!(kid, Kid::Content { .. });
            structure.elements[0].kids.iter().filter(content).count()
        };
        assert_eq!(parts(Vec::new(), None), 1);
        assert_eq!(
            parts(vec![link(), Op::PushState, line(), Op::PopState], None),
            1
        );
        assert_eq!(parts(vec![link(), line()], Some(3..4)), 2);
        assert_eq!(parts(vec![Op::PushState, line()], None), 2);
        assert_eq!(parts(vec![Op::PopState, Op::PushState], None), 2);
        assert_eq!(parts((0..65).map(|_| link()).collect(), None), 2);
    }

    #[test]
    fn a_heading_that_a_drawing_splits_is_one_heading() {
        let mut navigation = Navigation::default();
        navigation.heading("h", 1, "Title".into(), 0, 0.0, 0.0);
        let pages = vec![vec![
            text("h", 0, 1..4, ""),
            text("h:part12", 1, 9..12, ""),
            text("h:party", 2, 12..15, ""),
        ]];
        assert_eq!(
            read(pages, &navigation),
            ["Heading(2) [0:1-4, 0:9-12]", "Paragraph [0:12-15]"]
        );
    }

    #[test]
    fn pieces_read_in_their_order_and_join_where_they_touch() {
        let pages = vec![vec![
            text("a", 2, 1..4, "en"),
            text("a", 0, 4..7, "en"),
            text("a", 1, 7..10, "en"),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            ["Paragraph en [0:4-10, 0:1-4]"]
        );
    }

    #[test]
    fn words_in_another_language_stand_in_a_span_of_it() {
        let pages = vec![vec![
            text("a", 0, 1..4, "en-US"),
            text("a", 1, 4..7, "de-DE"),
            text("a", 2, 7..10, "DE-de"),
            text("a", 3, 10..13, ""),
            text("a", 4, 13..16, "EN-us"),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            ["Paragraph en-US [0:1-4, Span de-DE [0:4-10], 0:10-16]"]
        );
    }

    #[test]
    fn a_chart_in_the_line_of_a_text_reads_between_its_words() {
        let chart = |rank| {
            let alt = Some("Sales".to_owned());
            piece(
                "chart",
                rank,
                rank * 3..rank * 3 + 3,
                Content::Chart { alt },
            )
        };
        let pages = vec![vec![
            text("a", 0, 0..3, ""),
            chart(1),
            chart(2),
            text("a", 3, 9..12, ""),
            text("b", 4, 12..15, ""),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            [
                "Paragraph [0:0-3, Figure Sales [0:3-9], 0:9-12]",
                "Paragraph [0:12-15]"
            ]
        );
        let pages = vec![vec![
            text("a", 0, 0..3, ""),
            chart(1),
            text("b", 2, 6..9, ""),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            [
                "Paragraph [0:0-3]",
                "Figure Sales [0:3-6]",
                "Paragraph [0:6-9]"
            ]
        );
    }

    #[test]
    fn a_row_over_two_pages_is_one_row_and_a_missing_cell_an_empty_one() {
        let pages = vec![
            vec![
                in_cell(text("a", 0, 1..4, ""), 0, 0, json!({})),
                in_cell(text("b", 1, 4..7, ""), 0, 1, json!({})),
            ],
            vec![
                in_cell(text("b", 0, 1..4, ""), 0, 1, json!({})),
                in_cell(text("c", 1, 4..7, ""), 4, 0, json!({})),
                text("d", 2, 7..10, ""),
            ],
        ];
        assert_eq!(
            read(pages, &Navigation::default()),
            [
                "Table [Row [Cell [Paragraph [0:1-4]], Cell [Paragraph [0:4-7, 1:1-4]]], \
                 Row [Cell [Paragraph [1:4-7]], Cell []]]",
                "Paragraph [1:7-10]"
            ]
        );
    }

    #[test]
    fn merged_cells_reach_over_the_rows_there_are() {
        let tall = json!({"cell": {"rowSpan": 8, "isRowHeader": true}});
        let wide = json!({"cell": {"colSpan": 2, "isHeader": true}});
        let pages = vec![vec![
            in_cell(text("a", 0, 1..4, ""), 0, 0, wide),
            in_cell(text("b", 1, 4..7, ""), 1, 0, tall),
            in_cell(text("c", 2, 7..10, ""), 1, 1, json!({})),
            in_cell(text("d", 3, 10..13, ""), 2, 1, json!({})),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            ["Table [Row [ColumnHeader 1x2 [Paragraph [0:1-4]]], \
              Row [RowHeader 2x1 [Paragraph [0:4-7]], Cell [Paragraph [0:7-10]]], \
              Row [Cell [Paragraph [0:10-13]]]]"]
        );
    }

    #[test]
    fn a_table_in_a_cell_stands_in_that_cell() {
        let inner = json!({
            "table": {"tableId": "n-r1", "parentTableId": "t", "columnCount": 1},
            "clipGroup": {"id": "clip-t-r0-c1"},
        });
        let pages = vec![vec![
            in_cell(text("p", 0, 1..4, ""), 0, 0, json!({})),
            in_cell(text("p", 1, 4..7, ""), 0, 0, inner),
            in_cell(text("p", 2, 7..10, ""), 0, 1, json!({})),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            ["Table [Row [Cell [Paragraph [0:1-4]], \
              Cell [Table [Row [Cell [Paragraph [0:4-7]]]], Paragraph [0:7-10]]]]"]
        );
    }

    /// A picture or a rectangle in a cell of a table with a header row and two columns.
    fn shown(kind: &str, name: &str, cell: Value) -> Value {
        let mut shown = json!({
            "kind": kind, "relId": inline_picture("image/png", &png_pixel()),
            "x": 1, "y": 1, "w": 5, "h": 5, "fill": "#000000", "blockKey": name, "altText": name,
            "table": {
                "tableId": "t", "rowStart": 0, "rowEnd": 2, "rowCount": 2, "columnCount": 2,
                "headerRowCount": 1,
            },
            "cell": {"rowSpan": 1, "colSpan": 1},
        });
        for (key, value) in cell.as_object().unwrap() {
            shown["cell"][key] = value.clone();
        }
        shown
    }

    /// The roles, spans and texts of what `pages` hold.
    fn told<const N: usize>(pages: [Vec<Value>; N]) -> Vec<String> {
        fn outline(structure: &Structure, ElementId(id): ElementId) -> String {
            let element = &structure.elements[id as usize];
            let kids = element.kids.iter().filter_map(|kid| match kid {
                Kid::Element(kid) => Some(outline(structure, *kid)),
                _ => None,
            });
            let kids: Vec<_> = kids.collect();
            let mut text = format!("{:?}", element.role);
            if [element.row_span, element.col_span] != [1, 1] {
                text += &format!(" {}x{}", element.row_span, element.col_span);
            }
            text.extend(element.alt.iter().map(|alt| format!(" {alt}")));
            if !kids.is_empty() {
                text += &format!(" [{}]", kids.join(", "));
            }
            text
        }
        let mut resources = Resources::new(None, None, None);
        for (index, primitives) in pages.into_iter().enumerate() {
            let page = display_page(primitives);
            let (fonts, chains) = Default::default();
            let page = paint_page(&page, index as u32, &fonts, &chains, &mut resources).unwrap();
            resources.document.pages.push(page);
        }
        let structure = resources.tree.take().unwrap().finish(&[]);
        let kids = structure.kids.iter().map(|&id| outline(&structure, id));
        kids.collect()
    }

    #[test]
    fn a_header_row_painted_again_is_read_once_and_a_border_shows_its_cell() {
        let head = json!({"row": 0, "col": 0, "colSpan": 2, "isHeader": true});
        let mut again = head.clone();
        again["repeatedHeader"] = json!(true);
        let mut nested = shown("image", "unit", json!({"row": 0, "col": 0}));
        nested["table"]["tableId"] = json!("n");
        nested["table"]["parentTableId"] = json!("t");
        nested["table"]["columnCount"] = json!(1);
        nested["table"]["headerRowCount"] = Value::Null;
        nested["clipGroup"] = json!({"id": "clip-t-r0-c0"});
        let first = || vec![shown("image", "head", head.clone()), nested.clone()];
        let row = |row: u64| {
            vec![
                shown("image", "cell", json!({"row": row, "col": 0})),
                shown("rect", "", json!({"row": row, "col": 1})),
            ]
        };
        let later = |number: u64| {
            let head = vec![shown("image", "head", again.clone()), nested.clone()];
            [head, row(number)].concat()
        };
        let unit = "Table [Row [Cell [Figure unit]]]";
        let header = &format!("Row [ColumnHeader 1x2 [Figure head, {unit}]]");
        let body = "Row [Cell [Figure cell], Cell]";
        let table = |rows: &[&str]| vec![format!("Table [{}]", rows.join(", "))];
        assert_eq!(told([first(), later(1)]), table(&[header, body]));
        assert_eq!(told([[first(), later(1)].concat()]), table(&[header, body]));
        assert_eq!(told([later(1), later(2)]), table(&[header, body, body]));

        let only = |number: u64| [vec![nested.clone()], row(number)].concat();
        let header = &format!("Row [ColumnHeader [{unit}], Cell]");
        assert_eq!(told([only(1), only(2)]), table(&[header, body, body]));

        let holds = |number: u64| {
            let mut inner = nested.clone();
            inner["table"]["tableId"] = json!(format!("n{number}"));
            inner["clipGroup"]["id"] = json!(format!("clip-t-r{number}-c0"));
            vec![shown("image", "head", again.clone()), inner]
        };
        let header = "Row [ColumnHeader 1x2 [Figure head]]";
        let body = &format!("Row [Cell [{unit}], Cell]");
        assert_eq!(told([holds(1), holds(2)]), table(&[header, body, body]));

        let body = "Row [Cell [Figure cell], Cell]";
        let plain = |head: &Value| [vec![shown("image", "head", head.clone())], row(1)].concat();
        let head = json!({"row": 0, "col": 0, "colSpan": 2});
        assert_eq!(told([plain(&head)]), table(&[header, body]));
    }

    #[test]
    fn the_rest_of_a_merged_cell_stands_in_the_first_row_the_file_shows() {
        let rest = json!({"row": 4, "col": 0, "rowSpan": 3, "continuation": true});
        let cell = |row: u64| shown("image", "cell", json!({"row": row, "col": 1}));
        assert_eq!(
            told([vec![shown("image", "rest", rest.clone()), cell(5), cell(6)]]),
            ["Table [Row [Cell 2x1 [Figure rest], Cell [Figure cell]], \
              Row [Cell [Figure cell]]]"]
        );
        let taken = shown("image", "other", json!({"row": 5, "col": 0}));
        assert_eq!(
            told([vec![shown("image", "rest", rest), taken, cell(5)]]),
            ["Table [Row [Cell 2x1 [Figure rest], Cell], \
              Row [Cell [Figure other], Cell [Figure cell]]]"]
        );
    }

    #[test]
    fn the_parts_of_a_link_are_one_element_with_all_its_places() {
        let to = |mut piece: Piece, to: LinkTo, at: LinkAt| {
            piece.link = Some(LinkPart { to, at });
            piece
        };
        let site = || LinkTo::Uri("https://example.com/".into());
        let pages = vec![vec![
            text("a", 0, 0..3, "en"),
            to(text("a", 1, 3..6, "en"), site(), LinkAt::Op(6)),
            to(text("a", 2, 7..10, "de"), site(), LinkAt::Op(10)),
            to(
                text("a", 3, 11..14, "en"),
                LinkTo::Bookmark(1),
                LinkAt::Later(0),
            ),
            to(
                text("a", 4, 14..17, "en"),
                LinkTo::Bookmark(2),
                LinkAt::Later(1),
            ),
            to(
                figure("b", 5, 17..20, Some("A cat")),
                site(),
                LinkAt::Op(20),
            ),
        ]];
        assert_eq!(
            read(pages, &Navigation::default()),
            [
                "Paragraph en [0:0-3, Link [0:3-6, Span de [0:7-10], at 0:6, at 0:10], \
                 Link [0:11-14, at 0:90], Span [0:14-17]]",
                "Paragraph [Link [Figure A cat [0:17-20], at 0:20]]"
            ]
        );
    }

    #[test]
    fn a_paragraph_that_a_picture_begins_holds_it_and_takes_the_language_of_its_text() {
        let mut navigation = Navigation::default();
        navigation.paragraph("a");
        navigation.paragraph("b");
        navigation.paragraph("b:part7");
        let pages = vec![vec![
            figure("a:part0", 0, 1..4, Some("A cat")),
            text("a:part1", 1, 4..7, "en"),
            text("a", 2, 7..10, "de"),
            figure("b", 3, 10..13, Some("A dog")),
            text("b:part7", 4, 13..16, "en"),
        ]];
        assert_eq!(
            read(pages, &navigation),
            [
                "Paragraph en [Figure A cat [0:1-4], 0:4-7, Span de [0:7-10]]",
                "Paragraph [Figure A dog [0:10-13]]",
                "Paragraph en [0:13-16]"
            ]
        );
    }

    #[test]
    fn a_shape_filled_with_a_picture_is_one_and_what_paints_nothing_is_no_piece() {
        let mut picture = shape(5, 5);
        picture["decorative"] = json!(true);
        picture["fillPaint"] = json!({
            "kind": "picture", "pictureSrc": inline_picture("image/png", &png_pixel()),
        });
        let nothing = json!({
            "kind": "text", "text": "", "font": "12px Any", "width": 0, "x": 1, "baselineY": 9,
            "color": "#000000", "blockKey": "empty",
        });
        let mut resources = Resources::new(None, None, None);
        let (fonts, chains) = Default::default();
        let page = display_page(vec![nothing, picture]);
        paint_page(&page, 0, &fonts, &chains, &mut resources).unwrap();
        let missing = resources.warnings.iter();
        let missing =
            missing.filter(|warning| warning.kind == super::super::PdfWarningKind::AltTextMissing);
        assert_eq!(missing.count(), 1);
        let structure = resources.tree.take().unwrap().finish(&[]);
        let roles: Vec<_> = structure
            .elements
            .iter()
            .map(|element| element.role)
            .collect();
        assert_eq!(roles, [Role::Figure]);
    }

    #[test]
    fn a_picture_stands_in_its_paragraph_and_is_named_when_nothing_describes_it() {
        let pieces = || {
            vec![
                text("a", 0, 1..4, ""),
                figure("a", 1, 4..7, Some("A cat")),
                figure("b", 2, 7..10, None),
            ]
        };
        assert_eq!(
            read(vec![pieces()], &Navigation::default()),
            ["Paragraph [0:1-4, Figure A cat [0:4-7]]", "Figure [0:7-10]"]
        );
        let between = Between::default();
        assert_eq!(
            Tree::default().page(0, pieces(), &Navigation::default(), &between),
            1
        );
    }
}
