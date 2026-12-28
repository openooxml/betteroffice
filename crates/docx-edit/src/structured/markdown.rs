//! Markdown rendering of structured content. The rendering keeps story boundaries, heading,
//! list and table semantics and markup-view revisions; it never evaluates fields, fetches
//! relationships or claims to preserve Word layout. Tables Markdown cannot express are rendered
//! as HTML, whose text is entity-escaped rather than Markdown-escaped. Every document string is
//! inert: no line break survives, so none can open a block, and only http, https, mailto and
//! internal-anchor links are linked, judged after the decoding a consumer applies.

use std::borrow::Cow;
use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;

use ooxml_text::math::{math_delimiter, math_neighbours};

use super::{
    Block, BlockKind, BreakType, CachedResult, Diagnostic, DiagnosticCode, DocxLayoutMap,
    DocxSnapshotLayoutMap, DocxStructuredContent, ExportFailure, ExportPage, Exported,
    FormattingMark, FragmentSlice, HeadingInfo, Inline, InlineKind, Link, ListInfo, MarkdownAnchor,
    MarkdownContent, MarkdownOptions, NoteKind, PageFragment, PageMarkdownOptions, Revision,
    RevisionKind, Severity, StoryKind, TableData, TableRow, TextBoxes, VerticalMerge, byte_limit,
    export_fingerprint, invalid_options, span_savings,
};

/// Renders `content` within the byte limit, stopping between blocks or table rows.
/// Rendering a structure prints hidden text; `export_docx_markdown` leaves it out.
pub fn render_docx_markdown(
    content: &DocxStructuredContent,
    options: &MarkdownOptions,
) -> Result<MarkdownContent, ExportFailure> {
    render(content, options, HashMap::new(), false, None)
}

/// The page map of a paged export, as Markdown page markers read it.
#[derive(Clone, Copy, Debug)]
pub struct PageAnnotations<'a> {
    pub export_fingerprint: &'a str,
    pub pages: &'a [ExportPage],
    pub fragments: &'a [PageFragment],
}

impl<'a> From<&'a DocxLayoutMap> for PageAnnotations<'a> {
    fn from(map: &'a DocxLayoutMap) -> Self {
        Self {
            export_fingerprint: &map.export_fingerprint,
            pages: &map.pages,
            fragments: &map.fragments,
        }
    }
}

impl<'a> From<&'a DocxSnapshotLayoutMap> for PageAnnotations<'a> {
    fn from(map: &'a DocxSnapshotLayoutMap) -> Self {
        Self {
            export_fingerprint: &map.export_fingerprint,
            pages: &map.pages,
            fragments: &map.fragments,
        }
    }
}

/// Renders the content of a paged export as Markdown. With `page_markers`, each block marker is
/// followed by `<!-- docx-pages: N=label ... -->`, the physical page indexes and displayed
/// labels of every page showing the block, labels percent-encoded; no page break is inserted
/// into the text. The map must belong to `content`. Page comments stay without block markers.
/// Rendering a structure prints hidden text; `export_docx_markdown` leaves it out.
pub fn render_docx_markdown_with_pages(
    content: &DocxStructuredContent,
    pages: PageAnnotations<'_>,
    options: &PageMarkdownOptions,
) -> Result<MarkdownContent, ExportFailure> {
    if export_fingerprint(content) != pages.export_fingerprint {
        return Err(invalid_options(
            "The page map was not captured with this structured content.",
        ));
    }
    let mut annotations = HashMap::new();
    if options.page_markers == Some(true) {
        let labels: HashMap<u32, &str> = pages
            .pages
            .iter()
            .map(|page| (page.page_index, page.displayed_label.as_str()))
            .collect();
        let mut shown: HashMap<&str, BTreeSet<u32>> = HashMap::new();
        for fragment in pages.fragments {
            if matches!(
                fragment.slice,
                FragmentSlice::Block | FragmentSlice::Table { .. }
            ) {
                shown
                    .entry(fragment.node_id.as_str())
                    .or_default()
                    .insert(fragment.page_index);
            }
        }
        for (node, indexes) in shown {
            let mut marker = String::from("<!-- docx-pages:");
            for index in indexes {
                let _ = write!(
                    marker,
                    " {index}={}",
                    page_label(labels.get(&index).copied().unwrap_or_default())
                );
            }
            marker.push_str(" -->");
            annotations.insert(node.to_owned(), marker);
        }
    }
    let options = MarkdownOptions {
        max_bytes: options.max_bytes,
        block_markers: options.block_markers,
    };
    render(content, &options, annotations, false, None)
}

/// A displayed page label with everything but ASCII letters and digits percent-encoded.
fn page_label(label: &str) -> String {
    let mut output = String::with_capacity(label.len());
    for byte in label.bytes() {
        if byte.is_ascii_alphanumeric() {
            output.push(byte as char);
        } else {
            let _ = write!(output, "%{byte:02X}");
        }
    }
    output
}

pub(super) fn render(
    content: &DocxStructuredContent,
    options: &MarkdownOptions,
    pages: HashMap<String, String>,
    omit_hidden: bool,
    export: Option<&Exported>,
) -> Result<MarkdownContent, ExportFailure> {
    let max_bytes = byte_limit(options.max_bytes)?;
    let mut renderer = Renderer {
        output: String::new(),
        anchors: Vec::new(),
        lossy: BTreeSet::new(),
        block_lossy: Vec::new(),
        charged: 0,
        trimming: false,
        max_bytes,
        truncated: false,
        in_list: false,
        list_levels: 0,
        depth: 0,
        columns: [0; 10],
        omit_markers: options.block_markers == Some(false),
        open_list: OpenList::default(),
        paragraph_math: None,
        quoting: false,
        export,
        omit_hidden,
        pages,
    };
    let boxes = export.map(|export| &export.boxes);
    let hidden_notes = omit_hidden.then(|| hidden_notes(content, boxes));
    'stories: for story in &content.stories {
        let note = match (story.kind, story.note_id.as_deref()) {
            (StoryKind::Footnote, Some(id)) => Some(("fn", id)),
            (StoryKind::Endnote, Some(id)) => Some(("en", id)),
            _ => None,
        };
        if let Some(hidden) = &hidden_notes
            && note.is_some_and(|key| hidden.contains(&key))
        {
            renderer.lossy(HIDDEN);
            continue;
        }
        let kind = match story.kind {
            StoryKind::Body => "body",
            StoryKind::Header => "header",
            StoryKind::Footer => "footer",
            StoryKind::Footnote => "footnote",
            StoryKind::Endnote => "endnote",
            StoryKind::Comment => "comment",
        };
        let header = format!(
            "<!-- docx-story: {} {kind} -->\n\n",
            comment_text(&story.story)
        );
        if !renderer.push(&header) {
            break;
        }
        renderer.open_list = OpenList::default();
        let label = note.map(|(prefix, id)| format!("[^{prefix}-{}]: ", label_text(id)));
        for (index, block) in story.blocks.iter().enumerate() {
            let prefix = if index == 0 { label.as_deref() } else { None };
            if !renderer.block(block, prefix) {
                break 'stories;
            }
        }
        renderer.end_list();
    }
    let mut diagnostics = content.diagnostics.clone();
    for (code, message) in &renderer.lossy {
        diagnostics.push(Diagnostic {
            code: *code,
            severity: Severity::Info,
            anchor: None,
            message: (*message).to_owned(),
        });
    }
    if renderer.truncated {
        diagnostics.push(Diagnostic {
            code: DiagnosticCode::Truncated,
            severity: Severity::Warning,
            anchor: None,
            message:
                "The Markdown stopped at its byte limit; content after this point is not included."
                    .to_owned(),
        });
    }
    let markdown = renderer.output.trim_end().to_owned() + "\n";
    Ok(MarkdownContent {
        markdown: if renderer.output.is_empty() {
            String::new()
        } else {
            markdown
        },
        anchors: renderer.anchors,
        diagnostics,
        truncated: content.truncated || renderer.truncated,
    })
}

const UNLINKED: &str =
    "Link targets other than http, https, mailto and internal anchors are not linked.";
const HIDDEN: &str = "Hidden text is left out.";
pub(super) const HIDDEN_VISIBLE: &str = "Hidden text is rendered as visible text.";
const UNKNOWN_SYMBOLS: &str =
    "Symbol characters without a known Unicode character are written as stored.";

/// The list a Markdown reader still has open, followed where no block marker ends it.
#[derive(Default)]
struct OpenList {
    open: bool,
    /// Whether only empty paragraphs stand between the last item and the next.
    split: bool,
    /// Whether the bullets are `*`, which keeps a list apart from the one above it.
    star: bool,
    /// The last number at each depth, its delimiter in the document and the one written.
    numbers: [Option<(u32, char, char)>; 10],
    /// The depth of the item whose text the next line would continue.
    text: Option<usize>,
    /// Whether the last item at the first level follows the label of a note.
    label: bool,
    /// The depth at which the next item would join a list on the line of the last item.
    joins: Option<usize>,
}

impl OpenList {
    /// A comment at the indent of `depth` ends the lists from there on.
    fn close(&mut self, depth: usize) {
        self.open &= depth > 0;
        self.numbers[depth..].fill(None);
        self.text = None;
    }

    /// The item just added follows the label of a note. Markdown without notes reads the label as
    /// text the next item would continue; with notes, a nested item would join the same list.
    fn labelled(&mut self) {
        self.label = true;
        self.joins = Some(1);
        self.numbers[1] = self.numbers[0];
    }

    /// The marker that keeps an item out of the list above it, and whether it needs a blank line
    /// first: Markdown reads an empty item, or a number other than 1, as text of its parent.
    fn item(&mut self, depth: usize, marker: String, text: &str) -> (String, bool) {
        if !self.open {
            *self = Self::default();
        }
        self.star ^= std::mem::take(&mut self.split);
        self.open = true;
        let bare = text.trim().is_empty() && !marker.trim_end().contains(' ');
        let empty = bare && !marker.trim_end_matches(' ').contains(' ');
        let interrupts = !bare && (marker.starts_with('-') || matches!(&*marker, "1." | "1)"));
        let nested = self.text.is_some_and(|parent| depth > parent);
        let labelled = depth == 0 && std::mem::take(&mut self.label);
        let joins = self.joins.take() == Some(depth);
        self.text = (!empty).then_some(depth);
        let blank_line = labelled || (nested && !interrupts);
        // Markdown reads a literal marker such as `- 1.` as a list in the item.
        let literal = marker.strip_prefix("- ").unwrap_or_default();
        let literal = literal.split_whitespace().next().map(str::to_owned);
        let marker = self.sign(depth, marker, joins);
        if let Some(literal) = literal.filter(|literal| is_ordered_marker(literal)) {
            self.sign(depth + 1, literal, false);
            self.joins = Some(depth + 1);
        }
        (marker, blank_line)
    }

    fn sign(&mut self, depth: usize, marker: String, joins: bool) -> String {
        self.numbers[depth + 1..].fill(None);
        let previous = self.numbers[depth].take();
        if let Some(rest) = marker.strip_prefix('-') {
            self.star ^= joins && previous.is_none();
            return format!("{}{rest}", if self.star { '*' } else { '-' });
        }
        let (digits, delimiter) = marker.split_at(marker.len() - 1);
        let Ok(number) = digits.parse::<u32>() else {
            return marker;
        };
        let authored = if delimiter == ")" { ')' } else { '.' };
        let written = match previous {
            Some((last, _, '.')) if joins || last + 1 != number => ')',
            Some((last, _, _)) if joins || last + 1 != number => '.',
            Some((_, original, written)) if original == authored => written,
            _ => authored,
        };
        self.numbers[depth] = Some((number, authored, written));
        format!("{digits}{written}")
    }
}

#[derive(Default)]
struct Renderer<'a> {
    output: String,
    anchors: Vec<MarkdownAnchor>,
    lossy: BTreeSet<(DiagnosticCode, &'static str)>,
    /// The notes in `lossy` the block being rendered added.
    block_lossy: Vec<(DiagnosticCode, &'static str)>,
    /// The fewest bytes the block being rendered adds, as [`Renderer::charge`] counts them.
    charged: usize,
    /// Whitespace charged now may lead a heading or list item's text, which trims it.
    trimming: bool,
    max_bytes: usize,
    truncated: bool,
    in_list: bool,
    /// The levels in the document of the item being written and of those it nests under.
    list_levels: u16,
    depth: usize,
    /// The column at which an item of each depth starts.
    columns: [usize; 10],
    omit_markers: bool,
    open_list: OpenList,
    paragraph_math: Option<bool>,
    quoting: bool,
    export: Option<&'a Exported>,
    omit_hidden: bool,
    /// Page markers by block id.
    pages: HashMap<String, String>,
}

/// Whether a consumer can read `ch` as ending a line.
fn line_break(ch: char) -> bool {
    matches!(ch, '\r' | '\n' | '\u{2028}' | '\u{2029}')
}

/// Text safe inside an HTML comment.
fn comment_text(text: &str) -> String {
    let mut output = html_text(text);
    while output.contains("--") {
        output = output.replace("--", "- -");
    }
    output
}

/// Text safe inside a footnote label.
fn label_text(text: &str) -> String {
    text.chars()
        .map(|ch| if ch.is_alphanumeric() { ch } else { '-' })
        .collect()
}

/// Escapes Markdown and HTML syntax in document text, including a trailing `!` that a
/// following link would turn into an image.
fn escape(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut chars = text.chars().peekable();
    while let Some(ch) = chars.next() {
        let entity = ch == '&'
            && chars
                .peek()
                .is_some_and(|next| next.is_ascii_alphanumeric() || *next == '#');
        if line_break(ch) {
            output.push(' ');
            continue;
        }
        if matches!(
            ch,
            '\\' | '`' | '*' | '_' | '[' | ']' | '<' | '>' | '|' | '~'
        ) || entity
        {
            output.push('\\');
        }
        output.push(ch);
    }
    if output.ends_with('!') {
        output.insert(output.len() - 1, '\\');
    }
    output
}

/// Escapes text for a double-quoted Markdown link title.
fn title_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '\\' | '"' | '<' | '>' | '&' => {
                output.push('\\');
                output.push(ch);
            }
            ch if line_break(ch) => output.push(' '),
            ch => output.push(ch),
        }
    }
    output
}

/// Escapes document text for HTML element content.
fn html_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            ch if line_break(ch) => output.push(' '),
            ch => output.push(ch),
        }
    }
    output
}

/// Document text as Markdown or as HTML element content.
fn encoded(text: &str, html: bool) -> String {
    if html { html_text(text) } else { escape(text) }
}

/// Escapes text for an HTML attribute value.
fn attribute(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => output.push_str("&amp;"),
            '"' => output.push_str("&quot;"),
            '\'' => output.push_str("&#39;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            ch if line_break(ch) => output.push(' '),
            ch => output.push(ch),
        }
    }
    output
}

/// `href` as a link destination, `&` still unescaped, when what a consumer resolves it to is an
/// http, https or mailto URL or an internal anchor.
fn link_target(href: &str) -> Option<String> {
    let effective = effective_destination(href)?.to_ascii_lowercase();
    let allowed = effective.starts_with('#')
        || ["http:", "https:", "mailto:"]
            .iter()
            .any(|scheme| effective.starts_with(scheme));
    allowed.then(|| destination(href))
}

/// What a consumer reads the scheme of `href` from: ASCII whitespace and control characters
/// removed, HTML entities decoded (named, decimal and hex, with or without the semicolon) and
/// percent escapes decoded, until nothing changes. `None` when that does not settle.
fn effective_destination(href: &str) -> Option<String> {
    let mut current = href.to_owned();
    for _ in 0..8 {
        let stripped: String = current
            .chars()
            .filter(|ch| !ch.is_ascii_whitespace() && !ch.is_control())
            .collect();
        let next = percent_decoded(&entities_decoded(&stripped));
        if next == current {
            return Some(next);
        }
        current = next;
    }
    None
}

fn entities_decoded(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(at) = rest.find('&') {
        output.push_str(&rest[..at]);
        rest = &rest[at..];
        match entity(rest) {
            Some((ch, len)) => {
                output.push(ch);
                rest = &rest[len..];
            }
            None => {
                output.push('&');
                rest = &rest[1..];
            }
        }
    }
    output.push_str(rest);
    output
}

/// The character the entity reference opening `text` stands for, and the reference's length.
fn entity(text: &str) -> Option<(char, usize)> {
    let semicolon = |len: usize| len + usize::from(text[len..].starts_with(';'));
    if let Some(numeric) = text.strip_prefix("&#") {
        let (radix, start) = match numeric.strip_prefix(['x', 'X']) {
            Some(_) => (16, 3),
            None => (10, 2),
        };
        let digits = text[start..]
            .chars()
            .take_while(|ch| ch.is_digit(radix))
            .count();
        if digits == 0 {
            return None;
        }
        let ch = u32::from_str_radix(&text[start..start + digits], radix)
            .ok()
            .and_then(char::from_u32)
            .unwrap_or('\u{FFFD}');
        return Some((ch, semicolon(start + digits)));
    }
    let name = text[1..]
        .chars()
        .take_while(char::is_ascii_alphanumeric)
        .take(LONGEST_ENTITY_NAME)
        .count();
    (1..=name).rev().find_map(|end| {
        named_entity(&text[1..=end].to_ascii_lowercase()).map(|ch| (ch, semicolon(1 + end)))
    })
}

/// The length of the longest name `named_entity` knows, which bounds the prefixes tried.
const LONGEST_ENTITY_NAME: usize = 7;

fn named_entity(name: &str) -> Option<char> {
    Some(match name {
        "colon" => ':',
        "tab" => '\t',
        "newline" => '\n',
        "nbsp" => '\u{A0}',
        "amp" => '&',
        "lt" => '<',
        "gt" => '>',
        "quot" => '"',
        "apos" => '\'',
        "lpar" => '(',
        "rpar" => ')',
        "sol" => '/',
        "bsol" => '\\',
        "num" => '#',
        "percnt" => '%',
        "period" => '.',
        "plus" => '+',
        "hyphen" | "dash" => '-',
        "excl" => '!',
        "commat" => '@',
        "semi" => ';',
        "equals" => '=',
        "quest" => '?',
        "comma" => ',',
        "lowbar" => '_',
        "ast" => '*',
        "dollar" => '$',
        "grave" => '`',
        "verbar" | "vert" => '|',
        "lsqb" | "lbrack" => '[',
        "rsqb" | "rbrack" => ']',
        "lcub" | "lbrace" => '{',
        "rcub" | "rbrace" => '}',
        "hat" => '^',
        _ => return None,
    })
}

fn percent_decoded(text: &str) -> String {
    let bytes = text.as_bytes();
    let hex = |byte: u8| (byte as char).to_digit(16);
    let mut output = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        let escape = (bytes[index] == b'%')
            .then(|| Some(hex(*bytes.get(index + 1)?)? * 16 + hex(*bytes.get(index + 2)?)?))
            .flatten();
        match escape {
            Some(value) => {
                output.push(value as u8);
                index += 3;
            }
            None => {
                output.push(bytes[index]);
                index += 1;
            }
        }
    }
    String::from_utf8_lossy(&output).into_owned()
}

/// Escapes the pipes a Markdown table cell would otherwise split at.
fn escape_pipes(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut backslashes = 0usize;
    for ch in text.chars() {
        if ch == '|' && backslashes % 2 == 0 {
            output.push('\\');
        }
        backslashes = if ch == '\\' { backslashes + 1 } else { 0 };
        output.push(ch);
    }
    output
}

/// Percent-encodes what would end a link destination early. `&` is left for the caller to
/// write as `&amp;`, so no entity decoding can change the destination.
fn destination(href: &str) -> String {
    let mut output = String::with_capacity(href.len());
    for ch in href.chars() {
        match ch {
            '(' => output.push_str("%28"),
            ')' => output.push_str("%29"),
            '<' => output.push_str("%3C"),
            '>' => output.push_str("%3E"),
            '\\' => output.push_str("%5C"),
            '|' => output.push_str("%7C"),
            ch if ch.is_control() || ch.is_whitespace() => {
                let mut buffer = [0u8; 4];
                for byte in ch.encode_utf8(&mut buffer).bytes() {
                    let _ = write!(output, "%{byte:02X}");
                }
            }
            ch => output.push(ch),
        }
    }
    output
}

/// Escapes what would open a block construct at the start of a line.
fn line_start(text: String) -> String {
    let digits = text.chars().take_while(char::is_ascii_digit).count();
    if digits > 0
        && digits <= 9
        && text[digits..].starts_with(['.', ')'])
        && text[digits + 1..].starts_with([' ', '\t'])
    {
        return format!("{}\\{}", &text[..digits], &text[digits..]);
    }
    if text.starts_with(['-', '+', '=', '#']) || text.starts_with("    ") {
        return format!("\\{text}");
    }
    text
}

/// `text` with every line after a hard line break escaped as [`line_start`] escapes the first.
fn lines(text: &str) -> String {
    text.split("\\\n")
        .map(|line| line_start(line.to_owned()))
        .collect::<Vec<_>>()
        .join("\\\n")
}

fn is_ordered_marker(marker: &str) -> bool {
    let digits = marker.chars().take_while(char::is_ascii_digit).count();
    (1..=9).contains(&digits) && digits + 1 == marker.len() && marker.ends_with(['.', ')'])
}

fn revision_attributes(revision: &Revision) -> String {
    let mut attributes = String::new();
    match revision.kind {
        RevisionKind::MoveFrom => attributes.push_str(" data-move=\"from\""),
        RevisionKind::MoveTo => attributes.push_str(" data-move=\"to\""),
        RevisionKind::Insertion | RevisionKind::Deletion => {}
    }
    if let Some(author) = &revision.author {
        let _ = write!(attributes, " data-author=\"{}\"", attribute(author));
    }
    if let Some(date) = &revision.date {
        let _ = write!(attributes, " data-date=\"{}\"", attribute(date));
    }
    attributes
}

fn revision_tag(revision: &Revision) -> &'static str {
    match revision.kind {
        RevisionKind::Insertion | RevisionKind::MoveTo => "ins",
        RevisionKind::Deletion | RevisionKind::MoveFrom => "del",
    }
}

/// A page or column break inside a paragraph, which Markdown cannot show.
fn break_comment(break_type: BreakType) -> String {
    match break_type {
        BreakType::Column => "<!-- docx-break: column -->".to_owned(),
        _ => "<!-- docx-break: page -->".to_owned(),
    }
}

fn heading_level(heading: &HeadingInfo) -> usize {
    usize::from(heading.outline_level.min(5)) + 1
}

/// The blocks a paragraph's fields return as block results, which render after it.
fn result_blocks(inlines: &[Inline]) -> Vec<&Block> {
    let mut blocks = Vec::new();
    for inline in inlines {
        match &inline.content {
            InlineKind::Field {
                cached_result: CachedResult::Blocks { blocks: result },
                ..
            } => blocks.extend(result),
            InlineKind::Field {
                cached_result: CachedResult::Inline { inlines },
                ..
            }
            | InlineKind::ContentControl { inlines, .. } => blocks.extend(result_blocks(inlines)),
            _ => {}
        }
    }
    blocks
}

fn paragraph_of(block: &Block) -> Option<&[Inline]> {
    match &block.content {
        BlockKind::Paragraph { paragraph }
        | BlockKind::Heading { paragraph, .. }
        | BlockKind::ListItem { paragraph, .. } => Some(&paragraph.inlines),
        _ => None,
    }
}

fn breaks_only(inlines: &[Inline]) -> bool {
    !inlines.is_empty()
        && inlines
            .iter()
            .all(|inline| matches!(inline.content, InlineKind::Break { .. }))
}

/// The link around `inline`, unless everything in it carries that link itself: links do not nest.
fn outer_link(inline: &Inline) -> Option<&Link> {
    let link = inline.link.as_ref()?;
    (!repeats_link(&inline.content, link)).then_some(link)
}

fn repeats_link(content: &InlineKind, link: &Link) -> bool {
    match content {
        InlineKind::Field {
            cached_result: CachedResult::Inline { inlines },
            ..
        }
        | InlineKind::ContentControl { inlines, .. } => {
            inlines.iter().all(|inline| match &inline.link {
                Some(own) => own == link,
                None => repeats_link(&inline.content, link),
            })
        }
        _ => false,
    }
}

/// Whether a quote writes `inline`. The label of a shape is often its automatic name.
pub(super) fn quotable(inline: &Inline) -> bool {
    match &inline.content {
        InlineKind::Unsupported {
            element, alt_text, ..
        } => alt_text.is_some() && !element.starts_with("wps:"),
        InlineKind::Equation { latex, text, .. } => {
            latex.as_deref().is_some_and(|latex| !latex.is_empty()) || !text.trim().is_empty()
        }
        InlineKind::Break { break_type } => *break_type == BreakType::Line,
        _ => true,
    }
}

/// None for inlines that would produce no text even without a hidden mark.
pub(super) fn inline_visible(inline: &Inline) -> Option<bool> {
    match &inline.content {
        InlineKind::Field {
            cached_result: CachedResult::Inline { inlines },
            ..
        }
        | InlineKind::ContentControl { inlines, .. } => visibility(inlines),
        InlineKind::Field { .. } | InlineKind::CommentReference { .. } => None,
        InlineKind::Text { text, display_text }
            if display_text.as_deref().unwrap_or(text).is_empty() =>
        {
            None
        }
        _ => Some(
            !inline
                .marks
                .as_ref()
                .is_some_and(|marks| marks.contains(&FormattingMark::Hidden)),
        ),
    }
}

fn visibility(inlines: &[Inline]) -> Option<bool> {
    let mut result = None;
    for visible in inlines.iter().filter_map(inline_visible) {
        if visible {
            return Some(true);
        }
        result = Some(false);
    }
    result
}

fn note_prefix(kind: NoteKind) -> &'static str {
    match kind {
        NoteKind::Footnote => "fn",
        NoteKind::Endnote => "en",
    }
}

type NoteKey<'a> = (&'static str, &'a str);

fn hidden_notes<'a>(
    content: &'a DocxStructuredContent,
    boxes: Option<&'a TextBoxes>,
) -> HashSet<NoteKey<'a>> {
    fn scan_blocks<'a>(
        blocks: &'a [Block],
        boxes: Option<&'a TextBoxes>,
        visit: &mut impl FnMut(NoteKey<'a>, bool),
    ) {
        for block in blocks {
            match &block.content {
                BlockKind::Table { table } => {
                    for cell in table.rows.iter().flat_map(|row| &row.cells) {
                        scan_blocks(&cell.blocks, boxes, visit);
                    }
                }
                BlockKind::ContentControl { blocks, .. } => scan_blocks(blocks, boxes, visit),
                BlockKind::Paragraph { paragraph }
                | BlockKind::Heading { paragraph, .. }
                | BlockKind::ListItem { paragraph, .. } => {
                    scan_inlines(&paragraph.inlines, boxes, visit);
                    if let Some(stories) = boxes.and_then(|boxes| boxes.get(&block.id)) {
                        for story in stories {
                            scan_blocks(story, boxes, visit);
                        }
                    }
                }
                _ => {}
            }
        }
    }

    fn scan_inlines<'a>(
        inlines: &'a [Inline],
        boxes: Option<&'a TextBoxes>,
        visit: &mut impl FnMut(NoteKey<'a>, bool),
    ) {
        for inline in inlines {
            match &inline.content {
                InlineKind::NoteReference {
                    note_kind, note_id, ..
                } => {
                    let key = (note_prefix(*note_kind), note_id.as_str());
                    visit(key, inline_visible(inline) == Some(true));
                }
                InlineKind::Field {
                    cached_result: CachedResult::Blocks { blocks },
                    ..
                } => scan_blocks(blocks, boxes, visit),
                InlineKind::Field {
                    cached_result: CachedResult::Inline { inlines },
                    ..
                }
                | InlineKind::ContentControl { inlines, .. } => scan_inlines(inlines, boxes, visit),
                _ => {}
            }
        }
    }

    let mut hidden = HashSet::new();
    if !content
        .stories
        .iter()
        .any(|story| matches!(story.kind, StoryKind::Footnote | StoryKind::Endnote))
    {
        return hidden;
    }
    for story in &content.stories {
        scan_blocks(&story.blocks, boxes, &mut |key, visible| {
            if !visible {
                hidden.insert(key);
            }
        });
    }
    for story in &content.stories {
        if hidden.is_empty() {
            break;
        }
        scan_blocks(&story.blocks, boxes, &mut |key, visible| {
            if visible {
                hidden.remove(&key);
            }
        });
    }
    hidden
}

fn has_math(inlines: &[Inline]) -> bool {
    inlines.iter().any(|inline| match &inline.content {
        InlineKind::Equation {
            latex: Some(source),
            display,
            ..
        } => math_delimiter(source, *display).is_some(),
        InlineKind::Field {
            cached_result: CachedResult::Inline { inlines },
            ..
        }
        | InlineKind::ContentControl { inlines, .. } => has_math(inlines),
        _ => false,
    })
}

impl<'a> Renderer<'a> {
    fn literal(&self, text: String, html: bool) -> String {
        if self.paragraph_math == Some(true) && text.contains('$') {
            text.replace('$', if html { "&#36;" } else { r"\$" })
        } else {
            text
        }
    }

    fn equation(&mut self, source: &str, text: &str, display: bool, html: bool) -> String {
        let Some(delimiter) = math_delimiter(source, display) else {
            return self.unsupported(super::equation_element(display), Some(text), html);
        };
        if !self.charge(source) {
            return String::new();
        }
        let end = if source.ends_with('$') { "{}" } else { "" };
        if html {
            format!("{delimiter}{}{end}{delimiter}", html_text(source))
        } else {
            format!("{delimiter}{source}{end}{delimiter}")
        }
    }

    /// Appends `text` if it fits; otherwise marks the rendering truncated.
    fn push(&mut self, text: &str) -> bool {
        // The text returned ends in one line break, whatever blank lines follow.
        let shown = text.trim_end().len();
        let over = shown > 0 && self.output.len() + shown + 1 > self.max_bytes;
        if self.truncated || over {
            self.truncated = true;
            return false;
        }
        self.output.push_str(text);
        true
    }

    fn end_list(&mut self) {
        if self.in_list {
            self.in_list = false;
            self.push("\n");
        }
    }

    fn lossy(&mut self, message: &'static str) {
        let note = (DiagnosticCode::MarkdownLossy, message);
        if self.lossy.insert(note) {
            self.block_lossy.push(note);
        }
    }

    /// Whether the block being rendered can no longer fit.
    fn over(&self) -> bool {
        // Only blanks stand past the limit, which leave room for a block that writes nothing.
        self.output.len().min(self.max_bytes) + self.charged > self.max_bytes
    }

    /// Charges the fewest bytes `text` adds to the block once escaped in any context: each other
    /// character's own bytes and one per whitespace character, except the leading whitespace a
    /// heading or list item trims. Stops once the block cannot fit and returns whether it may.
    fn charge(&mut self, text: &str) -> bool {
        for ch in text.chars() {
            if self.over() {
                break;
            }
            if !ch.is_whitespace() {
                self.trimming = false;
                self.charged += ch.len_utf8();
            } else if !self.trimming {
                self.charged += 1;
            }
        }
        !self.over()
    }

    /// The marker comment for `block`, recorded with its anchor, and the comment naming its pages.
    fn marker(&mut self, block: &Block) -> String {
        if self.quoting {
            return String::new();
        }
        if self.omit_markers {
            return self.pages.get(&block.id).cloned().unwrap_or_default();
        }
        let marker = format!("docx-export:{}", self.anchors.len());
        self.charge(&marker);
        self.anchors.push(MarkdownAnchor {
            marker: marker.clone(),
            anchor: block.anchor.clone(),
        });
        match self.pages.get(&block.id) {
            Some(pages) => format!("<!-- {marker} -->{pages}"),
            None => format!("<!-- {marker} -->"),
        }
    }

    fn rollback(&mut self, anchors: usize, notes: usize) {
        self.anchors.truncate(anchors);
        for note in self.block_lossy.drain(notes..) {
            self.lossy.remove(&note);
        }
    }

    fn block(&mut self, block: &Block, prefix: Option<&str>) -> bool {
        let anchors = self.anchors.len();
        let in_list = self.in_list;
        self.charged = 0;
        self.block_lossy.clear();
        let rendered = if let BlockKind::Table { table } = &block.content {
            let mut output = self.block_start(block);
            let complete = self.table(&mut output, table, !self.simple(table), true);
            if !complete {
                if output.is_empty() || !self.push(&output) {
                    self.rollback(anchors, 0);
                    self.in_list = in_list;
                }
                self.truncated = true;
                return false;
            }
            output.push('\n');
            output
        } else {
            self.render_block(block, prefix)
        };
        if !self.over() && self.push(&rendered) {
            return true;
        }
        self.truncated = true;
        self.rollback(anchors, 0);
        self.in_list = in_list;
        false
    }

    /// Nests an item under the open items above its level: Markdown shows a line that is indented
    /// further than the item above it can hold as code.
    fn nest(&mut self, list: &ListInfo) {
        let open = if self.omit_markers {
            self.open_list.open && !self.open_list.split
        } else {
            self.in_list
        };
        if !open {
            self.list_levels = 0;
        }
        let level = 1_u16 << list.level.min(8);
        self.list_levels &= level - 1;
        self.depth = self.list_levels.count_ones() as usize;
        self.list_levels |= level;
    }

    fn block_start(&mut self, block: &Block) -> String {
        let mut output = String::new();
        let list_item = matches!(block.content, BlockKind::ListItem { .. });
        let silent = self.omit_markers && !self.quoting && !self.pages.contains_key(&block.id);
        if silent && matches!(block.content, BlockKind::ContentControl { .. }) {
            return output;
        }
        if self.in_list && !list_item {
            self.in_list = false;
            output.push('\n');
        }
        if self.quoting {
            return output;
        }
        if let BlockKind::ListItem { list, .. } = &block.content {
            self.nest(list);
        }
        let marker = self.marker(block);
        if list_item {
            if !marker.is_empty() {
                output.push_str(&" ".repeat(self.columns[self.depth]));
                self.open_list.close(self.depth);
            }
        } else if !marker.is_empty() || paragraph_of(block).is_none() {
            self.open_list = OpenList::default();
        }
        if !marker.is_empty() {
            output.push_str(&marker);
            output.push('\n');
        }
        output
    }

    fn render_block(&mut self, block: &Block, prefix: Option<&str>) -> String {
        let in_list = self.in_list;
        let mut output = self.block_start(block);
        let start = output.len();
        let unmarked = self.omit_markers && !self.quoting;
        let mut indent = if prefix.is_some() { 4 } else { 0 };
        let prefix = prefix.unwrap_or_default();
        let boxed_note = !prefix.is_empty() && !self.boxes(block).is_empty();
        match &block.content {
            BlockKind::Paragraph { paragraph } => {
                let text = if boxed_note {
                    lines(self.trimmed_inlines(&paragraph.inlines).trim_start())
                } else if unmarked {
                    let text = self.trimmed_inlines(&paragraph.inlines);
                    // Indented text would become a part of the item above it.
                    let blanks: &[char] = if self.open_list.open {
                        &[' ', '\t']
                    } else {
                        &[]
                    };
                    lines(text.trim_start_matches(blanks))
                } else {
                    lines(&self.inlines(&paragraph.inlines))
                };
                if !text.is_empty()
                    || !prefix.is_empty()
                    || (!unmarked && !self.quoting && self.boxes(block).is_empty())
                {
                    output.push_str(prefix);
                    output.push_str(&text);
                    output.push_str("\n\n");
                }
            }
            BlockKind::Heading { paragraph, .. } if breaks_only(&paragraph.inlines) => {
                let text = self.inlines(&paragraph.inlines).replace("\\\n", "");
                if !text.is_empty() || !prefix.is_empty() {
                    let _ = write!(output, "{prefix}{text}\n\n");
                }
            }
            BlockKind::Heading { paragraph, heading } => {
                let text = self
                    .trimmed_inlines(&paragraph.inlines)
                    .replace("\\\n", "<br>");
                output.push_str(prefix);
                if !text.trim().is_empty() {
                    if heading.outline_level > 5 {
                        self.lossy("Heading levels deeper than 6 are rendered as level 6.");
                    }
                    let _ = write!(
                        output,
                        "{} {}\n\n",
                        "#".repeat(heading_level(heading)),
                        text.trim_start()
                    );
                } else if !prefix.is_empty() {
                    output.push_str("\n\n");
                }
            }
            BlockKind::ListItem {
                paragraph, list, ..
            } => {
                let text = lines(&self.trimmed_inlines(&paragraph.inlines));
                let mut marker = self.list_marker(list);
                if marker.contains('$') && has_math(&paragraph.inlines) {
                    marker = marker.replace('$', r"\$");
                }
                let depth = self.depth;
                if unmarked {
                    let (signed, blank_line) = self.open_list.item(depth, marker, &text);
                    marker = signed;
                    if blank_line {
                        output.push('\n');
                    }
                    if !prefix.is_empty() {
                        self.open_list.labelled();
                    }
                }
                let item = format!("{marker} {}", text.trim_start());
                let content = item
                    .trim_start_matches(|ch: char| ch != ' ')
                    .trim_start_matches(' ');
                // No marker keeps lists apart in a text box: items stay at their own levels.
                let column = if self.quoting {
                    usize::from(list.level) * 4
                } else {
                    self.columns[depth]
                };
                let width = item.len() - content.len();
                indent += column + width;
                if !self.quoting {
                    // More than four blanks after a bullet belong to its text.
                    let bullet = marker.starts_with(['-', '*']) && width > 5;
                    let width = if bullet { 2 } else { width };
                    self.columns[depth + 1] = column + width.max(4);
                }
                output.push_str(prefix);
                let _ = writeln!(output, "{:column$}{item}", "");
                self.in_list = true;
            }
            BlockKind::Table { table } => {
                self.table(&mut output, table, !self.simple(table), false);
                output.push('\n');
            }
            BlockKind::ContentControl { blocks, .. } => {
                for block in blocks {
                    if self.over() {
                        break;
                    }
                    let rendered = self.render_block(block, None);
                    output.push_str(&rendered);
                }
            }
            _ if self.quoting => {}
            BlockKind::SectionBreak { break_type, .. } => {
                let kind = serde_json::to_value(break_type)
                    .ok()
                    .and_then(|value| value.as_str().map(str::to_owned))
                    .unwrap_or_default();
                let _ = write!(output, "<!-- docx-section-break: {kind} -->\n\n");
            }
            BlockKind::Break { break_type } => {
                let kind = serde_json::to_value(break_type)
                    .ok()
                    .and_then(|value| value.as_str().map(str::to_owned))
                    .unwrap_or_default();
                let _ = write!(output, "<!-- docx-break: {kind} -->\n\n");
            }
            BlockKind::Unsupported { element } => {
                let _ = write!(
                    output,
                    "<!-- docx-unsupported: {} -->\n\n",
                    comment_text(element)
                );
            }
        }
        if let Some(inlines) = paragraph_of(block) {
            // An empty line after its label ends a note, so a box alone starts on that line.
            if boxed_note && output[start..].trim_end() == prefix.trim_end() {
                output.truncate(start + prefix.len());
            }
            self.quotes(block, &mut output, Some(indent));
            if unmarked && !matches!(block.content, BlockKind::ListItem { .. }) {
                if output.trim_matches([' ', '\t', '\n']).is_empty() {
                    output.clear();
                    self.in_list = in_list;
                    self.open_list.split = true;
                } else {
                    self.open_list = OpenList::default();
                }
            }
            let results = result_blocks(inlines);
            if !results.is_empty() {
                self.lossy("Field results that span blocks are rendered after their paragraph.");
                for result in results {
                    if self.over() {
                        break;
                    }
                    let rendered = self.render_block(result, None);
                    output.push_str(&rendered);
                }
            }
        }
        output
    }

    fn boxes(&self, block: &Block) -> &'a [Vec<Block>] {
        self.export
            .and_then(|export| export.boxes.get(&block.id))
            .map(Vec::as_slice)
            .unwrap_or_default()
    }

    /// Quotes the boxes of `block` at column `indent`, or as HTML without one. The first quote of
    /// a list item follows without a blank line, which would end an item that has no text.
    fn quotes(&mut self, block: &Block, output: &mut String, indent: Option<usize>) {
        for (index, blocks) in self.boxes(block).iter().enumerate() {
            if self.over() {
                break;
            }
            let outer = self.quoting;
            self.quoting = true;
            if let Some(indent) = indent {
                let in_list = std::mem::take(&mut self.in_list);
                let mut inner = String::new();
                for child in blocks {
                    if self.over() {
                        break;
                    }
                    inner.push_str(&self.render_block(child, None));
                }
                self.in_list = in_list;
                let joined = !output.ends_with('\n') || output.ends_with("\n\n");
                if !joined && !(in_list && index == 0) {
                    output.push('\n');
                }
                for line in inner.trim_end().lines() {
                    let indent = if output.ends_with('\n') { indent } else { 0 };
                    let _ = write!(output, "{:indent$}>", "");
                    if !line.is_empty() {
                        output.push(' ');
                        output.push_str(line);
                    }
                    output.push('\n');
                }
                if !in_list {
                    output.push('\n');
                }
            } else {
                let inner = self.html_blocks(blocks);
                let _ = write!(output, "<blockquote>{inner}</blockquote>");
            }
            self.quoting = outer;
        }
    }

    fn list_marker(&mut self, list: &ListInfo) -> String {
        match list.marker.as_deref() {
            None => {
                self.lossy("Unresolved list markers are rendered as bullets.");
                "-".to_owned()
            }
            Some(_) if list.marker_hidden => {
                self.lossy("Hidden list markers are rendered as bullets.");
                "-".to_owned()
            }
            Some(marker) if list.format == "bullet" || marker.is_empty() => "-".to_owned(),
            Some(marker) if is_ordered_marker(marker) => marker.to_owned(),
            Some(marker) => {
                self.lossy("List markers Markdown cannot number are kept as literal text.");
                format!("- {}", escape(marker))
            }
        }
    }

    fn simple(&self, table: &TableData) -> bool {
        !table.rows.is_empty()
            && table.rows.iter().all(|row| {
                row.grid_before == 0
                    && row.grid_after == 0
                    && row.cells.len() == table.rows[0].cells.len()
                    && row.cells.iter().all(|cell| {
                        cell.grid_span == 1
                            && cell.row_span == 1
                            && cell.vertical_merge == VerticalMerge::None
                            && cell.blocks.len() <= 1
                            && cell.blocks.iter().all(|block| {
                                matches!(block.content, BlockKind::Paragraph { .. })
                                    && self.boxes(block).is_empty()
                                    && paragraph_of(block)
                                        .is_some_and(|inlines| result_blocks(inlines).is_empty())
                            })
                    })
            })
    }

    fn table(&mut self, output: &mut String, table: &TableData, html: bool, root: bool) -> bool {
        let closing = if html { "</table>\n" } else { "" };
        if html {
            output.push_str("<table>\n");
        }
        let start = output.len();
        let first_anchor = self.anchors.len();
        let charged = self.charged;
        let mut savings =
            (root && html).then(|| span_savings(&table.rows, r#" rowspan="2""#.len()));
        let mut merged = false;
        for (index, row) in table.rows.iter().enumerate() {
            let bytes = output.len();
            let anchors = self.anchors.len();
            let notes = self.block_lossy.len();
            if !self.over() {
                if html {
                    self.html_row(output, row, u32::MAX);
                } else {
                    self.pipe_row(output, row, index == 0);
                }
            }
            let clipped = savings.as_mut().and_then(Iterator::next).unwrap_or(0);
            let last = index + 1 == table.rows.len();
            let saved = if last { 0 } else { clipped };
            let size = self.output.len() + output.len() + closing.len();
            if self.over() || (root && size - saved > self.max_bytes) {
                if !root {
                    break;
                }
                if index == 0 {
                    output.clear();
                    return false;
                }
                self.rollback(anchors, notes);
                output.truncate(bytes);
                if merged {
                    output.truncate(start);
                    self.anchors.truncate(first_anchor);
                    self.charged = charged;
                    for (origin, row) in table.rows[..index].iter().enumerate() {
                        self.html_row(output, row, (index - origin) as u32);
                    }
                }
                output.push_str(closing);
                return false;
            }
            merged |= root && html && row.cells.iter().any(|cell| cell.row_span > 1);
        }
        output.push_str(closing);
        true
    }

    fn pipe_row(&mut self, output: &mut String, row: &TableRow, first: bool) {
        output.push('|');
        for cell in &row.cells {
            if self.over() {
                return;
            }
            let mut text = String::new();
            for block in &cell.blocks {
                text.push_str(&self.marker(block));
                if let BlockKind::Paragraph { paragraph } = &block.content {
                    let inlines = self.inlines(&paragraph.inlines);
                    text.push_str(&inlines.replace("\\\n", "<br>").replace('\n', " "));
                }
            }
            let _ = write!(output, " {} |", escape_pipes(&text));
        }
        output.push('\n');
        if first {
            output.push('|');
            for _ in &row.cells {
                output.push_str(" --- |");
            }
            output.push('\n');
        }
    }

    fn html_row(&mut self, output: &mut String, row: &TableRow, remaining: u32) {
        output.push_str("<tr>");
        let tag = if row.header { "th" } else { "td" };
        for cell in row.cells.iter().filter(|cell| cell.row_span > 0) {
            if self.over() {
                return;
            }
            let _ = write!(output, "<{tag}");
            if cell.grid_span > 1 {
                let _ = write!(output, " colspan=\"{}\"", cell.grid_span);
            }
            let span = cell.row_span.min(remaining);
            if span > 1 {
                let _ = write!(output, " rowspan=\"{span}\"");
            }
            let content = self.html_blocks(&cell.blocks);
            let _ = write!(output, ">{content}</{tag}>");
        }
        output.push_str("</tr>\n");
        if row.grid_before > 0 || row.grid_after > 0 {
            self.lossy("Skipped grid columns are not rendered in HTML tables.");
        }
    }

    /// Blocks inside an HTML table cell, each preceded by its marker.
    fn html_blocks<'b>(&mut self, blocks: impl IntoIterator<Item = &'b Block>) -> String {
        let mut output = String::new();
        for block in blocks {
            if self.over() {
                break;
            }
            output.push_str(&self.marker(block));
            match &block.content {
                BlockKind::Paragraph { paragraph } => {
                    let text = self.html_inlines(&paragraph.inlines);
                    if !text.is_empty() || (!self.quoting && self.boxes(block).is_empty()) {
                        let _ = write!(output, "<p>{text}</p>");
                    }
                }
                BlockKind::Heading { paragraph, .. } if breaks_only(&paragraph.inlines) => {
                    let text = self.html_inlines(&paragraph.inlines);
                    output.push_str(&text.replace("<br>", ""));
                }
                BlockKind::Heading { paragraph, heading } => {
                    let text = self.html_inlines(&paragraph.inlines);
                    if !text.trim().is_empty() {
                        let level = heading_level(heading);
                        let _ = write!(output, "<h{level}>{text}</h{level}>");
                    }
                }
                BlockKind::ListItem {
                    paragraph, list, ..
                } => {
                    let mut marker = match list.marker.as_deref() {
                        Some(marker) if !list.marker_hidden && !marker.is_empty() => {
                            format!("{} ", html_text(marker))
                        }
                        _ => {
                            self.lossy("List markers without a rendered value are left out of HTML tables.");
                            String::new()
                        }
                    };
                    if marker.contains('$') && has_math(&paragraph.inlines) {
                        marker = marker.replace('$', "&#36;");
                    }
                    let _ = write!(
                        output,
                        "<p>{marker}{}</p>",
                        self.html_inlines(&paragraph.inlines)
                    );
                }
                BlockKind::Table { table } => {
                    self.table(&mut output, table, true, false);
                }
                BlockKind::ContentControl { blocks, .. } => {
                    let inner = self.html_blocks(blocks);
                    output.push_str(&inner);
                }
                _ if self.quoting => {}
                BlockKind::SectionBreak { .. } => {
                    output.push_str("<!-- docx-section-break -->");
                }
                BlockKind::Break { .. } => output.push_str("<!-- docx-break -->"),
                BlockKind::Unsupported { element } => {
                    let _ = write!(
                        output,
                        "<!-- docx-unsupported: {} -->",
                        comment_text(element)
                    );
                }
            }
            if let Some(inlines) = paragraph_of(block) {
                self.quotes(block, &mut output, None);
                let results = result_blocks(inlines);
                if !results.is_empty() {
                    self.lossy(
                        "Field results that span blocks are rendered after their paragraph.",
                    );
                    let inner = self.html_blocks(results);
                    output.push_str(&inner);
                }
            }
        }
        output
    }

    fn html_inlines(&mut self, inlines: &[Inline]) -> String {
        self.write_inlines(inlines, Self::html_inline)
    }

    fn inline_text(&mut self, text: &str, html: bool) -> String {
        if !self.charge(text) {
            return String::new();
        }
        if !text.is_ascii() && text.contains(|ch| matches!(ch, '\u{f000}'..='\u{f0ff}')) {
            self.lossy(UNKNOWN_SYMBOLS);
        }
        self.literal(encoded(text, html), html)
    }

    fn html_inline(&mut self, inline: &Inline) -> String {
        let body = match &inline.content {
            InlineKind::Text { text, display_text } => {
                self.inline_text(display_text.as_deref().unwrap_or(text), true)
            }
            InlineKind::Tab => "\t".to_owned(),
            InlineKind::Break {
                break_type: BreakType::Line,
            } => "<br>".to_owned(),
            InlineKind::Break { break_type } => break_comment(*break_type),
            InlineKind::NoteReference {
                note_kind, note_id, ..
            } => {
                let prefix = note_prefix(*note_kind);
                format!("<sup>[{prefix}-{}]</sup>", html_text(&label_text(note_id)))
            }
            InlineKind::CommentReference { .. } => String::new(),
            InlineKind::Field { cached_result, .. } => match cached_result {
                CachedResult::Inline { inlines } => self.html_inlines(inlines),
                CachedResult::Blocks { .. } | CachedResult::Missing => String::new(),
            },
            InlineKind::Image { alt_text, .. } => {
                let alt = alt_text.as_deref().unwrap_or("image");
                if !self.charge(alt) {
                    return String::new();
                }
                format!("<img alt=\"{}\">", self.literal(attribute(alt), true))
            }
            InlineKind::ContentControl { inlines, .. } => self.html_inlines(inlines),
            InlineKind::Unsupported {
                element, alt_text, ..
            } => self.unsupported(element, alt_text.as_deref(), true),
            InlineKind::Equation {
                latex,
                text,
                display,
            } => self.equation(latex.as_deref().unwrap_or_default(), text, *display, true),
        };
        if body.is_empty() {
            return body;
        }
        let mut text = match &inline.content {
            InlineKind::Text { .. } => {
                self.html_marked(body, inline.marks.as_deref().unwrap_or_default())
            }
            _ => body,
        };
        if let Some(link) = outer_link(inline) {
            text = self.html_link(text, link);
        }
        for revision in &inline.revisions {
            let tag = revision_tag(revision);
            text = {
                let attributes = self.literal(revision_attributes(revision), true);
                format!("<{tag}{attributes}>{text}</{tag}>")
            };
        }
        text
    }

    fn html_marked(&mut self, text: String, marks: &[FormattingMark]) -> String {
        let mut text = text;
        for mark in marks {
            text = match mark {
                FormattingMark::Bold => format!("<strong>{text}</strong>"),
                FormattingMark::Italic => format!("<em>{text}</em>"),
                FormattingMark::Strike => format!("<s>{text}</s>"),
                FormattingMark::Underline { .. } => format!("<u>{text}</u>"),
                FormattingMark::Subscript => format!("<sub>{text}</sub>"),
                FormattingMark::Superscript => format!("<sup>{text}</sup>"),
                FormattingMark::Hidden => {
                    self.lossy(HIDDEN_VISIBLE);
                    text
                }
            };
        }
        text
    }

    fn html_link(&mut self, text: String, link: &Link) -> String {
        let Some(href) = link_target(&link.href) else {
            self.lossy(UNLINKED);
            return text;
        };
        let title = link
            .title
            .as_deref()
            .map(|title| format!(" title=\"{}\"", self.literal(attribute(title), true)))
            .unwrap_or_default();
        let href = self.literal(attribute(&href), true);
        format!("<a href=\"{href}\"{title}>{text}</a>")
    }

    /// [`Renderer::inlines`] of a block whose leading whitespace is trimmed.
    fn trimmed_inlines(&mut self, inlines: &[Inline]) -> String {
        self.trimming = true;
        let text = self.inlines(inlines);
        self.trimming = false;
        text
    }

    fn inlines(&mut self, inlines: &[Inline]) -> String {
        self.write_inlines(inlines, Self::inline)
    }

    fn write_inlines(
        &mut self,
        inlines: &[Inline],
        render: impl Fn(&mut Self, &Inline) -> String,
    ) -> String {
        let previous = self.paragraph_math;
        let math = previous.unwrap_or_else(|| has_math(inlines));
        self.paragraph_math = Some(math);
        let output = self.joined_inlines(inlines, math, render);
        self.paragraph_math = previous;
        output
    }

    fn joined_inlines(
        &mut self,
        inlines: &[Inline],
        math: bool,
        render: impl Fn(&mut Self, &Inline) -> String,
    ) -> String {
        let add = |output: &mut String, rendered: &str| {
            if math && !rendered.is_empty() && math_neighbours(output, rendered) {
                output.push(' ');
            }
            output.push_str(rendered);
        };
        let mut output = String::new();
        let hidden = self.omit_hidden
            && inlines
                .iter()
                .any(|inline| inline_visible(inline) == Some(false));
        if hidden {
            self.lossy(HIDDEN);
        }
        if let Some(export) = self.export
            && inlines.iter().any(|inline| {
                export.unknown_symbols.contains(&inline.id)
                    && !(hidden && inline_visible(inline) == Some(false))
            })
        {
            self.lossy(UNKNOWN_SYMBOLS);
        }
        let quoting = self.quoting;
        if !hidden && !quoting {
            for inline in inlines {
                if self.over() {
                    break;
                }
                add(&mut output, &render(self, inline));
            }
            return output;
        }
        let mut runs = inlines
            .iter()
            .filter(|inline| {
                (!quoting || quotable(inline))
                    && inline_visible(inline).is_some_and(|visible| visible || !hidden)
            })
            .peekable();
        while let Some(inline) = runs.next() {
            if self.over() {
                break;
            }
            let mut run = Cow::Borrowed(inline);
            if matches!(inline.content, InlineKind::Text { .. }) {
                while let Some(next) = runs.peek()
                    && matches!(next.content, InlineKind::Text { .. })
                    && run.to_mut().join_text(next).is_some()
                {
                    runs.next();
                }
            }
            add(&mut output, &render(self, &run));
        }
        output
    }

    fn unsupported(&self, element: &str, alt: Option<&str>, html: bool) -> String {
        let text = self.literal(encoded(alt.unwrap_or_default(), html), html);
        if self.quoting {
            text
        } else {
            format!("<!-- docx-unsupported: {} -->{text}", comment_text(element))
        }
    }

    fn inline(&mut self, inline: &Inline) -> String {
        let body = match &inline.content {
            InlineKind::Text { text, display_text } => {
                self.inline_text(display_text.as_deref().unwrap_or(text), false)
            }
            InlineKind::Tab => "\t".to_owned(),
            InlineKind::Break {
                break_type: BreakType::Line,
            } => "\\\n".to_owned(),
            InlineKind::Break { break_type } => break_comment(*break_type),
            InlineKind::NoteReference {
                note_kind, note_id, ..
            } => {
                let prefix = note_prefix(*note_kind);
                format!("[^{prefix}-{}]", label_text(note_id))
            }
            InlineKind::CommentReference { .. } => String::new(),
            InlineKind::Field { cached_result, .. } => match cached_result {
                CachedResult::Inline { inlines } => self.inlines(inlines),
                CachedResult::Blocks { .. } | CachedResult::Missing => String::new(),
            },
            InlineKind::Image { alt_text, .. } => {
                let alt = alt_text.as_deref().unwrap_or("image");
                if !self.charge(alt) {
                    return String::new();
                }
                format!("![{}]()", self.literal(escape(alt), false))
            }
            InlineKind::ContentControl { inlines, .. } => self.inlines(inlines),
            InlineKind::Unsupported {
                element, alt_text, ..
            } => self.unsupported(element, alt_text.as_deref(), false),
            InlineKind::Equation {
                latex,
                text,
                display,
            } => self.equation(latex.as_deref().unwrap_or_default(), text, *display, false),
        };
        if body.is_empty() {
            return body;
        }
        let mut text = match &inline.content {
            InlineKind::Text { display_text, .. } => self.marked(
                body,
                inline.marks.as_deref().unwrap_or_default(),
                display_text.as_deref(),
            ),
            _ => body,
        };
        if let Some(link) = outer_link(inline) {
            text = match link_target(&link.href) {
                None => {
                    self.lossy(UNLINKED);
                    text
                }
                Some(href) => {
                    let href = self.literal(href.replace('&', "&amp;"), false);
                    match &link.title {
                        Some(title) => {
                            let title = self.literal(title_text(title), false);
                            format!("[{text}]({href} \"{title}\")")
                        }
                        None => format!("[{text}]({href})"),
                    }
                }
            };
        }
        for revision in &inline.revisions {
            let tag = revision_tag(revision);
            text = {
                let attributes = self.literal(revision_attributes(revision), true);
                format!("<{tag}{attributes}>{text}</{tag}>")
            };
        }
        text
    }

    /// Wraps `text` in its marks, keeping surrounding whitespace outside the delimiters.
    fn marked(
        &mut self,
        text: String,
        marks: &[FormattingMark],
        display_text: Option<&str>,
    ) -> String {
        if marks.is_empty() || text.trim().is_empty() {
            return text;
        }
        let symbols_only = display_text.is_some_and(|s| !s.contains(char::is_alphanumeric));
        let leading = text.len() - text.trim_start().len();
        let trailing = text.len() - text.trim_end().len();
        let mut core = text[leading..text.len() - trailing].to_owned();
        for mark in marks {
            core = match mark {
                FormattingMark::Bold | FormattingMark::Italic | FormattingMark::Strike
                    if symbols_only =>
                {
                    core
                }
                FormattingMark::Bold => format!("**{core}**"),
                FormattingMark::Italic => format!("*{core}*"),
                FormattingMark::Strike => format!("~~{core}~~"),
                FormattingMark::Underline { .. } => format!("<u>{core}</u>"),
                FormattingMark::Subscript => format!("<sub>{core}</sub>"),
                FormattingMark::Superscript => format!("<sup>{core}</sup>"),
                FormattingMark::Hidden => {
                    self.lossy(HIDDEN_VISIBLE);
                    core
                }
            };
        }
        format!(
            "{}{core}{}",
            &text[..leading],
            &text[text.len() - trailing..]
        )
    }
}

#[cfg(test)]
mod tests {
    use super::super::{
        AnchorScope, ControlMetadata, ExportStory, MarkerSuffix, OutlineSource, ParagraphData,
        RevisionView, TableCell,
    };
    use super::*;
    use crate::read_types::Anchor;

    fn anchor() -> Anchor {
        Anchor::Paragraph {
            story: "body".to_owned(),
            para_id: "00000001".to_owned(),
        }
    }

    fn text(text: &str, link: Option<Link>) -> Inline {
        Inline {
            id: String::new(),
            anchor: anchor(),
            marks: Some(Vec::new()),
            link,
            revisions: Vec::new(),
            content: InlineKind::Text {
                text: text.to_owned(),
                display_text: None,
            },
        }
    }

    fn paragraph(inlines: Vec<Inline>) -> Block {
        Block {
            id: String::new(),
            anchor: anchor(),
            content: BlockKind::Paragraph {
                paragraph: ParagraphData {
                    style_id: None,
                    inlines,
                },
            },
        }
    }

    /// Renders `content` as a direct export does, which leaves out hidden text.
    fn export_hidden(content: &DocxStructuredContent) -> MarkdownContent {
        super::render(
            content,
            &MarkdownOptions::default(),
            HashMap::new(),
            true,
            None,
        )
        .unwrap()
    }

    fn unmarked(content: &DocxStructuredContent, max_bytes: Option<usize>) -> MarkdownContent {
        let options = MarkdownOptions {
            max_bytes: max_bytes.map(|max_bytes| max_bytes as u32),
            block_markers: Some(false),
        };
        render_docx_markdown(content, &options).unwrap()
    }

    /// A table of `rows` one-cell rows holding `blocks`, which only HTML can render when the cell
    /// spans two columns.
    fn table(rows: usize, grid_span: u32, blocks: Vec<Block>) -> Block {
        let cell = TableCell {
            anchor: anchor(),
            story: None,
            column: 0,
            grid_span,
            row_span: 1,
            vertical_merge: VerticalMerge::None,
            merge_origin: None,
            blocks,
        };
        Block {
            id: String::new(),
            anchor: anchor(),
            content: BlockKind::Table {
                table: TableData {
                    grid_columns: grid_span,
                    rows: vec![
                        TableRow {
                            header: false,
                            grid_before: 0,
                            grid_after: 0,
                            cells: vec![cell],
                        };
                        rows
                    ],
                },
            },
        }
    }

    fn content(blocks: Vec<Block>) -> DocxStructuredContent {
        DocxStructuredContent {
            schema_version: super::super::SCHEMA_VERSION,
            revision_view: RevisionView::Accepted,
            anchor_scope: AnchorScope::Snapshot,
            included_stories: Vec::new(),
            include_formatting: true,
            stories: vec![ExportStory {
                story: "body".to_owned(),
                kind: StoryKind::Body,
                part: None,
                note_id: None,
                comment: None,
                uses: Vec::new(),
                blocks,
            }],
            diagnostics: Vec::new(),
            truncated: false,
        }
    }

    /// `inlines` as a paragraph on its own and inside a table only HTML can render.
    fn render(inlines: Vec<Inline>) -> (String, String) {
        let table = table(1, 2, vec![paragraph(inlines.clone())]);
        let markdown = |block: Block| {
            let mut markdown = export_hidden(&content(vec![block])).markdown;
            for marker in [
                "<!-- docx-story: body body -->",
                "<!-- docx-export:0 -->",
                "<!-- docx-export:1 -->",
            ] {
                markdown = markdown.replace(marker, "");
            }
            markdown.trim().to_owned()
        };
        (markdown(paragraph(inlines)), markdown(table))
    }

    fn link(href: &str, title: Option<&str>) -> Option<Link> {
        Some(Link {
            href: href.to_owned(),
            title: title.map(str::to_owned),
        })
    }

    fn hidden(mut inline: Inline) -> Inline {
        inline
            .marks
            .get_or_insert_default()
            .push(FormattingMark::Hidden);
        inline
    }

    fn field(cached_result: CachedResult) -> Inline {
        Inline {
            content: InlineKind::Field {
                field_type: "REF".to_owned(),
                instruction: "REF target".to_owned(),
                cached_result,
                dirty: false,
                locked: false,
            },
            ..text("", None)
        }
    }

    fn control(inlines: Vec<Inline>) -> Inline {
        Inline {
            content: InlineKind::ContentControl {
                control: ControlMetadata {
                    control_id: "1".to_owned(),
                    ooxml_id: None,
                    control_type: "text".to_owned(),
                    tag: None,
                    alias: None,
                    lock: None,
                    showing_placeholder: false,
                    data_bound: false,
                },
                inlines,
            },
            ..text("", None)
        }
    }

    fn reference(note_kind: NoteKind, id: &str) -> Inline {
        Inline {
            content: InlineKind::NoteReference {
                note_kind,
                note_id: id.to_owned(),
                story: None,
            },
            ..text("", None)
        }
    }

    fn revision(kind: RevisionKind) -> Revision {
        Revision {
            kind,
            id: None,
            author: Some("Ann".to_owned()),
            date: None,
        }
    }

    fn markdown(blocks: Vec<Block>) -> MarkdownContent {
        export_hidden(&content(blocks))
    }

    #[test]
    fn public_renderers_print_hidden_text_in_markdown_and_html() {
        let mut blocks = vec![
            heading(vec![hidden(text("Title", None))]),
            item(vec![hidden(text("Entry", None))]),
        ];
        blocks.push(table(1, 2, blocks.clone()));
        let doc = content(blocks);
        let result = render_docx_markdown(&doc, &MarkdownOptions::default()).unwrap();
        for text in ["# Title", "1. Entry", "<h1>Title</h1>", "<p>1. Entry</p>"] {
            assert!(result.markdown.contains(text), "{}", result.markdown);
        }
        assert_eq!(result.diagnostics.len(), 1);
        assert_eq!(result.diagnostics[0].code, DiagnosticCode::MarkdownLossy);
        assert_eq!(
            result.diagnostics[0].message,
            "Hidden text is rendered as visible text."
        );
        let pages = PageAnnotations {
            export_fingerprint: &export_fingerprint(&doc),
            pages: &[],
            fragments: &[],
        };
        assert_eq!(
            render_docx_markdown_with_pages(&doc, pages, &PageMarkdownOptions::default()).unwrap(),
            result
        );
    }

    #[test]
    fn hidden_atoms_contribute_nothing_in_either_writer() {
        let mut inlines = vec![text("a", None), hidden(reference(NoteKind::Footnote, "1"))];
        for content in [
            InlineKind::Tab,
            InlineKind::Break {
                break_type: BreakType::Line,
            },
            InlineKind::Image {
                alt_text: Some("picture".to_owned()),
                relationship_id: None,
                part: None,
                external_target: None,
                drawing: None,
            },
            InlineKind::Unsupported {
                element: "w:object".to_owned(),
                alt_text: Some("object".to_owned()),
                drawing: None,
            },
        ] {
            inlines.push(hidden(Inline {
                content,
                ..text("", None)
            }));
        }
        inlines.push(text("b", None));
        assert_eq!(render(inlines), render(vec![text("ab", None)]));
    }

    #[test]
    fn hidden_text_does_not_spend_the_byte_budget() {
        let block = paragraph(vec![
            hidden(text(&"x".repeat(4096), None)),
            text("kept", None),
        ]);
        for block in [block.clone(), table(1, 2, vec![block])] {
            let result = super::render(
                &content(vec![block]),
                &MarkdownOptions {
                    max_bytes: Some(1024),
                    ..Default::default()
                },
                HashMap::new(),
                true,
                None,
            )
            .unwrap();
            assert!(!result.truncated);
            assert!(result.markdown.contains("kept"));
        }
    }

    #[test]
    fn hidden_content_is_reported_once_across_both_writers() {
        let block = paragraph(vec![hidden(text("secret", None))]);
        let result = markdown(vec![block.clone(), table(1, 2, vec![block])]);
        assert_eq!(result.diagnostics.len(), 1);
        assert_eq!(result.diagnostics[0].code, DiagnosticCode::MarkdownLossy);
        assert_eq!(result.diagnostics[0].message, "Hidden text is left out.");
    }

    #[test]
    fn already_silent_inlines_do_not_report_hidden_content() {
        let comment = Inline {
            content: InlineKind::CommentReference {
                comment_id: "1".to_owned(),
                story: None,
            },
            ..text("", None)
        };
        let result = markdown(vec![paragraph(vec![
            hidden(comment),
            hidden(field(CachedResult::Missing)),
            hidden(control(vec![])),
            hidden(text("", None)),
        ])]);
        assert!(result.diagnostics.is_empty());
    }

    #[test]
    fn field_and_control_visibility_comes_from_their_children() {
        let result = hidden(field(CachedResult::Inline {
            inlines: vec![hidden(control(vec![text("shown", None)]))],
        }));
        let omitted = control(vec![field(CachedResult::Inline {
            inlines: vec![hidden(text("secret", None))],
        })]);
        assert_eq!(
            render(vec![result, omitted]),
            render(vec![text("shown", None)])
        );
    }

    #[test]
    fn matching_runs_join_across_hidden_content_in_both_writers() {
        let bold = |value| Inline {
            marks: Some(vec![FormattingMark::Bold]),
            ..text(value, None)
        };
        let (markdown, html) = render(vec![
            bold("a"),
            hidden(bold("secret")),
            bold("b"),
            control(vec![hidden(text("secret", None))]),
            bold("c"),
        ]);
        assert_eq!(markdown, "**abc**");
        assert!(html.contains("<strong>abc</strong>"), "{html}");
        assert_eq!(render(vec![bold("a"), bold("b")]).0, "**a****b**");
    }

    #[test]
    fn joining_runs_preserves_link_and_revision_boundaries() {
        let linked = |value, href, kind| Inline {
            revisions: vec![revision(kind)],
            ..text(value, link(href, None))
        };
        let a = linked("a", "#one", RevisionKind::Insertion);
        let b = linked("b", "#one", RevisionKind::Insertion);
        let c = linked("c", "#two", RevisionKind::Insertion);
        let d = linked("d", "#two", RevisionKind::Deletion);
        let gap = hidden(text("secret", None));
        let runs = vec![a, gap.clone(), b, gap.clone(), c.clone(), gap, d.clone()];
        assert_eq!(
            render(runs),
            render(vec![linked("ab", "#one", RevisionKind::Insertion), c, d])
        );
    }

    #[test]
    fn a_linked_field_and_its_result_are_one_link() {
        let target = || link("#_Toc1", None);
        let linked = |inlines| Inline {
            link: target(),
            ..field(CachedResult::Inline { inlines })
        };
        for inlines in [
            vec![linked(vec![text("42", target())])],
            vec![linked(vec![text("42", None)])],
            vec![linked(vec![control(vec![text("42", target())])])],
        ] {
            let (markdown, html) = render(inlines);
            assert_eq!(markdown, "[42](#_Toc1)");
            assert!(
                html.contains(r##"<p><a href="#_Toc1">42</a></p>"##),
                "{html}"
            );
        }
    }

    #[test]
    fn text_beside_another_link_keeps_the_link_around_both() {
        let other = hidden(text("B", link("#other", None)));
        let around = Inline {
            link: link("#_Toc1", None),
            ..control(vec![text("A", None), other])
        };
        assert_eq!(render(vec![around]).0, "[A](#_Toc1)");
    }

    #[test]
    fn a_fully_hidden_link_leaves_no_destination_or_title() {
        let linked = hidden(text("secret", link("https://example.test", Some("title"))));
        assert_eq!(render(vec![linked]), render(vec![]));
    }

    fn heading(inlines: Vec<Inline>) -> Block {
        Block {
            content: BlockKind::Heading {
                paragraph: ParagraphData {
                    style_id: None,
                    inlines,
                },
                heading: HeadingInfo {
                    outline_level: 0,
                    source: OutlineSource::Direct,
                },
            },
            ..paragraph(vec![])
        }
    }

    fn item(inlines: Vec<Inline>) -> Block {
        item_at(0, "1.", inlines)
    }

    fn item_at(level: u8, marker: &str, inlines: Vec<Inline>) -> Block {
        Block {
            content: BlockKind::ListItem {
                paragraph: ParagraphData {
                    style_id: None,
                    inlines,
                },
                list: ListInfo {
                    num_id: "1".to_owned(),
                    abstract_num_id: None,
                    level,
                    format: "decimal".to_owned(),
                    marker: Some(marker.to_owned()),
                    suffix: MarkerSuffix::Space,
                    marker_hidden: false,
                },
                heading: None,
            },
            ..paragraph(vec![])
        }
    }

    #[test]
    fn items_after_a_note_label_keep_their_numbers_without_block_markers() {
        let shown = |items: &[(u8, &str)]| {
            let mut doc = content(
                items
                    .iter()
                    .map(|(level, marker)| item_at(*level, marker, vec![text("x", None)]))
                    .collect(),
            );
            doc.stories[0].kind = StoryKind::Footnote;
            doc.stories[0].note_id = Some("1".to_owned());
            let markdown = unmarked(&doc, None).markdown;
            markdown.split_once("[^fn-1]: ").unwrap().1.to_owned()
        };
        assert_eq!(
            shown(&[(0, "1."), (1, "1."), (1, "2."), (0, "2."), (0, "3.")]),
            "1. x\n    1) x\n    2) x\n\n2. x\n3. x\n"
        );
        assert_eq!(
            shown(&[(0, "1."), (1, "3."), (0, "2.")]),
            "1. x\n\n    3) x\n\n2. x\n"
        );
        assert_eq!(
            shown(&[(0, "1."), (1, "2."), (1, "3.")]),
            "1. x\n\n    2) x\n    3) x\n"
        );
        assert_eq!(
            shown(&[(0, ""), (1, ""), (1, ""), (0, "")]),
            "- x\n    * x\n    * x\n\n* x\n"
        );
    }

    #[test]
    fn an_item_with_a_blank_marker_and_no_text_is_no_underline_without_block_markers() {
        let doc = content(vec![
            item(vec![text("Parent", None)]),
            item_at(1, " ", vec![]),
        ]);
        assert!(unmarked(&doc, None).markdown.contains("Parent\n\n    -"));

        let doc = content(vec![
            item_at(0, "\u{a0}", vec![]),
            item_at(1, "2.", vec![text("x", None)]),
        ]);
        assert!(unmarked(&doc, None).markdown.ends_with("\n\n    2. x\n"));

        let doc = content(vec![
            item(vec![text("Parent", None)]),
            item_at(1, "\u{a0}", vec![]),
        ]);
        assert!(unmarked(&doc, None).markdown.contains("Parent\n\n    -"));
    }

    #[test]
    fn items_below_a_literal_number_keep_their_numbers_without_block_markers() {
        let shown = |list: &[(u8, &str)]| {
            let entry =
                |(level, marker): &(u8, &str)| item_at(*level, marker, vec![text("x", None)]);
            unmarked(&content(list.iter().map(entry).collect()), None).markdown
        };
        let list = shown(&[(0, "1. "), (1, "1."), (1, "2."), (0, "2. "), (1, "-")]);
        let expected = "- 1.  x\n    1) x\n    2) x\n- 2.  x\n    - ";
        assert!(list.contains(expected), "{list}");
        let list = shown(&[(0, "1. Part"), (1, "1.")]);
        assert!(list.contains("- 1. Part x\n    1) x\n"), "{list}");
    }

    #[test]
    fn a_limit_never_joins_two_paragraphs() {
        let wide = "y".repeat(2_000) + "\u{3000}";
        let doc = content(vec![
            paragraph(vec![text(&wide, None)]),
            paragraph(vec![text("x", None)]),
        ]);
        let full = unmarked(&doc, None).markdown;
        assert_eq!(unmarked(&doc, Some(full.len())).markdown, full);
        for max_bytes in full.len() - 8..full.len() {
            let cut = unmarked(&doc, Some(max_bytes));
            assert!(cut.truncated && full.starts_with(cut.markdown.trim_end()));
        }

        let doc = content(vec![paragraph(vec![text(&wide, None)]), paragraph(vec![])]);
        let full = unmarked(&doc, None);
        assert!(!full.truncated);
        for more in 0..4 {
            assert_eq!(unmarked(&doc, Some(full.markdown.len() + more)), full);
        }
    }

    #[test]
    fn items_nest_under_the_open_items_above_them() {
        let entry = |(level, marker): &(u8, &str)| item_at(*level, marker, vec![text("x", None)]);
        let shown = |blocks: Vec<Block>, block_markers| {
            let options = MarkdownOptions {
                block_markers,
                ..Default::default()
            };
            let markdown = render_docx_markdown(&content(blocks), &options)
                .unwrap()
                .markdown;
            markdown
                .lines()
                .filter(|line| !line.is_empty() && !line.trim_start().starts_with("<!--"))
                .collect::<Vec<_>>()
                .join("\n")
        };
        for (name, items, expected) in [
            (
                "a list that starts at a deeper level",
                &[(1, "1."), (2, "1."), (1, "2."), (0, "3.")][..],
                "1. x\n    1. x\n2. x\n3. x",
            ),
            (
                "a level that is skipped and returned to",
                &[(0, "1."), (2, "1."), (1, "2."), (2, "1."), (0, "2.")],
                "1. x\n    1. x\n    2. x\n        1. x\n2. x",
            ),
            (
                "items below a long number",
                &[(0, "99."), (1, "1."), (0, "100."), (1, "1."), (2, "1.")],
                "99. x\n    1. x\n100. x\n     1. x\n         1. x",
            ),
            (
                "items below a wide literal marker",
                &[(0, "   (a)"), (2, "1."), (0, "     (b)"), (1, "1.")],
                "-    (a) x\n     1. x\n-      (b) x\n    1. x",
            ),
        ] {
            let list: Vec<Block> = items.iter().map(entry).collect();
            let mut after_text = list.clone();
            after_text.insert(0, paragraph(vec![text("Text", None)]));
            after_text.insert(0, entry(&(0, "1.")));
            for block_markers in [None, Some(false)] {
                assert_eq!(shown(list.clone(), block_markers), expected, "{name}");
                assert_eq!(
                    shown(after_text.clone(), block_markers),
                    format!("1. x\nText\n{expected}"),
                    "{name}, after a text"
                );
            }
        }
    }

    #[test]
    fn an_item_nests_below_a_wide_literal_marker_with_another_sign() {
        let entry = |level, marker| item_at(level, marker, vec![text("x", None)]);
        let list = vec![
            entry(0, ""),
            paragraph(vec![]),
            entry(0, "    (a)"),
            entry(1, "1."),
        ];
        let shown = unmarked(&content(list), None).markdown;
        assert!(shown.ends_with("*     (a) x\n    1. x\n"), "{shown}");
    }

    #[test]
    fn a_hidden_heading_keeps_its_marker_and_anchor_only() {
        let omitted = control(vec![hidden(text("secret", None))]);
        let result = markdown(vec![heading(vec![omitted])]);
        assert_eq!(result.anchors.len(), 1);
        assert!(result.markdown.ends_with("<!-- docx-export:0 -->\n"));
    }

    #[test]
    fn an_item_with_only_hidden_runs_keeps_its_label_and_child_indent() {
        let result = markdown(vec![
            item_at(0, "Appendix A", vec![hidden(text("secret", None))]),
            item_at(1, "1.", vec![text("child", None)]),
        ]);
        assert!(
            result
                .markdown
                .contains("- Appendix A \n    <!-- docx-export:1 -->\n    1. child")
        );
    }

    #[test]
    fn a_hidden_heading_or_item_keeps_the_note_label() {
        for (kind, note_kind, first, label) in [
            (
                StoryKind::Footnote,
                NoteKind::Footnote,
                heading(vec![hidden(text("secret", None))]),
                "[^fn-1]: ",
            ),
            (
                StoryKind::Endnote,
                NoteKind::Endnote,
                item(vec![hidden(text("secret", None))]),
                "[^en-1]: 1. ",
            ),
        ] {
            let mut doc = content(vec![paragraph(vec![reference(note_kind, "1")])]);
            doc.stories.push(ExportStory {
                story: "note:1".to_owned(),
                kind,
                note_id: Some("1".to_owned()),
                blocks: vec![first, paragraph(vec![text("next", None)])],
                ..doc.stories[0].clone()
            });
            let result = export_hidden(&doc);
            let expected = format!("<!-- docx-export:1 -->\n{label}\n\n<!-- docx-export:2 -->");
            assert!(result.markdown.contains(&expected));
        }
    }

    #[test]
    fn hidden_runs_in_html_keep_the_list_number_but_skip_the_heading() {
        let inlines = vec![hidden(text("secret", None))];
        let blocks = vec![heading(inlines.clone()), item(inlines)];
        let result = markdown(vec![table(1, 2, blocks)]);
        assert_eq!(result.anchors.len(), 3);
        assert!(
            result
                .markdown
                .contains("<!-- docx-export:1 --><!-- docx-export:2 --><p>1. </p></td>")
        );
    }

    #[test]
    fn empty_headings_keep_only_their_marker_and_items_keep_their_number() {
        let mut blocks = vec![heading(vec![]), item(vec![])];
        blocks.push(table(1, 2, blocks.clone()));
        let result = markdown(blocks);
        assert!(!result.markdown.contains("\n#"));
        assert!(result.markdown.contains("\n1. \n"));
        assert!(!result.markdown.contains("<h1>"));
        assert!(result.markdown.contains("<p>1. </p>"));
    }

    #[test]
    fn hidden_paragraphs_render_like_empty_ones_including_pipe_cells() {
        let blocks = |inlines: Vec<Inline>| {
            let block = paragraph(inlines);
            markdown(vec![block.clone(), table(1, 1, vec![block])])
        };
        let result = blocks(vec![hidden(text("secret", None))]);
        assert_eq!(result.anchors.len(), 3);
        assert_eq!(result.markdown, blocks(vec![]).markdown);
        assert!(result.markdown.contains("| <!-- docx-export:2 --> |"));
    }

    #[test]
    fn only_notes_with_exclusively_hidden_references_are_omitted() {
        for (kind, note_kind) in [
            (StoryKind::Footnote, NoteKind::Footnote),
            (StoryKind::Endnote, NoteKind::Endnote),
        ] {
            let references = control(vec![
                hidden(reference(note_kind, "1")),
                hidden(reference(note_kind, "2")),
                reference(note_kind, "2"),
            ]);
            let mut doc = content(vec![table(1, 2, vec![paragraph(vec![references])])]);
            for (id, value) in [("1", "secret"), ("2", "shared"), ("3", "orphan")] {
                let story = ExportStory {
                    story: format!("note:{id}"),
                    kind,
                    note_id: Some(id.to_owned()),
                    blocks: vec![paragraph(vec![text(value, None)])],
                    ..doc.stories[0].clone()
                };
                doc.stories.insert(0, story);
            }
            let result = export_hidden(&doc);
            assert!(!result.markdown.contains("secret"));
            assert!(!result.markdown.contains("note:1"));
            assert!(result.markdown.contains("shared"));
            assert!(result.markdown.contains("orphan"));
            assert_eq!(result.anchors.len(), 4);
            assert_eq!(result.diagnostics.len(), 1);
            assert_eq!(result.diagnostics[0].message, "Hidden text is left out.");
        }
    }

    #[test]
    fn hidden_insertions_and_deletions_leave_no_revision_tags() {
        let mut doc = content(vec![]);
        doc.revision_view = RevisionView::Markup;
        let mut inlines = Vec::new();
        for kind in [RevisionKind::Insertion, RevisionKind::Deletion] {
            let mut inline = hidden(text("secret", None));
            inline.revisions.push(revision(kind));
            inlines.push(inline);
        }
        doc.stories[0].blocks.push(paragraph(inlines));
        let result = export_hidden(&doc);
        assert_eq!(result.markdown, markdown(vec![paragraph(vec![])]).markdown);
    }

    fn equation(source: &str) -> Inline {
        Inline {
            content: InlineKind::Equation {
                latex: Some(source.to_owned()),
                text: source.to_owned(),
                display: false,
            },
            ..text("", None)
        }
    }

    #[test]
    fn only_safe_equation_sources_from_json_get_delimiters() {
        let json = serde_json::to_string(&equation("a<b")).unwrap();
        let (md, html) = render(vec![serde_json::from_str(&json).unwrap()]);
        assert_eq!(md, r"<!-- docx-unsupported: m:oMath -->a\<b");
        assert!(html.contains("<!-- docx-unsupported: m:oMath -->a&lt;b"));
        for unsafe_text in [
            "",
            "a</b",
            "a<!--b",
            r"\href{javascript:alert(1)}{x}",
            r"\style{position:fixed}{x}",
            "a|b",
            "`",
            "a\nb",
            "\u{2028}",
            "$",
            r"\\$",
            r"E\",
            "50%",
            "{x=1",
            "x}",
            "[x](y)",
            " x",
            "x ",
            "  ",
        ] {
            let (md, html) = render(vec![text("$1", None), equation(unsafe_text)]);
            assert!(md.starts_with("$1<!-- docx-unsupported:"));
            assert!(html.contains("$1<!-- docx-unsupported:"));
        }
        assert_eq!(render(vec![equation(r"\\\$")]).0, r"$$\\\${}$$");
        assert_eq!(render(vec![equation(r"\$5+x")]).0, r"$$\$5+x$$");
        let (md, html) = render(vec![equation("0<a< b>1")]);
        assert!(md.contains("docx-unsupported") && html.contains("docx-unsupported"));
        let (md, html) = render(vec![equation("0<1< b>1")]);
        assert_eq!(md, "$0<1< b>1$");
        assert!(html.contains("$0&lt;1&lt; b&gt;1$"));
    }

    #[test]
    fn a_dollar_sign_in_a_link_or_an_author_never_pairs_with_an_equation() {
        let revised = Inline {
            link: link("https://a.test/?p=$1", None),
            revisions: vec![Revision {
                kind: RevisionKind::Insertion,
                author: Some("A$B".to_owned()),
                id: None,
                date: None,
            }],
            ..equation("x")
        };
        let (md, html) = render(vec![revised]);
        assert!(md.contains(r"[$x$](https://a.test/?p=\$1)"), "{md}");
        assert!(md.contains(r#"data-author="A&#36;B""#), "{md}");
        assert!(
            html.contains(r#"<a href="https://a.test/?p=&#36;1">$x$</a>"#),
            "{html}"
        );
        let (md, _) = render(vec![text("a", link("https://a.test/?p=$1", None))]);
        assert_eq!(md, "[a](https://a.test/?p=$1)");
    }

    #[test]
    fn an_equation_from_an_older_export_renders_as_it_did() {
        let json = r#"{"id":"a","anchor":{"kind":"paragraph","story":"body","paraId":"1"},"revisions":[],
            "kind":"unsupported","element":"m:oMath","altText":"x=1"}"#;
        let (md, html) = render(vec![text("$1 ", None), serde_json::from_str(json).unwrap()]);
        assert_eq!(md, "$1 <!-- docx-unsupported: m:oMath -->x=1");
        assert!(html.contains("<p>$1 <!-- docx-unsupported: m:oMath -->x=1</p>"));
    }

    #[test]
    fn inline_field_math_scopes_dollar_escaping_to_its_paragraph() {
        let field = field(CachedResult::Inline {
            inlines: vec![control(vec![equation("x")]), text("$4", None)],
        });
        let (md, html) = render(vec![
            text("$1", link("#price", None)),
            text("é", None),
            field,
            text("z", None),
        ]);
        assert_eq!(md, r"[\$1](#price)é $x$ \$4z");
        assert!(html.contains("&#36;1</a>é $x$ &#36;4z"));
    }

    #[test]
    fn dollars_beside_an_equation_keep_their_backslashes() {
        for (literal, markdown, cell) in [
            (r"\$5", r"\\\$5 $x$", r"\&#36;5 $x$"),
            ("a\\", r"a\\$x$", r"a\ $x$"),
            ("$", r"\$ $x$", "&#36; $x$"),
        ] {
            let (md, html) = render(vec![text(literal, None), equation("x")]);
            assert_eq!(md, markdown);
            assert!(html.contains(&format!("<p>{cell}</p>")), "{html}");
        }
    }

    #[test]
    fn only_the_paragraph_of_an_equation_escapes_its_dollars() {
        let blocks = vec![
            item_at(0, "$1.", vec![text("a ", None), equation("x")]),
            item_at(0, "$1.", vec![text("$2", None)]),
        ];
        let render = |blocks| {
            render_docx_markdown(&content(blocks), &MarkdownOptions::default())
                .unwrap()
                .markdown
        };
        let markdown = render(blocks.clone());
        assert!(markdown.contains(r"- \$1. a $x$"), "{markdown}");
        assert!(markdown.contains("- $1. $2"), "{markdown}");
        let html = render(vec![table(1, 2, blocks)]);
        assert!(html.contains("<p>&#36;1. a $x$</p>"), "{html}");
        assert!(html.contains("<p>$1. $2</p>"), "{html}");
    }

    #[test]
    fn text_before_a_hidden_run_keeps_its_distance_from_an_equation() {
        let (md, _) = render(vec![
            text("a", None),
            hidden(text(" secret ", None)),
            equation("x"),
        ]);
        assert_eq!(md, "a $x$");
    }

    #[test]
    fn math_escapes_image_alt_text() {
        let image = Inline {
            content: InlineKind::Image {
                alt_text: Some("$6".to_owned()),
                relationship_id: None,
                part: None,
                external_target: None,
                drawing: None,
            },
            ..text("", None)
        };
        let (md, html) = render(vec![equation("x"), image]);
        assert_eq!(md, r"$x$![\$6]()");
        assert!(html.contains(r#"$x$<img alt="&#36;6">"#));
    }

    #[test]
    fn script_destinations_are_never_linked_whatever_their_encoding() {
        for href in [
            "javascript&#58;alert(1)",
            "javascript:alert(1)",
            "JaVaScRiPt:alert(1)",
            "java&#x09;script:alert(1)",
            "java&Tab;script:alert(1)",
            "&#106;avascript:alert(1)",
            "&#x6A;avascript:alert(1)",
            "&#0000106avascript:alert(1)",
            "javascript&colon;alert(1)",
            "javascript&amp;#58;alert(1)",
            "javascript%3Aalert(1)",
            "%6Aavascript:alert(1)",
            " javascript:alert(1)",
            "\tjavascript:alert(1)",
            "\u{1}javascript:alert(1)",
            "java\nscript:alert(1)",
            "java\u{0}script:alert(1)",
            "vbscript:msgbox(1)",
            "data:text/html,<script>alert(1)</script>",
            "file:///etc/passwd",
        ] {
            let (markdown, html) = render(vec![text("click", link(href, None))]);
            assert_eq!(markdown, "click", "{href:?}");
            assert_eq!(
                html, "<table>\n<tr><td colspan=\"2\"><p>click</p></td></tr>\n</table>",
                "{href:?}"
            );
        }
    }

    #[test]
    fn allowed_destinations_are_encoded_against_entity_decoding() {
        let (markdown, html) = render(vec![text(
            "go",
            link("https://example.com/a b?x=(1)&y=<2>", None),
        )]);
        assert_eq!(
            markdown,
            "[go](https://example.com/a%20b?x=%281%29&amp;y=%3C2%3E)"
        );
        assert!(
            html.contains(r#"<a href="https://example.com/a%20b?x=%281%29&amp;y=%3C2%3E">go</a>"#),
            "{html}"
        );
        assert_eq!(
            render(vec![text("q", link("https://a.test/?a=1&b=2", None))]).0,
            "[q](https://a.test/?a=1&amp;b=2)"
        );
        for (href, expected) in [
            ("#_Toc1", "[go](#_Toc1)"),
            ("MAILTO:a@example.com", "[go](MAILTO:a@example.com)"),
            (
                "https://a.test/?q=&#58;",
                "[go](https://a.test/?q=&amp;#58;)",
            ),
            ("http://example.com", "[go](http://example.com)"),
        ] {
            assert_eq!(render(vec![text("go", link(href, None))]).0, expected);
        }
    }

    #[test]
    fn titles_and_alt_text_stay_on_one_line_and_inert() {
        let tooltip =
            "tip\n\n<img src=x onerror=alert(1)>\n\n</a><script>alert(1)</script>\u{2028}&amp;";
        let (markdown, html) = render(vec![text(
            "Link",
            link("https://example.com", Some(tooltip)),
        )]);
        assert_eq!(
            markdown,
            r#"[Link](https://example.com "tip  \<img src=x onerror=alert(1)\>  \</a\>\<script\>alert(1)\</script\> \&amp;")"#
        );
        assert!(
            html.contains(r#"title="tip  &lt;img src=x onerror=alert(1)&gt;  &lt;/a&gt;&lt;script&gt;alert(1)&lt;/script&gt; &amp;amp;""#),
            "{html}"
        );
        let image = Inline {
            content: InlineKind::Image {
                alt_text: Some(
                    "</a><script>alert(1)</script>\n\n<img src=x onerror=alert(1)>".to_owned(),
                ),
                relationship_id: None,
                part: None,
                external_target: None,
                drawing: None,
            },
            ..text("", None)
        };
        let (markdown, html) = render(vec![image]);
        assert_eq!(
            markdown,
            r"![\</a\>\<script\>alert(1)\</script\>  \<img src=x onerror=alert(1)\>]()"
        );
        assert!(
            html.contains(r#"<img alt="&lt;/a&gt;&lt;script&gt;alert(1)&lt;/script&gt;  &lt;img src=x onerror=alert(1)&gt;">"#),
            "{html}"
        );
    }

    #[test]
    fn document_text_cannot_open_a_block() {
        let (markdown, html) = render(vec![text(
            "a\n\n<img src=x onerror=alert(1)>\r\n# b\u{2029}[x](javascript:alert(1))",
            None,
        )]);
        assert_eq!(
            markdown,
            r"a  \<img src=x onerror=alert(1)\>  # b \[x\](javascript:alert(1))"
        );
        assert!(!markdown.contains('\n'));
        assert_eq!(
            html,
            "<table>\n<tr><td colspan=\"2\"><p>a  &lt;img src=x onerror=alert(1)&gt;  # b [x](javascript:alert(1))</p></td></tr>\n</table>"
        );
    }

    #[test]
    fn long_names_after_an_ampersand_decode_in_linear_time() {
        let href = format!("https://example.test/?x=1&{}=1", "A".repeat(1 << 20));
        assert_eq!(effective_destination(&href).as_deref(), Some(href.as_str()));
        assert_eq!(entities_decoded("&newlinex&verbarx&amp"), "\nx|x&");
    }

    #[test]
    fn oversized_blocks_stop_rendering_at_the_budget() {
        let max_bytes = 1_024;
        let cell = || vec![paragraph(vec![text("cell", None)])];
        for block in [
            paragraph(vec![text(&"x".repeat(1 << 22), None)]),
            table(20_000, 1, cell()),
            table(20_000, 2, cell()),
        ] {
            let mut renderer = Renderer {
                max_bytes,
                ..Renderer::default()
            };
            let partial = renderer.render_block(&block, None).len();
            assert!(partial < 4 * max_bytes, "{partial}");
            let is_table = matches!(block.content, BlockKind::Table { .. });
            let markdown = render_docx_markdown(
                &content(vec![paragraph(vec![text("kept", None)]), block]),
                &MarkdownOptions {
                    max_bytes: Some(max_bytes as u32),
                    ..Default::default()
                },
            )
            .unwrap();
            assert!(markdown.truncated);
            if is_table {
                let cells = markdown.markdown.matches("cell").count();
                assert!(cells > 0);
                assert_eq!(markdown.anchors.len(), 2 + cells);
            } else {
                assert_eq!(markdown.anchors.len(), 1);
            }
            assert!(markdown.markdown.contains("kept"), "{}", markdown.markdown);
        }
    }

    #[test]
    fn text_before_a_link_cannot_make_it_an_image() {
        let (markdown, _) = render(vec![
            text("see!", None),
            text("Docs", link("https://example.test/pixel", None)),
        ]);
        assert_eq!(markdown, r"see\![Docs](https://example.test/pixel)");
    }

    #[test]
    fn page_labels_cannot_close_or_extend_their_comment() {
        assert_eq!(page_label("-3-"), "%2D3%2D");
        assert_eq!(page_label("iv"), "iv");
        assert_eq!(page_label("--> <b>"), "%2D%2D%3E%20%3Cb%3E");
        assert_eq!(page_label("\u{4E00}"), "%E4%B8%80");
    }
}
