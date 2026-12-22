//! Markdown rendering of structured content: slide sections, title placeholders as headings,
//! paragraphs, literal list markers, tables, placeholders for unrepresented objects, and notes
//! and comments when exported. Tables Markdown cannot express are rendered as HTML, whose text is
//! entity-escaped rather than Markdown-escaped. Nothing is evaluated or fetched.

use std::collections::{BTreeSet, HashMap, HashSet};
use std::fmt::Write as _;

use super::*;

/// Renders Markdown within `options.max_bytes`, stopping between blocks or table rows.
pub fn render_pptx_markdown(
    content: &PptxStructuredContent,
    options: &PptxMarkdownOptions,
) -> Result<PptxMarkdownContent, ExportFailure> {
    render(content, options).map(|(rendered, _)| rendered)
}

/// The rendering and the bytes of block text it built on the way.
fn render(
    content: &PptxStructuredContent,
    options: &PptxMarkdownOptions,
) -> Result<(PptxMarkdownContent, usize), ExportFailure> {
    let max_bytes = byte_limit(options.max_bytes)?;
    validate(content)?;
    let mut renderer = Renderer {
        output: String::new(),
        anchors: Vec::new(),
        lossy: BTreeSet::new(),
        diagnostics: content.diagnostics.clone(),
        max_bytes,
        truncated: false,
        in_list: false,
        cut: false,
        built: 0,
    };
    'slides: for (index, slide) in content.slides.iter().enumerate() {
        let cut_in_shapes = content.truncated
            && index + 1 == content.slides.len()
            && slide.notes.is_none()
            && slide.comments.is_empty();
        if !renderer.slide(slide) || !renderer.shapes(&slide.shapes, cut_in_shapes) {
            break;
        }
        if let Some(notes) = &slide.notes
            && !renderer.notes(notes)
        {
            break;
        }
        for (index, comment) in slide.comments.iter().enumerate() {
            if !renderer.comment(comment, index == 0) {
                break 'slides;
            }
        }
        renderer.end_list();
    }
    let mut diagnostics = renderer.diagnostics;
    for message in &renderer.lossy {
        diagnostics.push(ExportDiagnostic {
            code: ExportDiagnosticCode::MarkdownLossy,
            severity: ExportSeverity::Info,
            anchor: None,
            message: (*message).to_owned(),
        });
    }
    if renderer.truncated {
        diagnostics.push(ExportDiagnostic {
            code: ExportDiagnosticCode::Truncated,
            severity: ExportSeverity::Warning,
            anchor: None,
            message:
                "The Markdown stopped at its byte limit; content after this point is not included."
                    .to_owned(),
        });
    }
    let markdown = if renderer.output.is_empty() {
        String::new()
    } else {
        renderer.output.trim_end().to_owned() + "\n"
    };
    Ok((
        PptxMarkdownContent {
            markdown,
            anchors: renderer.anchors,
            diagnostics,
            truncated: content.truncated || renderer.truncated,
        },
        renderer.built,
    ))
}

fn invalid(message: impl Into<String>) -> ExportFailure {
    ExportFailure {
        code: ExportFailureCode::InvalidContent,
        target: None,
        message: message.into(),
    }
}

/// Shape nesting the renderer accepts.
const MAX_RENDER_DEPTH: usize = 128;
/// Records and metadata entries one rendering validates before it refuses the content.
const MAX_RENDER_RECORDS: usize = 16 * MAX_BLOCKS_LIMIT as usize;
/// Checks the schema, anchor ownership, unique ids and marks, cell order, merges and record limits.
/// Editable paragraphs tile their story in UTF-16 units unless truncated. In `sourcePart` stories,
/// anchors share the shape's part and hash and descend from their parent paths. Paragraph paths
/// and the run paths within each paragraph strictly increase.
fn validate(content: &PptxStructuredContent) -> Result<(), ExportFailure> {
    if content.schema_version != SCHEMA_VERSION {
        return Err(invalid(format!(
            "structured content schema version {} is not supported; expected {SCHEMA_VERSION}",
            content.schema_version
        )));
    }
    let mut validator = Validator {
        truncated: content.truncated,
        ..Validator::default()
    };
    for slide in &content.slides {
        validator.slide(slide)?;
    }
    for diagnostic in &content.diagnostics {
        validator.charge(1)?;
        if let Some(anchor) = &diagnostic.anchor {
            if let PptxAnchor::SourcePart { path, .. } = anchor {
                validator.charge(path.len())?;
            }
            ordered(anchor)?;
        }
    }
    Ok(())
}

fn range_of(anchor: &PptxAnchor) -> Option<TextSpan> {
    match anchor {
        PptxAnchor::Range(range) => Some(TextSpan {
            start: range.start,
            end: range.end,
        }),
        PptxAnchor::Notes { range, .. } | PptxAnchor::Comment { range, .. } => Some(*range),
        _ => None,
    }
}

fn ordered(anchor: &PptxAnchor) -> Result<(), ExportFailure> {
    match range_of(anchor) {
        Some(range) if range.end < range.start => Err(invalid(format!(
            "anchor range {}..{} ends before it starts",
            range.start, range.end
        ))),
        _ => Ok(()),
    }
}

fn units(text: &str) -> u32 {
    text.encode_utf16().count() as u32
}

#[derive(Default)]
struct Validator {
    ids: HashSet<String>,
    records: usize,
    /// Whether the content says it stopped at its limits, so a story may end early.
    truncated: bool,
}

impl Validator {
    fn charge(&mut self, entries: usize) -> Result<(), ExportFailure> {
        self.records = self.records.saturating_add(entries);
        if self.records > MAX_RENDER_RECORDS {
            return Err(ExportFailure {
                code: ExportFailureCode::LimitExceeded,
                target: None,
                message: format!(
                    "content may hold at most {MAX_RENDER_RECORDS} records and metadata entries"
                ),
            });
        }
        Ok(())
    }

    fn record(&mut self, id: &str) -> Result<(), ExportFailure> {
        self.charge(1)?;
        if !self.ids.insert(id.to_owned()) {
            return Err(invalid(format!("id {id:?} occurs more than once")));
        }
        Ok(())
    }

    fn slide(&mut self, slide: &ExportSlide) -> Result<(), ExportFailure> {
        self.record(&slide.id)?;
        let PptxAnchor::Slide { slide_id } = &slide.anchor else {
            return Err(invalid(format!(
                "slide {} is not anchored to a slide",
                slide.id
            )));
        };
        for shape in &slide.shapes {
            self.shape(shape, slide_id, 0)?;
        }
        if let Some(notes) = &slide.notes {
            self.record(&notes.id)?;
            let expected = PptxAnchor::Notes {
                slide_id: slide_id.clone(),
                range: TextSpan {
                    start: 0,
                    end: units(&notes.text),
                },
            };
            if notes.anchor != expected {
                return Err(invalid(format!(
                    "notes {} are not anchored to their text",
                    notes.id
                )));
            }
        }
        for comment in &slide.comments {
            self.record(&comment.id)?;
            let expected = PptxAnchor::Comment {
                slide_id: slide_id.clone(),
                comment_id: comment.comment_id.clone(),
                range: TextSpan {
                    start: 0,
                    end: units(&comment.text),
                },
            };
            if comment.anchor != expected {
                return Err(invalid(format!(
                    "comment {} is not anchored to its text",
                    comment.id
                )));
            }
        }
        Ok(())
    }

    fn shape(
        &mut self,
        shape: &ExportShape,
        slide_id: &str,
        depth: usize,
    ) -> Result<(), ExportFailure> {
        self.record(&shape.id)?;
        if depth >= MAX_RENDER_DEPTH {
            return Err(invalid(format!(
                "shapes nest deeper than {MAX_RENDER_DEPTH} levels"
            )));
        }
        match (&shape.anchor, shape.kind) {
            (PptxAnchor::SourcePart { path, .. }, ExportShapeKind::Unknown) => {
                self.charge(path.len())?;
            }
            (
                PptxAnchor::Shape {
                    slide_id: owner, ..
                },
                kind,
            ) if owner == slide_id && kind != ExportShapeKind::Unknown => {}
            _ => {
                return Err(invalid(format!(
                    "shape {} is not anchored to itself on its slide",
                    shape.id
                )));
            }
        }
        if let Some(object) = &shape.object {
            self.record(&object.id)?;
            self.charge(
                object.relationship_ids.len() + object.parts.len() + object.external_targets.len(),
            )?;
        }
        for story in &shape.stories {
            self.story(story, &shape.anchor)?;
        }
        if let Some(table) = &shape.table {
            self.table(table, &shape.anchor)?;
        }
        for child in &shape.children {
            self.shape(child, slide_id, depth + 1)?;
        }
        Ok(())
    }

    fn table(
        &mut self,
        table: &ExportTable,
        shape_anchor: &PptxAnchor,
    ) -> Result<(), ExportFailure> {
        let rows = table.rows.len() as u64;
        let cell_at = |row: u32, column: u32| {
            let cells = &table.rows.get(row as usize)?.cells;
            let index = cells
                .binary_search_by_key(&column, |cell| cell.column)
                .ok()?;
            cells.get(index)
        };
        for (row_index, row) in table.rows.iter().enumerate() {
            for (index, cell) in row.cells.iter().enumerate() {
                self.record(&cell.id)?;
                let fits = cell.row as usize == row_index
                    && index
                        .checked_sub(1)
                        .is_none_or(|previous| row.cells[previous].column < cell.column)
                    && cell.column < table.columns
                    && cell.grid_span > 0
                    && cell.row_span > 0
                    && u64::from(cell.column) + u64::from(cell.grid_span)
                        <= u64::from(table.columns)
                    && u64::from(cell.row) + u64::from(cell.row_span) <= rows;
                let origin = match cell.merge_origin {
                    None => true,
                    Some(origin) => {
                        cell.merged
                            && cell_at(origin.row, origin.column).is_some_and(|owner| {
                                !owner.merged
                                    && (owner.row, owner.column) != (cell.row, cell.column)
                                    && owner.row <= cell.row
                                    && owner.column <= cell.column
                                    && owner.row + owner.row_span > cell.row
                                    && owner.column + owner.grid_span > cell.column
                            })
                    }
                };
                if !fits || !origin {
                    return Err(invalid(format!(
                        "table cell {} does not fit its table's grid",
                        cell.id
                    )));
                }
                match &cell.story {
                    Some(_) if matches!(shape_anchor, PptxAnchor::SourcePart { .. }) => {
                        return Err(invalid("a sourcePart table cannot contain cell stories"));
                    }
                    Some(story) => {
                        if cell.anchor != story.anchor {
                            return Err(invalid(format!(
                                "table cell {} is not anchored to its story",
                                cell.id
                            )));
                        }
                        self.story(story, shape_anchor)?;
                    }
                    None if cell.anchor != *shape_anchor => {
                        return Err(invalid(format!(
                            "table cell {} is not anchored to its table",
                            cell.id
                        )));
                    }
                    None => {}
                }
            }
        }
        Ok(())
    }

    fn source_child<'a>(
        &mut self,
        parent: &PptxAnchor,
        child: &'a PptxAnchor,
        previous: &[u32],
    ) -> Result<&'a [u32], ExportFailure> {
        if let PptxAnchor::SourcePart {
            part,
            part_sha256,
            path,
        } = child
            && let PptxAnchor::SourcePart {
                part: owner,
                part_sha256: hash,
                path: prefix,
            } = parent
            && part == owner
            && part_sha256 == hash
            && path.len() > prefix.len()
            && path.starts_with(prefix)
        {
            self.charge(path.len())?;
            if path.as_slice() <= previous {
                return Err(invalid("source text paths are out of order"));
            }
            return Ok(path);
        }
        Err(invalid("source text is not anchored within its parent"))
    }

    fn story(
        &mut self,
        story: &ExportStory,
        shape_anchor: &PptxAnchor,
    ) -> Result<(), ExportFailure> {
        self.record(&story.id)?;
        let PptxAnchor::Shape { slide_id, shape_id } = shape_anchor else {
            self.source_child(shape_anchor, &story.anchor, &[])?;
            let mut previous_paragraph: &[u32] = &[];
            for paragraph in &story.paragraphs {
                self.record(&paragraph.id)?;
                previous_paragraph =
                    self.source_child(&story.anchor, &paragraph.anchor, previous_paragraph)?;
                self.charge(paragraph.runs.len())?;
                let mut previous_run: &[u32] = &[];
                for run in &paragraph.runs {
                    previous_run = self.source_child(&paragraph.anchor, &run.anchor, previous_run)?;
                    validate_marks(run, paragraph)?;
                }
            }
            return Ok(());
        };
        let text_of = |anchor: &PptxAnchor| match anchor {
            PptxAnchor::Range(range)
                if &range.slide_id == slide_id && &range.shape_id == shape_id =>
            {
                Some((
                    range.story_id.clone(),
                    TextSpan {
                        start: range.start,
                        end: range.end,
                    },
                ))
            }
            _ => None,
        };
        let Some((story_id, span)) = text_of(&story.anchor).filter(|(_, span)| span.start == 0)
        else {
            return Err(invalid(format!(
                "story {} is not anchored to its shape's text",
                story.id
            )));
        };
        let mut previous_end: Option<u32> = None;
        for paragraph in &story.paragraphs {
            self.record(&paragraph.id)?;
            let range = match text_of(&paragraph.anchor) {
                Some((id, range)) if id == story_id => range,
                _ => {
                    return Err(invalid(format!(
                        "paragraph {} is not anchored in its story",
                        paragraph.id
                    )));
                }
            };
            let expected_start = previous_end.map_or(0, |end| u64::from(end) + 1);
            if range.start > range.end
                || range.end > span.end
                || u64::from(range.start) != expected_start
            {
                return Err(invalid(format!(
                    "paragraph {} is out of order or outside its story",
                    paragraph.id
                )));
            }
            previous_end = Some(range.end);
            let mut at = range.start;
            self.charge(paragraph.runs.len())?;
            for run in &paragraph.runs {
                validate_marks(run, paragraph)?;
                let run_range = match text_of(&run.anchor) {
                    Some((id, run_range)) if id == story_id => run_range,
                    _ => {
                        return Err(invalid(format!(
                            "a run of paragraph {} is not anchored in its story",
                            paragraph.id
                        )));
                    }
                };
                let length = match &run.content {
                    ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } => units(text),
                    ExportRunKind::LineBreak => 1,
                    ExportRunKind::Unsupported { .. } => 0,
                };
                if run_range.start != at
                    || run_range.end < run_range.start
                    || run_range.end - run_range.start != length
                {
                    return Err(invalid(format!(
                        "a run of paragraph {} does not match its range",
                        paragraph.id
                    )));
                }
                at = run_range.end;
            }
            if at != range.end {
                return Err(invalid(format!(
                    "the runs of paragraph {} do not cover its range",
                    paragraph.id
                )));
            }
        }
        if !self.truncated && previous_end.unwrap_or(0) != span.end {
            return Err(invalid(format!(
                "the paragraphs of story {} do not cover its text",
                story.id
            )));
        }
        Ok(())
    }
}

fn validate_marks(run: &ExportRun, paragraph: &ExportParagraph) -> Result<(), ExportFailure> {
    if run.marks.as_deref().is_some_and(repeats_a_mark) {
        return Err(invalid(format!(
            "a run of paragraph {} carries a formatting mark more than once",
            paragraph.id
        )));
    }
    Ok(())
}

/// Whether `marks` holds a kind of mark more than once.
fn repeats_a_mark(marks: &[ExportMark]) -> bool {
    let mut seen = 0_u8;
    marks.iter().any(|mark| {
        let bit = 1_u8
            << match mark {
                ExportMark::Bold => 0,
                ExportMark::Italic => 1,
                ExportMark::Underline { .. } => 2,
                ExportMark::Superscript => 3,
                ExportMark::Subscript => 4,
                ExportMark::SmallCaps => 5,
                ExportMark::AllCaps => 6,
            };
        let repeated = seen & bit != 0;
        seen |= bit;
        repeated
    })
}

struct Renderer {
    output: String,
    anchors: Vec<MarkdownAnchor>,
    lossy: BTreeSet<&'static str>,
    diagnostics: Vec<ExportDiagnostic>,
    max_bytes: usize,
    truncated: bool,
    in_list: bool,
    /// Whether the block being built stopped early because it cannot fit.
    cut: bool,
    /// Bytes of block text built, kept or not.
    built: usize,
}

struct Checkpoint {
    output: usize,
    anchors: usize,
    lossy: BTreeSet<&'static str>,
    in_list: bool,
}

/// Whether `ch` ends a line in Markdown or in a browser's text layout.
fn is_line_break(ch: char) -> bool {
    matches!(ch, '\r' | '\n' | '\u{2028}' | '\u{2029}')
}

/// Text safe inside a one-line HTML comment.
fn comment_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for ch in text.replace("--", "- -").chars() {
        match ch {
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            ch if is_line_break(ch) => output.push(' '),
            ch => output.push(ch),
        }
    }
    output
}

/// Escapes Markdown and HTML syntax in document text and puts it on one line, including a
/// trailing `!` that a following link would turn into an image.
fn escape(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut chars = text.chars().peekable();
    while let Some(ch) = chars.next() {
        if is_line_break(ch) {
            output.push(' ');
            continue;
        }
        let entity = ch == '&'
            && chars
                .peek()
                .is_some_and(|next| next.is_ascii_alphanumeric() || *next == '#');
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

/// Escapes document text for HTML element content.
fn html_text(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    for ch in text.chars() {
        match ch {
            '&' => output.push_str("&amp;"),
            '<' => output.push_str("&lt;"),
            '>' => output.push_str("&gt;"),
            ch if is_line_break(ch) => output.push(' '),
            ch => output.push(ch),
        }
    }
    output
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
            ch => output.push(ch),
        }
    }
    output
}

/// Link schemes rendered as links, the same as the DOCX and XLSX renderers.
const LINK_SCHEMES: [&str; 3] = ["http", "https", "mailto"];

/// `href` when the scheme a browser would read from it is allowed.
fn safe_href(href: &str) -> Option<&str> {
    let effective = effective_href(href)?;
    let (scheme, _) = effective.split_once(':')?;
    LINK_SCHEMES.contains(&scheme).then_some(href)
}

/// Rounds of decoding after which a still-changing link target is refused.
const MAX_DECODE_ROUNDS: usize = 8;

/// All of `href` as a browser reads its scheme: character references and percent escapes
/// decoded until stable, whitespace and controls (which browsers strip or skip) removed,
/// lowercased. `None` when decoding does not settle within [`MAX_DECODE_ROUNDS`].
fn effective_href(href: &str) -> Option<String> {
    let mut current = href.to_owned();
    for _ in 0..MAX_DECODE_ROUNDS {
        let decoded = percent_decoded(&references_decoded(&current));
        if decoded == current {
            return Some(
                current
                    .chars()
                    .filter(|ch| !ch.is_whitespace() && !ch.is_control())
                    .collect::<String>()
                    .to_ascii_lowercase(),
            );
        }
        current = decoded;
    }
    None
}

/// Named character references that spell URL syntax, whitespace or markup.
const NAMED_REFERENCES: [(&str, char); 28] = [
    ("AMP", '&'),
    ("GT", '>'),
    ("LT", '<'),
    ("NewLine", '\n'),
    ("QUOT", '"'),
    ("Tab", '\t'),
    ("amp", '&'),
    ("apos", '\''),
    ("bsol", '\\'),
    ("colon", ':'),
    ("comma", ','),
    ("commat", '@'),
    ("equals", '='),
    ("excl", '!'),
    ("gt", '>'),
    ("lowbar", '_'),
    ("lpar", '('),
    ("lt", '<'),
    ("nbsp", '\u{a0}'),
    ("num", '#'),
    ("percnt", '%'),
    ("period", '.'),
    ("plus", '+'),
    ("quest", '?'),
    ("quot", '"'),
    ("rpar", ')'),
    ("semi", ';'),
    ("sol", '/'),
];

/// `text` with character references decoded as a browser would: numeric and named, with or
/// without the closing `;`.
fn references_decoded(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut rest = text;
    while let Some(start) = rest.find('&') {
        output.push_str(&rest[..start]);
        let tail = &rest[start + 1..];
        match reference(tail) {
            Some((ch, length)) => {
                output.push(ch);
                rest = &tail[length..];
                rest = rest.strip_prefix(';').unwrap_or(rest);
            }
            None => {
                output.push('&');
                rest = tail;
            }
        }
    }
    output.push_str(rest);
    output
}

/// The character the reference after an `&` spells, with the bytes its number or name takes.
fn reference(text: &str) -> Option<(char, usize)> {
    if let Some(number) = text.strip_prefix('#') {
        let (digits, radix, prefix) = match number.strip_prefix(['x', 'X']) {
            Some(hex) => (hex, 16, 2),
            None => (number, 10, 1),
        };
        let length = digits
            .find(|ch: char| !ch.is_digit(radix))
            .unwrap_or(digits.len());
        if length == 0 {
            return None;
        }
        let value = u32::from_str_radix(&digits[..length], radix)
            .ok()
            .filter(|value| *value != 0)
            .and_then(char::from_u32)
            .unwrap_or('\u{fffd}');
        return Some((value, prefix + length));
    }
    NAMED_REFERENCES
        .iter()
        .filter(|(name, _)| text.starts_with(name))
        .max_by_key(|(name, _)| name.len())
        .map(|(name, ch)| (*ch, name.len()))
}

fn percent_decoded(text: &str) -> String {
    let bytes = text.as_bytes();
    let mut output = Vec::with_capacity(bytes.len());
    let mut index = 0;
    while index < bytes.len() {
        let hex = bytes
            .get(index + 1..index + 3)
            .and_then(|hex| std::str::from_utf8(hex).ok())
            .and_then(|hex| u8::from_str_radix(hex, 16).ok());
        match (bytes[index], hex) {
            (b'%', Some(byte)) => {
                output.push(byte);
                index += 3;
            }
            (byte, _) => {
                output.push(byte);
                index += 1;
            }
        }
    }
    String::from_utf8_lossy(&output).into_owned()
}

/// Percent-encodes whitespace and controls in a link target. A Markdown destination also
/// percent-encodes what could end it early and writes `&` as `&amp;`, which Markdown decodes
/// back to `&`.
fn destination(href: &str, markdown: bool) -> String {
    let mut output = String::with_capacity(href.len());
    for ch in href.chars() {
        match ch {
            ch if ch.is_whitespace() || ch.is_control() => {
                let mut buffer = [0u8; 4];
                for byte in ch.encode_utf8(&mut buffer).bytes() {
                    let _ = write!(output, "%{byte:02X}");
                }
            }
            ch if !markdown => output.push(ch),
            '&' => output.push_str("&amp;"),
            '(' => output.push_str("%28"),
            ')' => output.push_str("%29"),
            '<' => output.push_str("%3C"),
            '>' => output.push_str("%3E"),
            '\\' => output.push_str("%5C"),
            '|' => output.push_str("%7C"),
            ch => output.push(ch),
        }
    }
    output
}

/// Escapes the pipes a Markdown table cell would otherwise split at.
fn escape_pipes(text: &str) -> String {
    let mut output = String::with_capacity(text.len());
    let mut backslashes = 0usize;
    for ch in text.chars() {
        if ch == '|' && backslashes.is_multiple_of(2) {
            output.push('\\');
        }
        backslashes = if ch == '\\' { backslashes + 1 } else { 0 };
        output.push(ch);
    }
    output
}

/// Escapes what would open a block construct at the start of a trimmed line.
fn line_start(text: String) -> String {
    let digits = text.chars().take_while(char::is_ascii_digit).count();
    if digits > 0
        && digits <= 9
        && text[digits..].starts_with(['.', ')'])
        && (text.len() == digits + 1 || text[digits + 1..].starts_with([' ', '\t']))
    {
        return format!("{}\\{}", &text[..digits], &text[digits..]);
    }
    if text.starts_with(['-', '+', '=', '#']) {
        return format!("\\{text}");
    }
    text
}

/// Escaped `text` at the start of a line, its leading spaces and tabs kept as no-break spaces,
/// which cannot indent a code block, and what follows escaped against opening a block.
fn indented_line_start(text: &str) -> String {
    let rest = text.trim_start_matches([' ', '\t']);
    let mut output = String::with_capacity(text.len() + 8);
    for ch in text[..text.len() - rest.len()].chars() {
        output.push_str(if ch == '\t' {
            "\u{a0}\u{a0}\u{a0}\u{a0}"
        } else {
            "\u{a0}"
        });
    }
    output + &line_start(rest.to_owned())
}

fn is_ordered_marker(marker: &str) -> bool {
    let digits = marker.chars().take_while(char::is_ascii_digit).count();
    (1..=9).contains(&digits) && digits + 1 == marker.len() && marker.ends_with(['.', ')'])
}

fn is_title(shape: &ExportShape) -> bool {
    shape.placeholder.as_ref().is_some_and(|placeholder| {
        matches!(
            placeholder.placeholder_type.as_deref(),
            Some("title" | "ctrTitle")
        )
    })
}

fn has_text(paragraph: &ExportParagraph) -> bool {
    paragraph.runs.iter().any(|run| match &run.content {
        ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } => !text.is_empty(),
        ExportRunKind::LineBreak | ExportRunKind::Unsupported { .. } => true,
    })
}

fn story_text(story: &ExportStory) -> bool {
    story.paragraphs.iter().any(has_text)
}

fn blank_run(run: &ExportRun) -> bool {
    match &run.content {
        ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } => text.trim().is_empty(),
        ExportRunKind::LineBreak => true,
        ExportRunKind::Unsupported { .. } => false,
    }
}

/// The fewest bytes `text` escapes to: a line separator, three bytes, becomes one space and
/// nothing else shrinks.
fn least(text: &str) -> usize {
    text.len() / 3
}

/// The fewest bytes runs render to with whitespace trimmed at line starts: their text, a unit per
/// line break and the comment an unsupported inline leaves.
fn least_runs(runs: &[ExportRun]) -> usize {
    let mut line_start = true;
    let mut total = 0usize;
    for run in runs {
        let bytes = match &run.content {
            ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } if line_start => {
                least(text.trim_start())
            }
            ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } => least(text),
            ExportRunKind::LineBreak => 1,
            ExportRunKind::Unsupported { element } => least(element),
        };
        line_start = run.content == ExportRunKind::LineBreak || (line_start && bytes == 0);
        total = total.saturating_add(bytes);
    }
    total
}

fn least_row(row: &ExportTableRow) -> usize {
    row.cells
        .iter()
        .filter(|cell| !cell.merged)
        .map(|cell| {
            cell.story
                .iter()
                .flat_map(|story| &story.paragraphs)
                .fold(3usize, |least, paragraph| {
                    least.saturating_add(least_runs(&paragraph.runs))
                })
        })
        .fold(0, usize::saturating_add)
}

fn table_rows(table: &ExportTable, truncated: bool) -> &[ExportTableRow] {
    let rows = table.rows.as_slice();
    if !truncated || rows.len() < 2 {
        return rows;
    }
    let (last, previous) = rows.split_last().unwrap();
    if last.cells.iter().any(|cell| {
        cell.story.as_ref().is_some_and(|story| {
            let end = story.paragraphs.last().and_then(|p| range_of(&p.anchor));
            range_of(&story.anchor).is_some_and(|span| end.map_or(0, |p| p.end) < span.end)
        })
    }) {
        return previous;
    }
    if last.cells.len() < table.columns as usize {
        let mut spans: Vec<_> = rows
            .iter()
            .flat_map(|row| &row.cells)
            .filter(|cell| cell.row as usize + cell.row_span as usize == rows.len())
            .map(|cell| (cell.column, cell.column + cell.grid_span))
            .collect();
        spans.sort_unstable();
        let mut covered = 0;
        for (start, end) in spans {
            if start > covered {
                return previous;
            }
            covered = covered.max(end);
        }
        if covered < table.columns {
            return previous;
        }
    }
    rows
}

fn pipe_cell(cell: &ExportTableCell) -> bool {
    !cell.merged
        && cell.grid_span == 1
        && cell.row_span == 1
        && cell.story.as_ref().is_none_or(|story| {
            story.paragraphs.iter().filter(|p| has_text(p)).count() <= 1
                && story.paragraphs.iter().all(|paragraph| {
                    paragraph.list.is_none()
                        && paragraph
                            .runs
                            .iter()
                            .all(|run| run.content != ExportRunKind::LineBreak)
                })
        })
}

/// Defer rowspan attributes until the last kept row is known. Reserve their bytes when
/// the span first reaches two rows and whenever it gains a digit.
#[derive(Default)]
struct RowSpans<'a> {
    positions: Vec<(usize, &'a ExportTableCell)>,
    growth: HashMap<usize, usize>,
}

impl<'a> RowSpans<'a> {
    fn record(&mut self, offset: usize, cell: &'a ExportTableCell) {
        self.positions.push((offset, cell));
        let row = cell.row as usize;
        *self.growth.entry(row + 1).or_default() += r#" rowspan="2""#.len();
        let mut height = 10_u64;
        while height <= u64::from(cell.row_span) {
            *self.growth.entry(row + height as usize - 1).or_default() += 1;
            height *= 10;
        }
    }

    fn finish(self, output: &mut String, rows: usize) {
        let Some(&(start, first)) = self.positions.first() else {
            return;
        };
        if first.row as usize >= rows {
            return;
        }
        let tail = output.split_off(start);
        let mut previous = 0;
        for (offset, cell) in self.positions {
            if cell.row as usize >= rows {
                break;
            }
            output.push_str(&tail[previous..offset - start]);
            let span = walk::clipped_row_span(cell, rows);
            if span > 1 {
                let _ = write!(output, " rowspan=\"{span}\"");
            }
            previous = offset - start;
        }
        output.push_str(&tail[previous..]);
    }
}

fn object_label(kind: ExportObjectKind) -> &'static str {
    match kind {
        ExportObjectKind::Picture => "Picture",
        ExportObjectKind::Video => "Video",
        ExportObjectKind::Audio => "Audio",
        ExportObjectKind::Chart => "Chart",
        ExportObjectKind::SmartArt => "SmartArt",
        ExportObjectKind::EmbeddedObject => "Embedded object",
        ExportObjectKind::Unknown => "Unsupported content",
    }
}

fn alternative_text(shape: &ExportShape) -> Option<&str> {
    [shape.description.as_deref(), shape.title.as_deref()]
        .into_iter()
        .flatten()
        .find(|text| !text.trim().is_empty())
}

impl Renderer {
    fn checkpoint(&self) -> Checkpoint {
        Checkpoint {
            output: self.output.len(),
            anchors: self.anchors.len(),
            lossy: self.lossy.clone(),
            in_list: self.in_list,
        }
    }

    fn rollback(&mut self, checkpoint: Checkpoint) {
        self.truncated = true;
        self.output.truncate(checkpoint.output);
        self.anchors.truncate(checkpoint.anchors);
        self.lossy = checkpoint.lossy;
        self.in_list = checkpoint.in_list;
    }

    /// Appends `text` if it fits; otherwise marks the rendering truncated.
    fn push(&mut self, text: &str) -> bool {
        if self.truncated || self.output.len() + text.len() > self.max_bytes {
            self.truncated = true;
            return false;
        }
        self.output.push_str(text);
        true
    }

    /// Whether `pending` more bytes would run past the byte limit.
    fn over(&self, pending: usize) -> bool {
        self.output.len().saturating_add(pending) > self.max_bytes
    }

    /// Appends one rendered block, dropping the markers it recorded when it does not fit. A
    /// block whose text alone, `least` bytes, cannot fit is not rendered at all.
    fn block(&mut self, least: usize, render: impl FnOnce(&mut Self) -> String) -> bool {
        if self.truncated || self.over(least) {
            self.truncated = true;
            return false;
        }
        let checkpoint = self.checkpoint();
        let rendered = render(self);
        self.built += rendered.len();
        if !std::mem::take(&mut self.cut) && self.push(&rendered) {
            return true;
        }
        self.rollback(checkpoint);
        false
    }

    fn end_list(&mut self) {
        if self.in_list {
            self.in_list = false;
            self.push("\n");
        }
    }

    fn lossy(&mut self, message: &'static str) {
        self.lossy.insert(message);
    }

    /// The marker comment for a record, recorded with its anchor.
    fn marker(&mut self, anchor: &PptxAnchor) -> String {
        let marker = format!("pptx-export:{}", self.anchors.len());
        self.anchors.push(MarkdownAnchor {
            marker: marker.clone(),
            anchor: anchor.clone(),
        });
        format!("<!-- {marker} -->")
    }

    /// Output that leaves a list first separates itself from it.
    fn leave_list(&mut self) -> &'static str {
        if std::mem::take(&mut self.in_list) {
            "\n"
        } else {
            ""
        }
    }

    fn slide(&mut self, slide: &ExportSlide) -> bool {
        self.end_list();
        let name = slide.name.as_deref().filter(|name| !name.trim().is_empty());
        self.block(name.map_or(0, least), |renderer| {
            let mut heading = format!("## Slide {}", u64::from(slide.index) + 1);
            if let Some(name) = name {
                let _ = write!(heading, ": {}", escape(name));
            }
            if slide.hidden == Some(true) {
                heading.push_str(" (hidden)");
            }
            let marker = renderer.marker(&slide.anchor);
            format!("{marker}\n{heading}\n\n")
        })
    }

    fn shapes(&mut self, shapes: &[ExportShape], truncated: bool) -> bool {
        shapes.iter().enumerate().all(|(i, shape)| {
            let next = shapes.get(i + 1);
            self.shape(shape, next, truncated && next.is_none())
        })
    }

    fn shape(&mut self, shape: &ExportShape, next: Option<&ExportShape>, truncated: bool) -> bool {
        let paragraphs = shape.stories.iter().flat_map(|story| &story.paragraphs);
        let paired = shape.kind == ExportShapeKind::Shape
            && next.is_some_and(|choice| {
                choice.kind == ExportShapeKind::Unknown
                    && choice.id.strip_suffix(".c") == Some(shape.id.as_str())
            });
        if !paired || !paragraphs.clone().flat_map(|p| &p.runs).all(blank_run) {
            let title = is_title(shape);
            for paragraph in paragraphs.filter(|p| has_text(p)) {
                if !self.block(least_runs(&paragraph.runs), |renderer| {
                    renderer.paragraph(paragraph, title)
                }) {
                    return false;
                }
            }
        }
        if let Some(table) = &shape.table {
            let cut_here = truncated && shape.object.is_none() && shape.children.is_empty();
            if !self.table(&shape.anchor, table, cut_here) {
                return false;
            }
        }
        if let Some(object) = &shape.object
            && !self.block(alternative_text(shape).map_or(0, least), |renderer| {
                renderer.object(shape, object)
            })
        {
            return false;
        }
        self.shapes(&shape.children, truncated)
    }

    fn object(&mut self, shape: &ExportShape, object: &ExportObject) -> String {
        let leave = self.leave_list();
        let marker = self.marker(&shape.anchor);
        let body = match (object.kind, alternative_text(shape)) {
            (ExportObjectKind::Picture, alt) => {
                format!("![{}]()", escape(alt.unwrap_or("picture")))
            }
            (ExportObjectKind::Unknown, alt) => {
                let mut body = format!(
                    "<!-- pptx-unsupported: {} -->",
                    comment_text(&object.element)
                );
                if let Some(alt) = alt {
                    let _ = write!(body, "\n\\[{}\\]", escape(alt));
                }
                body
            }
            (kind, Some(alt)) => format!("\\[{}: {}\\]", object_label(kind), escape(alt)),
            (kind, None) => format!("\\[{}\\]", object_label(kind)),
        };
        format!("{leave}{marker}\n{body}\n\n")
    }

    fn paragraph(&mut self, paragraph: &ExportParagraph, title: bool) -> String {
        let title = title
            && (!matches!(paragraph.anchor, PptxAnchor::SourcePart { .. })
                || paragraph
                    .runs
                    .iter()
                    .any(|run| !matches!(run.content, ExportRunKind::Unsupported { .. })));
        let text = self.runs(&paragraph.runs, title);
        let mut output = String::new();
        match &paragraph.list {
            Some(list) if !title => {
                let indent = "    ".repeat(paragraph.level.min(8) as usize);
                let marker = self.list_marker(list);
                let anchor = self.marker(&paragraph.anchor);
                let _ = write!(
                    output,
                    "{indent}{anchor}\n{indent}{marker} {}\n",
                    line_start(text.trim_start().to_owned())
                );
                self.in_list = true;
            }
            _ => {
                output.push_str(self.leave_list());
                let anchor = self.marker(&paragraph.anchor);
                if title {
                    if paragraph.list.is_some() {
                        self.lossy("List markers of title paragraphs are not rendered.");
                    }
                    let _ = write!(output, "{anchor}\n### {}\n\n", text.trim_start());
                } else {
                    let _ = write!(
                        output,
                        "{anchor}\n{}\n\n",
                        line_start(text.trim_start().to_owned())
                    );
                }
            }
        }
        output
    }

    fn list_marker(&mut self, list: &ExportList) -> String {
        match list {
            ExportList::Bullet { .. } => "-".to_owned(),
            ExportList::Number { marker: None, .. } => {
                self.lossy("Unresolved list numbers are rendered as bullets.");
                "-".to_owned()
            }
            ExportList::Number {
                marker: Some(marker),
                ..
            } if is_ordered_marker(marker) => marker.clone(),
            ExportList::Number {
                marker: Some(marker),
                ..
            } => {
                self.lossy("List markers Markdown cannot number are kept as literal text.");
                format!("- {}", escape(marker))
            }
        }
    }

    /// The runs' Markdown, cut short once even without its leading whitespace it cannot fit. On a
    /// `single_line` line breaks become spaces; otherwise each line after a break is trimmed and
    /// escaped against opening a block.
    fn runs(&mut self, runs: &[ExportRun], single_line: bool) -> String {
        let mut output = String::new();
        let mut lead = None;
        let mut at_line_start = false;
        for run in runs {
            let broken = run.content == ExportRunKind::LineBreak;
            let mut rendered = if broken && single_line {
                " ".to_owned()
            } else {
                self.run(run, false)
            };
            if std::mem::take(&mut at_line_start) {
                let trimmed = rendered.trim_start();
                at_line_start = trimmed.is_empty();
                rendered = if at_line_start {
                    String::new()
                } else {
                    line_start(trimmed.to_owned())
                };
            }
            at_line_start |= broken && !single_line;
            if lead.is_none() && !rendered.trim_start().is_empty() {
                lead = Some(output.len() + rendered.len() - rendered.trim_start().len());
            }
            output.push_str(&rendered);
            if self.over(output.len() - lead.unwrap_or(output.len())) {
                self.cut = true;
                break;
            }
        }
        output
    }

    fn run(&mut self, run: &ExportRun, html: bool) -> String {
        let body = match &run.content {
            ExportRunKind::Text { text } | ExportRunKind::Field { text, .. } => {
                if html {
                    html_text(text)
                } else {
                    escape(text)
                }
            }
            ExportRunKind::LineBreak if html => "<br>".to_owned(),
            ExportRunKind::LineBreak => "\\\n".to_owned(),
            ExportRunKind::Unsupported { element } => {
                format!("<!-- pptx-unsupported: {} -->", comment_text(element))
            }
        };
        if body.is_empty()
            || !matches!(
                run.content,
                ExportRunKind::Text { .. } | ExportRunKind::Field { .. }
            )
        {
            return body;
        }
        let text = self.marked(body, run.marks.as_deref().unwrap_or_default(), html);
        match &run.link {
            None => text,
            Some(link) if !link.external => {
                self.lossy("Links within the presentation are rendered as plain text.");
                text
            }
            Some(link) => {
                match safe_href(&link.href) {
                    None => {
                        self.lossy("Link targets whose scheme is not http, https or mailto are not linked.");
                        text
                    }
                    Some(href) if html => {
                        format!(
                            "<a href=\"{}\">{text}</a>",
                            attribute(&destination(href, false))
                        )
                    }
                    Some(href) => format!("[{text}]({})", destination(href, true)),
                }
            }
        }
    }

    /// Wraps `text` in its marks, keeping surrounding whitespace outside Markdown delimiters.
    fn marked(&mut self, text: String, marks: &[ExportMark], html: bool) -> String {
        if marks.is_empty() || text.trim().is_empty() {
            return text;
        }
        let leading = text.len() - text.trim_start().len();
        let trailing = text.len() - text.trim_end().len();
        let mut core = text[leading..text.len() - trailing].to_owned();
        for mark in marks {
            core = match (mark, html) {
                (ExportMark::Bold, false) => format!("**{core}**"),
                (ExportMark::Bold, true) => format!("<strong>{core}</strong>"),
                (ExportMark::Italic, false) => format!("*{core}*"),
                (ExportMark::Italic, true) => format!("<em>{core}</em>"),
                (ExportMark::Underline { .. }, _) => format!("<u>{core}</u>"),
                (ExportMark::Superscript, _) => format!("<sup>{core}</sup>"),
                (ExportMark::Subscript, _) => format!("<sub>{core}</sub>"),
                (ExportMark::SmallCaps | ExportMark::AllCaps, _) => {
                    self.lossy("Capitalization is rendered as authored.");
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

    /// A pipe table when every shown cell is at most one line of text on an unmerged grid, and
    /// HTML otherwise.
    fn table(&mut self, anchor: &PptxAnchor, table: &ExportTable, truncated: bool) -> bool {
        let rows = table_rows(table, truncated);
        let simple = !rows.is_empty()
            && rows.iter().all(|row| {
                row.cells.len() == table.columns as usize && row.cells.iter().all(pipe_cell)
            });
        let start = self.checkpoint();
        let limit = self.max_bytes;
        let closing = if simple { "" } else { "</table>\n" };
        self.max_bytes = limit.saturating_sub(closing.len());
        let mut spans = RowSpans::default();
        let mut kept = 0;
        if self.block(0, |renderer| {
            let leave = renderer.leave_list();
            let marker = renderer.marker(anchor);
            let opening = if simple { "" } else { "<table>\n" };
            format!("{leave}{marker}\n{opening}")
        }) {
            for (index, row) in rows.iter().enumerate() {
                if let Some(extra) = spans.growth.remove(&index) {
                    self.max_bytes = self.max_bytes.saturating_sub(extra);
                }
                if !self.block(least_row(row), |renderer| {
                    if simple {
                        renderer.pipe_row(row, index == 0)
                    } else {
                        renderer.html_row(row, &mut spans)
                    }
                }) {
                    break;
                }
                kept += 1;
            }
        }
        self.max_bytes = limit;
        if self.truncated && kept < 2 {
            self.rollback(start);
            kept = 0;
        } else {
            let before = self.output.len();
            spans.finish(&mut self.output, kept);
            self.output.push_str(closing);
            if self.output.len() < limit {
                self.output.push('\n');
            }
            self.built += self.output.len() - before;
        }
        self.table_diagnostics(anchor, table, kept);
        !self.truncated
    }

    fn table_diagnostics(&mut self, anchor: &PptxAnchor, table: &ExportTable, kept: usize) {
        let shown = table.rows[..kept].iter().flat_map(|row| &row.cells);
        if kept < table.rows.len()
            && let PptxAnchor::Shape { slide_id, shape_id } = anchor
        {
            let stories: HashSet<_> = shown
                .clone()
                .filter_map(|cell| match &cell.anchor {
                    PptxAnchor::Range(range) => Some(range.story_id.as_str()),
                    _ => None,
                })
                .collect();
            self.diagnostics.retain(|diagnostic| {
                !matches!(&diagnostic.anchor, Some(PptxAnchor::Range(range))
                    if &range.slide_id == slide_id && &range.shape_id == shape_id
                        && !stories.contains(range.story_id.as_str()))
            });
        }
        for cell in shown.filter(|cell| cell.merged) {
            if cell.story.as_ref().is_some_and(story_text) {
                self.diagnostics.push(ExportDiagnostic {
                    code: ExportDiagnosticCode::MergeContinuationContentOmitted,
                    severity: ExportSeverity::Warning,
                    anchor: Some(cell.anchor.clone()),
                    message: "A merged-away table cell holds text PowerPoint does not show; the \
                              Markdown leaves it out."
                        .to_owned(),
                });
            }
        }
    }

    fn pipe_row(&mut self, row: &ExportTableRow, header: bool) -> String {
        let mut output = String::from("|");
        for cell in &row.cells {
            let mut text = String::new();
            for paragraph in cell
                .story
                .iter()
                .flat_map(|story| &story.paragraphs)
                .filter(|paragraph| has_text(paragraph))
            {
                text.push_str(&self.marker(&paragraph.anchor));
                text.push_str(&self.runs(&paragraph.runs, true));
            }
            let _ = write!(output, " {} |", escape_pipes(&text));
            if self.over(output.len()) {
                self.cut = true;
                return output;
            }
        }
        output.push('\n');
        if header {
            if self.over(output.len() + 2 + row.cells.len() * " --- |".len()) {
                self.cut = true;
                return output;
            }
            output.push('|');
            for _ in &row.cells {
                output.push_str(" --- |");
            }
            output.push('\n');
        }
        output
    }

    fn html_row<'a>(&mut self, row: &'a ExportTableRow, spans: &mut RowSpans<'a>) -> String {
        let mut output = String::from("<tr>");
        for cell in row.cells.iter().filter(|cell| !cell.merged) {
            output.push_str("<td");
            if cell.grid_span > 1 {
                let _ = write!(output, " colspan=\"{}\"", cell.grid_span);
            }
            if cell.row_span > 1 {
                spans.record(self.output.len() + output.len(), cell);
            }
            output.push('>');
            for paragraph in cell
                .story
                .iter()
                .flat_map(|story| &story.paragraphs)
                .filter(|paragraph| has_text(paragraph))
            {
                output.push_str(&self.marker(&paragraph.anchor));
                output.push_str("<p>");
                match &paragraph.list {
                    Some(ExportList::Bullet { character, .. })
                    | Some(ExportList::Number {
                        marker: Some(character),
                        ..
                    }) => {
                        let _ = write!(output, "{} ", html_text(character));
                    }
                    Some(ExportList::Number { marker: None, .. }) => {
                        self.lossy("Unresolved list numbers are left out of HTML tables.");
                    }
                    None => {}
                }
                for run in &paragraph.runs {
                    output.push_str(&self.run(run, true));
                    if self.over(output.len()) {
                        self.cut = true;
                        return output;
                    }
                }
                output.push_str("</p>");
            }
            output.push_str("</td>");
            if self.over(output.len()) {
                self.cut = true;
                return output;
            }
        }
        output.push_str("</tr>\n");
        output
    }

    fn notes(&mut self, notes: &ExportNotes) -> bool {
        self.end_list();
        let least = notes
            .text
            .chars()
            .filter(|ch| !ch.is_whitespace())
            .map(char::len_utf8)
            .sum();
        self.block(least, |renderer| {
            let marker = renderer.marker(&notes.anchor);
            let quoted = notes
                .text
                .split('\n')
                .map(|line| {
                    if line.trim().is_empty() {
                        ">".to_owned()
                    } else {
                        format!("> {}", indented_line_start(&escape(line)))
                    }
                })
                .collect::<Vec<_>>()
                .join("\n");
            format!("**Notes**\n\n{marker}\n{quoted}\n\n")
        })
    }

    fn comment(&mut self, comment: &ExportComment, first: bool) -> bool {
        if first {
            self.end_list();
        }
        self.block(least(comment.text.trim_start()), |renderer| {
            let heading = if first { "**Comments**\n\n" } else { "" };
            let marker = renderer.marker(&comment.anchor);
            let indent = if comment.parent_id.is_some() {
                "    "
            } else {
                ""
            };
            let mut attribution = Vec::new();
            if let Some(author) = &comment.author {
                attribution.push(format!("**{}**", escape(author)));
            }
            let details: Vec<String> = comment
                .date
                .iter()
                .map(|date| escape(date))
                .chain(comment.resolved.then(|| "resolved".to_owned()))
                .collect();
            if !details.is_empty() {
                attribution.push(format!("({})", details.join(", ")));
            }
            let text = comment
                .text
                .split('\n')
                .map(escape)
                .collect::<Vec<_>>()
                .join("<br>");
            let line = if attribution.is_empty() {
                indented_line_start(&text)
            } else {
                format!("{}: {text}", attribution.join(" "))
            };
            renderer.in_list = true;
            format!("{heading}{indent}{marker}\n{indent}- {line}\n")
        })
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::structured::walk::tests::{deck_with_shapes, deck_with_table, table_shape};

    fn exported(bytes: &[u8]) -> PptxStructuredContent {
        export_pptx_structured(bytes, &PptxExportOptions::default()).unwrap()
    }

    /// Slide 1 holding one text box whose single paragraph is `runs`.
    fn paragraph(runs: &str) -> PptxStructuredContent {
        exported(&deck_with_shapes(&format!(
            r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p>{runs}</a:p></p:txBody></p:sp>"#
        )))
    }

    fn rendered(content: &PptxStructuredContent, max_bytes: u32) -> (PptxMarkdownContent, usize) {
        render(
            content,
            &PptxMarkdownOptions {
                max_bytes: Some(max_bytes),
            },
        )
        .unwrap()
    }

    fn check_markers(content: &PptxMarkdownContent, limit: u32) {
        assert!(content.markdown.len() <= limit as usize);
        let mut markers = content.markdown.split("<!-- pptx-export:").skip(1);
        for (index, anchor) in content.anchors.iter().enumerate() {
            assert_eq!(anchor.marker, format!("pptx-export:{index}"));
            assert!(markers.next().unwrap().starts_with(&format!("{index} -->")));
        }
        assert_eq!(markers.next(), None);
    }

    fn check_cut(content: &PptxMarkdownContent, limit: u32) {
        check_markers(content, limit);
        assert!(content.truncated);
        assert!(
            content
                .diagnostics
                .iter()
                .any(|d| d.code == ExportDiagnosticCode::Truncated)
        );
    }

    #[test]
    fn markdown_keeps_more_whole_pipe_rows_than_the_same_json_limit() {
        let deck = deck_with_table(1_280);
        let limit = 16_384;
        let options = PptxExportOptions {
            max_bytes: Some(limit),
            ..Default::default()
        };
        let structured = export_pptx_structured(&deck, &options).unwrap();
        assert!(structured.truncated);
        assert!(serde_json::to_vec(&structured).unwrap().len() <= limit as usize);
        let table = structured.slides[0].shapes[0].table.as_ref().unwrap();
        let content = export_pptx_markdown(&deck, &options).unwrap();
        check_cut(&content, limit);
        let text = &content.markdown;
        assert!(text.contains("| --- | --- |\n") && !text.contains("<table>"));
        let count = text.matches("right ").count();
        assert!(count > table.rows.len() * 5);
        assert_eq!(text.matches("left ").count(), count);
        assert!(text.ends_with(&format!("right {} |\n", count - 1)));
        assert_eq!(content.anchors.len(), 2 + 2 * count);
        let large = export_pptx_markdown(
            &deck,
            &PptxExportOptions {
                max_bytes: Some(1 << 20),
                ..Default::default()
            },
        )
        .unwrap();
        check_markers(&large, 1 << 20);
        assert!(large.markdown.contains("right 1279 |\n"));
    }

    #[test]
    fn markdown_closes_a_partial_html_table_and_clips_the_crossing_merge() {
        let deck = deck_with_shapes(&table_shape(300, true));
        let limit = 2_048;
        let options = PptxExportOptions {
            max_bytes: Some(limit),
            ..Default::default()
        };
        let content = export_pptx_markdown(&deck, &options).unwrap();
        check_cut(&content, limit);
        let text = &content.markdown;
        let kept = text.matches("<tr>").count();
        assert!((10..100).contains(&kept));
        assert_eq!(text.matches("</tr>").count(), kept);
        assert!(text.contains(&format!(r#"rowspan="{kept}""#)));
        assert!(text.ends_with(&format!("right {}</p></td></tr>\n</table>\n", kept - 1)));
        assert_eq!(content.anchors.len(), kept + 3);
        let omitted = ExportDiagnosticCode::MergeContinuationContentOmitted;
        let hidden = content.diagnostics.iter().filter(|d| d.code == omitted);
        assert_eq!(hidden.count(), kept - 1);

        let mut full = exported(&deck);
        let table = full.slides[0].shapes[0].table.as_mut().unwrap();
        let dropped = table.rows[kept].cells[1].story.as_mut().unwrap();
        dropped.paragraphs[0].runs[0].marks = Some(vec![ExportMark::AllCaps]);
        full.diagnostics.push(ExportDiagnostic {
            code: ExportDiagnosticCode::UnsupportedContent,
            severity: ExportSeverity::Warning,
            anchor: Some(dropped.anchor.clone()),
            message: "Dropped row".to_owned(),
        });
        let exact = text.len() as u32;
        for bytes in [exact, exact + 32] {
            let (render, built) = rendered(&full, bytes);
            check_cut(&render, bytes);
            assert_eq!(render.markdown, *text);
            assert!(built < bytes as usize + 1_024);
            assert!(render.diagnostics.iter().all(|d| {
                d.message != "Dropped row" && d.code != ExportDiagnosticCode::MarkdownLossy
            }));
        }
        let (shorter, _) = rendered(&full, exact - 1);
        check_cut(&shorter, exact - 1);
        assert_eq!(shorter.markdown.matches("<tr>").count(), kept - 1);
    }

    #[test]
    fn a_block_cut_inside_a_cell_leaves_only_complete_pipe_rows() {
        let deck = deck_with_table(5);
        for max_blocks in [6, 7] {
            let options = PptxExportOptions {
                max_blocks: Some(max_blocks),
                ..Default::default()
            };
            let content = export_pptx_markdown(&deck, &options).unwrap();
            check_cut(&content, DEFAULT_MAX_BYTES);
            assert_eq!(content.anchors.len(), 6);
            assert!(content.markdown.contains("| --- | --- |"));
            assert!(content.markdown.ends_with("right 1 |\n"));
            let mut structured = export_pptx_structured(&deck, &options).unwrap();
            assert_eq!(content, rendered(&structured, DEFAULT_MAX_BYTES).0);
            if max_blocks == 7 {
                let table = structured.slides[0].shapes[0].table.as_mut().unwrap();
                table.rows[2].cells.truncate(1);
                assert_eq!(content, rendered(&structured, DEFAULT_MAX_BYTES).0);
                let table = structured.slides[0].shapes[0].table.as_mut().unwrap();
                table.rows[2].cells[0].grid_span = 2;
                let (merged, _) = rendered(&structured, DEFAULT_MAX_BYTES);
                check_cut(&merged, DEFAULT_MAX_BYTES);
                assert!(merged.markdown.contains(r#"<td colspan="2">"#));
                assert!(merged.markdown.contains("left 2"));
            }
        }
    }

    #[test]
    fn a_lone_header_fits_only_when_it_is_the_whole_table() {
        let options = PptxExportOptions {
            max_bytes: Some(1_024),
            ..Default::default()
        };
        let one = export_pptx_markdown(&deck_with_table(1), &options).unwrap();
        check_markers(&one, 1_024);
        assert!(one.markdown.contains("right 0 |"));
        let wide = table_shape(3, false).replace("right 1", &"x".repeat(950));
        let cut = export_pptx_markdown(&deck_with_shapes(&wide), &options).unwrap();
        check_cut(&cut, 1_024);
        assert!(!cut.markdown.contains("left 0"));
        assert_eq!(cut.anchors.len(), 1);
    }

    #[test]
    fn a_following_paragraph_that_does_not_fit_keeps_the_whole_table() {
        let deck = deck_with_shapes(&format!(
            r#"{}<p:sp><p:nvSpPr><p:cNvPr id="3" name="After"/></p:nvSpPr><p:spPr/>
            <p:txBody><a:bodyPr/><a:p><a:r><a:t>{}</a:t></a:r></a:p></p:txBody></p:sp>"#,
            table_shape(10, false),
            "after".repeat(100)
        ));
        let session = DeckSession::open(&deck, 7).unwrap();
        let read = session
            .export_markdown(&PptxExportOptions {
                max_bytes: Some(1_024),
                ..Default::default()
            })
            .unwrap()
            .unwrap();
        assert_eq!(read.version, session.version());
        check_cut(&read.content, 1_024);
        assert!(read.content.markdown.ends_with("right 9 |\n"));
        assert_eq!(read.content.anchors.len(), 22);
    }

    #[test]
    fn text_before_a_link_cannot_make_it_an_image() {
        let mut content = paragraph("<a:r><a:t>see!Docs</a:t></a:r>");
        let runs = &mut content.slides[0].shapes[0].stories[0].paragraphs[0].runs;
        let mut linked = runs[0].clone();
        for (run, text, first) in [(&mut runs[0], "see!", true), (&mut linked, "Docs", false)] {
            if let PptxAnchor::Range(range) = &mut run.anchor {
                if first {
                    range.end = range.start + 4;
                } else {
                    range.start += 4;
                }
            }
            run.content = ExportRunKind::Text {
                text: text.to_owned(),
            };
        }
        linked.link = Some(ExportLink {
            href: "https://example.test/pixel".to_owned(),
            external: true,
        });
        runs.push(linked);
        let (markdown, _) = rendered(&content, 1 << 20);
        assert!(
            markdown
                .markdown
                .contains(r"see\![Docs](https://example.test/pixel)"),
            "{}",
            markdown.markdown
        );
    }

    #[test]
    fn a_block_too_long_for_the_limit_is_not_built() {
        let content = paragraph(&format!("<a:r><a:t>{}</a:t></a:r>", "a".repeat(1 << 20)));
        let (markdown, built) = rendered(&content, 1_024);
        assert!(markdown.truncated && !markdown.markdown.contains("aaaa"));
        assert!(built < 1_024, "{built} bytes built");
    }

    #[test]
    fn blocks_stop_building_once_they_pass_the_limit() {
        let content = paragraph(&"<a:r><a:t>**********</a:t></a:r><a:br/>".repeat(1_000));
        let (markdown, built) = rendered(&content, 16_384);
        assert!(markdown.truncated && !markdown.markdown.contains(r"\*"));
        assert!(built < 16_384 + 1_024, "{built} bytes built");
        let content = exported(&deck_with_table(2_000));
        let (markdown, built) = rendered(&content, 65_536);
        check_cut(&markdown, 65_536);
        assert!(markdown.markdown.contains("left 0"));
        assert!(!markdown.markdown.contains("left 1999"));
        assert!(built < 65_536 + 1_024, "{built} bytes built");
    }
}
