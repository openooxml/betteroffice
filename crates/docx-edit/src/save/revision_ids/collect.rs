use std::collections::BTreeSet;

use docx_parse::inline::PropertyChangeInfo;
use docx_parse::paragraph::{CommentRange, RangeEnd, RangeStart, TrackedChangeInfo};

use super::{
    BlockContent, Collected, MAX_ID, ModelKind, ParagraphContent, RunContent, SessionIds, Value,
    Write, block_key, field_if_not_skipped, js_space, push_pointer,
};

#[cfg(test)]
use super::count_work;

pub(super) fn collect<const PATHS: bool>(
    value: &impl Visit,
    session: &SessionIds,
    skipped_views: &BTreeSet<String>,
) -> Collected {
    let mut collector = Collector::<PATHS> {
        session,
        skipped_views,
        found: Collected::default(),
        path: String::new(),
    };
    value.visit(&mut collector);
    collector.found
}

pub(super) trait Visit {
    const SCAN: bool = true;

    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>);

    fn visit_field<const PATHS: bool>(&self, key: &str, collector: &mut Collector<PATHS>) {
        if Self::SCAN {
            collector.at(key, |collector| self.visit(collector));
        }
    }
}

pub(super) struct Collector<'a, const PATHS: bool> {
    session: &'a SessionIds,
    skipped_views: &'a BTreeSet<String>,
    found: Collected,
    path: String,
}

impl<const PATHS: bool> Collector<'_, PATHS> {
    fn at(&mut self, key: &str, visit: impl FnOnce(&mut Self)) {
        #[cfg(test)]
        count_work(|work| work.fields += 1);
        if PATHS || !self.skipped_views.is_empty() {
            let length = self.path.len();
            push_pointer(&mut self.path, key);
            if !self.skipped_views.contains(&self.path) {
                visit(self);
            }
            self.path.truncate(length);
        } else {
            visit(self);
        }
    }

    fn index(&mut self, index: usize, visit: impl FnOnce(&mut Self)) {
        #[cfg(test)]
        count_work(|work| work.fields += 1);
        if PATHS || !self.skipped_views.is_empty() {
            let length = self.path.len();
            write!(self.path, "/{index}").unwrap();
            if !self.skipped_views.contains(&self.path) {
                visit(self);
            }
            self.path.truncate(length);
        } else {
            visit(self);
        }
    }

    fn field(&mut self, key: &str, value: &impl Visit) {
        value.visit_field(key, self);
    }

    fn string_path(&mut self) {
        if PATHS {
            self.found.string_paths.insert(self.path.clone());
        }
    }

    fn tag(&mut self, key: &str) {
        if PATHS {
            self.at(key, Self::string_path);
        }
    }

    fn reserve(&mut self, id: u32, raises_base: bool) {
        if id >= MAX_ID {
            return;
        }
        #[cfg(test)]
        count_work(|work| work.reservation_inserts += 1);
        self.found.used.insert(id);
        if PATHS {
            *self
                .found
                .reservations
                .entry((self.path.clone(), id))
                .or_default() += 1;
        }
        if raises_base {
            self.found.max = self.found.max.max(id);
        }
    }

    fn number(&mut self, key: &str, id: f64, raises_base: bool) {
        let word_id = id as u32;
        if id == f64::from(word_id) {
            self.at(key, |collector| collector.reserve(word_id, raises_base));
        }
    }

    fn annotation(&mut self, node_type: &str, id: f64) {
        let raises_base = match node_type {
            "bookmarkStart" | "bookmarkEnd" | "moveFromRangeStart" | "moveFromRangeEnd"
            | "moveToRangeStart" | "moveToRangeEnd" => true,
            "commentRangeStart" | "commentRangeEnd" | "commentReference" => false,
            _ => return,
        };
        self.number("id", id, raises_base);
    }

    fn site(&mut self, id: u64) {
        #[cfg(test)]
        count_work(|work| work.site_inserts += 1);
        self.found.site_count += 1;
        self.found.sites.entry(id).or_default().remaining += 1;
    }

    fn info(&mut self, id: f64, author: &str, date: Option<&str>, rsid: Option<&str>) {
        if let Some(id) = self.session.placeholder(id) {
            self.site(id);
            return;
        }
        self.number("id", id, true);
        self.at("author", |collector| collector.scan_xml(author));
        if let Some(date) = date {
            self.at("date", |collector| collector.scan_xml(date));
        }
        if let Some(rsid) = rsid {
            self.at("rsid", |collector| collector.scan_xml(rsid));
        }
    }

    fn block(&mut self, block: &BlockContent) {
        #[cfg(test)]
        match block {
            BlockContent::Paragraph(_) | BlockContent::Table(_) | BlockContent::BlockSdt(_) => {
                count_work(|work| work.collected_blocks += 1);
            }
            BlockContent::RawXml(_) => {}
        }
        match block {
            BlockContent::Paragraph(paragraph) => paragraph.visit(self),
            BlockContent::Table(table) => table.visit(self),
            BlockContent::BlockSdt(control) => control.visit(self),
            BlockContent::RawXml(raw) => raw.visit(self),
        }
    }

    fn body_blocks(&mut self, blocks: &[BlockContent]) {
        for (index, block) in blocks.iter().enumerate() {
            let before = self.found.site_count;
            self.index(index, |collector| collector.block(block));
            if !PATHS && self.found.site_count != before {
                #[cfg(test)]
                count_work(|work| work.block_inserts += 1);
                self.found.body_blocks_with_sites.push(index);
            }
        }
    }

    fn scan_xml(&mut self, text: &str) {
        self.string_path();
        #[cfg(test)]
        count_work(|work| {
            work.strings += 1;
            work.string_bytes += text.len();
        });
        let bytes = text.as_bytes();
        if bytes.len() < 8 {
            return;
        }
        for index in memchr::memchr_iter(b'w', bytes) {
            if !bytes[index..].starts_with(b"w:id")
                || (index > 0
                    && (bytes[index - 1].is_ascii_alphanumeric() || bytes[index - 1] == b'_'))
            {
                continue;
            }
            let tail = text[index + 4..].trim_start_matches(js_space);
            let Some(tail) = tail.strip_prefix('=') else {
                continue;
            };
            let Some(tail) = tail.trim_start_matches(js_space).strip_prefix(['\'', '"']) else {
                continue;
            };
            let digits = tail.bytes().take_while(u8::is_ascii_digit).count();
            if matches!(tail.as_bytes().get(digits), Some(b'\'' | b'"'))
                && let Ok(id) = tail[..digits].parse::<u32>()
            {
                self.reserve(id, true);
            }
        }
    }

    fn json_record<'v>(&mut self, get: impl Fn(&str) -> Option<&'v Value>, model: bool) -> bool {
        if !self.skipped_views.is_empty() {
            return self.classify_json_record(
                |collector, key| {
                    field_if_not_skipped(
                        &mut collector.path,
                        collector.skipped_views,
                        key,
                        get(key),
                    )
                },
                model,
            );
        }
        self.classify_json_record(|_, key| get(key), model)
    }

    fn classify_json_record<'v>(
        &mut self,
        get: impl Fn(&mut Self, &str) -> Option<&'v Value>,
        model: bool,
    ) -> bool {
        let id = get(self, "id").and_then(Value::as_f64);
        let revision_id =
            |collector: &mut Self| get(collector, "revisionId").and_then(Value::as_f64);
        let revision_without_id = if id.is_none() {
            revision_id(self)
        } else {
            None
        };
        if id.is_none() && revision_without_id.is_none() {
            return false;
        }
        if get(self, "author").is_some_and(Value::is_string) {
            if model && let Some(placeholder) = id.and_then(|id| self.session.placeholder(id)) {
                self.site(placeholder);
                return true;
            }
            let comment = get(self, "content").is_some_and(Value::is_array);
            if let Some(id) = id {
                self.number("id", id, !comment);
            }
            if let Some(id) = id.map_or(revision_without_id, |_| revision_id(self)) {
                self.number("revisionId", id, !comment);
            }
        } else if let Some(id) = id
            && let Some(node_type) = get(self, "type").and_then(Value::as_str)
        {
            self.annotation(node_type, id);
        }
        false
    }

    fn json(&mut self, value: &Value, model: Option<ModelKind>) {
        match value {
            Value::Object(record) => {
                let get = |key: &str| {
                    #[cfg(test)]
                    count_work(|work| match key {
                        "id" => work.model_id_lookups += 1,
                        "author" => work.model_author_lookups += 1,
                        _ => {}
                    });
                    record.get(key)
                };
                if self.json_record(get, model.is_some()) {
                    return;
                }
                let kind = model.map(|kind| kind.for_record(record));
                let fields = kind.map_or(&[][..], |kind| kind.fields(record));
                for &key in fields {
                    if let Some(value) = record.get(key) {
                        self.json_field(kind, key, value);
                    }
                }
                for (key, value) in record {
                    if !fields.contains(&key.as_str()) {
                        self.json_field(kind, key, value);
                    }
                }
            }
            Value::Array(items) => {
                for (index, item) in items.iter().enumerate() {
                    self.index(index, |collector| collector.json(item, model));
                }
            }
            Value::String(text) => self.scan_xml(text),
            Value::Null | Value::Bool(_) | Value::Number(_) => {}
        }
    }

    fn json_field(&mut self, model: Option<ModelKind>, key: &str, value: &Value) {
        self.at(key, |collector| {
            collector.json(value, model.map(|kind| kind.child(key)));
        });
    }

    fn model(&mut self, value: &Value) {
        self.json(value, Some(ModelKind::Any));
    }
}

impl Collected {
    pub(super) fn reserve_source_ids(&mut self, parts: &[(String, Vec<u8>)]) {
        for (_, bytes) in parts {
            let decoded;
            let bytes = match bytes.as_slice() {
                [0xff, 0xfe, rest @ ..] | [0xfe, 0xff, rest @ ..] => {
                    let decode: fn([u8; 2]) -> u16 = if bytes[0] == 0xff {
                        u16::from_le_bytes
                    } else {
                        u16::from_be_bytes
                    };
                    let units: Vec<_> = rest
                        .as_chunks::<2>()
                        .0
                        .iter()
                        .map(|&pair| decode(pair))
                        .collect();
                    decoded = String::from_utf16_lossy(&units);
                    decoded.as_bytes()
                }
                _ => bytes,
            };
            for offset in memchr::memmem::find_iter(bytes, b":id") {
                let Some(tail) = bytes[offset + 3..].trim_ascii_start().strip_prefix(b"=") else {
                    continue;
                };
                let Some((&quote, value)) = tail.trim_ascii_start().split_first() else {
                    continue;
                };
                if !matches!(quote, b'\'' | b'"') {
                    continue;
                }
                if let Some(end) = memchr::memchr(quote, value)
                    && let Some(id) = source_revision_id(&value[..end])
                    && id < MAX_ID
                {
                    self.used.insert(id);
                    self.max = self.max.max(id);
                }
            }
        }
    }
}

fn source_revision_id(value: &[u8]) -> Option<u32> {
    let value = std::str::from_utf8(value).ok()?;
    let Some((head, tail)) = value.split_once('&') else {
        return value.trim_ascii().parse().ok();
    };
    let mut decoded = head.to_owned();
    for part in tail.split('&') {
        let (reference, rest) = part.strip_prefix('#')?.split_once(';')?;
        let (digits, radix) = reference
            .strip_prefix('x')
            .map_or((reference, 10), |digits| (digits, 16));
        if !digits.as_bytes().first()?.is_ascii_hexdigit() {
            return None;
        }
        let byte = u8::from_str_radix(digits, radix).ok()?;
        if !matches!(byte, b'0'..=b'9' | b'+' | b'\t' | b'\n' | b'\r' | b' ') {
            return None;
        }
        decoded.push(char::from(byte));
        decoded.push_str(rest);
    }
    decoded.trim_ascii().parse().ok()
}

impl Visit for String {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.scan_xml(self);
    }
}

impl<T: Visit> Visit for Option<T> {
    const SCAN: bool = T::SCAN;

    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        if let Some(value) = self {
            value.visit(collector);
        }
    }

    fn visit_field<const PATHS: bool>(&self, key: &str, collector: &mut Collector<PATHS>) {
        if let Some(value) = self {
            value.visit_field(key, collector);
        }
    }
}

impl<T: Visit> Visit for Vec<T> {
    const SCAN: bool = T::SCAN;

    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        if T::SCAN {
            for (index, value) in self.iter().enumerate() {
                collector.index(index, |collector| value.visit(collector));
            }
        }
    }
}

impl<T: Visit> Visit for Box<T> {
    const SCAN: bool = T::SCAN;

    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        self.as_ref().visit(collector);
    }
}

impl<K: Visit, T: Visit> Visit for (K, T) {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let (key, value) = self;
        collector.index(0, |collector| key.visit(collector));
        collector.index(1, |collector| value.visit(collector));
    }
}

impl Visit for u32 {
    const SCAN: bool = false;

    fn visit<const PATHS: bool>(&self, _: &mut Collector<PATHS>) {}
}

trait Scalar {}

impl Scalar for bool {}
impl Scalar for f64 {}
impl Scalar for u32 {}
impl Scalar for usize {}
impl<T: Scalar> Scalar for Option<T> {}
impl<T: Scalar> Scalar for Vec<T> {}
impl Scalar for docx_parse::serializer::S13StayedUnits {}
impl Scalar for (u32, u32, u32) {}
impl Scalar for docx_parse::serializer::S13ToldBreaks {}
/// A part as it was opened, whose numbers the written one does not take.
impl Scalar for (String, Option<String>) {}

fn scalar(_: &impl Scalar) {}

macro_rules! scalars {
    ($($field:ident),+ $(,)?) => {
        $(scalar($field);)+
    };
}

impl Visit for Value {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.json(self, None);
    }
}

impl Visit for docx_parse::paragraph_patch::Attrs {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.json_record(|key| self.get(key), false);
        for (key, child) in self {
            collector.field(key, child);
        }
    }
}

impl Visit for BlockContent {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let before = collector.found.site_count;
        collector.block(self);
        if !PATHS && collector.found.site_count != before {
            #[cfg(test)]
            count_work(|work| work.block_inserts += 1);
            collector
                .found
                .blocks_with_sites
                .insert(block_key(self).unwrap());
        }
    }
}

impl Visit for ParagraphContent {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Inline(node) => node.visit(collector),
            Self::Tracked(change) => change.visit(collector),
            Self::RangeStart(range) => range.visit(collector),
            Self::RangeEnd(range) => range.visit(collector),
            Self::CommentRange(range) => range.visit(collector),
        }
    }
}

impl Visit for docx_parse::inline::InlineNode {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Run(run) => run.visit(collector),
            Self::Hyperlink(link) => link.visit(collector),
            Self::BookmarkStart(bookmark) => bookmark.visit(collector),
            Self::BookmarkEnd(bookmark) => bookmark.visit(collector),
            Self::SimpleField(field) => field.visit(collector),
            Self::ComplexField(field) => field.visit(collector),
            Self::InlineSdt(control) => control.visit(collector),
            Self::Math(math) => math.visit(collector),
            Self::RawXml(raw) => raw.visit(collector),
            Self::Tracked(change) => change.visit(collector),
        }
    }
}

impl Visit for RunContent {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.tag("type");
        match self {
            Self::Text {
                text,
                preserve_space,
            } => {
                scalar(preserve_space);
                collector.field("text", text);
            }
            Self::InstrText { text } => collector.field("text", text),
            Self::Break { break_type, clear } => {
                collector.field("breakType", break_type);
                collector.field("clear", clear);
            }
            Self::Symbol { font, char } => {
                collector.field("font", font);
                collector.field("char", char);
            }
            Self::CommentReference { id } => {
                if let Some(id) = id {
                    collector.number("id", *id, false);
                }
            }
            Self::FieldChar {
                char_type,
                fld_lock,
                dirty,
                form_data,
                raw_form_data_xml: _,
            } => {
                scalars!(fld_lock, dirty);
                collector.field("charType", char_type);
                collector.field("formData", form_data);
            }
            Self::Drawing {
                image,
                drawing_properties,
            } => {
                collector.field("image", image);
                collector.field("drawing", drawing_properties);
            }
            Self::Shape {
                shape,
                drawing_properties,
            } => {
                collector.field("shape", shape);
                collector.field("drawing", drawing_properties);
            }
            Self::Chart {
                chart,
                drawing_properties,
            } => {
                collector.field("chart", chart);
                collector.field("drawing", drawing_properties);
            }
            Self::HorizontalRule { rule } => collector.field("rule", rule),
            Self::OpaqueDrawing {
                kind,
                xml,
                preview,
                previews,
                text_box,
                drawing_properties,
            } => {
                collector.field("kind", kind);
                collector.field("xml", xml);
                collector.field("preview", preview);
                collector.field("previews", previews);
                collector.field("textBox", text_box);
                collector.field("drawing", drawing_properties);
            }
            Self::FootnoteRef {
                id,
                custom_mark_follows,
            }
            | Self::EndnoteRef {
                id,
                custom_mark_follows,
            } => {
                scalars!(id, custom_mark_follows);
            }
            Self::Tab
            | Self::FootnoteRefMark
            | Self::EndnoteRefMark
            | Self::Separator
            | Self::ContinuationSeparator
            | Self::SoftHyphen
            | Self::NoBreakHyphen => {}
        }
    }
}

impl Visit for TrackedChangeInfo {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self { id, author, date } = self;
        collector.info(*id, author, date.as_deref(), None);
    }
}

impl Visit for PropertyChangeInfo {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            id,
            author,
            date,
            rsid,
        } = self;
        collector.info(*id, author, date.as_deref(), rsid.as_deref());
    }
}

impl Visit for docx_parse::inline::BookmarkStart {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            node_type,
            id,
            name,
            col_first,
            col_last,
            position,
        } = self;
        scalars!(col_first, col_last);
        if PATHS {
            collector.field("type", node_type);
        }
        collector.number("id", *id, true);
        collector.field("name", name);
        collector.field("position", position);
    }
}

impl Visit for docx_parse::inline::BookmarkEnd {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            node_type,
            id,
            position,
        } = self;
        if PATHS {
            collector.field("type", node_type);
        }
        collector.number("id", *id, true);
        collector.field("position", position);
    }
}

impl Visit for RangeStart {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            node_type,
            id,
            author,
            date,
            name,
        } = self;
        collector.annotation(node_type, *id);
        collector.field("type", node_type);
        collector.field("author", author);
        collector.field("date", date);
        collector.field("name", name);
    }
}

impl Visit for RangeEnd {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self { node_type, id } = self;
        collector.annotation(node_type, *id);
        collector.field("type", node_type);
    }
}

impl Visit for CommentRange {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            node_type,
            id,
            offset,
        } = self;
        scalar(offset);
        collector.annotation(node_type, *id);
        collector.field("type", node_type);
    }
}

impl Visit for docx_parse::paragraph_patch::UnitV1 {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.tag("kind");
        match self {
            Self::Text { text, attrs } => {
                collector.field("text", text);
                collector.field("attrs", attrs);
            }
            Self::Atom {
                atom_kind,
                payload,
                attrs,
            } => {
                collector.field("atomKind", atom_kind);
                collector.field("payload", payload);
                collector.field("attrs", attrs);
            }
        }
    }
}

impl Visit for docx_parse::paragraph_patch::SlotV1 {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.tag("state");
        match self {
            Self::Missing => {}
            Self::Present { value } => collector.field("value", value),
        }
    }
}

impl Visit for docx_parse::vml::Watermark {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.tag("kind");
        match self {
            Self::Text {
                text,
                font,
                color,
                semitransparent,
                layout,
                font_size,
            } => {
                scalars!(semitransparent, font_size);
                collector.field("text", text);
                collector.field("font", font);
                collector.field("color", color);
                collector.field("layout", layout);
            }
            Self::Picture {
                relationship_id,
                media_path,
                content_type,
                data_url,
                scale,
                washout,
                width_emu,
                height_emu,
            } => {
                scalars!(scale, washout, width_emu, height_emu);
                collector.field("relId", relationship_id);
                collector.field("mediaPath", media_path);
                collector.field("contentType", content_type);
                collector.field("dataUrl", data_url);
            }
        }
    }
}

macro_rules! wire_name {
    ($field:ident) => {
        stringify!($field)
    };
    ($field:ident => $name:literal) => {
        $name
    };
}

macro_rules! record {
    ($ty:path; $($scalar:ident),+ $(,)?) => {
        impl Visit for $ty {
            const SCAN: bool = false;

            fn visit<const PATHS: bool>(&self, _: &mut Collector<PATHS>) {
                let Self { $($scalar,)* } = self;
                $(scalar($scalar);)*
            }
        }
    };
    ($ty:path {
        $($field:ident $(=> $name:literal)?),* $(,)?
    } $(tags { $($tag:ident => $tag_name:literal),+ $(,)? })?
      $(skip { $($ignored:ident),+ $(,)? })?) => {
        impl Visit for $ty {
            fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
                let Self { $($field,)* $($($tag,)*)? $($($ignored,)*)? } = self;
                $($(scalar($ignored);)*)?
                $(if PATHS {
                    $(collector.field($tag_name, $tag);)*
                })?
                $(collector.field(wire_name!($field $(=> $name)?), $field);)*
            }
        }
    };
}

macro_rules! string_enum {
    ($ty:path { $($variant:ident),+ $(,)? }) => {
        impl Visit for $ty {
            fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
                match self {
                    $(Self::$variant)|+ => collector.string_path(),
                }
            }
        }
    };
}

string_enum!(docx_parse::inline::RunType { Run });
string_enum!(docx_parse::inline::RunPropertyChangeType { RunPropertyChange });
string_enum!(docx_parse::inline::RawInlineXmlType { RawXml });
string_enum!(docx_parse::inline::MathType { MathEquation });
string_enum!(docx_parse::inline::HyperlinkType { Hyperlink });
string_enum!(docx_parse::inline::InlineSdtType { InlineSdt });
string_enum!(docx_parse::inline::SimpleFieldType { SimpleField });
string_enum!(docx_parse::inline::ComplexFieldType { ComplexField });
string_enum!(docx_parse::inline::BookmarkStartType { BookmarkStart });
string_enum!(docx_parse::inline::BookmarkEndType { BookmarkEnd });
string_enum!(docx_parse::inline::DirectionKind { Dir, Bdo });
string_enum!(docx_parse::image::DrawingPlacement { Inline, Anchor });
string_enum!(docx_parse::image::DrawingType {
    Picture,
    Shape,
    TextBox,
    Group,
    Chart,
    Diagram,
    Other,
});
string_enum!(docx_parse::relationships::TargetMode { Internal, External });
string_enum!(docx_parse::paragraph_patch::PatchErrorCode {
    MissingSource,
    SourceDigestMismatch,
    InvalidPlan,
    SeedMismatch,
    AmbiguousAlignment,
    AmbiguousDonor,
    InvalidBoundary,
    UnsupportedKey,
    UnsupportedStructure,
    PropertyConflict,
    PatchConflict,
    ResultMismatch,
});

impl Visit for docx_parse::paragraph_patch::InheritanceStateV1 {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Current => {}
            Self::Unknown => collector.string_path(),
        }
    }
}

impl Visit for docx_parse::paragraph_patch::DonorV1 {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::At { at } => scalar(at),
            Self::Pilcrow => {}
        }
        collector.tag("kind");
    }
}

impl Visit for ooxml_drawingml::GeometryPathCommand {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Move { x, y } | Self::Line { x, y } => {
                scalars!(x, y);
            }
            Self::Quad { cpx, cpy, x, y } => {
                scalars!(cpx, cpy, x, y);
            }
            Self::Cubic {
                cp1x,
                cp1y,
                cp2x,
                cp2y,
                x,
                y,
            } => {
                scalars!(cp1x, cp1y, cp2x, cp2y, x, y);
            }
            Self::Close => {}
        }
        collector.tag("type");
    }
}

impl Visit for ooxml_drawingml::ColorTransform {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Tint(value)
            | Self::Shade(value)
            | Self::Hue(value)
            | Self::HueMod(value)
            | Self::HueOff(value)
            | Self::Sat(value)
            | Self::SatMod(value)
            | Self::SatOff(value)
            | Self::Lum(value)
            | Self::LumMod(value)
            | Self::LumOff(value)
            | Self::Red(value)
            | Self::RedMod(value)
            | Self::RedOff(value)
            | Self::Green(value)
            | Self::GreenMod(value)
            | Self::GreenOff(value)
            | Self::Blue(value)
            | Self::BlueMod(value)
            | Self::BlueOff(value)
            | Self::Alpha(value)
            | Self::AlphaMod(value)
            | Self::AlphaOff(value) => scalar(value),
            Self::Comp | Self::Inv | Self::Gray | Self::Gamma | Self::InvGamma => {}
        }
        collector.tag("kind");
    }
}

impl Visit for docx_parse::serializer::S13SpliceAnchor {
    const SCAN: bool = false;

    fn visit<const PATHS: bool>(&self, _: &mut Collector<PATHS>) {
        match self {
            Self::Before(ordinal) | Self::After(ordinal) => scalar(ordinal),
        }
    }
}

impl Visit for ooxml_drawingml::chart::ChartLabelRun {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        match self {
            Self::Text(text) => collector.field("text", text),
            Self::Field(field) => collector.field("field", field),
        }
    }
}

impl Visit for docx_parse::document::DocumentBody {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            content,
            sections,
            final_section_properties,
            custom_root_bindings,
            comments,
        } = self;
        collector.at("content", |collector| collector.body_blocks(content));
        collector.field("sections", sections);
        collector.field("finalSectionProperties", final_section_properties);
        collector.field("customRootBindings", custom_root_bindings);
        collector.field("comments", comments);
    }
}

impl Visit for docx_parse::notes::Note {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            story_type,
            id,
            note_type,
            content,
            custom_root_bindings,
            verbatim_xml,
            source_ordinal,
        } = self;
        scalar(source_ordinal);
        collector.annotation(story_type, *id);
        collector.field("type", story_type);
        collector.field("noteType", note_type);
        collector.field("content", content);
        collector.field("customRootBindings", custom_root_bindings);
        collector.field("verbatimXml", verbatim_xml);
    }
}

impl Visit for docx_parse::comments::Comment {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            id,
            author,
            initials,
            date,
            content,
            parent_id,
            done,
            status,
            author_id,
            durable_id,
            para_id,
            date_utc,
            palette_index,
            block_content,
        } = self;
        scalars!(parent_id, done, palette_index);
        collector.number("id", *id, false);
        collector.field("author", author);
        collector.field("initials", initials);
        collector.field("date", date);
        collector.field("content", content);
        collector.field("status", status);
        collector.field("authorId", author_id);
        collector.field("durableId", durable_id);
        collector.field("paraId", para_id);
        collector.field("dateUtc", date_utc);
        collector.field("blockContent", block_content);
    }
}

impl Visit for docx_parse::shape::Shape {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            shape_kind,
            shape_type,
            drawing_xml,
            drawing_run_xml,
            drawing_model,
            text_box,
            id,
            name,
            size,
            offset,
            position,
            wrap,
            fill,
            outline,
            transform,
            text_body,
            geometry_path,
            children,
            custom_geometry,
            scene,
            fill_paint,
            stroke_paint,
            effects,
            effect_extent,
            text_body_properties,
            title,
            description,
            decorative,
            hidden,
            relative_height,
        } = self;
        scalars!(text_box, decorative, hidden, relative_height);
        if let Some(model) = drawing_model {
            collector.at("drawingModel", |collector| collector.model(model));
        }
        collector.field("type", shape_kind);
        collector.field("shapeType", shape_type);
        collector.field("drawingXml", drawing_xml);
        collector.field("drawingRunXml", drawing_run_xml);
        collector.field("id", id);
        collector.field("name", name);
        collector.field("size", size);
        collector.field("offset", offset);
        collector.field("position", position);
        collector.field("wrap", wrap);
        collector.field("fill", fill);
        collector.field("outline", outline);
        collector.field("transform", transform);
        collector.field("textBody", text_body);
        if PATHS {
            collector.field("geometryPath", geometry_path);
        }
        collector.field("children", children);
        collector.field("customGeometry", custom_geometry);
        collector.field("scene", scene);
        collector.field("fillPaint", fill_paint);
        collector.field("strokePaint", stroke_paint);
        collector.field("effects", effects);
        collector.field("effectExtent", effect_extent);
        collector.field("textBodyProperties", text_body_properties);
        collector.field("title", title);
        collector.field("description", description);
    }
}

impl Visit for docx_parse::shape::ShapeTextBody {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            vertical,
            rotation,
            anchor,
            anchor_center,
            auto_fit,
            margins,
            content,
        } = self;
        scalars!(vertical, rotation, anchor_center);
        collector.field("anchor", anchor);
        collector.field("autoFit", auto_fit);
        collector.field("margins", margins);
        collector.at("content", |collector| {
            for (index, block) in content.iter().enumerate() {
                collector.index(index, |collector| collector.model(block));
            }
        });
    }
}

impl Visit for docx_parse::serializer::S13TablePatch {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        let Self {
            ordinal,
            before,
            after,
            whole,
            row_plan,
        } = self;
        scalar(ordinal);
        scalar(whole);
        scalar(row_plan);
        collector.at("before", |collector| collector.model(before));
        collector.at("after", |collector| collector.model(after));
    }
}

record!(docx_parse::serializer::S13SaveRequest {
    determinism,
    document,
    header_entries => "headerEntries",
    footer_entries => "footerEntries",
    footnotes,
    endnotes,
    footnote_separators => "footnoteSeparators",
    endnote_separators => "endnoteSeparators",
    relationship_entries => "relationshipEntries",
    numbering,
    options,
    selective,
    paragraph_ids => "paragraphIds",
});

record!(docx_parse::formatting::ConditionalFormatStyle;
    first_row, last_row, first_column, last_column, odd_h_band, even_h_band,
    odd_v_band, even_v_band, nw_cell, ne_cell, sw_cell, se_cell,
);
record!(docx_parse::formatting::NumberingProperties; num_id, ilvl);
record!(docx_parse::formatting::SpacingExplicit; before, after);
record!(docx_parse::formatting::TextReflection;
    blur_radius, start_opacity, end_opacity, distance, direction,
);
record!(docx_parse::image::ImageWrapPoint; x, y);
record!(docx_parse::image::OptionalPoint; x, y);
record!(docx_parse::inline::ContentPosition; offset);
record!(docx_parse::numbering::LegacyLevel; legacy, legacy_space, legacy_indent);
record!(docx_parse::numbering::PictureBulletSize; width, height);
record!(docx_parse::section::Column; width, space);
record!(docx_parse::serializer::S13SourceParagraph; path, block);
record!(docx_parse::shape::RelativeRect; left, top, right, bottom);
record!(docx_parse::shape::SceneTransform;
    offset_x, offset_y, width, height, child_offset_x, child_offset_y, child_width,
    child_height, rotation, flip_h, flip_v,
);
record!(docx_parse::shape::ShapeOffset; x, y);
record!(ooxml_drawingml::ImageCrop; left, top, right, bottom);
record!(ooxml_drawingml::ImagePadding; top, bottom, left, right);
record!(ooxml_drawingml::ImageRotationBounds; width, height, offset_x, offset_y);
record!(ooxml_drawingml::ImageSize; width, height);
record!(ooxml_drawingml::Transform2D; rotation, flip_h, flip_v);

record!(docx_parse::document::Section {
    id,
    properties,
    content
});

record!(docx_parse::header_footer::HeaderFooter {
    story_type => "type",
    hdr_ftr_type => "hdrFtrType",
    content,
    custom_root_bindings => "customRootBindings",
    watermark,
    watermark_box => "watermarkBox",
});

record!(docx_parse::block::BlockSdt { node_type => "type", properties, content });

record!(docx_parse::paragraph::Paragraph {
    node_type => "type",
    para_id => "paraId",
    para_id_attribute => "paraIdAttribute",
    text_id => "textId",
    extra_attributes => "extraAttributes",
    formatting,
    property_changes => "propertyChanges",
    p_pr_ins => "pPrIns",
    p_pr_del => "pPrDel",
    content,
    list_rendering => "listRendering",
    section_properties => "sectionProperties",
    field_origins => "fieldOrigins",
} skip { repeated_para_id, source_ordinal, rendered_page_break_before });

record!(docx_parse::serializer::FieldOrigins { part } skip { fields });

record!(docx_parse::paragraph::TrackedInline { node_type => "type", info, content });

record!(docx_parse::paragraph::ParagraphPropertyChange {
    node_type => "type",
    info,
    previous_formatting => "previousFormatting",
    current_formatting => "currentFormatting",
});

record!(docx_parse::table::Table {
    node_type => "type",
    formatting,
    property_changes => "propertyChanges",
    grid_change => "gridChange",
    rows,
    trailing_bookmarks => "trailingBookmarks",
} skip { column_widths });

record!(docx_parse::table::TableRow {
    node_type => "type",
    extra_attributes => "extraAttributes",
    property_exceptions => "propertyExceptions",
    formatting,
    property_changes => "propertyChanges",
    structural_change => "structuralChange",
    structural_deletion => "structuralDeletion",
    cells,
    leading_bookmarks => "leadingBookmarks",
    trailing_bookmarks => "trailingBookmarks",
});

record!(docx_parse::table::TableCell {
    node_type => "type",
    formatting,
    property_changes => "propertyChanges",
    structural_change => "structuralChange",
    content,
    leading_bookmarks => "leadingBookmarks",
});

record!(docx_parse::table::TablePropertyChange {
    node_type => "type",
    info,
    previous_formatting => "previousFormatting",
    current_formatting => "currentFormatting",
});

record!(docx_parse::table::TableRowPropertyChange {
    node_type => "type",
    info,
    previous_formatting => "previousFormatting",
    current_formatting => "currentFormatting",
});

record!(docx_parse::table::TableCellPropertyChange {
    node_type => "type",
    info,
    previous_formatting => "previousFormatting",
    current_formatting => "currentFormatting",
});

record!(docx_parse::table::TableStructuralChangeInfo {
    node_type => "type",
    info,
    v_merge => "vMerge",
    v_merge_orig => "vMergeOrig",
});

record!(docx_parse::inline::Run {
    formatting,
    property_changes => "propertyChanges",
    content,
    direction_scopes => "directionScopes",
} tags { node_type => "type" });

record!(docx_parse::inline::RunPropertyChange {
    info,
    previous_formatting => "previousFormatting",
    current_formatting => "currentFormatting",
} tags { node_type => "type" });

record!(docx_parse::inline::RawInlineXml {
    xml,
} tags { node_type => "type" } skip { source_ordinal });

record!(docx_parse::inline::MathEquation {
    display,
    omml_xml => "ommlXml",
    plain_text => "plainText",
} tags { node_type => "type" });

record!(docx_parse::inline::Hyperlink {
    relationship_id => "rId",
    href,
    anchor,
    tooltip,
    target,
    doc_location => "docLocation",
    children,
    structured_children => "structuredChildren",
} tags { node_type => "type" } skip { history });

record!(docx_parse::inline::InlineSdt {
    properties,
    content,
} tags { node_type => "type" });

record!(docx_parse::inline::SimpleField {
    instruction,
    field_type => "fieldType",
    content,
    structured_result => "structuredResult",
    field_tree => "fieldTree",
} tags { node_type => "type" } skip { fld_lock, dirty });

record!(docx_parse::inline::ComplexField {
    instruction,
    field_type => "fieldType",
    field_code => "fieldCode",
    field_result => "fieldResult",
    formatting,
    raw_form_data_xml => "rawFormDataXml",
    source_run_xml => "sourceRunXml",
    source_run_digest => "sourceRunDigest",
    structured_code => "structuredCode",
    structured_result => "structuredResult",
    field_tree => "fieldTree",
    direction_scopes => "directionScopes",
} tags { node_type => "type" } skip { fld_lock, dirty });

record!(docx_parse::inline::StructuredFieldContent {
    inline, blocks,
} skip { block_count });

record!(docx_parse::inline::StructuredFieldTree {
    code,
    result,
    children,
    display_mode => "displayMode",
} skip { version });

record!(docx_parse::numbering::AbstractNumbering {
    multi_level_type => "multiLevelType",
    num_style_link => "numStyleLink",
    style_link => "styleLink",
    levels,
    name,
} skip { abstract_num_id });

record!(docx_parse::paragraph_patch::AtomEditV1 { payload } skip { at });

record!(docx_parse::paragraph_patch::AttrDeltaV1 {
    path,
    before,
    after
});

record!(docx_parse::borders::BorderSpec {
    style, color,
} skip { size, space, shadow, frame });

record!(docx_parse::borders::Borders {
    top,
    bottom,
    left,
    right,
    inside_h => "insideH",
    inside_v => "insideV",
    between,
    bar,
    start,
    end,
    tl2br,
    tr2bl,
});

record!(docx_parse::formatting::CellMargins {
    top,
    bottom,
    left,
    right,
    start,
    end
});

record!(docx_parse::chart::Chart {
    content_type => "type",
    chart_type => "chartType",
    relationship_id => "rId",
    path,
    title,
    legend,
    series,
    axes,
    size,
    wrap,
    position,
    plot_groups => "plotGroups",
    axis_list => "axisList",
    description,
    drawing_xml => "drawingXml",
} skip { decorative, relative_height, omitted_series, omitted_points });

record!(ooxml_drawingml::chart::ChartAxes { category, value });

record!(ooxml_drawingml::chart::ChartAxis {
    id,
    title,
    labels,
    axis_type => "axisType",
    position,
    cross_axis_id => "crossAxisId",
    crosses,
    cross_between => "crossBetween",
    number_format => "numberFormat",
    major_tick_mark => "majorTickMark",
    minor_tick_mark => "minorTickMark",
    tick_label_position => "tickLabelPosition",
    major_gridline_line => "majorGridlineLine",
    minor_gridline_line => "minorGridlineLine",
    text,
    line,
} skip {
    min, max, crosses_at, major_unit, minor_unit, logarithmic_base, reversed, hidden,
    major_gridlines, minor_gridlines,
});

record!(ooxml_drawingml::chart::ChartDataLabels {
    separator,
    position,
    number_format => "numberFormat",
    text,
    points,
} skip {
    delete, show_value, show_category_name, show_series_name, show_percent,
    show_legend_key, show_bubble_size, source_linked,
});

record!(ooxml_drawingml::chart::ChartLegend {
    position, text,
} skip { visible, overlay });

record!(ooxml_drawingml::chart::ChartLine {
    color,
} skip { none, width_emu });

record!(ooxml_drawingml::chart::ChartMarker {
    symbol, color,
} skip { size });

record!(ooxml_drawingml::chart::ChartPlotGroup {
    chart_type => "chartType",
    grouping,
    axis_ids => "axisIds",
    series,
    scatter_style => "scatterStyle",
    radar_style => "radarStyle",
    size_represents => "sizeRepresents",
    data_labels => "dataLabels",
} skip {
    overlap, gap_width, vary_colors, first_slice_angle, hole_size, pie_tilt, show_data_labels,
    bubble_scale, wireframe, hi_low_lines, up_down_bars, marker,
});

record!(ooxml_drawingml::chart::ChartPoint {
    color, line,
} skip { index, explosion });

record!(ooxml_drawingml::chart::ChartPointLabel {
    text, labels, runs,
} skip { index });

record!(ooxml_drawingml::chart::ChartSeries {
    name,
    categories,
    color,
    category_formula => "categoryFormula",
    value_formula => "valueFormula",
    value_format => "valueFormat",
    axis_ids => "axisIds",
    points,
    grouping,
    marker,
    data_labels => "dataLabels",
    line,
} skip { values, index, order, smooth, x_values, bubble_sizes, not_available_indices, error_indices });

record!(ooxml_drawingml::chart::ChartTextProperties {
    font, color,
} skip { size_pt, bold, italic, spacing_pt });

record!(ooxml_drawingml::ColorValue {
    rgb,
    theme_color => "themeColor",
    theme_tint => "themeTint",
    theme_shade => "themeShade",
} tags { transforms => "transforms" } skip { auto, luminance_modulation, luminance_offset, saturation_modulation, alpha });

record!(docx_parse::inline::DirectionScope {
    val, extra,
} tags { kind => "kind" } skip { id });

record!(docx_parse::section::DocumentGrid {
    grid_type => "type",
} skip { line_pitch, char_space });

record!(docx_parse::image::DrawingProperties {
    doc_pr_id => "docPrId",
    name,
    title,
    descr,
} tags { placement => "placement", drawing_type => "type" } skip { hidden, decorative });

record!(docx_parse::shape::DrawingScene {
    root,
    title,
    description,
} skip { version, decorative, hidden });

record!(docx_parse::shape::DrawingSceneNode {
    kind,
    id,
    name,
    transform,
    shape,
    children,
    fill,
    effects,
    relationship_id => "relationshipId",
});

record!(docx_parse::inline::FieldFormData {
    name,
    help_text => "helpText",
    status_text => "statusText",
    entry_macro => "entryMacro",
    exit_macro => "exitMacro",
    control_type => "controlType",
    default_value => "defaultValue",
    text_type => "textType",
    text_format => "textFormat",
    list_entries => "listEntries",
} skip { enabled, calculate_on_exit, checked, default_checked, checkbox_size, selected_index });

record!(docx_parse::formatting::FloatingTableProperties {
    horz_anchor => "horzAnchor",
    vert_anchor => "vertAnchor",
    tblp_x_spec => "tblpXSpec",
    tblp_y_spec => "tblpYSpec",
} skip { tblp_x, tblp_y, top_from_text, bottom_from_text, left_from_text, right_from_text });

record!(docx_parse::formatting::FontFamily {
    ascii,
    h_ansi => "hAnsi",
    east_asia => "eastAsia",
    cs,
    ascii_theme => "asciiTheme",
    h_ansi_theme => "hAnsiTheme",
    east_asia_theme => "eastAsiaTheme",
    cs_theme => "csTheme",
    hint,
});

record!(ooxml_drawingml::GradientFill {
    gradient_type => "type", stops,
} skip { angle });

record!(ooxml_drawingml::GradientStop {
    color,
} skip { position });

record!(ooxml_drawingml::PatternFill { preset, fg, bg });

record!(docx_parse::vml::HorizontalRule {
    alignment,
    color,
    xml,
} skip { width, width_percent, height, no_shade });

record!(docx_parse::image::Image {
    image_type => "type",
    id,
    name,
    relationship_id => "rId",
    src,
    mime_type => "mimeType",
    filename,
    alt,
    title,
    size,
    original_size => "originalSize",
    wrap,
    position,
    transform,
    padding,
    crop,
    shape_type => "shapeType",
    hlink_href => "hlinkHref",
    outline,
    effects,
    rotation_bounds => "rotationBounds",
    hyperlink,
    effect_extent => "effectExtent",
} skip {
    opacity, decorative, no_change_aspect, layout_in_cell, allow_overlap, horizontal_rule,
});

record!(ooxml_drawingml::ImageEffect {
    kind, colors, raw_name => "rawName",
} skip { amount, threshold });

record!(ooxml_drawingml::ImageEffects {
    ordered,
} skip { brightness, contrast, saturation });

record!(ooxml_drawingml::ImageHyperlink {
    href,
    tooltip,
    target,
    doc_location,
} skip { history });

record!(docx_parse::image::ImagePosition {
    simple_pos => "simplePos",
    horizontal,
    vertical,
} skip { use_simple_pos, relative_height, behind_doc, hidden, locked });

record!(docx_parse::image::ImageWrap {
    wrap_type => "type", wrap_text => "wrapText", polygon,
} skip { dist_t, dist_b, dist_l, dist_r });

record!(docx_parse::paragraph_patch::InheritanceV1 {
    paragraph,
    runs,
    paragraph_mark => "paragraphMark",
});

record!(docx_parse::paragraph_patch::InsertedTextV1 {
    text,
    attrs,
    inherit
});

record!(docx_parse::paragraph_patch::LegacyParagraphV1 {
    detail,
} tags { code => "code" } skip { ordinal, front });

record!(docx_parse::numbering::LevelOverride {
    lvl,
} skip { ilvl, start_override });

record!(ooxml_drawingml::LineEnd { end_type => "type", width, length });

record!(docx_parse::section::LineNumbering {
    restart,
} skip { start, count_by, distance });

record!(docx_parse::numbering::ListLevel {
    num_fmt => "numFmt",
    lvl_text => "lvlText",
    lvl_jc => "lvlJc",
    suffix,
    p_pr => "pPr",
    r_pr => "rPr",
    legacy,
} skip { ilvl, start, lvl_restart, is_lgl });

record!(docx_parse::numbering::ListRendering {
    marker,
    num_fmt => "numFmt",
    marker_font_family => "markerFontFamily",
    marker_color => "markerColor",
    marker_suffix => "markerSuffix",
    level_num_fmts => "levelNumFmts",
} skip {
    level, num_id, is_bullet, marker_hidden, marker_font_size, marker_bold,
    marker_italic, abstract_num_id, start_override, indent_left, indent_first_line,
    hanging_indent,
});

record!(docx_parse::notes::NoteProperties {
    position,
    num_fmt => "numFmt",
    num_restart => "numRestart",
    custom_number_format => "customNumberFormat",
    separators,
} skip { num_start });

record!(docx_parse::notes::NoteSeparatorReference {
    kind,
} skip { note_id });

record!(docx_parse::numbering::NumberingDefinitions {
    abstract_nums => "abstractNums",
    nums,
    first_picture_bullet => "firstPictureBullet",
});

record!(docx_parse::numbering::NumberingInstance {
    level_overrides => "levelOverrides",
} skip { num_id, abstract_num_id });

record!(docx_parse::section::PageBorders {
    top,
    bottom,
    left,
    right,
    display,
    offset_from => "offsetFrom",
    z_order => "zOrder",
});

record!(docx_parse::section::PageNumberingProperties {
    format,
    chapter_separator => "chapterSeparator",
} skip { start, chapter_style });

record!(docx_parse::shape::PaintStop {
    color,
} skip { position });

record!(docx_parse::formatting::ParagraphCnfStyle {
    val,
    first_row => "firstRow",
    last_row => "lastRow",
    first_column => "firstColumn",
    last_column => "lastColumn",
    odd_v_band => "oddVBand",
    even_v_band => "evenVBand",
    odd_h_band => "oddHBand",
    even_h_band => "evenHBand",
    first_row_first_column => "firstRowFirstColumn",
    first_row_last_column => "firstRowLastColumn",
    last_row_first_column => "lastRowFirstColumn",
    last_row_last_column => "lastRowLastColumn",
});

record!(docx_parse::formatting::ParagraphFormatting {
    alignment,
    line_spacing_rule => "lineSpacingRule",
    borders,
    shading,
    tabs,
    style_id => "styleId",
    frame,
    cnf_style => "cnfStyle",
    run_properties => "runProperties",
    spacing_explicit => "spacingExplicit",
    num_pr => "numPr",
    num_pr_from_style => "numPrFromStyle",
} skip {
    bidi, space_before, space_after, space_before_lines, space_after_lines,
    line_spacing, before_autospacing, after_autospacing, indent_left,
    indent_right, indent_first_line, hanging_indent, indent_left_chars, indent_right_chars,
    indent_first_line_chars, hanging_indent_chars, keep_next, keep_lines, widow_control,
    page_break_before, contextual_spacing, outline_level,
    suppress_line_numbers, suppress_auto_hyphens, snap_to_grid, auto_space_de,
    auto_space_dn, adjust_right_ind,
});

record!(docx_parse::formatting::ParagraphFrame {
    h_anchor => "hAnchor",
    v_anchor => "vAnchor",
    x_align => "xAlign",
    y_align => "yAlign",
    wrap,
} skip { width, height, x, y });

record!(docx_parse::paragraph_patch::ParagraphPatchV1 {
    session_key => "sessionKey",
    seed,
    control_text => "controlText",
    atom_edits => "atomEdits",
    text_edits => "textEdits",
    run_edits => "runEdits",
    para_deltas => "paraDeltas",
    para_inherit => "paraInherit",
    mark_inherit => "markInherit",
    result_sha256 => "resultSha256",
} tags { inheritance => "inheritance" } skip { ordinal, front });

record!(docx_parse::shape::PictureTile {
    alignment, flip,
} skip { offset_x, offset_y, scale_x, scale_y });

record!(docx_parse::image::PositionAxis {
    relative_to => "relativeTo", alignment,
} skip { pos_offset, offset });

record!(docx_parse::paragraph::RawAttribute { name, value });

record!(docx_parse::relationships::Relationship {
    id,
    relationship_type => "type",
    target,
} tags { target_mode => "targetMode" });

record!(docx_parse::paragraph_patch::RunEditV1 {
    deltas,
    target,
    inherit,
} skip { from, to });

record!(docx_parse::formatting::RunLanguage { latin, east_asia => "eastAsia", bidi });

record!(docx_parse::serializer::S13ParagraphId {
    part, para_id => "paraId",
} skip { ordinal });

record!(docx_parse::serializer::S13ParagraphIds {
    removed_comment_ids => "removedCommentIds",
    section_edits => "sectionEdits",
    assignments,
    patched_parts => "patchedParts",
    spliced_parts => "splicedParts",
    whole_parts => "wholeParts",
    touched_parts => "touchedParts",
    page_numbers => "pageNumbers",
    opened_watermarks => "openedWatermarks",
} skip { opened_fields });

record!(docx_parse::serializer::S13PageNumbers {
    part,
    sha256,
    paragraphs
});

record!(docx_parse::serializer::S13PageNumber { code, from, to } skip { locked });

record!(docx_parse::serializer::S13PatchedPart { part, para_ids => "paraIds" });

record!(docx_parse::serializer::S13SaveOptions {
    modified_by => "modifiedBy",
} skip { update_modified_date });

record!(docx_parse::serializer::S13SelectiveSave {
    changed_para_ids => "changedParaIds",
    source_paragraphs => "sourceParagraphs",
});

record!(docx_parse::serializer::S13SourceParagraphs {
    part_sha256 => "partSha256",
    paragraphs,
});

record!(docx_parse::serializer::S13SplicedPart {
    part,
    sha256,
    inserted,
    replaced,
    paragraph_patches => "paragraphPatches",
    legacy_paragraphs => "legacyParagraphs",
    table_patches => "tablePatches",
} skip { paragraphs, changed, removed, format_only, stayed, breaks });

record!(docx_parse::serializer::paragraph_ids::S13TouchedPart {
    part,
    unedited,
    lines,
    opened,
    names,
} skip { touched });

record!(docx_parse::serializer::S13EditedLines { edited, made } skip { stayed });

record!(docx_parse::serializer::paragraph_ids::S13WholePart {
    part, sha256,
} skip { changed });

record!(docx_parse::inline::SdtCheckboxGlyph { value, font });

record!(docx_parse::inline::SdtControlState {
    value,
    selected_value => "selectedValue",
} skip { checked, selected_index, enabled, placeholder });

record!(docx_parse::inline::SdtDataBinding {
    xpath,
    store_item_id => "storeItemID",
    prefix_mappings => "prefixMappings",
});

record!(docx_parse::inline::SdtDateState {
    full_date => "fullDate",
    format,
    language,
    calendar,
    storage_format => "storageFormat",
});

record!(docx_parse::inline::SdtGalleryState {
    gallery, category,
} skip { unique });

record!(docx_parse::inline::SdtListItem { display_text => "displayText", value });

record!(docx_parse::inline::SdtProperties {
    sdt_type => "sdtType",
    alias,
    tag,
    lock,
    placeholder,
    date_format => "dateFormat",
    list_items => "listItems",
    run_properties => "runProperties",
    date_state => "dateState",
    list_last_value => "listLastValue",
    checked_state => "checkedState",
    unchecked_state => "uncheckedState",
    gallery,
    appearance,
    color,
    control_state => "controlState",
    data_binding => "dataBinding",
    raw_properties_xml => "rawPropertiesXml",
    raw_end_properties_xml => "rawEndPropertiesXml",
} skip {
    id, showing_placeholder, checked, temporary, label, tab_index, multi_line,
    repeating_section, repeating_section_item,
});

record!(docx_parse::section::SectionBackground {
    color,
    theme_color => "themeColor",
    theme_tint => "themeTint",
    theme_shade => "themeShade",
});

record!(docx_parse::serializer::SectionEdit {
    properties,
} skip { paragraph, body_paragraphs, donor });

record!(docx_parse::serializer::SectionEdits {
    sha256, edits,
} skip { only_sections });

record!(docx_parse::section::SectionProperties {
    section_id => "sectionId",
    orientation,
    section_start => "sectionStart",
    vertical_align => "verticalAlign",
    header_references => "headerReferences",
    footer_references => "footerReferences",
    line_numbers => "lineNumbers",
    page_numbering => "pageNumbering",
    page_borders => "pageBorders",
    background,
    footnote_pr => "footnotePr",
    endnote_pr => "endnotePr",
    doc_grid => "docGrid",
    columns,
} skip {
    page_width, page_height, margin_top, margin_bottom, margin_left, margin_right,
    header_distance, footer_distance, gutter, column_count, column_space, equal_width,
    separator, footnote_columns, bidi, title_pg, even_and_odd_headers,
    paper_src_first, paper_src_other,
});

record!(docx_parse::paragraph_patch::SeedV1 {
    units,
    properties,
    unit_sha256 => "unitSha256",
    inherit,
});

record!(docx_parse::serializer::SerializerDeterminism { seed, now });

record!(docx_parse::scalars::ShadingProperties {
    color,
    fill,
    pattern
});

record!(docx_parse::shape::ShapeEffect {
    kind, color, raw_name => "rawName",
} skip { opacity, blur_radius, distance, direction, size });

record!(ooxml_drawingml::ShapeFill { fill_type => "type", color, gradient, pattern });

record!(docx_parse::shape::ShapeFillPaint {
    kind,
    color,
    theme_color => "themeColor",
    gradient_type => "gradientType",
    stops,
    path_shape => "pathShape",
    pattern_preset => "patternPreset",
    foreground_color => "foregroundColor",
    background_color => "backgroundColor",
    picture,
    fill_mode => "fillMode",
    tile,
    focus_rect => "focusRect",
    src_rect => "srcRect",
    stretch_rect => "stretchRect",
} skip {
    angle, rotate_with_shape, theme_ref_index, picture_opacity,
});

record!(ooxml_drawingml::ShapeOutline {
    color,
    gradient,
    style,
    cap,
    join,
    head_end => "headEnd",
    tail_end => "tailEnd",
} skip { width });

record!(docx_parse::shape::ShapeStrokePaint {
    fill,
    dash,
    compound,
    alignment,
    cap,
    join,
    head_end => "headEnd",
    tail_end => "tailEnd",
} skip { width, custom_dash, miter_limit, theme_ref_index });

record!(docx_parse::shape::ShapeTextBodyProperties {
    vertical,
    anchor,
    wrap,
    horizontal_overflow => "horizontalOverflow",
    vertical_overflow => "verticalOverflow",
    auto_fit => "autoFit",
    preset_text_warp => "presetTextWarp",
    margins,
} skip {
    rotation, upright, anchor_center, columns, column_spacing, font_scale,
    line_spacing_reduction, from_word_art,
});

record!(docx_parse::section::StoryReference {
    reference_type => "type",
    relationship_id => "rId",
});

record!(docx_parse::shape::StrokeEnd { end_type => "type", width, length });

record!(docx_parse::tabs::TabStop {
    alignment, leader,
} skip { position });

record!(docx_parse::formatting::TableCellFormatting {
    width,
    borders,
    margins,
    shading,
    vertical_align => "verticalAlign",
    text_direction => "textDirection",
    v_merge => "vMerge",
    conditional_format => "conditionalFormat",
} skip { grid_span, fit_text, no_wrap, hide_mark });

record!(docx_parse::formatting::TableFormatting {
    caption,
    description,
    width,
    justification,
    cell_spacing => "cellSpacing",
    indent,
    borders,
    cell_margins => "cellMargins",
    layout,
    style_id => "styleId",
    look,
    shading,
    overlap,
    floating,
} skip { bidi, style_row_band_size, style_col_band_size });

record!(docx_parse::formatting::TableLook {
    value,
} skip { first_column, first_row, last_column, last_row, no_h_band, no_v_band });

record!(docx_parse::formatting::TableMeasurement {
    kind => "type",
} skip { value });

record!(docx_parse::formatting::TableRowFormatting {
    cell_margins => "cellMargins",
    height,
    height_rule => "heightRule",
    justification,
    width_before => "widthBefore",
    width_after => "widthAfter",
    conditional_format => "conditionalFormat",
} skip {
    header, cant_split, hidden, hidden_content_only, grid_before, grid_after,
});

record!(docx_parse::paragraph_patch::TextEditV1 {
    insert,
} tags { donor => "donor" } skip { from, to });

record!(docx_parse::formatting::TextFill {
    kind, color, stops,
} skip { angle });

record!(docx_parse::formatting::TextFormatting {
    underline,
    vert_align => "vertAlign",
    color,
    highlight,
    shading,
    font_family => "fontFamily",
    language,
    ligatures,
    effect,
    emphasis_mark => "emphasisMark",
    modern_effects => "modernEffects",
    style_id => "styleId",
} skip {
    bold, bold_cs, italic, italic_cs, strike, double_strike, small_caps, all_caps,
    hidden, font_size, font_size_cs, spacing, position, scale, kerning,
    contextual_alternates, emboss, imprint, outline, shadow, rtl, cs, snap_to_grid,
});

record!(docx_parse::formatting::TextGlow {
    color,
} skip { radius });

record!(docx_parse::formatting::TextGradientStop {
    color,
} skip { position });

record!(docx_parse::formatting::TextModernEffects {
    glow,
    shadow,
    reflection,
    text_fill => "textFill",
    text_outline => "textOutline",
});

record!(docx_parse::formatting::TextOutline {
    color, dash,
} skip { width, no_fill });

record!(docx_parse::formatting::TextShadow {
    color,
} skip { blur_radius, distance, direction });

record!(docx_parse::scalars::UnderlineValue { style, color });

impl Visit for docx_parse::vml::WatermarkBox {
    fn visit<const PATHS: bool>(&self, collector: &mut Collector<PATHS>) {
        collector.field("horizontal", &self.horizontal);
        collector.field("horizontalRelative", &self.horizontal_relative);
        collector.field("vertical", &self.vertical);
        collector.field("verticalRelative", &self.vertical_relative);
    }
}
