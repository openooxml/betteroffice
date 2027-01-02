//! Word paragraph identities (`w14:paraId`): value rules, allocation, the
//! package inventory, and identity patches applied in place to source XML.

use std::collections::{BTreeMap, BTreeSet, HashMap};
use std::ops::Range;

use quick_xml::Reader;
use quick_xml::events::Event;

pub const W14_NAMESPACE: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
pub const MC_NAMESPACE: &str = "http://schemas.openxmlformats.org/markup-compatibility/2006";

/// Largest paragraph ID Word accepts; the value must stay below `0x80000000`.
pub const MAX_PARAGRAPH_ID: u32 = 0x7FFF_FFFF;
/// Largest paragraph ID [`allocate_paragraph_id`] generates; it never generates zero.
pub const MAX_GENERATED_PARAGRAPH_ID: u32 = 0x7FFF_FFFE;
const PROBES: u32 = 64;

/// Parses an authored paragraph ID: eight hexadecimal digits in either case, at
/// most [`MAX_PARAGRAPH_ID`].
pub fn parse_paragraph_id(value: &str) -> Option<u32> {
    if value.len() != 8 || !value.bytes().all(|byte| byte.is_ascii_hexdigit()) {
        return None;
    }
    u32::from_str_radix(value, 16)
        .ok()
        .filter(|id| *id <= MAX_PARAGRAPH_ID)
}

pub fn format_paragraph_id(id: u32) -> String {
    format!("{id:08X}")
}

/// The `attempt`-th allocation candidate for `owner`: FNV-1a over the owner's
/// UTF-8, a `0xFF` separator and the little-endian attempt, mapped into
/// `1..=MAX_GENERATED_PARAGRAPH_ID`.
pub fn paragraph_id_candidate(owner: &str, attempt: u32) -> u32 {
    let mut hash = 0xcbf2_9ce4_8422_2325_u64;
    for byte in owner.bytes().chain([0xFF]).chain(attempt.to_le_bytes()) {
        hash ^= u64::from(byte);
        hash = hash.wrapping_mul(0x0000_0100_0000_01b3);
    }
    1 + (hash % u64::from(MAX_GENERATED_PARAGRAPH_ID)) as u32
}

/// Allocates deterministically for `owner`: the first of 64 hashed candidates
/// `occupied` lacks, else the smallest ID it lacks. `None` only when no ID is
/// free.
pub fn allocate_paragraph_id(owner: &str, occupied: &BTreeSet<u32>) -> Option<u32> {
    allocate_paragraph_id_where(owner, |id| occupied.contains(&id))
}

/// [`allocate_paragraph_id`] over an occupancy test, for IDs held in several sets.
pub fn allocate_paragraph_id_where(owner: &str, occupied: impl Fn(u32) -> bool) -> Option<u32> {
    allocate_below(owner, occupied, MAX_GENERATED_PARAGRAPH_ID)
}

fn allocate_below(owner: &str, occupied: impl Fn(u32) -> bool, max: u32) -> Option<u32> {
    (0..PROBES)
        .map(|attempt| paragraph_id_candidate(owner, attempt))
        .find(|id| *id <= max && !occupied(*id))
        .or_else(|| (1..=max).find(|id| !occupied(*id)))
}

/// Every valid paragraph ID an XML part of the package already uses: the
/// `paraId` and `paraIdParent` attributes of stories, notes, comments, their
/// companion parts and nested XML alike, each part counted once.
pub fn package_paragraph_ids(parts: &[(String, Vec<u8>)]) -> BTreeSet<u32> {
    let mut ids = BTreeSet::new();
    for (path, bytes) in parts {
        if path.to_ascii_lowercase().ends_with(".xml") {
            ids.extend(paragraph_id_attributes(bytes));
        }
    }
    ids
}

/// The valid Word paragraph ID of every `w:p` in each XML part of a DOCX
/// package, by part URI, in document order and in canonical form. Namespaces
/// resolve as in [`paragraph_occurrences`].
pub fn paragraph_ids_by_part(
    data: &[u8],
) -> Result<BTreeMap<String, Vec<String>>, crate::xml::ParseError> {
    let parts = ooxml_opc::unzip_parts(data).map_err(crate::xml::ParseError::Container)?;
    Ok(parts
        .iter()
        .filter(|(path, _)| path.to_ascii_lowercase().ends_with(".xml"))
        .filter_map(|(path, bytes)| {
            ooxml_opc::progress::pulse();
            let occurrences = paragraph_occurrences(std::str::from_utf8(bytes).ok()?)?;
            let ids: Vec<String> = occurrences
                .into_iter()
                .filter_map(|occurrence| parse_paragraph_id(occurrence.para_id.as_deref()?))
                .map(format_paragraph_id)
                .collect();
            (!ids.is_empty()).then(|| (format!("/{}", path.trim_start_matches('/')), ids))
        })
        .collect())
}

/// The valid values of every `paraId` and `paraIdParent` attribute of one
/// XML part, decoded and unescaped as the parser reads them.
pub fn paragraph_id_attributes(xml: &[u8]) -> BTreeSet<u32> {
    let mut ids = BTreeSet::new();
    let mut reader = Reader::from_reader(xml);
    loop {
        match reader.read_event() {
            Ok(Event::Start(element) | Event::Empty(element)) => {
                for attribute in element.attributes().flatten() {
                    if !matches!(
                        attribute.key.local_name().as_ref(),
                        b"paraId" | b"paraIdParent"
                    ) {
                        continue;
                    }
                    #[allow(deprecated)]
                    let value = attribute.decode_and_unescape_value(reader.decoder());
                    if let Some(id) = value.ok().as_deref().and_then(parse_paragraph_id) {
                        ids.insert(id);
                    }
                }
            }
            Ok(Event::Eof) | Err(_) => break,
            Ok(_) => {}
        }
    }
    ids
}

/// One `w:p` start tag of a part; ordinals count them in document order.
#[derive(Clone, Debug, Eq, PartialEq)]
pub struct ParagraphOccurrence {
    pub ordinal: u32,
    /// Byte range of the start tag.
    pub tag: Range<usize>,
    /// The authored paragraph ID, unescaped: `w14:paraId`, else `paraId`, else `w:paraId`.
    pub para_id: Option<String>,
    /// The unescaped `w:id` of the enclosing `w:comment`, `w:footnote` or `w:endnote`.
    pub item_id: Option<String>,
}

pub(crate) struct Tag<'a> {
    pub(crate) range: Range<usize>,
    pub(crate) name: &'a str,
    pub(crate) end: bool,
    pub(crate) empty: bool,
    pub(crate) attributes: Vec<(&'a str, Range<usize>)>,
}

#[cfg(feature = "test-support")]
static TAGGED_BYTES: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);

/// The bytes [`tags`] has read since the previous call, so a test can pin how often a save
/// tokenizes a part.
#[cfg(feature = "test-support")]
pub fn take_tagged_bytes() -> usize {
    TAGGED_BYTES.swap(0, std::sync::atomic::Ordering::Relaxed)
}

/// Walks the tags of `xml` in order, skipping comments, CDATA, processing
/// instructions and declarations. `None` on an unterminated construct.
pub(crate) fn tags(xml: &str) -> Option<Vec<Tag<'_>>> {
    #[cfg(feature = "test-support")]
    TAGGED_BYTES.fetch_add(xml.len(), std::sync::atomic::Ordering::Relaxed);
    let bytes = xml.as_bytes();
    let mut result = Vec::new();
    let mut cursor = 0;
    while let Some(relative) = xml[cursor..].find('<') {
        let start = cursor + relative;
        let rest = &xml[start..];
        let skip = if rest.starts_with("<!--") {
            Some("-->")
        } else if rest.starts_with("<![CDATA[") {
            Some("]]>")
        } else if rest.starts_with("<?") {
            Some("?>")
        } else {
            None
        };
        if let Some(terminator) = skip {
            cursor = start + rest.find(terminator)? + terminator.len();
            continue;
        }
        let mut quote = None;
        let mut close = None;
        for (offset, byte) in bytes[start + 1..].iter().enumerate() {
            match (quote, *byte) {
                (None, b'"' | b'\'') => quote = Some(*byte),
                (Some(current), byte) if current == byte => quote = None,
                (None, b'>') => {
                    close = Some(start + 1 + offset);
                    break;
                }
                _ => {}
            }
        }
        let close = close?;
        cursor = close + 1;
        if rest.starts_with("<!") {
            continue;
        }
        let end = rest.starts_with("</");
        let inner = &xml[start + if end { 2 } else { 1 }..close];
        let name_end = inner
            .find(|character: char| character.is_ascii_whitespace() || character == '/')
            .unwrap_or(inner.len());
        let name = &inner[..name_end];
        let empty = !end && inner.trim_end().ends_with('/');
        let mut attributes = Vec::new();
        if !end {
            let base = start + 1;
            let mut position = name_end;
            let text = inner.as_bytes();
            loop {
                while position < text.len() && text[position].is_ascii_whitespace() {
                    position += 1;
                }
                if position >= text.len() || text[position] == b'/' {
                    break;
                }
                let key_start = position;
                while position < text.len()
                    && !text[position].is_ascii_whitespace()
                    && text[position] != b'='
                {
                    position += 1;
                }
                let key = &inner[key_start..position];
                while position < text.len() && text[position] != b'"' && text[position] != b'\'' {
                    position += 1;
                }
                let quote = *text.get(position)?;
                let value_start = position + 1;
                let value_end = value_start + inner[value_start..].find(quote as char)?;
                attributes.push((key, base + value_start..base + value_end));
                position = value_end + 1;
            }
        }
        result.push(Tag {
            range: start..close + 1,
            name,
            end,
            empty,
            attributes,
        });
    }
    Some(result)
}

/// An attribute value as the parser reads it; `None` when it does not unescape.
pub(crate) fn unescaped(xml: &str, range: Range<usize>) -> Option<String> {
    quick_xml::escape::unescape(&xml[range])
        .ok()
        .map(|value| value.into_owned())
}

pub(crate) fn attribute<'a>(tag: &Tag<'a>, name: &str) -> Option<Range<usize>> {
    tag.attributes
        .iter()
        .find(|(key, _)| *key == name)
        .map(|(_, range)| range.clone())
}

pub(crate) fn ensure_ignorable(
    xml: &str,
    root: &Tag<'_>,
    ignored: &str,
    declarations: &mut String,
    edits: &mut Vec<(Range<usize>, String)>,
) -> Option<String> {
    let bound: BTreeMap<&str, String> = root
        .attributes
        .iter()
        .filter_map(|(name, range)| Some((name.strip_prefix("xmlns:")?, range)))
        .map(|(prefix, range)| Some((prefix, unescaped(xml, range.clone())?)))
        .collect::<Option<_>>()?;
    if let Some((prefix, range)) = root.attributes.iter().find_map(|(name, range)| {
        let (prefix, local) = name.split_once(':')?;
        (local == "Ignorable" && bound.get(prefix).is_some_and(|uri| uri == MC_NAMESPACE))
            .then(|| (prefix, range.clone()))
    }) {
        let value = unescaped(xml, range.clone())?;
        if !value.split_whitespace().any(|prefix| prefix == ignored) {
            let suffix = if value.is_empty() {
                ignored.to_owned()
            } else {
                format!(" {ignored}")
            };
            edits.push((range.end..range.end, suffix));
        }
        return Some(prefix.to_owned());
    }
    let prefix = bound
        .get_key_value("mc")
        .filter(|(_, uri)| uri.as_str() == MC_NAMESPACE)
        .or_else(|| bound.iter().find(|(_, uri)| uri.as_str() == MC_NAMESPACE))
        .map(|(prefix, _)| (*prefix).to_owned())
        .unwrap_or_else(|| {
            let prefix = (0..)
                .map(|index| {
                    if index == 0 {
                        "mc".to_owned()
                    } else {
                        format!("mc{index}")
                    }
                })
                .find(|prefix| !bound.contains_key(prefix.as_str()))
                .unwrap_or_default();
            declarations.push_str(&format!(" xmlns:{prefix}=\"{MC_NAMESPACE}\""));
            prefix
        });
    declarations.push_str(&format!(" {prefix}:Ignorable=\"{ignored}\""));
    Some(prefix)
}

/// Which of a `w:p` element's attribute names is its Word 2010 `paraId`: one
/// whose prefix `resolve` binds to that namespace, else a literal
/// `w14:paraId` when `w14` is unbound.
pub fn word_para_id_name<'a, 'b>(
    names: impl IntoIterator<Item = &'a str>,
    resolve: impl Fn(&str) -> Option<&'b str>,
) -> Option<&'a str> {
    let mut unbound = None;
    for name in names {
        let Some((prefix, "paraId")) = name.split_once(':') else {
            continue;
        };
        match resolve(prefix) {
            Some(W14_NAMESPACE) => return Some(name),
            None if prefix == "w14" => unbound = Some(name),
            _ => {}
        }
    }
    unbound
}

/// The namespace declarations in scope while walking a part's tags.
#[derive(Default)]
struct Scopes<'a>(Vec<Vec<(&'a str, &'a str)>>);

impl<'a> Scopes<'a> {
    fn enter(&mut self, xml: &'a str, tag: &Tag<'a>) {
        self.0.push(
            tag.attributes
                .iter()
                .filter_map(|(key, range)| {
                    Some((key.strip_prefix("xmlns:")?, xml[range.clone()].trim()))
                })
                .collect(),
        );
    }

    fn leave(&mut self) {
        self.0.pop();
    }

    fn resolve(&self, prefix: &str) -> Option<&'a str> {
        self.0.iter().rev().find_map(|scope| {
            scope
                .iter()
                .find(|(bound, _)| *bound == prefix)
                .map(|(_, uri)| *uri)
        })
    }

    /// The Word 2010 `paraId` attribute of `tag`; see [`word_para_id_name`].
    fn word_para_id(&self, tag: &Tag<'_>) -> Option<Range<usize>> {
        let name = word_para_id_name(tag.attributes.iter().map(|(key, _)| *key), |prefix| {
            self.resolve(prefix)
        })?;
        attribute(tag, name)
    }

    /// The value range of the paragraph ID attribute the parser reads, in its order.
    fn para_id(&self, tag: &Tag<'_>) -> Option<Range<usize>> {
        self.word_para_id(tag)
            .or_else(|| attribute(tag, "paraId"))
            .or_else(|| attribute(tag, "w:paraId"))
    }
}

/// Walks the tags of `xml` with the namespace bindings in scope at each start
/// tag; `visit` sees every tag, end tags included.
fn walk<'a>(xml: &'a str, mut visit: impl FnMut(&Tag<'a>, &Scopes<'a>)) -> Option<()> {
    let mut scopes = Scopes::default();
    for tag in tags(xml)? {
        if tag.end {
            visit(&tag, &scopes);
            scopes.leave();
            continue;
        }
        scopes.enter(xml, &tag);
        visit(&tag, &scopes);
        if tag.empty {
            scopes.leave();
        }
    }
    Some(())
}

/// Every `w:p` start tag of a part in document order. `None` when the XML
/// cannot be scanned.
pub fn paragraph_occurrences(xml: &str) -> Option<Vec<ParagraphOccurrence>> {
    paragraph_inventory(xml, false).map(|part| part.0)
}

type BodyInventory = (Vec<ParagraphOccurrence>, Vec<Range<u32>>, (Vec<u32>, bool));

#[doc(hidden)]
pub fn paragraph_inventory(xml: &str, collect: bool) -> Option<BodyInventory> {
    use crate::xml::{local_name, namespaces, rebinds_standard_prefix};
    let mut items: Vec<Option<String>> = Vec::new();
    let (mut occurrences, mut ranges) = (Vec::new(), Vec::new());
    let (mut transfers, mut cells) = (Vec::new(), collect);
    let mut path = [""; 7];
    let mut has_cell = false;
    let (mut valid, mut bodies) = (true, 0);
    let (mut pending, mut last) = (None, 0);
    let (mut fields, mut cell) = (0, 0);
    let (mut prefixes, mut sections) = (HashMap::new(), HashMap::new());
    walk(xml, |tag, scopes| {
        let ordinal = occurrences.len() as u32;
        let depth = scopes.0.len();
        if collect && !tag.end {
            let name = tag.name;
            let bindings = scopes.0.last().unwrap();
            valid &= !tag.attributes.iter().any(|(key, _)| *key == "xmlns")
                && bindings.iter().all(|&(prefix, uri)| {
                    !rebinds_standard_prefix(prefix, uri)
                        && *prefixes.entry(prefix).or_insert(uri) == uri
                });
            if depth == 1 {
                valid &= name == "w:document" && scopes.resolve("w") == Some(namespaces::W);
            }
            bodies += usize::from(local_name(name) == "body");
            valid &= bodies <= 1;
            let level = depth.min(path.len());
            path[level - 1] = name;
            has_cell |= name == "w:tc";
            let value = |key| attribute(tag, key).and_then(|r| unescaped(xml, r));
            cells &= match depth {
                4 if path[2] == "w:tbl" => matches!(name, "w:tblPr" | "w:tblGrid" | "w:tr"),
                5 if path[3] == "w:tr" => matches!(name, "w:trPr" | "w:tblPrEx" | "w:tc"),
                6 if path[4] == "w:tc" => name == "w:p" || name == "w:tcPr" && ordinal == cell,
                _ => path[2] != "w:tbl" || local_name(name) != "fldChar",
            };
            match local_name(name) {
                "gridSpan" | "gridBefore" | "gridAfter" | "hMerge" | "sdt" | "cellIns"
                | "cellDel" | "cellMerge" | "oMath" | "oMathPara" => cells = false,
                "fldChar" => match value("w:fldCharType").as_deref() {
                    Some("begin") => fields += 1,
                    Some("end") if fields > 0 => fields -= 1,
                    Some("separate") => {}
                    _ => valid = false,
                },
                "tbl" => valid &= depth == 3 && path[1] == "w:body",
                "tr" => valid &= depth == 4 && path[2] == "w:tbl",
                "tc" if depth == 5 && path[3] == "w:tr" && !tag.empty => cell = ordinal,
                "p" if name == "w:p" && depth != 3 => {
                    let nested = path[2] == "w:p" && path[3] != "w:pPr";
                    valid &= nested || depth == 6 && path[4] == "w:tc";
                }
                "pPr" | "sectPr" | "pgSz" | "pgMar" | "type" if depth <= 6 => {
                    let block = if depth == 3 { 0 } else { last };
                    valid &= sections.insert((name, depth), block) != Some(block);
                }
                "tc" | "vMerge" | "ins" | "del" | "footnoteRef" | "endnoteRef"
                | "commentReference" | "footnoteReference" | "endnoteReference" => valid = false,
                "bookmarkStart" | "bookmarkEnd" | "permStart" | "permEnd" => {
                    cells &= path[2] == "w:p" && local_name(name).starts_with("bookmark");
                    valid &= tag.empty && attribute(tag, "w:id").is_some();
                }
                "proofErr" => match value("w:type").as_deref() {
                    Some("spellStart" | "spellEnd" | "gramStart" | "gramEnd") => {}
                    _ => valid = false,
                },
                n if n.starts_with("move") || n.starts_with("customXmlMove") => valid = false,
                n if n.ends_with("RangeStart") || n.ends_with("RangeEnd") => valid = false,
                n => valid &= !n.ends_with("Change"),
            }
            if depth <= 3 {
                let gap = &xml[last..tag.range.start];
                let adjacent = || gap.trim_matches([' ', '\t', '\r', '\n']).is_empty();
                pending = match (depth, path[1], name, pending) {
                    (3, "w:body", "w:tbl", _) => Some((ordinal, 0)),
                    (3, _, "w:p", Some((at, n))) if at < ordinal && adjacent() => Some((at, n + 1)),
                    _ => None,
                };
            }
            pending =
                pending.filter(|_| table_sequence_tag(&path[2..level], name, !bindings.is_empty()));
        }
        cells &= tag.name != "w:tr" || !(tag.end || tag.empty) || std::mem::take(&mut has_cell);
        valid &= !tag.end || tag.name != "w:tc" || ordinal > cell;
        pending = pending.filter(|_| depth != 3 || fields == 0);
        if depth == 3 && (tag.end || tag.empty) {
            last = tag.range.end;
            if let Some((start, 0)) = pending.filter(|(start, _)| *start < ordinal) {
                ranges.push(start..ordinal);
            }
            if let Some((start, 2)) = pending {
                transfers.push(start);
                pending = None;
            }
        }
        match tag.name {
            "w:comment" | "w:footnote" | "w:endnote" => {
                if tag.end {
                    items.pop();
                } else if !tag.empty {
                    items.push(attribute(tag, "w:id").and_then(|range| unescaped(xml, range)));
                }
            }
            "w:p" if !tag.end => {
                ooxml_opc::progress::tick();
                occurrences.push(ParagraphOccurrence {
                    ordinal,
                    para_id: scopes.para_id(tag).and_then(|range| unescaped(xml, range)),
                    item_id: items.last().cloned().flatten(),
                    tag: tag.range.clone(),
                });
            }
            _ => {}
        }
    })?;
    let checks = valid.then_some((transfers, cells)).unwrap_or_default();
    Some((occurrences, if valid { ranges } else { Vec::new() }, checks))
}

fn table_sequence_tag(path: &[&str], name: &str, declares: bool) -> bool {
    match crate::xml::local_name(name) {
        "tbl" => path == ["w:tbl"],
        "tr" => path == ["w:tbl", "w:tr"],
        "tc" => path == ["w:tbl", "w:tr", "w:tc"],
        "p" if path[0] == "w:tbl" => path == ["w:tbl", "w:tr", "w:tc", "w:p"],
        "AlternateContent" | "Choice" | "Fallback" | "sdt" | "sdtContent" | "customXml"
        | "smartTag" | "txbx" | "txbxContent" | "textbox" => false,
        _ if path[0] == "w:tbl" => true,
        _ if declares || !name.starts_with("w:") => false,
        "proofErr" | "bookmarkStart" | "bookmarkEnd" | "permStart" | "permEnd" | "oMath"
        | "oMathPara" => false,
        "sectPr" | "numberingChange" | "pPrChange" | "rPrChange" | "ins" | "del" | "moveFrom"
        | "moveTo" | "conflictIns" | "conflictDel" | "pict" | "drawing" | "br" | "cr"
        | "fldChar" | "fldSimple" | "instrText" => false,
        "p" => path.len() == 1,
        _ if matches!(path, [_, "w:pPr", ..] | [_, "w:r", "w:rPr", ..]) => true,
        _ if matches!(path, [_, "w:r"]) => true,
        "t" | "tab" | "noBreakHyphen" | "softHyphen" | "sym" | "lastRenderedPageBreak" => {
            matches!(path, [_, "w:r", _])
        }
        _ => false,
    }
}

/// Whether the model reads the setting `tag` and does not write it back: one that says off, none or
/// automatic, which only a style that turns the setting on gives a meaning.
fn unwritten(xml: &str, tag: &Tag) -> bool {
    let value = |name| attribute(tag, name).and_then(|at| unescaped(xml, at));
    let is = |name, off: &[&str]| value(name).is_some_and(|value| off.contains(&&*value));
    match tag.name {
        "w:caps" | "w:smallCaps" | "w:strike" | "w:dstrike" | "w:outline" | "w:shadow"
        | "w:emboss" | "w:imprint" | "w:vanish" | "w:rtl" => is("w:val", &["0", "false", "off"]),
        "w:highlight" | "w:u" | "w:em" => is("w:val", &["none"]),
        "w:color" => is("w:val", &["auto"]),
        "w:vertAlign" => is("w:val", &["baseline"]),
        "w:shd" => value("w:fill").is_none_or(|fill| fill == "auto"),
        "w:tab" => is("w:leader", &["none"]),
        _ => false,
    }
}

/// Whether the paragraph `xml` holds nothing but text, with settings that the model writes as it
/// reads them, beside the end of a section.
pub fn holds_only_text(xml: &str) -> bool {
    let known = |path: &[&str], tag: &Tag| match path {
        [] => tag.name == "w:p",
        ["w:p"] => matches!(tag.name, "w:pPr" | "w:r" | "w:proofErr"),
        ["w:p", "w:r"] => matches!(
            tag.name,
            "w:rPr" | "w:t" | "w:tab" | "w:lastRenderedPageBreak"
        ),
        ["w:p", "w:r", "w:rPr"] | ["w:p", "w:pPr", "w:rPr"] => {
            RUN_SETTINGS.contains(&tag.name) && !unwritten(xml, tag)
        }
        ["w:p", "w:pPr", "w:tabs"] => !unwritten(xml, tag),
        ["w:p", "w:pPr"] => PARAGRAPH_SETTINGS.contains(&tag.name),
        ["w:p", "w:pPr", "w:sectPr", ..] | ["w:p", "w:pPr", "w:numPr" | "w:pBdr"] => true,
        _ => false,
    };
    let Some(tags) = tags(xml) else {
        return false;
    };
    let mut path = Vec::new();
    tags.iter().all(|tag| {
        if tag.end {
            path.pop();
            return true;
        }
        let known = known(&path, tag);
        if !tag.empty {
            path.push(tag.name);
        }
        known
    })
}

const RUN_SETTINGS: [&str; 31] = [
    "w:rStyle",
    "w:rFonts",
    "w:b",
    "w:bCs",
    "w:i",
    "w:iCs",
    "w:caps",
    "w:smallCaps",
    "w:strike",
    "w:dstrike",
    "w:outline",
    "w:shadow",
    "w:emboss",
    "w:imprint",
    "w:vanish",
    "w:color",
    "w:spacing",
    "w:w",
    "w:kern",
    "w:position",
    "w:sz",
    "w:szCs",
    "w:highlight",
    "w:u",
    "w:em",
    "w:shd",
    "w:vertAlign",
    "w:rtl",
    "w:lang",
    "w14:ligatures",
    "w14:cntxtAlts",
];

const PARAGRAPH_SETTINGS: [&str; 24] = [
    "w:pStyle",
    "w:keepNext",
    "w:keepLines",
    "w:pageBreakBefore",
    "w:widowControl",
    "w:numPr",
    "w:suppressLineNumbers",
    "w:pBdr",
    "w:shd",
    "w:tabs",
    "w:suppressAutoHyphens",
    "w:autoSpaceDE",
    "w:autoSpaceDN",
    "w:bidi",
    "w:adjustRightInd",
    "w:snapToGrid",
    "w:spacing",
    "w:ind",
    "w:contextualSpacing",
    "w:jc",
    "w:outlineLvl",
    "w:cnfStyle",
    "w:rPr",
    "w:sectPr",
];

/// Which paragraphs of a part hold or adjoin XML that a save may copy but not edit, such as a
/// comment, an element of another namespace or a `w:t` with an outer space Word drops.
#[derive(Clone, Debug, Default)]
pub struct UnusualSpots {
    inside: BTreeSet<u32>,
    /// Those of `inside` with a spot other than a comment, processing instruction, CDATA section
    /// or foreign element.
    modelled: BTreeSet<u32>,
    beside: BTreeSet<u32>,
    outside: bool,
}

impl UnusualSpots {
    /// `None` when no byte of `xml` can be kept, because the parser does not read it as written.
    pub fn find(xml: &str) -> Option<Self> {
        let spots = crate::xml::unusual_spots(xml.as_bytes())?;
        let mut found = Self::default();
        if spots.is_empty() {
            return Some(found);
        }
        // Each paragraph outside any other, with the ordinals of those in it.
        let mut paragraphs: Vec<(Range<usize>, Range<u32>)> = Vec::new();
        let (mut depth, mut count) = (0usize, 0u32);
        for tag in tags(xml)?.into_iter().filter(|tag| tag.name == "w:p") {
            if tag.end {
                depth = depth.checked_sub(1)?;
            } else {
                if depth == 0 {
                    paragraphs.push((tag.range.clone(), count..count));
                }
                count += 1;
                depth += usize::from(!tag.empty);
            }
            let (span, ordinals) = paragraphs.last_mut()?;
            span.end = tag.range.end;
            ordinals.end = count;
        }
        // Indices into `paragraphs`, so that many spots at one paragraph add its ordinals once.
        let (mut inside, mut modelled) = (BTreeSet::new(), BTreeSet::new());
        let mut beside = BTreeSet::new();
        for spot in spots {
            let next = paragraphs.partition_point(|(span, _)| span.start <= spot);
            let before = next.checked_sub(1);
            if let Some(at) = before.filter(|at| paragraphs[*at].0.contains(&spot)) {
                inside.insert(at);
                if !stays_in_place(&xml[spot..]) {
                    modelled.insert(at);
                }
            } else {
                found.outside = true;
                beside.extend(before);
                beside.extend((next < paragraphs.len()).then_some(next));
            }
        }
        let ordinals = |held: BTreeSet<usize>| {
            held.into_iter()
                .flat_map(|at| paragraphs[at].1.clone())
                .collect()
        };
        found.inside = ordinals(inside);
        found.modelled = ordinals(modelled);
        found.beside = ordinals(beside);
        Some(found)
    }

    pub fn is_empty(&self) -> bool {
        self.inside.is_empty() && !self.outside
    }

    /// Whether the paragraph holds such a spot.
    pub fn holds(&self, ordinal: u32) -> bool {
        self.inside.contains(&ordinal)
    }

    /// Whether an edit of the paragraph has to be written from the model, as a patch of its source
    /// would leave a spot that only the model reads right.
    pub fn needs_model(&self, ordinal: u32) -> bool {
        self.modelled.contains(&ordinal)
    }

    /// Whether an edit of paragraph `ordinal` keeps what its spots hold. `source` is the paragraph
    /// element before the edit and `written` after it, or `None` when the edit removes it.
    pub fn edit_keeps(&self, ordinal: u32, source: &str, written: Option<&str>) -> bool {
        if !self.holds(ordinal) {
            return true;
        }
        match written {
            Some(written) => {
                count_asides(written) >= count_asides(source)
                    && !crate::serializer::splice::drops_markup(source, written)
            }
            // Its text may have joined another paragraph, which the content would not follow.
            None => !holds_foreign_content(source),
        }
    }

    /// Whether a save that removes the paragraphs `moved` or inserts others next to them, and
    /// patches tables if `tables`, leaves the surroundings of every spot between paragraphs alone.
    pub fn admits(&self, moved: impl IntoIterator<Item = u32>, tables: bool) -> bool {
        !(tables && self.outside)
            && !moved
                .into_iter()
                .any(|ordinal| self.beside.contains(&ordinal))
    }
}

/// Whether the spot `xml` starts with has no place in the text, so that a patch of the text around
/// it leaves it where it is: a comment, processing instruction or foreign element. A CDATA section
/// is text itself.
fn stays_in_place(xml: &str) -> bool {
    let name = xml.trim_start_matches(['<', '/']);
    let end = name.find(|c: char| c.is_ascii_whitespace() || matches!(c, '/' | '>'));
    name.starts_with(['!', '?']) || crate::inline::is_foreign_name(&name[..end.unwrap_or(0)])
}

/// How many comments and processing instructions `xml` holds, where [`UnusualSpots::find`] accepts
/// it: none of them holds a `<` then.
fn count_asides(xml: &str) -> usize {
    xml.matches("<!--").count() + xml.matches("<?").count()
}

/// Whether `xml` holds one of [`count_asides`] or an element outside the `w` prefix.
fn holds_foreign_content(xml: &str) -> bool {
    count_asides(xml) > 0
        || tags(xml).is_none_or(|tags| tags.iter().any(|tag| !tag.name.starts_with("w:")))
}

/// Unnested tables outside drawings, textboxes and content controls, merged and
/// offset cells included: their rows are patched by position, not by grid shape.
pub fn simple_table_spans(xml: &str) -> Option<Vec<Range<usize>>> {
    let mut result = Vec::new();
    let mut ancestors = Vec::new();
    let mut tables: Vec<(usize, bool, Vec<usize>)> = Vec::new();
    for tag in tags(xml)? {
        if tag.end {
            if ancestors.pop()? != tag.name {
                return None;
            }
            if tag.name == "w:tbl" {
                let (start, simple, rows) = tables.pop()?;
                if simple && rows.iter().all(|cells| *cells > 0) {
                    result.push(start..tag.range.end);
                }
            }
            continue;
        }
        if tag.name == "w:tbl" {
            let simple = tables.is_empty()
                && !ancestors.iter().any(|name| {
                    matches!(
                        *name,
                        "w:drawing" | "w:pict" | "w:txbxContent" | "w:sdt" | "w:sdtContent"
                    )
                });
            for (_, simple, _) in &mut tables {
                *simple = false;
            }
            if !tag.empty {
                tables.push((tag.range.start, simple, Vec::new()));
            }
        } else if let Some((_, _, rows)) = tables.last_mut() {
            match tag.name {
                "w:tr" if ancestors.last() == Some(&"w:tbl") => rows.push(0),
                "w:tc" if ancestors.last() == Some(&"w:tr") => {
                    *rows.last_mut()? += 1;
                }
                _ => {}
            }
        }
        if !tag.empty {
            ancestors.push(tag.name);
        }
    }
    ancestors.is_empty().then_some(result)
}

/// Sets the paragraph ID of the `w:p` start tags at the `patches` ordinals and
/// leaves every other byte in place. Namespaces resolve at each patched tag:
/// its Word 2010 `paraId` attribute is replaced, or one is inserted under a
/// prefix bound to that namespace there, declaring one on the tag when its
/// `w14` is bound elsewhere. With `declare`, a root that does not declare
/// `w14` gains the namespace and lists it in `mc:Ignorable`. `None` when an
/// ordinal is absent, the XML cannot be scanned, or the root binds a needed
/// prefix to another namespace.
pub fn patch_paragraph_ids(
    xml: &str,
    patches: &BTreeMap<u32, String>,
    declare: bool,
) -> Option<String> {
    let mut edits: Vec<(Range<usize>, String)> = Vec::new();
    let mut needs_root = false;
    let mut ordinal = 0u32;
    walk(xml, |tag, scopes| {
        if tag.end || tag.name != "w:p" {
            return;
        }
        if let Some(id) = patches.get(&ordinal) {
            let (edit, unbound) = paragraph_id_edit(tag, scopes, id);
            needs_root |= unbound;
            edits.push(edit);
        }
        ordinal += 1;
    })?;
    if patches.keys().any(|patch| *patch >= ordinal) {
        return None;
    }
    let tags = tags(xml)?;
    let root = tags.iter().find(|tag| !tag.end)?;
    if needs_root && declare {
        match attribute(root, "xmlns:w14") {
            Some(range) if xml[range.clone()].trim() != W14_NAMESPACE => return None,
            Some(_) => {}
            None => {
                let mut declarations = format!(" xmlns:w14=\"{W14_NAMESPACE}\"");
                ensure_ignorable(xml, root, "w14", &mut declarations, &mut edits)?;
                let at = root.range.end - if root.empty { 2 } else { 1 };
                edits.push((at..at, declarations));
            }
        }
    }
    Some(apply(xml, edits))
}

pub(crate) fn patch_paragraph_id_in_scope(
    xml: &str,
    id: &str,
    namespaces: &BTreeMap<String, String>,
) -> Option<String> {
    let scanned = tags(xml)?;
    let tag = scanned.iter().find(|tag| !tag.end)?;
    if tag.name != "w:p" {
        return None;
    }
    let mut scopes = Scopes(vec![
        namespaces
            .iter()
            .map(|(prefix, uri)| (prefix.as_str(), uri.as_str()))
            .collect(),
    ]);
    scopes.enter(xml, tag);
    let (mut edit, _) = paragraph_id_edit(tag, &scopes, id);
    if edit.0.is_empty() && !edit.1.contains("xmlns:") {
        let prefix = edit.1.trim_start().split_once(':')?.0;
        if !tag
            .attributes
            .iter()
            .any(|(name, _)| name.strip_prefix("xmlns:") == Some(prefix))
        {
            edit.1 = format!(" xmlns:{prefix}=\"{W14_NAMESPACE}\"{}", edit.1);
        }
    }
    Some(apply(xml, vec![edit]))
}

/// The edit setting a `w:p` tag's Word 2010 paragraph ID under the namespace
/// bindings in scope at it, and whether it relies on the root declaring `w14`.
fn paragraph_id_edit(
    tag: &Tag<'_>,
    scopes: &Scopes<'_>,
    id: &str,
) -> ((Range<usize>, String), bool) {
    if let Some(range) = scopes.word_para_id(tag) {
        return ((range, id.to_owned()), false);
    }
    let at = tag.range.start + "<w:p".len();
    let insert = |text: String| (at..at, text);
    match scopes.resolve("w14") {
        Some(W14_NAMESPACE) => (insert(format!(" w14:paraId=\"{id}\"")), false),
        None => (insert(format!(" w14:paraId=\"{id}\"")), true),
        Some(_) => {
            let bound = scopes.0.iter().rev().flatten().find(|(prefix, uri)| {
                !prefix.is_empty()
                    && *uri == W14_NAMESPACE
                    && scopes.resolve(prefix) == Some(W14_NAMESPACE)
            });
            match bound {
                Some((prefix, _)) => (insert(format!(" {prefix}:paraId=\"{id}\"")), false),
                None => {
                    let prefix = (0..)
                        .map(|index| format!("w14p{index}"))
                        .find(|candidate| {
                            scopes.resolve(candidate).is_none()
                                && !tag.attributes.iter().any(|(key, _)| {
                                    key.split_once(':')
                                        .is_some_and(|(used, _)| used == candidate)
                                })
                        })
                        .unwrap_or_default();
                    (
                        insert(format!(
                            " xmlns:{prefix}=\"{W14_NAMESPACE}\" {prefix}:paraId=\"{id}\""
                        )),
                        true,
                    )
                }
            }
        }
    }
}

/// Rewrites every `paraId` and `paraIdParent` attribute value, under any
/// prefix, whose unescaped value numerically equals a key of `renames`,
/// leaving every other byte in place. `None` when the XML cannot be scanned.
pub fn patch_paragraph_id_references(xml: &str, renames: &HashMap<u32, String>) -> Option<String> {
    let mut edits = Vec::new();
    for tag in tags(xml)? {
        for (key, range) in &tag.attributes {
            let local = key.rsplit(':').next().unwrap_or(key);
            if matches!(local, "paraId" | "paraIdParent")
                && let Some(renamed) = unescaped(xml, range.clone())
                    .as_deref()
                    .and_then(parse_paragraph_id)
                    .and_then(|id| renames.get(&id))
            {
                edits.push((range.clone(), renamed.clone()));
            }
        }
    }
    Some(apply(xml, edits))
}

/// Applies disjoint edits in one pass. Edits at the same offset land later-listed first.
fn apply(xml: &str, edits: Vec<(Range<usize>, String)>) -> String {
    let mut edits: Vec<_> = edits.into_iter().enumerate().collect();
    crate::sort::sort_by_key(&mut edits, &|(index, (range, _))| {
        (range.start, std::cmp::Reverse(*index))
    });
    let mut output = String::with_capacity(xml.len());
    let mut cursor = 0;
    for (_, (range, text)) in edits {
        debug_assert!(range.start >= cursor, "overlapping paragraph id edits");
        output.push_str(&xml[cursor..range.start]);
        output.push_str(&text);
        cursor = range.end;
    }
    output.push_str(&xml[cursor..]);
    output
}

#[cfg(test)]
mod tests {
    use super::*;

    const TABLE: &str = "<w:tbl><w:tr><w:tc><w:p/></w:tc></w:tr></w:tbl>";

    fn body_document(body: &str) -> String {
        use crate::xml::namespaces::{A, W};
        let strict = crate::xml::strict_namespace(W).unwrap();
        format!(
            "<w:document xmlns:w='{W}' xmlns:w14='{W14_NAMESPACE}' xmlns:a='{A}' \
             xmlns:mc='{MC_NAMESPACE}' xmlns:x='urn:x' xmlns:alias='{W}' xmlns:q='{strict}'>\
             <w:body>{body}</w:body></w:document>"
        )
    }

    #[test]
    fn unusual_spots_name_the_paragraphs_that_hold_or_adjoin_them() {
        let plain = "<w:p/>";
        let boxed = "<w:p kind='a'><w:r><w:txbxContent><w:p/></w:txbxContent></w:r></w:p>";
        for (body, inside, beside) in [
            (format!("{plain}{TABLE}"), vec![], vec![]),
            (format!("{plain}{boxed}{plain}"), vec![1, 2], vec![]),
            (
                format!("{plain}{plain}<!--c-->{plain}{plain}"),
                vec![],
                vec![1, 2],
            ),
            (format!("{boxed}<?pi x?>{plain}"), vec![0, 1], vec![0, 1, 2]),
            (
                TABLE.replace("<w:p/>", "<w:p/><!--c--><w:p/><w:p/>"),
                vec![],
                vec![0, 1],
            ),
            (
                format!("{plain}<x:b>{plain}{plain}{plain}</x:b>{plain}"),
                vec![],
                vec![0, 1, 3, 4],
            ),
        ] {
            let spots = UnusualSpots::find(&body_document(&body)).unwrap();
            assert_eq!(spots.inside, BTreeSet::from_iter(inside), "{body}");
            assert_eq!(spots.beside, BTreeSet::from_iter(beside), "{body}");
        }
        let kinds = "<w:p><!--c--><x:b/></w:p><w:p kind='a'/><w:p><w:r><w:t> a</w:t></w:r></w:p>";
        let spots = UnusualSpots::find(&body_document(kinds)).unwrap();
        assert_eq!(spots.inside, BTreeSet::from([0, 1, 2]));
        assert_eq!(spots.modelled, BTreeSet::from([1, 2]));
        for body in ["<w:p>&nbsp;</w:p>", "<w:p>a & b</w:p>", "<!-- <w:p/> -->"] {
            assert!(UnusualSpots::find(&body_document(body)).is_none(), "{body}");
        }
    }

    #[test]
    fn many_unusual_spots_at_many_nested_paragraphs_are_found_in_linear_time() {
        const COUNT: usize = 20_000;
        let nested = format!(
            "<w:p><w:r><w:txbxContent>{}</w:txbxContent></w:r></w:p>",
            "<w:p/>".repeat(COUNT)
        );
        let comments = "<!---->".repeat(COUNT);
        for body in [
            nested.replace("</w:r></w:p>", &format!("</w:r>{comments}</w:p>")),
            format!("{nested}{comments}"),
        ] {
            let xml = body_document(&body);
            let started = std::time::Instant::now();
            let spots = UnusualSpots::find(&xml).unwrap();
            let elapsed = started.elapsed();
            assert_eq!(spots.inside.len() + spots.beside.len(), COUNT + 1);
            assert!(elapsed < std::time::Duration::from_secs(5), "{elapsed:?}");
        }
    }

    fn check_tables(xml: &str, expected: &[(u32, u32)]) {
        let (occurrences, mut ranges, (transfers, _)) = paragraph_inventory(xml, true).unwrap();
        ranges.retain(|range| transfers.contains(&range.start));
        assert_eq!(occurrences, paragraph_occurrences(xml).unwrap(), "{xml}");
        let expected: Vec<_> = expected.iter().map(|&(start, end)| start..end).collect();
        assert_eq!(ranges, expected, "{xml}");
    }

    #[test]
    fn body_tables_share_occurrence_ordinals_through_the_second_paragraph() {
        let before = "<w:p><w:txbxContent><w:p/></w:txbxContent></w:p>";
        let table = TABLE.replace("<w:p/>", "<w:p/><w:p w14:paraId='0000000A'/>");
        let plain = concat!(
            "<w:p><w:pPr><w:tabs><w:tab/></w:tabs></w:pPr><w:r><w:rPr><w:b/></w:rPr>",
            "<w:t>text</w:t><w:tab/><w:noBreakHyphen/><w:softHyphen/><w:sym/>",
            "<w:lastRenderedPageBreak/></w:r></w:p>"
        );
        let first = format!("{before}{table}\n\t{plain} \r<w:p></w:p>");
        check_tables(&body_document(&first), &[(2, 4)]);
        let two = format!("{first}{TABLE}<w:p/><w:p/>");
        check_tables(&body_document(&two), &[(2, 4), (6, 7)]);
        let reset = format!("{TABLE}<w:p/>{TABLE}<w:p/><w:p/>");
        check_tables(&body_document(&reset), &[(2, 3)]);
        check_tables(PART, &[]);
        for item in ["comment", "footnote", "endnote"] {
            let xml = format!(
                "<w:{item}s xmlns:w='{}' xmlns:w14='{W14_NAMESPACE}'>\
                 <w:{item} w:id='&#55;'><w:p w14:paraId='0000001&#x41;'>\
                 <w:r><w:pict><w:txbxContent><w:p paraId='0000001&#66;'/></w:txbxContent>\
                 </w:pict></w:r></w:p></w:{item}>\
                 <w:{item} w:id='8'><w:p w:paraId='0000001&#67;'/></w:{item}></w:{item}s>",
                crate::xml::namespaces::W
            );
            check_tables(&xml, &[]);
        }
        assert_eq!(paragraph_inventory("<w:p", true), None);
        assert_eq!(paragraph_occurrences("<w:p"), None);
    }

    #[test]
    fn cell_tables_need_closed_fields_but_no_following_paragraphs() {
        let tables = |blocks: &str| {
            let (_, ranges, checks) = paragraph_inventory(&body_document(blocks), true).unwrap();
            (ranges, checks)
        };
        for tail in ["", "<w:p/>", "<w:p/><w:p/>", TABLE] {
            let (ranges, (transfers, cells)) = tables(&format!("{TABLE}{tail}"));
            assert!(cells);
            assert_eq!(ranges[0], 0..1);
            if tail == TABLE {
                assert_eq!(ranges[1], 1..2);
            }
            assert_eq!(transfers.len(), usize::from(tail == "<w:p/><w:p/>"));
        }
        let begin = "<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r></w:p>";
        let end = "<w:p><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>";
        for blocks in [
            format!("{begin}{TABLE}{end}"),
            format!("{}{end}", TABLE.replace("<w:p/>", begin)),
            format!("{begin}{}", TABLE.replace("<w:p/>", end)),
        ] {
            assert!(tables(&blocks).0.is_empty(), "{blocks}");
        }
        for extra in [
            "<w:tcPr><w:gridSpan w:val='2'/></w:tcPr>",
            "<w:tcPr><w:hMerge/></w:tcPr>",
            "<w:tcPr><w:cellIns w:id='2'/></w:tcPr>",
            "<w:p><w:sdt><w:sdtContent/></w:sdt></w:p>",
        ] {
            let other = TABLE.replace("<w:p/>", &format!("{extra}<w:p/>"));
            let blocks = format!("{TABLE}<w:p/><w:p/>{other}");
            check_tables(&body_document(&blocks), &[(0, 1)]);
            let (_, (_, cells)) = tables(&blocks);
            assert!(!cells, "{extra}");
        }
    }

    #[test]
    fn cell_table_structure_is_checked_across_the_body_independently_of_deletions() {
        let grid = "<w:tblPr/><w:tblGrid><w:gridCol w:w='1000'/></w:tblGrid>";
        let row = "<w:tr><w:tblPrEx/><w:trPr/><w:tc><w:tcPr/><w:p/></w:tc></w:tr>";
        let table = format!("<w:tbl>{grid}{row}</w:tbl>");
        let tail = "<w:p/><w:p/>";
        let bookmark = "<w:bookmarkStart w:id='1' w:name='mark'/>";
        let check = |blocks: &str, expected: &[u32], cells: bool| {
            let xml = body_document(blocks);
            let (_, _, (transfers, usable)) = paragraph_inventory(&xml, true).unwrap();
            assert_eq!(transfers, expected, "{blocks}");
            assert_eq!(usable, cells, "{blocks}");
        };
        check(&format!("{table}{tail}{table}"), &[0], true);
        for other in [
            table.replace("</w:tbl>", "<w:tr/></w:tbl>"),
            table.replace("</w:tbl>", "<w:tr></w:tr></w:tbl>"),
            table.replace("</w:tbl>", "<w:tr><w:trPr/></w:tr></w:tbl>"),
            table.replace("<w:tr>", &format!("<w:tr>{bookmark}")),
            table.replace("<w:tbl>", &format!("<w:tbl>{bookmark}")),
            table.replace("<w:tr>", "<w:tr><w:unknown/>"),
            table.replace("<w:tbl>", "<w:tbl><w:unknown/>"),
            table.replace("<w:tc>", "<w:tc><w:unknown/>"),
            table.replace("</w:tc>", "<w:tcPr/></w:tc>"),
        ] {
            check(&format!("{other}{tail}"), &[0], false);
            check(&format!("{table}{tail}{other}"), &[0], false);
        }
        for other in [
            table.replace(row, &format!("<w:customXml>{row}</w:customXml>")),
            table.replace("<w:tc><w:tcPr/><w:p/></w:tc>", "<w:tc/>"),
            table.replace("<w:p/>", ""),
        ] {
            check(&format!("{other}{tail}"), &[], false);
            check(&format!("{table}{tail}{other}"), &[], false);
        }
    }

    #[test]
    fn body_table_ranges_do_not_cross_complex_fields() {
        let begin = "<w:p><w:r><w:fldChar w:fldCharType='b&#101;gin'/></w:r></w:p>";
        let end = "<w:p><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>";
        let inside = TABLE.replace("<w:p/>", begin);
        let closing = TABLE.replace("<w:p/>", end);
        let sequence = format!("{TABLE}<w:p/><w:p/>");
        for blocks in [
            format!("{begin}{closing}<w:p/><w:p/>"),
            format!("{inside}<w:p/><w:p/>{end}"),
            format!("{begin}{sequence}{end}"),
            format!("{begin}{begin}{end}{sequence}{end}"),
            format!("{TABLE}{begin}<w:p/>{end}"),
            format!("{TABLE}<w:p/>{begin}{end}"),
            format!("{sequence}{end}"),
            format!("{sequence}<w:p><w:r><w:fldChar/></w:r></w:p>"),
            format!("{sequence}<w:p><w:r><w:fldChar w:fldCharType='other'/></w:r></w:p>"),
        ] {
            check_tables(&body_document(&blocks), &[]);
        }
        let mixed = format!("{begin}{sequence}{end}{sequence}");
        check_tables(&body_document(&mixed), &[(5, 6)]);
        let closed = TABLE.replace("<w:p/>", &format!("{begin}{end}"));
        check_tables(&body_document(&format!("{closed}<w:p/><w:p/>")), &[(0, 2)]);
    }

    #[test]
    fn body_table_ranges_require_spliceable_markup_elsewhere_in_the_part() {
        let sequence = format!("{TABLE}<w:p/><w:p/>");
        for other in [
            "<w:p xmlns:y='urn:first'/><w:p xmlns:y='urn:second'/>",
            "<w:p><w:proofErr/></w:p>",
            "<w:p><w:proofErr w:type='unknown'/></w:p>",
            "<w:p><w:bookmarkEnd/></w:p>",
            "<w:p><w:permStart/></w:p>",
            "<w:p><w:permStart w:id='2'><w:r/></w:permStart></w:p>",
            "<w:p><w:customXmlInsRangeStart/></w:p>",
            "<w:p><w:moveFromRangeEnd w:id='1'/></w:p>",
            "<w:p><w:commentRangeEnd w:id='01'/></w:p>",
            "<w:p><w:r><w:footnoteReference w:id='01'/></w:r></w:p>",
            "<w:p><w:ins w:id='01'><w:r><w:t>added</w:t></w:r></w:ins></w:p>",
            "<w:p><w:pPr/><w:pPr/></w:p>",
            "<w:p><w:pPr><w:sectPr><w:p/></w:sectPr></w:pPr></w:p>",
            "<w:p><w:pPr><w:sectPr><w:pgMar/><w:pgMar/></w:sectPr></w:pPr></w:p>",
            "<w:sectPr/><w:sectPr/>",
            "<w:customXml><w:p/></w:customXml>",
            "<w:tr><w:tc><w:p/></w:tc></w:tr>",
            "<w:tbl><w:tr><w:tc/></w:tr></w:tbl>",
            "<w:tbl><w:tr><w:tc><w:tcPr/></w:tc></w:tr></w:tbl>",
        ] {
            check_tables(&body_document(&format!("{sequence}{other}")), &[]);
        }
        let marked = concat!(
            "<w:p><w:bookmarkStart w:id='1'/><w:permStart w:id='2'/>",
            "<w:proofErr w:type='spellStart'/><w:r><w:t>word</w:t></w:r>",
            "<w:proofErr w:type='spellEnd'/><w:permEnd w:id='2'/><w:bookmarkEnd w:id='1'/>",
            "<w:r><w:br w:type='page'/></w:r></w:p>"
        );
        check_tables(&body_document(&format!("{marked}{sequence}")), &[(1, 2)]);
    }

    #[test]
    fn body_tables_require_one_body_and_consistent_bindings_through_the_part_end() {
        let body = format!("{TABLE}<w:p/><w:p/>");
        let xml = body_document(&body);
        check_tables(&xml, &[(0, 1)]);
        for invalid in [
            format!(
                "<w:body xmlns:w='{}'>{body}</w:body>",
                crate::xml::namespaces::W
            ),
            xml.replace("w:document", "x:document"),
            xml.replace("w:body", "x:body"),
            xml.replace("</w:body>", "</w:body><w:body/>"),
            xml.replace("</w:body>", "<w:p><w:body/></w:p></w:body>"),
            xml.replace("</w:body>", "<x:body/></w:body>"),
            xml.replace("</w:body>", "<w:p xmlns='urn:default'/></w:body>"),
            xml.replace("</w:body>", "<w:p xmlns:x='urn:other'/></w:body>"),
            xml.replace("</w:body>", "<w:p xmlns:wp='urn:other'/></w:body>"),
            xml.replace("<w:tbl>", "<w:tbl xmlns:w='urn:other'>"),
            xml.replace(crate::xml::namespaces::W, "urn:other"),
            xml.replace(
                crate::xml::namespaces::W,
                crate::xml::strict_namespace(crate::xml::namespaces::W).unwrap(),
            ),
        ] {
            check_tables(&invalid, &[]);
        }
    }

    #[test]
    fn body_tables_require_direct_unwrapped_rows_cells_and_paragraphs() {
        check_tables(&body_document(&format!("{TABLE}<w:p/><w:p/>")), &[(0, 1)]);
        check_tables(&body_document("<w:tbl/><w:p/><w:p/>"), &[]);
        for element in ["tbl", "tr", "tc", "p"] {
            let name = format!("w:{element}");
            for other in [
                element.to_owned(),
                format!("x:{element}"),
                format!("alias:{element}"),
            ] {
                let table = TABLE.replace(&name, &other);
                check_tables(&body_document(&format!("{table}<w:p/><w:p/>")), &[]);
            }
        }
        for wrapper in ["w:tc", "w:txbxContent", "w:drawing", "w:sdt"] {
            let body = format!("<{wrapper}>{TABLE}<w:p/><w:p/></{wrapper}>");
            check_tables(&body_document(&body), &[]);
        }
        for nested in [
            "w:tbl",
            "tbl",
            "x:tbl",
            "w:tr",
            "w:tc",
            "w:p",
            "w:txbxContent",
            "mc:AlternateContent",
            "mc:Choice",
            "mc:Fallback",
            "w:sdt",
            "w:sdtContent",
            "w:txbx",
            "w:textbox",
            "w:customXml",
            "w:smartTag",
        ] {
            let table = TABLE.replace("<w:p/>", &format!("<w:p><{nested}/></w:p>"));
            check_tables(&body_document(&format!("{table}<w:p/><w:p/>")), &[]);
        }
    }

    #[test]
    fn body_tables_need_two_adjacent_plain_paragraphs() {
        check_tables(&body_document(&format!("{TABLE}<w:p/><w:p/>")), &[(0, 1)]);
        check_tables(&body_document(&format!("{TABLE}<w:p/>")), &[]);
        for bad in ["<p/>", "<x:p/>", "<alias:p/>", "<w:p xmlns:y='urn:y'/>"] {
            check_tables(&body_document(&format!("{TABLE}{bad}<w:p/>")), &[]);
            check_tables(&body_document(&format!("{TABLE}<w:p/>{bad}")), &[]);
        }
        for gap in ["<w:bookmarkStart/>", "text", "&#32;", "\u{a0}"] {
            check_tables(&body_document(&format!("{TABLE}{gap}<w:p/><w:p/>")), &[]);
            check_tables(&body_document(&format!("{TABLE}<w:p/>{gap}<w:p/>")), &[]);
        }
        for content in [
            "<w:fldSimple/>",
            "<w:r><w:fldChar/></w:r>",
            "<w:r><w:drawing/></w:r>",
            "<w:r><w:br/></w:r>",
            "<w:r><w:t><w:tab/></w:t></w:r>",
            "<w:r xmlns:y='urn:y'/>",
            "<w:pPr><a:x/></w:pPr>",
            "<w:pPr><a:x><q:del/></a:x></w:pPr>",
            "<w:pPr><w:p/></w:pPr>",
            "<w:pPr><w:fldSimple/></w:pPr>",
            "<w:pPr><w:fldChar/></w:pPr>",
            "<w:pPr><w:bookmarkEnd w:id='1'/></w:pPr>",
            "<w:pPr><w:permStart w:id='2'/></w:pPr>",
            "<w:pPr><w:proofErr w:type='spellStart'/></w:pPr>",
            "<w:r><w:rPr><w:oMath/></w:rPr></w:r>",
            "<w:r><w:rPr><w:drawing/></w:rPr></w:r>",
            "<w:r><w:rPr><w:br/></w:rPr></w:r>",
            "<w:pPr><w:rPr><w:moveFrom/></w:rPr></w:pPr>",
            "<w:pPr><w:rPr><w:moveTo/></w:rPr></w:pPr>",
            "<w:pPr><w:rPr><w:conflictIns/></w:rPr></w:pPr>",
            "<w:pPr><w:rPr><w:conflictDel/></w:rPr></w:pPr>",
            "<w:pPr><w:rPr><w:del/></w:rPr></w:pPr>",
            "<w:pPr><w:pPrChange/></w:pPr>",
            "<w:pPr><w:numPr><w:numberingChange/></w:numPr></w:pPr>",
            "<w:pPr><w:sectPr/></w:pPr>",
            "<w:r><w:rPr><w:rPrChange/></w:rPr></w:r>",
            "<w:r><w:rPr><w:b><w:ins/></w:b></w:rPr></w:r>",
            "<w:pPr><w:tbl/></w:pPr>",
            "<w:pPr><w:sdt/></w:pPr>",
        ] {
            let bad = format!("<w:p>{content}</w:p>");
            check_tables(&body_document(&format!("{TABLE}{bad}<w:p/>")), &[]);
            check_tables(&body_document(&format!("{TABLE}<w:p/>{bad}")), &[]);
        }
    }

    #[test]
    fn simple_tables_are_classified_from_the_complete_source_xml() {
        let cell = "<w:tc><w:p/></w:tc>";
        let table = format!("<w:tbl><w:tr>{cell}{cell}</w:tr></w:tbl>");
        assert_eq!(
            simple_table_spans(&table),
            Some(std::iter::once(0..table.len()).collect())
        );
        for xml in [
            table.replace("<w:tc>", "<w:tc><w:tcPr><w:vMerge/></w:tcPr>"),
            table.replace(
                "<w:tc>",
                "<w:tc><w:tcPr><w:vMerge w:val=\"restart\"/></w:tcPr>",
            ),
            table.replace("<w:tc>", "<w:tc><w:tcPr><w:gridSpan w:val=\"2\"/></w:tcPr>"),
            table.replace(
                "<w:tr>",
                "<w:tr><w:trPr><w:gridBefore w:val=\"0\"/></w:trPr>",
            ),
            table.replace(
                "<w:tr>",
                "<w:tr><w:trPr><w:gridAfter w:val=\"1\"/></w:trPr>",
            ),
            table.replace("</w:tbl>", &format!("<w:tr>{cell}</w:tr></w:tbl>")),
        ] {
            assert_eq!(
                simple_table_spans(&xml),
                Some(std::iter::once(0..xml.len()).collect()),
                "{xml}"
            );
        }
        for xml in [
            table.replace("<w:p/>", &format!("{table}<w:p/>")),
            format!("<w:drawing><w:txbxContent>{table}</w:txbxContent></w:drawing>"),
            format!("<w:pict><w:txbxContent>{table}</w:txbxContent></w:pict>"),
            format!("<w:sdt><w:sdtContent>{table}</w:sdtContent></w:sdt>"),
        ] {
            assert_eq!(simple_table_spans(&xml), Some(Vec::new()), "{xml}");
        }
    }

    /// The per-edit `replace_range` form `apply` replaced.
    fn apply_by_replacement(xml: &str, mut edits: Vec<(Range<usize>, String)>) -> String {
        edits.sort_by_key(|(range, _)| std::cmp::Reverse(range.start));
        let mut output = xml.to_owned();
        for (range, text) in edits {
            output.replace_range(range, &text);
        }
        output
    }

    #[test]
    fn edits_apply_in_one_pass_as_replacement_did() {
        let xml = "<w:p a=\"1\">é<w:r/>日本</w:p><w:p/>";
        let at = |needle: &str| xml.find(needle).unwrap();
        let cases: Vec<Vec<(Range<usize>, String)>> = vec![
            vec![],
            vec![(at("1")..at("1") + 1, "22".into())],
            vec![(0..0, "<x/>".into()), (xml.len()..xml.len(), "<y/>".into())],
            vec![
                (at("<w:r/>")..at("<w:r/>"), " b=\"2\"".into()),
                (at("<w:r/>")..at("<w:r/>"), " c=\"3\"".into()),
                (at("日")..at("本"), "月".into()),
            ],
            vec![
                (at("é")..at("<w:r/>"), String::new()),
                (at("<w:r/>")..at("日"), "<w:r w14:paraId=\"1\"/>".into()),
                (
                    at("<w:p/>") + 4..at("<w:p/>") + 4,
                    " w14:paraId=\"2\"".into(),
                ),
            ],
        ];
        for edits in cases {
            assert_eq!(apply(xml, edits.clone()), apply_by_replacement(xml, edits));
        }
    }

    /// Wall-clock, so kept out of the default suite: `cargo test -- --ignored applying_edits`.
    #[test]
    #[ignore = "timing-sensitive; run on demand"]
    fn applying_edits_scales_linearly() {
        let input = |paragraphs: usize| {
            let xml = "<w:p><w:r><w:t>text</w:t></w:r></w:p>".repeat(paragraphs);
            let edits: Vec<_> = (0..paragraphs)
                .map(|index| {
                    let at = index * 37 + 4;
                    (at..at, format!(" w14:paraId=\"{index:08X}\""))
                })
                .collect();
            (xml, edits)
        };
        let time = |(xml, edits): &(String, Vec<(Range<usize>, String)>)| {
            let edits = edits.clone();
            let started = std::time::Instant::now();
            let output = apply(xml, edits);
            let elapsed = started.elapsed();
            drop(std::hint::black_box(output));
            elapsed
        };
        let (small, large) = (input(10_000), input(80_000));
        let (mut fastest_small, mut fastest_large) =
            (std::time::Duration::MAX, std::time::Duration::MAX);
        for _ in 0..5 {
            fastest_small = fastest_small.min(time(&small));
            fastest_large = fastest_large.min(time(&large));
        }
        assert!(
            fastest_large < fastest_small * 24,
            "8x the edits took {:.1}x as long",
            fastest_large.as_secs_f64() / fastest_small.as_secs_f64()
        );
    }

    #[test]
    fn accepts_eight_hex_digits_below_the_word_limit_in_either_case() {
        assert_eq!(parse_paragraph_id("0000000A"), Some(10));
        assert_eq!(parse_paragraph_id("0000000a"), Some(10));
        assert_eq!(parse_paragraph_id("00000000"), Some(0));
        assert_eq!(parse_paragraph_id("7FFFFFFF"), Some(MAX_PARAGRAPH_ID));
        for invalid in [
            "80000000",
            "FFFFFFFF",
            "0000000",
            "000000000",
            "0000000G",
            "",
            "100:5",
        ] {
            assert_eq!(parse_paragraph_id(invalid), None, "{invalid:?}");
        }
    }

    #[test]
    fn allocation_is_deterministic_probes_collisions_and_reports_exhaustion() {
        for owner in ["7:0", "body:p3", "1~42", ""] {
            for attempt in 0..PROBES {
                let id = paragraph_id_candidate(owner, attempt);
                assert_eq!(id, paragraph_id_candidate(owner, attempt));
                assert!((1..=MAX_GENERATED_PARAGRAPH_ID).contains(&id));
            }
        }
        let first = paragraph_id_candidate("owner", 0);
        assert_eq!(
            allocate_paragraph_id("owner", &BTreeSet::new()),
            Some(first)
        );
        assert_eq!(
            allocate_paragraph_id("owner", &BTreeSet::from([first])),
            Some(paragraph_id_candidate("owner", 1))
        );
        let probes: BTreeSet<u32> = (0..PROBES)
            .map(|attempt| paragraph_id_candidate("owner", attempt))
            .chain([1, 2])
            .collect();
        assert_eq!(allocate_paragraph_id("owner", &probes), Some(3));
        assert_eq!(allocate_below("owner", |id| id <= 3, 3), None);
        assert_eq!(allocate_below("owner", |id| id != 2, 3), Some(2));
    }

    #[test]
    fn inventory_reads_every_xml_part_once_and_ignores_other_parts() {
        let parts = vec![
            (
                "word/document.xml".to_owned(),
                br#"<w:document><w:p w14:paraId="0000000A"/><w:txbxContent><w:p w14:paraId="0000000b"/></w:txbxContent><w:p w14:paraId="bad"/></w:document>"#.to_vec(),
            ),
            (
                "word/commentsExtended.xml".to_owned(),
                br#"<w15:commentsEx><w15:commentEx w15:paraId="0000000C" w15:paraIdParent="0000000D"/></w15:commentsEx>"#.to_vec(),
            ),
            (
                "word/_rels/document.xml.rels".to_owned(),
                br#"<Relationships paraId="0000000E"/>"#.to_vec(),
            ),
        ];
        assert_eq!(
            package_paragraph_ids(&parts)
                .into_iter()
                .collect::<Vec<_>>(),
            vec![10, 11, 12, 13]
        );
    }

    #[test]
    fn inventory_and_occurrences_read_escaped_ids_as_the_parser_does() {
        let document = br#"<w:document><w:comment w:id="&#55;"><w:p w14:paraId="0000001&#x41;"/></w:comment><w:p paraId="0000001&#66;"/></w:document>"#;
        let parts = vec![
            ("word/document.xml".to_owned(), document.to_vec()),
            (
                "word/commentsExtended.xml".to_owned(),
                br#"<w15:commentsEx><w15:commentEx w15:paraId="0000002&#x43;" w15:paraIdParent="0000002&amp;"/></w15:commentsEx>"#.to_vec(),
            ),
        ];
        assert_eq!(
            package_paragraph_ids(&parts)
                .into_iter()
                .collect::<Vec<_>>(),
            vec![0x1A, 0x1B, 0x2C]
        );
        let occurrences = paragraph_occurrences(std::str::from_utf8(document).unwrap()).unwrap();
        assert_eq!(
            occurrences
                .iter()
                .map(|occurrence| (occurrence.para_id.as_deref(), occurrence.item_id.as_deref()))
                .collect::<Vec<_>>(),
            [(Some("0000001A"), Some("7")), (Some("0000001B"), None)]
        );
    }

    const PART: &str = concat!(
        r#"<?xml version="1.0"?><!-- <w:p> --><w:comments xmlns:w="w" >"#,
        r#"<w:comment w:id="3"><w:p w14:paraId="0000000A"/><w:p><![CDATA[<w:p>]]></w:p></w:comment>"#,
        r#"<w:pPr/><w:p paraId='0000000B' w:rsidR="00"><w:pStyle/></w:p></w:comments>"#
    );

    #[test]
    fn occurrences_count_start_tags_outside_comments_and_cdata() {
        let occurrences = paragraph_occurrences(PART).unwrap();
        let summary: Vec<_> = occurrences
            .iter()
            .map(|occurrence| {
                (
                    occurrence.ordinal,
                    occurrence.para_id.as_deref(),
                    occurrence.item_id.as_deref(),
                    &PART[occurrence.tag.clone()],
                )
            })
            .collect();
        assert_eq!(
            summary,
            [
                (
                    0,
                    Some("0000000A"),
                    Some("3"),
                    r#"<w:p w14:paraId="0000000A"/>"#
                ),
                (1, None, Some("3"), "<w:p>"),
                (
                    2,
                    Some("0000000B"),
                    None,
                    r#"<w:p paraId='0000000B' w:rsidR="00">"#
                ),
            ]
        );
    }

    #[test]
    fn paragraph_id_root_patches_reuse_mc_aliases_in_every_story() {
        for name in [
            "document",
            "hdr",
            "ftr",
            "footnotes",
            "endnotes",
            "comments",
        ] {
            for (metadata, written) in [
                ("", " ve:Ignorable=\"w14\""),
                (" ve:Ignorable='draw'", " ve:Ignorable='draw w14'"),
                (" ve:Ignorable=''", " ve:Ignorable='w14'"),
            ] {
                let root = format!(
                    "<w:{name} xmlns:w=\"{}\" xmlns:ve=\"{MC_NAMESPACE}\" xmlns:draw=\"{}\"{metadata}>",
                    crate::xml::namespaces::W,
                    crate::xml::namespaces::WP14
                );
                let source = format!("{root}<w:p w:rsidR='00112233'/></w:{name}>");
                let patches = BTreeMap::from([(0, "00000001".to_owned())]);
                let patched = patch_paragraph_ids(&source, &patches, true).unwrap();
                let expected_root = if metadata.is_empty() {
                    root.replace('>', &format!(" xmlns:w14=\"{W14_NAMESPACE}\"{written}>"))
                } else {
                    root.replace(metadata, written)
                        .replace('>', &format!(" xmlns:w14=\"{W14_NAMESPACE}\">"))
                };
                assert_eq!(
                    patched,
                    source
                        .replace(&root, &expected_root)
                        .replace("<w:p w:rsidR=", "<w:p w14:paraId=\"00000001\" w:rsidR=")
                );
                assert_eq!(patch_paragraph_ids(&patched, &patches, true), Some(patched));
            }
        }
    }

    #[test]
    fn paragraph_id_root_patches_preserve_an_unrelated_mc_binding() {
        let source = format!(
            "<w:hdr xmlns:w=\"{}\" xmlns:mc=\"urn:source\"><w:p/></w:hdr>",
            crate::xml::namespaces::W
        );
        let patched =
            patch_paragraph_ids(&source, &BTreeMap::from([(0, "00000001".to_owned())]), true)
                .unwrap();
        assert_eq!(
            patched,
            source.replace(
                "><w:p/>",
                &format!(
                    " xmlns:w14=\"{W14_NAMESPACE}\" xmlns:mc1=\"{MC_NAMESPACE}\" mc1:Ignorable=\"w14\"><w:p w14:paraId=\"00000001\"/>"
                )
            )
        );
        assert!(crate::xml::reads_as_written(patched.as_bytes()));
    }

    #[test]
    fn patches_touch_only_the_start_tags_and_the_root_declarations() {
        let patches = BTreeMap::from([(1, "00000011".to_owned()), (2, "00000012".to_owned())]);
        let patched = patch_paragraph_ids(PART, &patches, true).unwrap();
        let expected = PART
            .replacen(
                "<w:p><![CDATA",
                r#"<w:p w14:paraId="00000011"><![CDATA"#,
                1,
            )
            .replacen(
                "<w:p paraId='0000000B'",
                r#"<w:p w14:paraId="00000012" paraId='0000000B'"#,
                1,
            )
            .replacen(
                r#"xmlns:w="w" >"#,
                &format!(
                    r#"xmlns:w="w"  xmlns:w14="{W14_NAMESPACE}" xmlns:mc="{MC_NAMESPACE}" mc:Ignorable="w14">"#
                ),
                1,
            );
        assert_eq!(patched, expected);
        assert_eq!(
            patch_paragraph_ids(PART, &BTreeMap::from([(2, "00000012".to_owned())]), false)
                .unwrap(),
            PART.replacen(
                "<w:p paraId='0000000B'",
                r#"<w:p w14:paraId="00000012" paraId='0000000B'"#,
                1
            )
        );
        let ignorable =
            format!(r#"<w:hdr xmlns:mc="{MC_NAMESPACE}" mc:Ignorable="w15"><w:p/></w:hdr>"#);
        assert_eq!(
            patch_paragraph_ids(
                &ignorable,
                &BTreeMap::from([(0, "00000001".to_owned())]),
                true
            )
            .unwrap(),
            ignorable.replacen("\"w15\"", "\"w15 w14\"", 1).replacen(
                "><w:p/>",
                &format!(r#" xmlns:w14="{W14_NAMESPACE}"><w:p w14:paraId="00000001"/>"#),
                1
            )
        );
        let declared = format!(r#"<w:hdr xmlns:w14="{W14_NAMESPACE}"><w:p/></w:hdr>"#);
        assert_eq!(
            patch_paragraph_ids(
                &declared,
                &BTreeMap::from([(0, "00000001".to_owned())]),
                true
            )
            .unwrap(),
            declared.replacen("<w:p/>", r#"<w:p w14:paraId="00000001"/>"#, 1)
        );
        assert_eq!(
            patch_paragraph_ids(PART, &BTreeMap::from([(3, "00000001".to_owned())]), true),
            None
        );
        assert_eq!(
            patch_paragraph_ids(
                r#"<w:hdr xmlns:w14="urn:other"><w:p/></w:hdr>"#,
                &BTreeMap::from([(0, "00000001".to_owned())]),
                true
            ),
            None
        );
    }

    #[test]
    fn reference_patches_rename_every_matching_companion_attribute() {
        let companions = r#"<w15:commentsEx><w15:commentEx w15:paraId="0000000a" w15:done="0"/><w15:commentEx w15:paraId="0000000C" w15:paraIdParent="0000000A"/><w15:commentEx w15:paraId="0000000D" w15:paraIdParent="0000000&#x41;"/></w15:commentsEx>"#;
        let renames = HashMap::from([(10, "00000099".to_owned())]);
        assert_eq!(
            patch_paragraph_id_references(companions, &renames).unwrap(),
            companions
                .replacen("0000000a", "00000099", 1)
                .replacen("\"0000000A\"", "\"00000099\"", 1)
                .replacen("0000000&#x41;", "00000099", 1)
        );
    }

    /// The value of each `w:p`'s attribute that resolves to the Word 2010 `paraId`.
    fn resolved_para_ids(xml: &str) -> Vec<Option<String>> {
        use quick_xml::NsReader;
        use quick_xml::name::{Namespace, ResolveResult};
        let mut reader = NsReader::from_str(xml);
        let mut ids = Vec::new();
        loop {
            match reader.read_event().unwrap() {
                Event::Start(element) | Event::Empty(element)
                    if element.name().as_ref() == b"w:p" =>
                {
                    let mut id = None;
                    for attribute in element.attributes() {
                        let attribute = attribute.unwrap();
                        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
                        if local.as_ref() == b"paraId"
                            && namespace
                                == ResolveResult::Bound(Namespace(W14_NAMESPACE.as_bytes()))
                        {
                            id = Some(String::from_utf8(attribute.value.to_vec()).unwrap());
                        }
                    }
                    ids.push(id);
                }
                Event::Eof => break,
                _ => {}
            }
        }
        ids
    }

    #[test]
    fn patches_resolve_the_word_namespace_at_each_paragraph() {
        let xml = format!(
            r#"<w:document xmlns:w="w" xmlns:w14="{W14_NAMESPACE}" xmlns:mc="{MC_NAMESPACE}" mc:Ignorable="w14"><w:body><w:p xmlns:w14="urn:other" w14:paraId="ABCDEF01"/><x:wrap xmlns:x="x" xmlns:wx="{W14_NAMESPACE}" xmlns:w14="urn:other"><w:p/><w:p wx:paraId="0000000F"/></x:wrap><w:p/></w:body></w:document>"#
        );
        let patches = BTreeMap::from([
            (0, "0000000A".to_owned()),
            (1, "0000000B".to_owned()),
            (2, "0000000C".to_owned()),
            (3, "0000000D".to_owned()),
        ]);
        let patched = patch_paragraph_ids(&xml, &patches, true).unwrap();
        assert_eq!(
            patched,
            xml.replacen(
                r#"<w:p xmlns:w14="urn:other""#,
                &format!(
                    r#"<w:p xmlns:w14p0="{W14_NAMESPACE}" w14p0:paraId="0000000A" xmlns:w14="urn:other""#
                ),
                1
            )
            .replacen("<w:p/><w:p wx", r#"<w:p wx:paraId="0000000B"/><w:p wx"#, 1)
            .replacen(r#"wx:paraId="0000000F""#, r#"wx:paraId="0000000C""#, 1)
            .replacen("<w:p/></w:body>", r#"<w:p w14:paraId="0000000D"/></w:body>"#, 1)
        );
        assert_eq!(
            resolved_para_ids(&patched),
            ["0000000A", "0000000B", "0000000C", "0000000D"].map(|id| Some(id.to_owned()))
        );
    }
}
