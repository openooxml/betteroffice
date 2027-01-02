//! The names a Word document's own parts are handed out under. A document names its styles, its
//! notes and such by relationship and may call them anything. Readers ask for them under the names
//! Word gives them, so a part linked under another name is handed out under that one. So is the
//! main part of a workbook.

use quick_xml::Reader;
use quick_xml::events::Event;

/// What the main part links once, by the last segment of the relationship's type.
const USUAL: [(&str, &str); 13] = [
    ("styles", "word/styles.xml"),
    ("numbering", "word/numbering.xml"),
    ("theme", "word/theme/theme1.xml"),
    ("settings", "word/settings.xml"),
    ("fontTable", "word/fontTable.xml"),
    ("webSettings", "word/webSettings.xml"),
    ("footnotes", "word/footnotes.xml"),
    ("endnotes", "word/endnotes.xml"),
    ("comments", "word/comments.xml"),
    ("commentsExtended", "word/commentsExtended.xml"),
    ("commentsIds", "word/commentsIds.xml"),
    ("commentsExtensible", "word/commentsExtensible.xml"),
    ("people", "word/people.xml"),
];
const TYPES: [&str; 3] = [
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/",
    "http://purl.oclc.org/ooxml/officeDocument/relationships/",
    "http://schemas.microsoft.com/office/",
];
/// The name of a workbook's main part that readers ask for.
const WORKBOOK: &str = "xl/workbook.xml";
/// What is read at most of the content types or of a part's links, and what they take at most with
/// other names in them.
pub(crate) const MAX_BYTES: u64 = 32 * 1024 * 1024;
/// The most parts or links read from one part, as many as the document parser takes.
const MAX_TAGS: usize = 250_000;
const CONTENT_TYPES: &str = "[Content_Types].xml";
const PACKAGE_LINKS: &str = "_rels/.rels";

/// Folders and files of a Word document that hold none of [`USUAL`].
const OTHERS: [&str; 10] = [
    "docProps/",
    "customXml/",
    "word/document.xml",
    "word/header",
    "word/footer",
    "word/glossary/",
    "word/charts/",
    "word/diagrams/",
    "word/embeddings/",
    "word/stylesWithEffects.xml",
];

/// The content types or links of a part would take more than the reader allows with their new names.
pub(crate) struct TooLarge;

/// Which parts of a package are handed out under another name.
pub(crate) struct PartNames {
    /// Each name, and the one it is handed out under. The two change places, whether or not the
    /// package has a part of either name: its content types may name one that is gone.
    pairs: Vec<(String, String)>,
}

impl PartNames {
    /// `None` where every part is handed out as it is named. That is told by the names alone for a
    /// document whose parts have the usual ones.
    pub(crate) fn of(names: &[&str], read: impl Fn(&str) -> Option<Vec<u8>>) -> Option<Self> {
        let is_usual = |name: &&&str| {
            !name.ends_with(".xml")
                || name.eq_ignore_ascii_case(CONTENT_TYPES)
                || USUAL.iter().any(|(_, usual)| usual == *name)
                || OTHERS.iter().any(|other| name.starts_with(*other))
        };
        let has = |folder: &str| names.iter().any(|name| name.starts_with(folder));
        if names.iter().all(|name| is_usual(&name)) || has("ppt/") {
            return None;
        }
        let named = |path: &str| names.iter().find(|name| name.eq_ignore_ascii_case(path));
        let text = |path: &str| String::from_utf8(read(named(path)?)?).ok();
        let main = links(&text(PACKAGE_LINKS)?, "")
            .into_iter()
            .find(|link| link.kind() == Some("officeDocument"))?
            .path
            .filter(|main| !main.eq_ignore_ascii_case(WORKBOOK))?;
        let main = *named(&main)?;
        let kind = content_type(&text(CONTENT_TYPES)?, main)?;
        if is_workbook(&kind) && has_type_of_its_own(main) {
            let pairs = changed_places(names, main, WORKBOOK);
            return Some(Self { pairs });
        }
        let is_word = kind.contains("wordprocessingml") || kind.contains("ms-word");
        if !is_word || has("xl/") {
            return None;
        }
        let links = links(&text(&links_of(main))?, main);
        let mut pairs: Vec<(String, String)> = Vec::new();
        for (kind, usual) in USUAL {
            let parts: Vec<&str> = (links.iter().filter(|link| link.kind() == Some(kind)))
                .filter_map(|link| named(link.path.as_deref()?).copied())
                .collect();
            let Some(own) = parts.first() else { continue };
            let is_taken = |name: &str| pairs.iter().any(|(own, _)| own.eq_ignore_ascii_case(name));
            if parts.iter().any(|part| part.eq_ignore_ascii_case(usual))
                || is_taken(own)
                || is_taken(usual)
                || own.eq_ignore_ascii_case(main)
                || usual.eq_ignore_ascii_case(main)
                || !has_type_of_its_own(own)
            {
                continue;
            }
            pairs.extend(changed_places(names, own, usual));
        }
        (!pairs.is_empty()).then_some(Self { pairs })
    }

    /// The name that `own`, a part's name in the package, is handed out under.
    pub(crate) fn of_part<'a>(&'a self, own: &'a str) -> &'a str {
        let pair = self.pairs.iter().find(|(from, _)| from == own);
        pair.map_or(own, |(_, to)| to)
    }

    /// The name in the package of the part that is handed out as `name`.
    pub(crate) fn own_of<'a>(&'a self, name: &'a str) -> &'a str {
        let pair = self.pairs.iter().find(|(_, to)| to == name);
        pair.map_or(name, |(own, _)| own)
    }

    fn of_path(&self, path: &str) -> Option<&str> {
        let pair = (self.pairs.iter()).find(|(from, _)| from.eq_ignore_ascii_case(path));
        pair.map(|(_, to)| to.as_str())
    }

    /// `bytes`, the content types or the links of the part `own` names, with the names the parts
    /// are handed out under. `None` where it names none of them.
    pub(crate) fn renamed(
        &self,
        own: &str,
        bytes: &[u8],
        limit: u64,
    ) -> Result<Option<Vec<u8>>, TooLarge> {
        if !names_parts(own) {
            return Ok(None);
        }
        let limit = usize::try_from(limit.min(MAX_BYTES)).unwrap_or(usize::MAX);
        if bytes.len() > limit {
            return Err(TooLarge);
        }
        let Ok(xml) = std::str::from_utf8(bytes) else {
            return Ok(None);
        };
        let is_types = own.eq_ignore_ascii_case(CONTENT_TYPES);
        let owner = if is_types {
            String::new()
        } else {
            owner_of(own)
        };
        let now = self.of_path(&owner).unwrap_or(&owner);
        let has_moved = folder(now) != folder(&owner);
        let mut out = String::with_capacity(xml.len());
        let mut written = 0;
        let element = if is_types { "Override" } else { "Relationship" };
        for tag in elements(xml, element)? {
            let attribute = tag.attribute(if is_types { "PartName" } else { "Target" });
            let Some((range, value)) = attribute.filter(|_| !tag.is_external()) else {
                continue;
            };
            let Some(path) = resolved(&owner, &value) else {
                continue;
            };
            let target = match self.of_path(&path) {
                Some(name) if is_types => format!("/{name}"),
                Some(name) => (name.strip_prefix(folder(now)))
                    .map_or_else(|| format!("/{name}"), str::to_owned),
                None if has_moved && !value.starts_with('/') => format!("/{path}"),
                None => continue,
            };
            out.push_str(&xml[written..range.start]);
            out.push_str(&quick_xml::escape::escape(&target));
            written = range.end;
            if out.len() + (xml.len() - written) > limit {
                return Err(TooLarge);
            }
        }
        if written == 0 {
            return Ok(None);
        }
        out.push_str(&xml[written..]);
        Ok(Some(out.into_bytes()))
    }
}

/// The pairs that hand `own` out as `usual`, each with its links. A part that has that name already
/// is handed out as `own`.
fn changed_places(names: &[&str], own: &str, usual: &str) -> Vec<(String, String)> {
    [(own, usual), (usual, own)]
        .into_iter()
        .flat_map(|(from, to)| {
            [
                (from.to_owned(), to.to_owned()),
                (links_of(from), links_of(to)),
            ]
        })
        .map(|(from, to)| {
            let named = names.iter().find(|name| name.eq_ignore_ascii_case(&from));
            (named.map_or(from, |named| (*named).to_owned()), to)
        })
        .collect()
}

/// Whether `own` may have another name without losing its content type. One with another ending can
/// have it from that ending.
fn has_type_of_its_own(own: &str) -> bool {
    !own.eq_ignore_ascii_case(CONTENT_TYPES)
        && own
            .rsplit('.')
            .next()
            .is_some_and(|end| end.eq_ignore_ascii_case("xml"))
}

struct Link {
    relationship_type: String,
    /// The part it leads to; `None` outside the package.
    path: Option<String>,
}

impl Link {
    fn kind(&self) -> Option<&str> {
        let is_known = TYPES
            .iter()
            .any(|known| self.relationship_type.starts_with(known));
        self.relationship_type
            .rsplit('/')
            .next()
            .filter(|_| is_known)
    }
}

fn links(xml: &str, owner: &str) -> Vec<Link> {
    let tags = elements(xml, "Relationship").unwrap_or_default();
    let link = |tag: Tag<'_>| {
        let (_, relationship_type) = tag.attribute("Type")?;
        let target = tag.attribute("Target").filter(|_| !tag.is_external());
        let path = target.and_then(|(_, target)| resolved(owner, &target));
        Some(Link {
            relationship_type,
            path,
        })
    };
    tags.into_iter().filter_map(link).collect()
}

/// Whether a part of the content type `kind` is the main part of a workbook, of one with macros or
/// of a template. That of a binary workbook is no XML.
fn is_workbook(kind: &str) -> bool {
    kind.ends_with(".main+xml") && (kind.contains("spreadsheetml") || kind.contains("ms-excel"))
}

/// The content type of `part`, its own or else the one of its ending.
fn content_type(types: &str, part: &str) -> Option<String> {
    let type_of = |element, attribute, wanted: &str| {
        let value = |tag: &Tag<'_>, name| tag.attribute(name).map(|(_, value)| value);
        let tags = elements(types, element).unwrap_or_default();
        let tag = tags.iter().find(|tag| {
            value(tag, attribute)
                .is_some_and(|value| value.trim_start_matches('/').eq_ignore_ascii_case(wanted))
        })?;
        value(tag, "ContentType")
    };
    let ending = part.rsplit('.').next().unwrap_or_default();
    type_of("Override", "PartName", part).or_else(|| type_of("Default", "Extension", ending))
}

/// An element's tag in `xml`, as written there.
struct Tag<'x> {
    xml: &'x str,
    attributes: Vec<(&'x str, &'x str)>,
}

impl Tag<'_> {
    /// Where the value of the attribute `name` stands in the file, and the value.
    fn attribute(&self, name: &str) -> Option<(std::ops::Range<usize>, String)> {
        let (_, value) = self.attributes.iter().find(|(key, _)| *key == name)?;
        let start = value.as_ptr() as usize - self.xml.as_ptr() as usize;
        let text = quick_xml::escape::unescape(value).ok()?;
        Some((start..start + value.len(), text.into_owned()))
    }

    fn is_external(&self) -> bool {
        (self.attribute("TargetMode"))
            .is_some_and(|(_, mode)| mode.eq_ignore_ascii_case("External"))
    }
}

/// The tags of the elements `name` in `xml`; none where it is not well formed.
fn elements<'x>(xml: &'x str, name: &str) -> Result<Vec<Tag<'x>>, TooLarge> {
    let body = xml.trim_start_matches('\u{feff}');
    let mut reader = Reader::from_str(body);
    let mut found = Vec::new();
    loop {
        let start = match reader.read_event() {
            Ok(Event::Start(start) | Event::Empty(start)) => start,
            Ok(Event::Eof) => return Ok(found),
            Ok(_) => continue,
            Err(_) => return Ok(Vec::new()),
        };
        if start.local_name().as_ref() != name.as_bytes() {
            continue;
        }
        let end = usize::try_from(reader.buffer_position()).unwrap_or(body.len());
        let Some(read) = body.get(..end) else {
            return Ok(Vec::new());
        };
        let Some(open) = read.rfind('<') else {
            continue;
        };
        if found.len() == MAX_TAGS {
            return Err(TooLarge);
        }
        found.push(Tag {
            xml,
            attributes: written_attributes(&read[open..]),
        });
    }
}

/// The attributes of `tag`, a well-formed one, their values as written.
fn written_attributes(tag: &str) -> Vec<(&str, &str)> {
    let mut rest = tag;
    let mut found = Vec::new();
    while let Some((before, after)) = rest.split_once('=') {
        let key = before
            .trim_end()
            .rsplit(char::is_whitespace)
            .next()
            .unwrap_or_default();
        let value = after.trim_start();
        let Some(quote) = value
            .chars()
            .next()
            .filter(|quote| matches!(quote, '"' | '\''))
        else {
            break;
        };
        let Some((value, tail)) = value[1..].split_once(quote) else {
            break;
        };
        found.push((key, value));
        rest = tail;
    }
    found
}

/// The part that `target`, a link of the part `owner`, leads to.
fn resolved(owner: &str, target: &str) -> Option<String> {
    let target = target
        .split(['?', '#'])
        .next()
        .unwrap_or_default()
        .replace('\\', "/");
    if target.is_empty() || target.contains(':') {
        return None;
    }
    let mut path: Vec<&str> = match target.starts_with('/') {
        true => Vec::new(),
        false => folder(owner)
            .split('/')
            .filter(|step| !step.is_empty())
            .collect(),
    };
    for step in target
        .split('/')
        .filter(|step| !step.is_empty() && *step != ".")
    {
        if step == ".." {
            path.pop();
        } else {
            path.push(step);
        }
    }
    Some(path.join("/"))
}

/// The folder of `path` with its last slash.
fn folder(path: &str) -> &str {
    &path[..path.rfind('/').map_or(0, |at| at + 1)]
}

/// The name of the part with the links of `part`.
fn links_of(part: &str) -> String {
    let folder = folder(part);
    format!("{folder}_rels/{}.rels", &part[folder.len()..])
}

/// The part whose links `links` names.
fn owner_of(links: &str) -> String {
    let name = without_end(links, ".rels").unwrap_or(links);
    let (before, part) = name.split_at(folder(name).len());
    format!("{}{part}", without_end(before, "_rels/").unwrap_or(before))
}

/// Whether the part `name` is the content types or the links of a part.
pub(crate) fn names_parts(name: &str) -> bool {
    name.eq_ignore_ascii_case(CONTENT_TYPES) || without_end(name, ".rels").is_some()
}

/// `name` without `end`, in capitals or not; `None` where it does not end so.
fn without_end<'a>(name: &'a str, end: &str) -> Option<&'a str> {
    let (before, last) = name.split_at_checked(name.len().checked_sub(end.len())?)?;
    last.eq_ignore_ascii_case(end).then_some(before)
}

#[cfg(test)]
mod tests {
    use std::collections::BTreeMap;
    use std::io::Cursor;
    use std::sync::Arc;

    use zip::write::SimpleFileOptions;
    use zip::{CompressionMethod, ZipArchive, ZipWriter};

    use crate::{
        RetainedPackage, rezip_parts, rezip_parts_preserving, rezip_parts_reusing, unzip_parts,
        unzip_parts_where, unzip_parts_with_limits,
    };

    const KINDS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    fn types(parts: &[&str]) -> String {
        let parts = parts.iter().map(|part| {
            format!(r#"<Override PartName="/{part}" ContentType="application/part+xml"/>"#)
        });
        format!(
            r#"<Types><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>{}</Types>"#,
            parts.collect::<String>()
        )
    }

    fn links(links: &[(&str, &str)]) -> String {
        let links = links.iter().enumerate().map(|(id, (kind, target))| {
            let kind = if kind.contains(':') {
                (*kind).to_owned()
            } else {
                format!("{KINDS}/{kind}")
            };
            format!(r#"<Relationship Id="rId{id}" Type="{kind}" Target="{target}"/>"#)
        });
        format!(
            "<Relationships>{}</Relationships>",
            links.collect::<String>()
        )
    }

    fn package(parts: &[(&str, String)]) -> Vec<u8> {
        let start = (
            "_rels/.rels",
            links(&[("officeDocument", "word/document.xml")]),
        );
        let parts = [&[start, ("word/document.xml", "<d/>".to_owned())], parts].concat();
        let parts: Vec<_> = (parts.into_iter())
            .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
            .collect();
        rezip_parts(&parts).unwrap()
    }

    /// The parts of `data`, as both readers hand them out.
    fn read(data: &[u8]) -> BTreeMap<String, String> {
        let text = |bytes: Vec<u8>| String::from_utf8(bytes).unwrap();
        let parts: BTreeMap<_, _> = (unzip_parts(data).unwrap().into_iter())
            .map(|(name, bytes)| (name, text(bytes)))
            .collect();
        let retained = RetainedPackage::new(Arc::from(data)).unwrap();
        let one_by_one: BTreeMap<_, _> = (retained.parts().enumerate())
            .map(|(position, (name, size))| {
                let bytes = retained.read(position).unwrap();
                assert_eq!(bytes.len() as u64, size);
                (name.to_owned(), text(bytes))
            })
            .collect();
        assert_eq!(one_by_one, parts);
        parts
    }

    #[test]
    fn a_linked_part_has_its_usual_name_with_its_links_and_its_type() {
        let data = package(&[
            (
                "[Content_Types].xml",
                types(&[
                    "word/styles2.xml",
                    "word/Notes.xml",
                    "word/theme/theme7.xml",
                ]),
            ),
            (
                "word/_rels/document.xml.rels",
                links(&[
                    ("styles", "styles2.xml"),
                    ("footnotes", "/word/notes.xml"),
                    ("theme", "theme/theme7.xml"),
                    (
                        "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
                        "ex.xml",
                    ),
                    ("image", "media/a.png"),
                ]),
            ),
            ("word/styles2.xml", "styles".into()),
            ("word/Notes.xml", "notes".into()),
            ("word/ex.xml", "ex".into()),
            (
                "word/_rels/Notes.xml.rels",
                links(&[("image", "media/a.png")]),
            ),
            ("word/theme/theme7.xml", "theme".into()),
            ("word/media/a.png", "png".into()),
        ]);
        let parts = read(&data);
        for (name, text) in [
            ("styles.xml", "styles"),
            ("footnotes.xml", "notes"),
            ("commentsExtended.xml", "ex"),
            ("theme/theme1.xml", "theme"),
        ] {
            assert_eq!(parts[&format!("word/{name}")], text);
        }
        assert_eq!(
            parts["word/_rels/footnotes.xml.rels"],
            links(&[("image", "media/a.png")])
        );
        assert_eq!(
            parts["word/_rels/document.xml.rels"],
            links(&[
                ("styles", "styles.xml"),
                ("footnotes", "footnotes.xml"),
                ("theme", "theme/theme1.xml"),
                (
                    "http://schemas.microsoft.com/office/2011/relationships/commentsExtended",
                    "commentsExtended.xml"
                ),
                ("image", "media/a.png"),
            ])
        );
        assert_eq!(
            parts["[Content_Types].xml"],
            types(&[
                "word/styles.xml",
                "word/footnotes.xml",
                "word/theme/theme1.xml"
            ])
        );
        let only = unzip_parts_where(&data, u64::MAX, |name| name == "word/styles.xml").unwrap();
        assert_eq!(only, [("word/styles.xml".to_owned(), b"styles".to_vec())]);
    }

    #[test]
    fn a_part_that_has_the_usual_name_without_a_link_changes_places() {
        let parts = read(&package(&[
            (
                "[Content_Types].xml",
                types(&["word/styles.xml", "word/styles2.xml"]),
            ),
            (
                "word/_rels/document.xml.rels",
                links(&[("styles", "styles2.xml")]),
            ),
            ("word/styles.xml", "left over".into()),
            ("word/styles2.xml", "linked".into()),
        ]));
        assert_eq!(
            [&parts["word/styles.xml"], &parts["word/styles2.xml"]],
            ["linked", "left over"]
        );
        assert_eq!(
            parts["[Content_Types].xml"],
            types(&["word/styles2.xml", "word/styles.xml"])
        );
    }

    #[test]
    fn what_a_part_from_another_folder_links_is_found_from_its_new_place() {
        let parts = read(&package(&[
            ("[Content_Types].xml", types(&["notes/foot.xml"])),
            (
                "word/_rels/document.xml.rels",
                links(&[("footnotes", "../notes/foot.xml")]),
            ),
            ("notes/foot.xml", "notes".into()),
            (
                "notes/_rels/foot.xml.rels",
                links(&[("image", "a.png"), ("image", "/word/b.png")]),
            ),
            ("notes/a.png", "png".into()),
        ]));
        assert_eq!(parts["word/footnotes.xml"], "notes");
        assert_eq!(
            parts["word/_rels/footnotes.xml.rels"],
            links(&[("image", "/notes/a.png"), ("image", "/word/b.png")])
        );
        assert_eq!(
            parts["word/_rels/document.xml.rels"],
            links(&[("footnotes", "footnotes.xml")])
        );
    }

    #[test]
    fn a_content_type_left_over_for_the_usual_name_stays_that_of_no_part() {
        let parts = read(&package(&[
            (
                "[Content_Types].xml",
                types(&["word/styles2.xml", "word/styles.xml"]),
            ),
            (
                "word/_rels/document.xml.rels",
                links(&[("styles", "styles2.xml")]),
            ),
            ("word/styles2.xml", "styles".into()),
        ]));
        assert_eq!(parts["word/styles.xml"], "styles");
        assert_eq!(
            parts["[Content_Types].xml"],
            types(&["word/styles.xml", "word/styles2.xml"])
        );
    }

    #[test]
    fn links_that_grow_with_their_new_names_count_as_unpacked() {
        let folder = "f".repeat(60_000);
        let own = format!("{folder}/s.xml");
        let own_links = format!("{folder}/_rels/s.xml.rels");
        let data = package(&[
            ("[Content_Types].xml", types(&[&own])),
            (
                "word/_rels/document.xml.rels",
                links(&[("styles", &format!("/{own}"))]),
            ),
            (&own, "styles".into()),
            (&own_links, links(&vec![("image", "b"); 1_000])),
        ]);
        let error = unzip_parts_with_limits(&data, 10_000_000).unwrap_err();
        assert_eq!(error, "inflated size exceeds 10000000 bytes");
        assert!(RetainedPackage::new(Arc::from(data)).is_err());
    }

    #[test]
    fn links_are_listed_only_within_the_limit() {
        let other = |links: String| {
            package(&[
                ("[Content_Types].xml", types(&["word/styles2.xml"])),
                (
                    "word/_rels/document.xml.rels",
                    self::links(&[("styles", "styles2.xml")]),
                ),
                ("word/styles2.xml", "styles".into()),
                ("word/header1.xml", "header".into()),
                ("word/_rels/header1.xml.rels", links),
            ])
        };
        let many = |count| {
            format!(
                "<Relationships>{}</Relationships>",
                "<Relationship/>".repeat(count)
            )
        };
        let long = format!("<Relationships>{}</Relationships>", " ".repeat(33 << 20));
        assert_eq!(read(&other(many(250_000)))["word/styles.xml"], "styles");
        for links in [many(250_001), long] {
            let data = other(links);
            assert!(unzip_parts(&data).is_err());
            assert!(RetainedPackage::new(Arc::from(data)).is_err());
        }
    }

    #[test]
    fn the_parts_that_name_others_are_found_in_any_capitals() {
        let parts = [
            (
                "[CONTENT_TYPES].XML",
                types(&["word/styles2.xml", "word/notes.xml"]),
            ),
            (
                "_RELS/.Rels",
                links(&[("officeDocument", "word/document.xml")]),
            ),
            ("word/document.xml", "<d/>".into()),
            (
                "word/_Rels/document.xml.RELS",
                links(&[("styles", "styles2.xml"), ("footnotes", "notes.xml")]),
            ),
            ("word/styles2.xml", "styles".into()),
            ("word/notes.xml", "notes".into()),
            ("word/_RELS/notes.xml.Rels", links(&[("image", "a.png")])),
        ]
        .map(|(name, xml): (&str, String)| (name.to_owned(), xml.into_bytes()));
        let parts = read(&rezip_parts(&parts).unwrap());
        assert_eq!(
            parts["[CONTENT_TYPES].XML"],
            types(&["word/styles.xml", "word/footnotes.xml"])
        );
        assert_eq!(
            parts["word/_Rels/document.xml.RELS"],
            links(&[("styles", "styles.xml"), ("footnotes", "footnotes.xml")])
        );
        assert_eq!(
            parts["word/_rels/footnotes.xml.rels"],
            links(&[("image", "a.png")])
        );
    }

    #[test]
    fn a_document_has_its_type_from_its_ending_too() {
        let main =
            "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
        let all = format!(
            r#"<Types><Default Extension="XML" ContentType="{main}"/><Default Extension="part" ContentType="application/part+xml"/><Override PartName="/word/styles2.xml" ContentType="application/part+xml"/></Types>"#
        );
        let parts = read(&package(&[
            ("[Content_Types].xml", all.clone()),
            (
                "word/_rels/document.xml.rels",
                links(&[("styles", "styles2.xml"), ("footnotes", "notes.part")]),
            ),
            ("word/styles2.xml", "styles".into()),
            ("word/notes.part", "notes".into()),
        ]));
        assert_eq!(parts["word/styles.xml"], "styles");
        assert_eq!(parts["word/notes.part"], "notes");
        assert_eq!(
            parts["[Content_Types].xml"],
            all.replace("styles2.xml", "styles.xml")
        );
    }

    #[test]
    fn a_byte_order_mark_stays_and_moves_no_name() {
        let marked = |xml: String| format!("\u{feff}{xml}");
        let start = links(&[("officeDocument", "word/document.xml")]).replace(
            "<Relationships>",
            "<Relationships><Relationship Id=\"é\"></Relationship>",
        );
        let parts = [
            ("[Content_Types].xml", marked(types(&["word/styles2.xml"]))),
            ("_rels/.rels", marked(start)),
            ("word/document.xml", "<d/>".into()),
            (
                "word/_rels/document.xml.rels",
                marked(links(&[("styles", "styles2.xml")])),
            ),
            ("word/styles2.xml", "styles".into()),
        ]
        .map(|(name, xml): (&str, String)| (name.to_owned(), xml.into_bytes()));
        let parts = read(&rezip_parts(&parts).unwrap());
        assert_eq!(parts["word/styles.xml"], "styles");
        assert_eq!(
            parts["word/_rels/document.xml.rels"],
            marked(links(&[("styles", "styles.xml")]))
        );
        assert_eq!(
            parts["[Content_Types].xml"],
            marked(types(&["word/styles.xml"]))
        );
    }

    #[test]
    fn the_content_types_and_the_links_of_a_part_are_never_one_of_its_own() {
        let rels = "word/_rels/document.xml.rels";
        for target in ["/[Content_Types].xml", "_rels/document.xml.rels"] {
            let parts = [
                ("[Content_Types].xml", types(&[])),
                (rels, links(&[("styles", target)])),
                ("word/other.xml", "other".into()),
            ];
            let all = read(&package(&parts));
            assert!(!all.contains_key("word/styles.xml"), "{target}");
            for (name, text) in parts {
                assert_eq!(all[name], text, "{target}");
            }
        }
    }

    #[test]
    fn a_save_copies_what_nobody_edited_as_it_is_packed() {
        let parts = package(&[
            ("[Content_Types].xml", types(&["word/styles2.xml"])),
            (
                "word/_rels/document.xml.rels",
                links(&[("styles", "styles2.xml")]),
            ),
            ("word/styles2.xml", "styles".into()),
        ]);
        let mut source = ZipWriter::new(Cursor::new(Vec::new()));
        let stored = SimpleFileOptions::default().compression_method(CompressionMethod::Stored);
        let mut archive = ZipArchive::new(Cursor::new(parts.as_slice())).unwrap();
        for index in 0..archive.len() {
            let mut member = archive.by_index(index).unwrap();
            let name = member.name().unwrap().into_owned();
            source.start_file(name, stored).unwrap();
            std::io::copy(&mut member, &mut source).unwrap();
        }
        let source = source.finish().unwrap().into_inner();

        let mut parts = unzip_parts(&source).unwrap();
        let mut added = vec![1];
        assert_eq!(rezip_parts_preserving(&parts, &source).unwrap(), source);
        assert_eq!(
            rezip_parts_reusing(&parts, &source, &mut added).unwrap(),
            source
        );
        assert!(added.is_empty());

        let edited = parts
            .iter_mut()
            .find(|(name, _)| name == "word/document.xml");
        edited.unwrap().1 = b"<d>edited</d>".to_vec();
        let saved = rezip_parts_preserving(&parts, &source).unwrap();
        assert_eq!(unzip_parts(&saved).unwrap(), parts);
        let mut saved = ZipArchive::new(Cursor::new(saved.as_slice())).unwrap();
        let styles = saved.by_name("word/styles.xml").unwrap();
        assert_eq!(styles.compression(), CompressionMethod::Stored);
    }

    #[test]
    fn a_workbook_a_deck_and_a_drawing_keep_their_names() {
        let office = format!("{KINDS}/officeDocument");
        let drawing = "http://schemas.microsoft.com/visio/2010/relationships/document";
        for (kind, main, content_type) in [
            (office.as_str(), "xl/workbook.xml", "spreadsheetml.sheet"),
            (
                &office,
                "ppt/presentation.xml",
                "presentationml.presentation",
            ),
            (&office, "deck/main.xml", "presentationml.presentation"),
            (drawing, "visio/document.xml", "visio.drawing"),
        ] {
            let (folder, name) = main.split_once('/').unwrap();
            let parts = [
                (
                    "[Content_Types].xml".to_owned(),
                    types(&[])
                        .replace("/word/document.xml", &format!("/{main}"))
                        .replace("wordprocessingml.document", content_type),
                ),
                ("_rels/.rels".to_owned(), links(&[(kind, main)])),
                (main.to_owned(), "main".to_owned()),
                (
                    format!("{folder}/_rels/{name}.rels"),
                    links(&[
                        ("styles", "styles2.xml"),
                        ("theme", "theme/theme2.xml"),
                        ("comments", "../word/comments2.xml"),
                    ]),
                ),
                (format!("{folder}/styles2.xml"), "styles".to_owned()),
                (format!("{folder}/theme/theme2.xml"), "theme".to_owned()),
                ("word/comments2.xml".to_owned(), "comments".to_owned()),
            ];
            let bytes: Vec<_> = parts
                .iter()
                .map(|(name, xml)| (name.clone(), xml.clone().into_bytes()))
                .collect();
            assert_eq!(
                read(&rezip_parts(&bytes).unwrap()),
                BTreeMap::from(parts),
                "{main}"
            );
        }
    }

    #[test]
    fn other_packages_and_parts_keep_their_names() {
        let rels = "word/_rels/document.xml.rels";
        for parts in [
            vec![
                ("[Content_Types].xml", types(&[])),
                (
                    rels,
                    links(&[("styles", "styles.xml"), ("styles", "styles2.xml")]),
                ),
                ("word/styles.xml", "a".into()),
                ("word/styles2.xml", "b".into()),
            ],
            vec![
                ("[Content_Types].xml", types(&[])),
                (rels, links(&[("styles", "gone.xml")])),
                ("word/styles2.xml", "b".into()),
            ],
            vec![
                ("[Content_Types].xml", types(&[])),
                (rels, links(&[])),
                ("word/glossary/styles2.xml", "b".into()),
                ("word/x.xml", "b".into()),
            ],
            vec![
                ("[Content_Types].xml", "<Types/>".into()),
                (rels, links(&[("styles", "styles2.xml")])),
                ("word/styles2.xml", "b".into()),
            ],
            vec![
                ("[Content_Types].xml", types(&[])),
                (rels, links(&[("styles", "styles2.xml")])),
                ("word/styles2.xml", "b".into()),
                ("xl/workbook.xml", "b".into()),
            ],
        ] {
            let all = read(&package(&parts));
            for (name, text) in parts {
                assert_eq!(all[name], text, "{name}");
            }
        }
    }

    /// A workbook whose main part is `main`, of the content type `kind`, with `parts` beside it.
    fn workbook(main: &str, kind: &str, parts: &[(&str, &str)]) -> Vec<u8> {
        let mut types = format!(r#"<Override PartName="/{main}" ContentType="{kind}"/>"#);
        if parts.iter().any(|(name, _)| *name == "xl/workbook.xml") {
            types +=
                &format!(r#"<Override PartName="/xl/workbook.xml" ContentType="{SHEET_MAIN}"/>"#);
        }
        let mut all = vec![
            (
                "[Content_Types].xml".to_owned(),
                format!("<Types>{types}</Types>").into_bytes(),
            ),
            (
                "_rels/.rels".to_owned(),
                links(&[("officeDocument", main)]).into_bytes(),
            ),
            (main.to_owned(), b"linked".to_vec()),
            (
                super::links_of(main),
                links(&[("worksheet", "/xl/worksheets/a.xml")]).into_bytes(),
            ),
            ("xl/worksheets/a.xml".to_owned(), b"sheet".to_vec()),
        ];
        let parts = parts.iter();
        all.extend(parts.map(|(name, text)| ((*name).to_owned(), text.as_bytes().to_vec())));
        rezip_parts(&all).unwrap()
    }

    const SHEET_MAIN: &str =
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

    #[test]
    fn the_linked_workbook_has_the_usual_name() {
        for kind in [
            SHEET_MAIN,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
            "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
            "application/vnd.ms-excel.template.macroEnabled.main+xml",
        ] {
            for main in ["xl/workbook2.xml", "book.xml", "other/Main.xml"] {
                let parts = read(&workbook(main, kind, &[]));
                assert_eq!(parts["xl/workbook.xml"], "linked");
                assert!(!parts.contains_key(main));
                assert!(parts["xl/_rels/workbook.xml.rels"].contains("/xl/worksheets/a.xml"));
                assert!(parts["_rels/.rels"].contains(r#"Target="xl/workbook.xml""#));
                let types = &parts["[Content_Types].xml"];
                assert!(types.contains(&format!(
                    r#"PartName="/xl/workbook.xml" ContentType="{kind}""#
                )));
            }
        }
    }

    #[test]
    fn a_workbook_that_nothing_links_stays_beside_the_linked_one() {
        let data = workbook(
            "xl/workbook2.xml",
            SHEET_MAIN,
            &[
                ("xl/workbook.xml", "unlinked"),
                ("xl/_rels/workbook.xml.rels", "<Relationships/>"),
            ],
        );
        let parts = read(&data);
        assert_eq!(parts["xl/workbook.xml"], "linked");
        assert!(parts["xl/_rels/workbook.xml.rels"].contains("a.xml"));
        assert_eq!(parts["xl/workbook2.xml"], "unlinked");
        assert_eq!(parts["xl/_rels/workbook2.xml.rels"], "<Relationships/>");
        assert!(parts["_rels/.rels"].contains(r#"Target="xl/workbook.xml""#));
        let given: Vec<_> = unzip_parts(&data).unwrap();
        assert_eq!(rezip_parts_preserving(&given, &data).unwrap(), data);
    }

    #[test]
    fn other_packages_with_a_workbook_keep_their_names() {
        let binary = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
        for (main, kind) in [
            ("xl/workbook.xml", SHEET_MAIN),
            ("xl/Workbook.xml", SHEET_MAIN),
            ("xl/workbook.bin", binary),
            ("xl/other.xml", "application/xml"),
        ] {
            let parts = read(&workbook(main, kind, &[]));
            assert_eq!(parts[main], "linked");
        }
    }
}
