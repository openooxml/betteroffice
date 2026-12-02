//! What a save did to each package part and what it lost, as plain data.

use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet};

use docx_parse::serializer::DroppedStructure;
use quick_xml::NsReader;
use quick_xml::events::{BytesStart, Event};
use quick_xml::name::ResolveResult;
use serde::{Deserialize, Serialize};

/// Every part of the source and saved packages, by what the save did to it; each sorted by path.
#[derive(Clone, Debug, Default, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PartOutcomes {
    /// Saved as the source bytes.
    pub identical: Vec<String>,
    /// Source bytes with only the edited spans rewritten.
    pub patched: Vec<String>,
    /// Regenerated whole from the model.
    pub rewritten: Vec<String>,
    /// Not in the source.
    pub added: Vec<String>,
    /// In the source but not saved.
    pub removed: Vec<String>,
}

impl PartOutcomes {
    /// The outcome of a save that returned the source bytes.
    pub fn identical(parts: impl IntoIterator<Item = String>) -> Self {
        let mut identical: Vec<String> = parts.into_iter().collect();
        identical.sort();
        Self {
            identical,
            ..Self::default()
        }
    }

    /// Parts whose saved bytes differ from the source, or that were added or removed.
    pub fn changed(&self) -> Vec<&str> {
        let mut changed: Vec<&str> = [&self.patched, &self.rewritten, &self.added, &self.removed]
            .into_iter()
            .flatten()
            .map(String::as_str)
            .collect();
        changed.sort_unstable();
        changed
    }
}

/// What a save lost from the parts it wrote. `Nothing` only when every written part was checked.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum Dropped {
    Nothing,
    /// Parts with losses; `unchecked` names the written parts the check could not read.
    Found {
        parts: Vec<PartLoss>,
        unchecked: Vec<UncheckedPart>,
    },
    /// No checked part lost anything, but these written parts were not checked.
    NotChecked {
        parts: Vec<UncheckedPart>,
    },
}

impl Dropped {
    pub fn is_nothing(&self) -> bool {
        matches!(self, Self::Nothing)
    }

    /// The parts with losses; empty unless `Found`.
    pub fn losses(&self) -> &[PartLoss] {
        match self {
            Self::Found { parts, .. } => parts,
            _ => &[],
        }
    }

    /// The part `part`'s losses, if it has any.
    pub fn part(&self, part: &str) -> Option<&PartLoss> {
        self.losses().iter().find(|loss| loss.part == part)
    }
}

/// What one written part has fewer of than its source. An edit that deletes content shows here too.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PartLoss {
    pub part: String,
    pub elements: Vec<NameLoss>,
    pub attributes: Vec<NameLoss>,
    /// Where in the part the writer dropped structure: paragraphs, in DOCX.
    pub places: Vec<LossPlace>,
}

impl PartLoss {
    /// The element named `name` (as the source writes it, e.g. `w14:textFill`), if it shrank.
    pub fn element(&self, name: &str) -> Option<&NameLoss> {
        self.elements.iter().find(|loss| loss.name == name)
    }

    /// The attribute named `name` (as the source writes it), if it shrank.
    pub fn attribute(&self, name: &str) -> Option<&NameLoss> {
        self.attributes.iter().find(|loss| loss.name == name)
    }
}

/// A name whose count shrank: `name` is qualified as the source writes it.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct NameLoss {
    pub name: String,
    /// Namespace URI; empty for an unqualified attribute.
    pub namespace: String,
    pub before: u32,
    pub after: u32,
}

/// One place the writer dropped structure from, by ordinal in its part.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct LossPlace {
    pub ordinal: u32,
    pub id: Option<String>,
    pub text: String,
    pub dropped: Vec<String>,
}

/// A written part the loss check did not read.
#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct UncheckedPart {
    pub part: String,
    pub reason: UncheckedReason,
}

#[derive(Clone, Debug, PartialEq, Eq, Serialize, Deserialize)]
#[serde(tag = "kind", rename_all = "camelCase")]
pub enum UncheckedReason {
    /// Not an XML part, so there are no names to count.
    NotXml,
    /// The source or saved XML could not be read.
    Unreadable { message: String },
}

/// The part names of `package`, read from its directory without inflating any part.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub fn part_names(package: &[u8]) -> Result<Vec<String>, String> {
    let names = RefCell::new(Vec::new());
    ooxml_opc::unzip_parts_where(package, ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES, |name| {
        names.borrow_mut().push(name.to_owned());
        false
    })?;
    Ok(names.into_inner())
}

/// Sorts every part by outcome and checks the ones a save wrote. A changed part the writer did
/// not report in `patched` was written whole; rewritten parts, and parts `places` names, are
/// compared with their source by an element and attribute census.
// Used by betteroffice-docx; not part of the stable API.
#[doc(hidden)]
pub fn package_report(
    source: &[(String, Vec<u8>)],
    saved: &[u8],
    patched: &BTreeSet<String>,
    places: Vec<DroppedStructure>,
) -> Result<(PartOutcomes, Dropped), String> {
    let saved = ooxml_opc::unzip_parts(saved)?;
    Ok(parts_report(source, &saved, patched, places))
}

fn parts_report(
    source: &[(String, Vec<u8>)],
    saved: &[(String, Vec<u8>)],
    patched: &BTreeSet<String>,
    places: Vec<DroppedStructure>,
) -> (PartOutcomes, Dropped) {
    let source: BTreeMap<&str, &[u8]> = source
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let saved: BTreeMap<&str, &[u8]> = saved
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let mut places: BTreeMap<String, Vec<LossPlace>> =
        places
            .into_iter()
            .fold(BTreeMap::new(), |mut by_part, dropped| {
                by_part
                    .entry(dropped.part.clone())
                    .or_default()
                    .extend(loss_places(dropped));
                by_part
            });
    let mut outcomes = PartOutcomes::default();
    let mut checked = Vec::new();
    let names: BTreeSet<&str> = source.keys().chain(saved.keys()).copied().collect();
    for name in names {
        match (source.get(name), saved.get(name)) {
            (Some(before), Some(after)) if before == after => {
                outcomes.identical.push(name.to_owned())
            }
            (Some(before), Some(after)) => {
                let rewritten = !patched.contains(name);
                if rewritten {
                    outcomes.rewritten.push(name.to_owned());
                } else {
                    outcomes.patched.push(name.to_owned());
                }
                if rewritten || places.contains_key(name) {
                    checked.push((name, *before, *after));
                }
            }
            (None, Some(_)) => outcomes.added.push(name.to_owned()),
            (Some(_), None) => outcomes.removed.push(name.to_owned()),
            (None, None) => {}
        }
    }
    let mut losses = Vec::new();
    let mut unchecked = Vec::new();
    for (name, before, after) in checked {
        let part_places = places.remove(name).unwrap_or_default();
        match part_loss(name, before, after) {
            Ok((elements, attributes)) => {
                if !elements.is_empty() || !attributes.is_empty() || !part_places.is_empty() {
                    losses.push(PartLoss {
                        part: name.to_owned(),
                        elements,
                        attributes,
                        places: part_places,
                    });
                }
            }
            Err(reason) => {
                if !part_places.is_empty() {
                    losses.push(PartLoss {
                        part: name.to_owned(),
                        elements: Vec::new(),
                        attributes: Vec::new(),
                        places: part_places,
                    });
                }
                unchecked.push(UncheckedPart {
                    part: name.to_owned(),
                    reason,
                });
            }
        }
    }
    let dropped = match (losses.is_empty(), unchecked.is_empty()) {
        (true, true) => Dropped::Nothing,
        (true, false) => Dropped::NotChecked { parts: unchecked },
        (false, _) => Dropped::Found {
            parts: losses,
            unchecked,
        },
    };
    (outcomes, dropped)
}

fn loss_places(dropped: DroppedStructure) -> Vec<LossPlace> {
    if dropped.paragraphs.is_empty() {
        return vec![LossPlace {
            ordinal: 0,
            id: None,
            text: String::new(),
            dropped: dropped.dropped,
        }];
    }
    dropped
        .paragraphs
        .into_iter()
        .map(|paragraph| LossPlace {
            ordinal: paragraph.ordinal,
            id: (!paragraph.para_id.is_empty()).then_some(paragraph.para_id),
            text: paragraph.text,
            dropped: paragraph.dropped,
        })
        .collect()
}

fn part_loss(
    name: &str,
    before: &[u8],
    after: &[u8],
) -> Result<(Vec<NameLoss>, Vec<NameLoss>), UncheckedReason> {
    if !is_xml_part(name) {
        return Err(UncheckedReason::NotXml);
    }
    let before = Census::of(before)?;
    let after = Census::of(after)?;
    Ok((
        shrunk(&before.elements, &after.elements),
        shrunk(&before.attributes, &after.attributes),
    ))
}

fn is_xml_part(name: &str) -> bool {
    let name = name.to_ascii_lowercase();
    name.ends_with(".xml") || name.ends_with(".rels")
}

type Counts = BTreeMap<(String, String), (String, u32)>;

/// Element and attribute counts by `(namespace, local)`, with the first qualified name seen.
#[derive(Default)]
struct Census {
    elements: Counts,
    attributes: Counts,
}

impl Census {
    fn of(xml: &[u8]) -> Result<Self, UncheckedReason> {
        let unreadable = |error: &dyn std::fmt::Display| UncheckedReason::Unreadable {
            message: error.to_string(),
        };
        let mut reader = NsReader::from_reader(xml);
        reader.config_mut().check_end_names = true;
        let mut census = Self::default();
        loop {
            let (namespace, event) = reader
                .read_resolved_event()
                .map_err(|error| unreadable(&error))?;
            match event {
                Event::Start(element) | Event::Empty(element) => {
                    count(&mut census.elements, &namespace, element.name().0, || {
                        element.local_name().as_ref().to_vec()
                    });
                    census
                        .count_attributes(&reader, &element)
                        .map_err(|error| unreadable(&error))?;
                }
                Event::Eof => return Ok(census),
                _ => {}
            }
        }
    }

    fn count_attributes(
        &mut self,
        reader: &NsReader<&[u8]>,
        element: &BytesStart<'_>,
    ) -> Result<(), quick_xml::events::attributes::AttrError> {
        for attribute in element.attributes() {
            let attribute = attribute?;
            if attribute.key.as_namespace_binding().is_some() {
                continue;
            }
            let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
            count(&mut self.attributes, &namespace, attribute.key.0, || {
                local.as_ref().to_vec()
            });
        }
        Ok(())
    }
}

fn count(
    counts: &mut Counts,
    namespace: &ResolveResult<'_>,
    qualified: &[u8],
    local: impl FnOnce() -> Vec<u8>,
) {
    let namespace = match namespace {
        ResolveResult::Bound(namespace) => String::from_utf8_lossy(namespace.as_ref()).into_owned(),
        _ => String::new(),
    };
    let local = String::from_utf8_lossy(&local()).into_owned();
    counts
        .entry((namespace, local))
        .or_insert_with(|| (String::from_utf8_lossy(qualified).into_owned(), 0))
        .1 += 1;
}

fn shrunk(before: &Counts, after: &Counts) -> Vec<NameLoss> {
    before
        .iter()
        .filter_map(|(key, (name, before))| {
            let after = after.get(key).map_or(0, |(_, count)| *count);
            (after < *before).then(|| NameLoss {
                name: name.clone(),
                namespace: key.0.clone(),
                before: *before,
                after,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use docx_parse::serializer::DroppedParagraph;

    use super::*;

    const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

    fn part(name: &str, xml: &str) -> (String, Vec<u8>) {
        (name.to_owned(), xml.as_bytes().to_vec())
    }

    fn document(body: &str) -> String {
        format!(r#"<w:document xmlns:w="{W}"><w:body>{body}</w:body></w:document>"#)
    }

    fn report(
        source: &[(String, Vec<u8>)],
        saved: &[(String, Vec<u8>)],
        patched: &[&str],
        places: Vec<DroppedStructure>,
    ) -> (PartOutcomes, Dropped) {
        let patched = patched.iter().map(|part| (*part).to_owned()).collect();
        parts_report(source, saved, &patched, places)
    }

    #[test]
    fn parts_are_sorted_by_outcome() {
        let source = [
            part("a.xml", "<a/>"),
            part("b.xml", "<b/>"),
            part("c.xml", "<c/>"),
            part("d.xml", "<d/>"),
        ];
        let saved = [
            part("a.xml", "<a/>"),
            part("b.xml", "<b x='1'/>"),
            part("c.xml", "<c x='1'/>"),
            part("e.xml", "<e/>"),
        ];
        let (parts, dropped) = report(&source, &saved, &["b.xml"], Vec::new());
        assert_eq!(
            parts,
            PartOutcomes {
                identical: vec!["a.xml".to_owned()],
                patched: vec!["b.xml".to_owned()],
                rewritten: vec!["c.xml".to_owned()],
                added: vec!["e.xml".to_owned()],
                removed: vec!["d.xml".to_owned()],
            }
        );
        assert_eq!(parts.changed(), ["b.xml", "c.xml", "d.xml", "e.xml"]);
        assert_eq!(dropped, Dropped::Nothing);
    }

    #[test]
    fn a_rewritten_part_reports_elements_and_attributes_it_lost_by_source_name() {
        let source = [part(
            "word/document.xml",
            &document(r#"<w:p><w:r><w:rPr><w:b w:val="1"/></w:rPr><w:t>x</w:t></w:r></w:p><w:p/>"#),
        )];
        let saved = [part(
            "word/document.xml",
            r#"<d:document xmlns:d="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><d:body><d:p><d:r><d:t>x</d:t></d:r></d:p><d:p/></d:body></d:document>"#,
        )];
        let (_, dropped) = report(&source, &saved, &[], Vec::new());
        let loss = dropped.part("word/document.xml").unwrap();
        let names: Vec<_> = loss
            .elements
            .iter()
            .map(|loss| loss.name.as_str())
            .collect();
        assert_eq!(names, ["w:b", "w:rPr"]);
        assert_eq!(
            loss.attribute("w:val"),
            Some(&NameLoss {
                name: "w:val".to_owned(),
                namespace: W.to_owned(),
                before: 1,
                after: 0,
            })
        );
    }

    #[test]
    fn a_patched_part_is_left_to_the_writer_unless_it_reports_a_place() {
        let source = [part("word/document.xml", &document("<w:p/><w:p/>"))];
        let saved = [part("word/document.xml", &document("<w:p/>"))];
        let (_, dropped) = report(&source, &saved, &["word/document.xml"], Vec::new());
        assert_eq!(dropped, Dropped::Nothing);

        let places = vec![DroppedStructure {
            part: "word/document.xml".to_owned(),
            dropped: vec!["w:p".to_owned()],
            paragraphs: vec![DroppedParagraph {
                ordinal: 1,
                para_id: String::new(),
                text: String::new(),
                dropped: vec!["w:p".to_owned()],
            }],
        }];
        let (_, dropped) = report(&source, &saved, &["word/document.xml"], places);
        let loss = dropped.part("word/document.xml").unwrap();
        assert_eq!(loss.element("w:p").map(|loss| loss.after), Some(1));
        assert_eq!(loss.places[0].id, None);
    }

    #[test]
    fn written_parts_the_census_cannot_read_are_not_checked() {
        let source = [
            part("word/media/image1.png", "png"),
            part("word/document.xml", &document("<w:p/>")),
        ];
        let saved = [
            part("word/media/image1.png", "png2"),
            part("word/document.xml", "<w:document"),
        ];
        let (_, dropped) = report(&source, &saved, &[], Vec::new());
        let Dropped::NotChecked { parts } = dropped else {
            panic!("{dropped:?}");
        };
        assert_eq!(parts[0].part, "word/document.xml");
        assert!(matches!(
            parts[0].reason,
            UncheckedReason::Unreadable { .. }
        ));
        assert_eq!(
            parts[1],
            UncheckedPart {
                part: "word/media/image1.png".to_owned(),
                reason: UncheckedReason::NotXml,
            }
        );
    }

    #[test]
    fn element_counts_agree_with_the_fidelity_census() {
        let xml = document(
            r#"<w:p xmlns:mc="urn:mc"><mc:AlternateContent><mc:Choice/><mc:Fallback/></mc:AlternateContent></w:p>"#,
        );
        let ours = Census::of(xml.as_bytes()).unwrap();
        let theirs = ooxml_fidelity::element_census(&[part("word/document.xml", &xml)]).unwrap();
        let ours: BTreeMap<(String, String), usize> = ours
            .elements
            .into_iter()
            .map(|(key, (_, count))| (key, count as usize))
            .collect();
        assert_eq!(ours, theirs);
    }

    #[test]
    fn dropped_serializes_with_a_kind_tag() {
        let dropped = Dropped::NotChecked {
            parts: vec![UncheckedPart {
                part: "word/media/image1.emf".to_owned(),
                reason: UncheckedReason::NotXml,
            }],
        };
        let json = serde_json::to_value(&dropped).unwrap();
        assert_eq!(
            json,
            serde_json::json!({
                "kind": "notChecked",
                "parts": [{ "part": "word/media/image1.emf", "reason": { "kind": "notXml" } }],
            })
        );
        assert_eq!(serde_json::from_value::<Dropped>(json).unwrap(), dropped);
    }
}

#[cfg(test)]
mod writer_tests {
    use docx_parse::serializer::{S13SaveRequest, write_docx_s13_parts_with_report};
    use serde_json::json;
    use sha2::{Digest, Sha256};

    use super::*;

    const MAIN: &str = "word/document.xml";

    fn source() -> String {
        let paragraphs = [
            r#"<w:p><w:r><w:t>keep</w:t></w:r></w:p>"#,
            r#"<w:p><w:r><w:t>old</w:t></w:r></w:p>"#,
            r#"<w:p><w:hyperlink w:anchor="target"><w:r><w:t>linked</w:t></w:r></w:hyperlink></w:p>"#,
        ]
        .concat();
        format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{paragraphs}</w:body></w:document>"#
        )
    }

    /// A save of paragraph 1 edited, planned as a splice of `planned` source paragraphs.
    fn save(planned: &[u32]) -> (Vec<(String, Vec<u8>)>, Vec<u8>, BTreeSet<String>) {
        let source = source();
        let content: Vec<_> = ["keep", "new", "linked"]
            .into_iter()
            .enumerate()
            .map(|(ordinal, text)| {
                json!({
                    "type": "paragraph", "sourceOrdinal": ordinal,
                    "content": [{ "type": "run", "content": [{ "type": "text", "text": text }] }],
                })
            })
            .collect();
        let request: S13SaveRequest = serde_json::from_value(json!({
            "determinism": { "seed": "0".repeat(64), "now": "2030-01-02T03:04:05.006Z" },
            "document": { "content": content },
            "options": { "updateModifiedDate": false },
            "paragraphIds": { "splicedParts": [{
                "part": MAIN,
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": planned, "changed": [1],
            }]},
        }))
        .unwrap();
        let parts = vec![
            (
                "[Content_Types].xml".to_owned(),
                br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec(),
            ),
            (
                "_rels/.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_vec(),
            ),
            (MAIN.to_owned(), source.into_bytes()),
        ];
        let (bytes, report) = write_docx_s13_parts_with_report(request, &parts, None).unwrap();
        (parts, bytes, report.patched_parts)
    }

    #[test]
    fn a_spliced_part_is_patched() {
        let (parts, bytes, patched) = save(&[0, 1, 2]);
        let (outcomes, dropped) = package_report(&parts, &bytes, &patched, Vec::new()).unwrap();
        assert_eq!(outcomes.patched, [MAIN]);
        assert_eq!(dropped, Dropped::Nothing);
    }

    #[test]
    fn a_splice_the_writer_abandons_is_rewritten_and_checked() {
        let (parts, bytes, patched) = save(&[0, 1, 2, 99]);
        let (outcomes, dropped) = package_report(&parts, &bytes, &patched, Vec::new()).unwrap();
        assert_eq!(outcomes.rewritten, [MAIN], "{outcomes:?}");
        assert!(outcomes.patched.is_empty());
        let loss = dropped.part(MAIN).unwrap_or_else(|| panic!("{dropped:?}"));
        let hyperlink = loss.element("w:hyperlink").unwrap();
        assert_eq!((hyperlink.before, hyperlink.after), (1, 0));
        assert!(loss.attribute("w:anchor").is_some(), "{loss:?}");
    }
}
