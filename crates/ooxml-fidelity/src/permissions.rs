use std::collections::BTreeMap;

use quick_xml::events::Event;
use quick_xml::name::{Namespace, ResolveResult};
use quick_xml::{NsReader, XmlVersion};

use crate::registry::MC_NAMESPACE;
use crate::wml::W;
use crate::{FidelityError, Part, XmlLimits};

const STRICT: &str = "http://purl.oclc.org/ooxml/wordprocessingml/main";

fn story_part(name: &str) -> bool {
    matches!(
        name,
        "word/document.xml"
            | "word/footnotes.xml"
            | "word/endnotes.xml"
            | "word/comments.xml"
            | "word/glossary/document.xml"
    ) || ["word/header", "word/footer"].into_iter().any(|stem| {
        name.strip_prefix(stem)
            .and_then(|tail| tail.strip_suffix(".xml"))
            .is_some_and(|number| number.bytes().all(|b| b.is_ascii_digit()))
    })
}

#[derive(Default, PartialEq, Eq)]
struct Boundary {
    start: bool,
    id: String,
    attributes: Vec<(Vec<u8>, String)>,
}

fn boundaries(bytes: &[u8]) -> Option<Vec<Boundary>> {
    let limits = XmlLimits::default();
    if bytes.len() > limits.max_bytes {
        return None;
    }
    if std::str::from_utf8(bytes)
        .is_ok_and(|xml| !xml.contains("permStart") && !xml.contains("permEnd"))
    {
        return Some(Vec::new());
    }
    let mut reader = NsReader::from_reader(bytes);
    let mut events = Vec::new();
    let mut depth = 0usize;
    for _ in 0..limits.max_events {
        let event = reader.read_event().ok()?;
        let tag = match event {
            Event::Start(tag) => {
                if tag.local_name().as_ref() == b"Fallback"
                    && reader.resolver().resolve_element(tag.name()).0
                        == ResolveResult::Bound(Namespace(MC_NAMESPACE.as_bytes()))
                {
                    reader.read_to_end(tag.name()).ok()?;
                    continue;
                }
                depth += 1;
                if depth > limits.max_depth {
                    return None;
                }
                tag
            }
            Event::Empty(tag) => tag,
            Event::End(_) => {
                depth = depth.checked_sub(1)?;
                continue;
            }
            Event::DocType(_) => return None,
            Event::Eof => return (depth == 0).then_some(events),
            _ => continue,
        };
        let start = match tag.local_name().as_ref() {
            b"permStart" => true,
            b"permEnd" => false,
            _ => continue,
        };
        let (ns, _) = reader.resolver().resolve_element(tag.name());
        if ns != ResolveResult::Bound(Namespace(W.as_bytes()))
            && ns != ResolveResult::Bound(Namespace(STRICT.as_bytes()))
        {
            continue;
        }
        let mut boundary = Boundary {
            start,
            ..Boundary::default()
        };
        for attr in tag.attributes() {
            let attr = attr.ok()?;
            let (namespace, local) = reader.resolver().resolve_attribute(attr.key);
            if namespace != ns {
                continue;
            }
            let value = attr
                .decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder())
                .ok()?;
            match local.as_ref() {
                b"id" => boundary.id = value.into_owned(),
                b"ed" | b"edGrp" | b"colFirst" | b"colLast" | b"displacedByCustomXml" => {
                    boundary
                        .attributes
                        .push((local.as_ref().to_vec(), value.into_owned()));
                }
                _ => {}
            }
        }
        boundary.attributes.sort_unstable();
        events.push(boundary);
    }
    None
}

#[derive(Default, PartialEq, Eq)]
struct Counts {
    open: usize,
    orphan_ends: usize,
    pairs: usize,
}

impl Counts {
    fn only_existing_defects(&self, old: &Self) -> bool {
        if self.open > old.open || self.orphan_ends > old.orphan_ends {
            return false;
        }
        match (old.pairs, self.pairs) {
            (0, 0) => true,
            (0, 1) => self.open < old.open || self.orphan_ends < old.orphan_ends,
            (_, 0) => false,
            (before, after) => after <= before && self != old,
        }
    }
}

fn changed(before: &[Boundary], after: &[Boundary]) -> bool {
    if before == after {
        return false;
    }
    let mut counts = BTreeMap::<&str, [Counts; 2]>::new();
    for (side, events) in [before, after].into_iter().enumerate() {
        for event in events {
            let count = &mut counts.entry(&event.id).or_default()[side];
            if event.start {
                count.open += 1;
            } else if count.open == 0 || event.id.trim().is_empty() {
                count.orphan_ends += 1;
            } else {
                count.open -= 1;
                count.pairs += 1;
            }
        }
    }
    counts.retain(|_, [old, new]| new.only_existing_defects(old));
    let keep = |event: &&Boundary| !counts.contains_key(event.id.as_str());
    before.iter().filter(keep).ne(after.iter().filter(keep))
}

pub(crate) fn findings(before: &[Part], after: &[Part]) -> Result<Vec<String>, FidelityError> {
    let mut stories = BTreeMap::<&str, [Vec<&[u8]>; 2]>::new();
    for (side, parts) in [before, after].into_iter().enumerate() {
        for (name, bytes) in parts {
            if story_part(name) {
                stories.entry(name).or_default()[side].push(bytes);
            }
        }
    }
    let mut findings = Vec::new();
    for (part, [old, new]) in stories {
        if old == new || old.len() > 1 {
            continue;
        }
        let Some(a) = boundaries(old.first().copied().unwrap_or_default()) else {
            continue;
        };
        let mut b = Vec::new();
        for bytes in new {
            if let Some(events) = boundaries(bytes) {
                b.extend(events);
            }
        }
        if changed(&a, &b) {
            findings.push(format!("permission boundaries changed: {part}"));
        }
    }
    Ok(findings)
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{assert_only_parts_changed, compare_packages, roundtrip_findings};

    const W14: &str = "http://schemas.microsoft.com/office/word/2010/wordml";
    const START: &str = r#"<w:permStart w:id="7" w:edGrp="everyone"/>"#;
    const END: &str = r#"<w:permEnd w:id="7"/>"#;
    const TEXT: &str = "<w:r><w:t>X</w:t></w:r>";

    fn package(body: &str) -> Vec<Part> {
        vec![(
            "word/document.xml".into(),
            format!(r#"<w:document xmlns:w="{W}" xmlns:w14="{W14}"><w:body>{body}</w:body></w:document>"#)
                .into_bytes(),
        )]
    }

    fn allowed(before: &str, after: &str) {
        assert_only_parts_changed(&package(before), &package(after), &["word/document.xml"]);
    }

    #[test]
    fn split_inside_range() {
        let one = format!("<w:p>{START}{TEXT}{TEXT}{END}</w:p>");
        let two = format!("<w:p>{START}{TEXT}</w:p><w:p>{TEXT}{END}</w:p>");
        allowed(&one, &two);
        allowed(&two, &one);
    }

    #[test]
    fn edit_before_spanning_range() {
        allowed(
            &format!("<w:p>{START}{TEXT}</w:p><w:p>{TEXT}{END}</w:p>"),
            &format!("<w:p>{TEXT}{START}{TEXT}</w:p><w:p>{TEXT}{END}</w:p>"),
        );
    }

    #[test]
    fn edit_after_spanning_range() {
        allowed(
            &format!("<w:p>{START}{TEXT}</w:p><w:p>{TEXT}{END}</w:p>"),
            &format!("<w:p>{START}{TEXT}</w:p><w:p>{TEXT}{END}{TEXT}</w:p>"),
        );
    }

    #[test]
    fn edit_outside_table_range() {
        let table = |prefix: &str| {
            format!(
                "<w:tbl><w:tr><w:tc><w:p>{prefix}{START}{TEXT}</w:p></w:tc>\
                 <w:tc><w:p>{TEXT}{END}</w:p></w:tc></w:tr></w:tbl>"
            )
        };
        allowed(&table(""), &table(TEXT));
    }

    #[test]
    fn insert_on_both_sides_without_para_id() {
        let marked = format!("<w:p>{START}{TEXT}{END}</w:p>");
        allowed(&marked, &format!("<w:p/>{marked}<w:p/>"));
    }

    #[test]
    fn replacement_across_marker() {
        allowed(
            &format!(
                "<w:p><w:r><w:t>Before</w:t></w:r>{START}<w:r><w:t>After</w:t></w:r>{END}</w:p>"
            ),
            &format!("<w:p>{START}<w:r><w:t>Something else</w:t></w:r>{END}</w:p>"),
        );
    }

    #[test]
    fn insert_unrelated_footnote() {
        let notes = |prefix: &str| {
            vec![(
                "word/footnotes.xml".into(),
                format!(
                    r#"<w:footnotes xmlns:w="{W}">{prefix}<w:footnote w:id="2"><w:p>{START}{TEXT}{END}</w:p></w:footnote></w:footnotes>"#
                )
                .into_bytes(),
            )]
        };
        let after = notes(r#"<w:footnote w:id="1"><w:p/></w:footnote>"#);
        assert_only_parts_changed(&notes(""), &after, &["word/footnotes.xml"]);
    }

    fn identical(parts: &[Part]) {
        assert!(roundtrip_findings(parts, parts).unwrap().is_empty());
        assert_only_parts_changed(parts, parts, &[]);
    }

    #[test]
    fn alternate_content_uses_choice() {
        let alternate = |fallback: &str| {
            format!(
                r#"<mc:AlternateContent xmlns:mc="{}"><mc:Choice Requires="w14">{START}{END}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#,
                crate::registry::MC_NAMESPACE
            )
        };
        let both = alternate(&format!("{START}{END}"));
        identical(&package(&both));
        allowed(&both, &alternate(""));
    }

    #[test]
    fn ignore_custom_xml() {
        let part = |body: &str| {
            vec![(
                "customXml/item1.xml".into(),
                format!(r#"<data xmlns:w="{W}">{body}</data>"#).into_bytes(),
            )]
        };
        identical(&part(START));
        assert_only_parts_changed(&part(""), &part(START), &["customXml/item1.xml"]);
    }

    #[test]
    fn existing_defects_are_silent() {
        for body in [START, END, &format!("{START}{END}{START}{END}")] {
            identical(&package(body));
            allowed(body, &format!("{body}<w:p/>"));
        }
        identical(&package("<w:permStart"));
        allowed(START, &START.replace("everyone", "editors"));
        allowed(START, &format!("{START}{END}"));
        allowed(END, "<w:p/>");
        let pair = format!("{START}{END}");
        allowed(&format!("{pair}{pair}"), &pair);
        let other = pair.replace('7', "8");
        let before = package(&format!("{START}{other}"));
        assert!(!findings(&before, &package(&pair)).unwrap().is_empty());
    }

    #[test]
    fn identical_duplicate_parts() {
        identical(&[
            ("customXml/item1.xml".into(), b"<a/>".to_vec()),
            ("customXml/item1.xml".into(), b"<b/>".to_vec()),
        ]);
        let original = package(&format!("{START}{END}"));
        let mut duplicate = original.clone();
        duplicate.extend(package("<w:p/>"));
        identical(&duplicate);
        assert!(findings(&duplicate, &original).unwrap().is_empty());
    }

    #[test]
    fn edit_both_ends_of_100_000_ranges() {
        use std::fmt::Write as _;
        use std::time::{Duration, Instant};

        let mut ranges = String::new();
        for id in 0..100_000 {
            write!(
                ranges,
                r#"<w:permStart w:id="{id}"/>{TEXT}<w:permEnd w:id="{id}"/>"#
            )
            .unwrap();
        }
        let before = package(&format!("<w:p>{ranges}</w:p>"));
        let after = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{ranges}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let started = Instant::now();
        assert!(findings(&before, &after).unwrap().is_empty());
        assert!(started.elapsed() < Duration::from_secs(10));
    }

    #[test]
    fn permission_boundaries_survive_a_text_edit_across_paragraphs() {
        let before = package(&format!("<w:p>{START}</w:p><w:p>{END}</w:p>"));
        let after = package(&format!(
            r#"<w:p><d:permStart xmlns:d="{W}" d:edGrp="everyone" d:id="7"/><w:r><w:t>More</w:t></w:r></w:p><w:p>{END}</w:p>"#
        ));
        assert!(
            compare_packages(&before, &after)
                .unwrap()
                .permission_findings
                .is_empty()
        );
    }

    #[test]
    fn unrelated_paragraph_insertion_and_edits_around_or_inside_range_pass() {
        let before = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let inner_edit = package(&format!(
            "<w:p><w:r><w:t>Intro</w:t></w:r></w:p><w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>XY</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let before_edit = package(&format!(
            "<w:p><w:r><w:t>AA</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>B</w:t></w:r></w:p>"
        ));
        let after_edit = package(&format!(
            "<w:p><w:r><w:t>A</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>BB</w:t></w:r></w:p>"
        ));
        assert_only_parts_changed(&before, &inner_edit, &["word/document.xml"]);
        assert_only_parts_changed(&before, &before_edit, &["word/document.xml"]);
        assert_only_parts_changed(&before, &after_edit, &["word/document.xml"]);
    }

    #[test]
    fn whole_paragraph_edits_allow_missing_or_new_paragraph_ids() {
        let before = package(&format!(
            "<w:p>{START}<w:r><w:t>Alpha</w:t></w:r>{END}</w:p>"
        ));
        for attr in ["", r#" w14:paraId="00000001""#] {
            let after = package(&format!(
                "<w:p{attr}>{START}<w:r><w:t>Beta</w:t></w:r>{END}</w:p>"
            ));
            assert_only_parts_changed(&before, &after, &["word/document.xml"]);
        }
    }

    #[test]
    fn identical_paragraphs_without_ids_allow_insertions_and_deletions() {
        let text = "<w:r><w:t>Alpha</w:t></w:r>";
        let plain = format!("<w:p>{text}</w:p>");
        let marked = format!("<w:p>{START}{text}{END}</w:p>");
        let before = package(&format!("{marked}{plain}"));
        let moved = package(&format!("{plain}{marked}"));
        assert_only_parts_changed(&before, &moved, &["word/document.xml"]);
        let inserted = package(&format!("{plain}{marked}{plain}"));
        assert_only_parts_changed(&before, &inserted, &["word/document.xml"]);
    }

    #[test]
    fn many_ranges_share_an_unchanged_suffix_after_an_edit() {
        let ranges = (0..1000)
            .map(|id| {
                format!(
                    r#"<w:permStart w:id="{id}"/><w:r><w:t>X</w:t></w:r><w:permEnd w:id="{id}"/>"#
                )
            })
            .collect::<String>();
        let tail = "z".repeat(1 << 20);
        let document = |prefix: &str| {
            package(&format!(
                "<w:p><w:r><w:t>{prefix}</w:t></w:r>{ranges}<w:r><w:t>{tail}</w:t></w:r></w:p>"
            ))
        };
        assert!(
            findings(&document("A"), &document("BB"))
                .unwrap()
                .is_empty()
        );
    }

    #[test]
    fn repeated_text_around_a_range_can_change() {
        let marked = |left: &str, right: &str| {
            package(&format!(
                r#"<w:p w14:paraId="00000001"><w:r><w:t>{left}</w:t></w:r>{START}<w:r><w:t>X</w:t></w:r>{END}<w:r><w:t>{right}</w:t></w:r></w:p>"#
            ))
        };
        let before = marked("A", "BXC");
        let moved = marked("AAXB", "C");
        assert_only_parts_changed(&before, &moved, &["word/document.xml"]);
        assert_only_parts_changed(&moved, &before, &["word/document.xml"]);
        assert_only_parts_changed(&before, &marked("AA", "BXCC"), &["word/document.xml"]);
    }

    #[test]
    fn unsupported_xml_containing_perm_does_not_abort_reports() {
        let unchanged = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data>permissions</data>".to_vec(),
        )];
        assert!(
            roundtrip_findings(&unchanged, &unchanged)
                .unwrap()
                .is_empty()
        );

        let changed_before = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data><permStart/></data>".to_vec(),
        )];
        let changed_after = vec![(
            "customXml/item1.xml".into(),
            b"<!DOCTYPE data><data><permStart/><permEnd/></data>".to_vec(),
        )];
        let report = roundtrip_findings(&changed_before, &changed_after).unwrap();
        assert!(report.iter().any(|v| v.contains("unparseable")));
    }

    #[test]
    fn permission_findings_include_lost_pairs_changed_ids_owners_and_order() {
        let pair = format!("{START}{END}");
        let other = pair.replace('7', "8");
        let before = package(&format!("<w:p>{pair}{other}</w:p>"));
        for changed in [
            pair.clone(),
            format!("{other}{pair}"),
            format!("{}{other}", pair.replace('7', "9")),
            format!("{}{other}", pair.replace("everyone", "editors")),
            format!("{pair}{}", START.replace('7', "8")),
        ] {
            let after = package(&format!("<w:p>{changed}</w:p>"));
            assert!(
                !compare_packages(&before, &after)
                    .unwrap()
                    .permission_findings
                    .is_empty()
            );
            assert!(
                roundtrip_findings(&before, &after)
                    .unwrap()
                    .iter()
                    .any(|v| v.contains("permission boundaries"))
            );
        }
    }

    #[test]
    fn permission_pairs_may_overlap_but_must_remain_complete() {
        let crossed = format!(
            "{START}{}{END}{}",
            START.replace('7', "8"),
            END.replace('7', "8")
        );
        allowed(&crossed, &format!("<w:p>{crossed}</w:p>"));
        let before = package(&format!("{START}{END}"));
        for malformed in [
            END.to_owned(),
            START.to_owned(),
            format!("{END}{START}"),
            format!("{START}{START}{END}{END}"),
            format!("{START}{}", END.replace('7', "8")),
            "<w:permStart/><w:permEnd/>".to_owned(),
            r#"<w:permStart id="7"/><w:permEnd id="7"/>"#.to_owned(),
        ] {
            let after = package(&malformed);
            identical(&after);
            assert!(!findings(&before, &after).unwrap().is_empty());
        }
    }
}
