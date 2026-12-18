//! Part-by-part package comparison: which parts a save left alone, changed, added or
//! removed, a readable diff of each changed XML part, and the element-census losses.

use std::collections::BTreeMap;
use std::fmt::Write as _;

use ooxml_diff::{DiffKind, DiffLimits, LimitFallback, diff_tokens};

use crate::census::{Loss, element_census, losses};
use crate::error::FidelityError;
use crate::{Part, is_xml_part};

const DIFF_LIMITS: DiffLimits = DiffLimits::new(100_000, 4_000_000, LimitFallback::ReplaceMiddle);
const CONTEXT_LINES: usize = 2;
const MAX_DIFF_LINES: usize = 120;
const MAX_PREVIEW_TOKENS: usize = 200_000;
const MAX_PREVIEW_BYTES: usize = 4 * 1024 * 1024;
const MAX_INDENT_DEPTH: usize = 32;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum PartStatus {
    Identical,
    Changed,
    Added,
    Removed,
}

impl PartStatus {
    fn label(self) -> &'static str {
        match self {
            Self::Identical => "identical",
            Self::Changed => "changed",
            Self::Added => "added",
            Self::Removed => "removed",
        }
    }
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct PartComparison {
    pub name: String,
    pub status: PartStatus,
    /// A line diff of a changed or added or removed part; `None` when identical.
    pub diff: Option<String>,
}

#[derive(Clone, Debug, PartialEq, Eq)]
pub struct PackageComparison {
    /// Every part of either package, by name.
    pub parts: Vec<PartComparison>,
    /// Element names whose count fell across the parts that changed or went away.
    pub losses: Vec<Loss>,
    pub permission_findings: Vec<String>,
}

impl PackageComparison {
    pub fn status(&self, name: &str) -> Option<PartStatus> {
        self.parts
            .iter()
            .find(|part| part.name == name)
            .map(|part| part.status)
    }

    pub fn names(&self, status: PartStatus) -> Vec<&str> {
        self.parts
            .iter()
            .filter(|part| part.status == status)
            .map(|part| part.name.as_str())
            .collect()
    }

    /// Every part identical.
    pub fn is_identical(&self) -> bool {
        self.parts
            .iter()
            .all(|part| part.status == PartStatus::Identical)
    }

    /// Names of the parts that are not identical.
    pub fn touched(&self) -> Vec<&str> {
        self.parts
            .iter()
            .filter(|part| part.status != PartStatus::Identical)
            .map(|part| part.name.as_str())
            .collect()
    }

    /// A readable report: one line per part, then each diff, then the census losses.
    pub fn report(&self) -> String {
        let mut out = String::new();
        for part in &self.parts {
            let _ = writeln!(out, "{:<10} {}", part.status.label(), part.name);
        }
        for part in &self.parts {
            if let Some(diff) = &part.diff {
                let _ = writeln!(out, "\n--- {} ({})\n{diff}", part.name, part.status.label());
            }
        }
        if self.losses.is_empty() {
            out.push_str("\nelement census: no losses\n");
        } else {
            out.push_str("\nelement census losses:\n");
            for loss in &self.losses {
                let _ = writeln!(
                    out,
                    "  {{{}}}{}: {} -> {}",
                    loss.namespace, loss.local, loss.before, loss.after
                );
            }
        }
        for finding in &self.permission_findings {
            let _ = writeln!(out, "{finding}");
        }
        out
    }
}

/// Compares two packages' parts by name and bytes.
pub fn compare_packages(
    before: &[Part],
    after: &[Part],
) -> Result<PackageComparison, FidelityError> {
    let permission_findings = crate::permissions::findings(before, after)?;
    let before: BTreeMap<&str, &[u8]> = before
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let after: BTreeMap<&str, &[u8]> = after
        .iter()
        .map(|(name, bytes)| (name.as_str(), bytes.as_slice()))
        .collect();
    let mut parts = Vec::new();
    let mut lost = Vec::new();
    let mut gained = Vec::new();
    for name in before
        .keys()
        .chain(after.keys())
        .copied()
        .collect::<std::collections::BTreeSet<_>>()
    {
        let (status, old, new) = match (before.get(name), after.get(name)) {
            (Some(old), Some(new)) if old == new => (PartStatus::Identical, Some(*old), Some(*new)),
            (Some(old), Some(new)) => (PartStatus::Changed, Some(*old), Some(*new)),
            (Some(old), None) => (PartStatus::Removed, Some(*old), None),
            (None, Some(new)) => (PartStatus::Added, None, Some(*new)),
            (None, None) => continue,
        };
        if status != PartStatus::Identical {
            if let Some(old) = old {
                lost.push((name.to_owned(), old.to_vec()));
            }
            if let Some(new) = new {
                gained.push((name.to_owned(), new.to_vec()));
            }
        }
        parts.push(PartComparison {
            name: name.to_owned(),
            status,
            diff: None,
        });
    }
    let losses = losses(&element_census(&lost)?, &element_census(&gained)?);
    for part in &mut parts {
        if part.status != PartStatus::Identical {
            let empty: &[u8] = &[];
            part.diff = Some(part_diff(
                &part.name,
                before.get(part.name.as_str()).copied().unwrap_or(empty),
                after.get(part.name.as_str()).copied().unwrap_or(empty),
            ));
        }
    }
    Ok(PackageComparison {
        parts,
        losses,
        permission_findings,
    })
}

/// Panics with the full report unless exactly the parts in `changed` differ, each changed,
/// added or removed, and every other part is identical.
#[track_caller]
pub fn assert_only_parts_changed(before: &[Part], after: &[Part], changed: &[&str]) {
    let comparison = compare_packages(before, after).expect("the packages must parse");
    let mut expected: Vec<&str> = changed.to_vec();
    expected.sort_unstable();
    expected.dedup();
    let mut touched = comparison.touched();
    touched.sort_unstable();
    assert!(
        touched == expected && comparison.permission_findings.is_empty(),
        "expected exactly {expected:?} to differ, but {touched:?} did\n\n{}",
        comparison.report()
    );
}

/// Panics with the full report unless every part is identical.
#[track_caller]
pub fn assert_packages_identical(before: &[Part], after: &[Part]) {
    assert_only_parts_changed(before, after, &[]);
}

fn part_diff(name: &str, old: &[u8], new: &[u8]) -> String {
    let (Ok(old_text), Ok(new_text), true) = (
        std::str::from_utf8(old),
        std::str::from_utf8(new),
        is_xml_part(name),
    ) else {
        return format!("binary part: {} -> {} bytes", old.len(), new.len());
    };
    let (Some(old_lines), Some(new_lines)) = (pretty_lines(old_text), pretty_lines(new_text))
    else {
        return format!(
            "preview truncated: {} -> {} bytes exceed the preview limits",
            old.len(),
            new.len()
        );
    };
    let Ok(diff) = diff_tokens(&old_lines, &new_lines, DIFF_LIMITS) else {
        return format!(
            "diff over budget: {} -> {} lines",
            old_lines.len(),
            new_lines.len()
        );
    };
    let mut rendered = Vec::new();
    let last = diff.hunks.len().saturating_sub(1);
    for (index, hunk) in diff.hunks.iter().enumerate() {
        match hunk.kind {
            DiffKind::Equal => {
                let lines = &old_lines[hunk.old.clone()];
                let head = if index == 0 {
                    0
                } else {
                    CONTEXT_LINES.min(lines.len())
                };
                let tail = if index == last {
                    0
                } else {
                    CONTEXT_LINES.min(lines.len() - head)
                };
                rendered.extend(lines[..head].iter().map(|line| format!("  {line}")));
                if head + tail < lines.len() {
                    rendered.push("  ...".to_owned());
                }
                rendered.extend(
                    lines[lines.len() - tail..]
                        .iter()
                        .map(|line| format!("  {line}")),
                );
            }
            DiffKind::Delete => rendered.extend(
                old_lines[hunk.old.clone()]
                    .iter()
                    .map(|line| format!("- {line}")),
            ),
            DiffKind::Insert => rendered.extend(
                new_lines[hunk.new.clone()]
                    .iter()
                    .map(|line| format!("+ {line}")),
            ),
        }
    }
    if rendered.iter().all(|line| line.starts_with("  ")) {
        return "no line differences (whitespace between tags)".to_owned();
    }
    if rendered.len() > MAX_DIFF_LINES {
        let more = rendered.len() - MAX_DIFF_LINES;
        rendered.truncate(MAX_DIFF_LINES);
        rendered.push(format!("... {more} more lines"));
    }
    rendered.join("\n")
}

enum Token<'a> {
    Open(&'a str),
    Close(&'a str),
    Standalone(&'a str),
    Text(&'a str),
}

fn tokens(xml: &str) -> Option<Vec<Token<'_>>> {
    let bytes = xml.as_bytes();
    let mut out = Vec::new();
    let mut at = 0;
    while at < bytes.len() {
        if out.len() >= MAX_PREVIEW_TOKENS {
            return None;
        }
        if bytes[at] != b'<' {
            let end = xml[at..].find('<').map_or(xml.len(), |offset| at + offset);
            out.push(Token::Text(&xml[at..end]));
            at = end;
            continue;
        }
        let end = tag_end(xml, at);
        let tag = &xml[at..end];
        out.push(if tag.starts_with("</") {
            Token::Close(tag)
        } else if tag.starts_with("<?") || tag.starts_with("<!") || tag.ends_with("/>") {
            Token::Standalone(tag)
        } else {
            Token::Open(tag)
        });
        at = end;
    }
    Some(out)
}

fn tag_end(xml: &str, start: usize) -> usize {
    let rest = &xml[start..];
    for (opener, closer) in [("<!--", "-->"), ("<![CDATA[", "]]>"), ("<?", "?>")] {
        if rest.starts_with(opener) {
            return rest
                .find(closer)
                .map_or(xml.len(), |offset| start + offset + closer.len());
        }
    }
    let mut quote = None;
    for (offset, byte) in rest.bytes().enumerate() {
        match (quote, byte) {
            (Some(open), byte) if byte == open => quote = None,
            (None, b'"' | b'\'') => quote = Some(byte),
            (None, b'>') => return start + offset + 1,
            _ => {}
        }
    }
    xml.len()
}

/// One line per tag, indented by depth, with an element's lone text kept on its tag's line;
/// `None` once the tokens, the indentation depth or the formatted bytes pass their limits.
fn pretty_lines(xml: &str) -> Option<Vec<String>> {
    let tokens = tokens(xml)?;
    let mut lines = Vec::new();
    let mut bytes = 0usize;
    let mut depth = 0usize;
    let mut index = 0;
    let mut push = |depth: usize, text: String| {
        bytes = bytes.saturating_add(text.len() + depth.min(MAX_INDENT_DEPTH) * 2);
        lines.push(format!(
            "{}{text}",
            "  ".repeat(depth.min(MAX_INDENT_DEPTH))
        ));
        (bytes <= MAX_PREVIEW_BYTES).then_some(())
    };
    while index < tokens.len() {
        match &tokens[index] {
            Token::Open(tag) => {
                if let (Some(Token::Text(text)), Some(Token::Close(close))) =
                    (tokens.get(index + 1), tokens.get(index + 2))
                {
                    push(depth, format!("{tag}{text}{close}"))?;
                    index += 3;
                    continue;
                }
                push(depth, (*tag).to_owned())?;
                depth += 1;
            }
            Token::Close(tag) => {
                depth = depth.saturating_sub(1);
                push(depth, (*tag).to_owned())?;
            }
            Token::Standalone(tag) => push(depth, (*tag).to_owned())?,
            Token::Text(text) => {
                if !(text.trim().is_empty() && text.contains('\n')) {
                    push(depth, (*text).to_owned())?;
                }
            }
        }
        index += 1;
    }
    Some(lines)
}

#[cfg(test)]
mod tests {
    use super::*;

    fn package(document: &str) -> Vec<Part> {
        vec![
            ("word/document.xml".to_owned(), document.as_bytes().to_vec()),
            ("word/media/image1.png".to_owned(), vec![0x89, 0x50]),
            ("word/styles.xml".to_owned(), b"<s/>".to_vec()),
        ]
    }

    #[test]
    fn identical_packages_report_every_part_identical() {
        let comparison = compare_packages(&package("<d/>"), &package("<d/>")).unwrap();
        assert!(comparison.is_identical());
        assert!(comparison.losses.is_empty());
        assert_eq!(comparison.names(PartStatus::Identical).len(), 3);
    }

    #[test]
    fn a_changed_part_carries_a_line_diff() {
        let before = package(r#"<d><p>one</p><p>two</p></d>"#);
        let after = package(r#"<d><p>one</p><p>2</p></d>"#);
        let comparison = compare_packages(&before, &after).unwrap();
        assert_eq!(comparison.touched(), vec!["word/document.xml"]);
        let diff = comparison.parts[0].diff.as_deref().unwrap();
        assert!(diff.contains("-   <p>two</p>"), "{diff}");
        assert!(diff.contains("+   <p>2</p>"), "{diff}");
        assert!(diff.contains("    <p>one</p>"), "{diff}");
    }

    #[test]
    fn added_and_removed_parts_are_listed() {
        let before = package("<d/>");
        let mut after = package("<d/>");
        after.remove(2);
        after.push(("word/footer1.xml".to_owned(), b"<f/>".to_vec()));
        let comparison = compare_packages(&before, &after).unwrap();
        assert_eq!(
            comparison.names(PartStatus::Added),
            vec!["word/footer1.xml"]
        );
        assert_eq!(
            comparison.names(PartStatus::Removed),
            vec!["word/styles.xml"]
        );
        assert_eq!(comparison.losses.len(), 1);
        assert_eq!(comparison.losses[0].local, "s");
    }

    #[test]
    fn a_binary_part_is_summarised() {
        let before = package("<d/>");
        let mut after = package("<d/>");
        after[1].1 = vec![1, 2, 3];
        let comparison = compare_packages(&before, &after).unwrap();
        assert_eq!(
            comparison.parts[1].diff.as_deref(),
            Some("binary part: 2 -> 3 bytes")
        );
    }

    #[test]
    fn element_losses_are_listed() {
        let comparison = compare_packages(
            &package(r#"<d xmlns:w="ns"><w:p/><w:p/></d>"#),
            &package(r#"<d xmlns:w="ns"><w:p/></d>"#),
        )
        .unwrap();
        assert_eq!(comparison.losses.len(), 1);
        assert_eq!(comparison.losses[0].local, "p");
        assert!(comparison.report().contains("{ns}p: 2 -> 1"));
    }

    #[test]
    fn the_assertion_accepts_exactly_the_named_parts() {
        assert_only_parts_changed(
            &package("<d>a</d>"),
            &package("<d>b</d>"),
            &["word/document.xml"],
        );
        assert_packages_identical(&package("<d/>"), &package("<d/>"));
    }

    #[test]
    #[should_panic(expected = "expected exactly [] to differ")]
    fn the_assertion_names_an_unexpected_change() {
        assert_only_parts_changed(&package("<d>a</d>"), &package("<d>b</d>"), &[]);
    }

    #[test]
    #[should_panic(expected = "expected exactly [\"word/document.xml\"]")]
    fn the_assertion_rejects_a_named_part_that_did_not_change() {
        assert_only_parts_changed(&package("<d/>"), &package("<d/>"), &["word/document.xml"]);
    }

    fn nested(depth: usize, text: &str) -> Vec<u8> {
        format!("{}{text}{}", "<a>".repeat(depth), "</a>".repeat(depth)).into_bytes()
    }

    #[test]
    fn a_deeply_nested_part_gets_a_bounded_preview() {
        let before = nested(50_000, "one");
        let after = nested(50_000, "two");
        let started = std::time::Instant::now();
        let diff = part_diff("word/document.xml", &before, &after);
        assert!(diff.len() < 16 * 1024, "{} bytes", diff.len());
        assert!(started.elapsed() < std::time::Duration::from_secs(5));
    }

    #[test]
    fn a_part_over_the_token_limit_gets_a_bounded_summary() {
        let before = format!("<d>{}</d>", "<p/>".repeat(MAX_PREVIEW_TOKENS));
        let after = format!("<d>{}</d>", "<q/>".repeat(MAX_PREVIEW_TOKENS));
        let diff = part_diff("word/document.xml", before.as_bytes(), after.as_bytes());
        assert!(diff.len() < 4096, "{} bytes", diff.len());
        assert!(diff.contains("preview truncated"), "{diff}");
    }

    #[test]
    fn a_part_over_the_byte_limit_gets_a_bounded_summary() {
        let before = format!("<d>{}</d>", "x".repeat(MAX_PREVIEW_BYTES + 1));
        let diff = part_diff("word/document.xml", before.as_bytes(), b"<d/>");
        assert!(diff.len() < 4096, "{} bytes", diff.len());
        assert!(diff.contains("preview truncated"), "{diff}");
    }

    #[test]
    fn a_depth_beyond_the_census_limit_is_refused_without_a_preview() {
        let before = vec![("word/document.xml".to_owned(), nested(50_000, "one"))];
        let after = vec![("word/document.xml".to_owned(), nested(50_000, "two"))];
        assert!(compare_packages(&before, &after).is_err());
    }

    #[test]
    fn pretty_lines_keep_attribute_text_and_whitespace_text() {
        let lines = pretty_lines(r#"<?xml version="1.0"?><a b="x>y"><t> </t><c/></a>"#).unwrap();
        assert_eq!(
            lines,
            vec![
                r#"<?xml version="1.0"?>"#,
                r#"<a b="x>y">"#,
                "  <t> </t>",
                "  <c/>",
                "</a>"
            ]
        );
    }
}

#[test]
#[should_panic(expected = "permission boundaries changed")]
fn permission_loss_in_an_expected_part_is_not_an_allowed_edit() {
    let source = format!(
        r#"<w:p xmlns:w="{}"><w:permStart w:id="7"/><w:permEnd w:id="7"/></w:p>"#,
        crate::wml::W
    );
    let name = "word/document.xml";
    assert_only_parts_changed(
        &[(name.into(), source.into_bytes())],
        &[(name.into(), b"<p/>".to_vec())],
        &[name],
    );
}
