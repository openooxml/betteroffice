use docx_layout::types::{BlockId, FieldRun, Fragment, Layout, LayoutBlock, Run};
use serde_json::Value;
use std::collections::{BTreeMap, HashMap};

#[derive(Default)]
pub(crate) struct PageReferences {
    targets: HashMap<String, Option<Target>>,
    entries: HashMap<String, Entry>,
    has_bookmarks: bool,
}

pub(crate) fn in_body(story: &str) -> bool {
    let mut parts = story.split(':');
    parts.next() == Some("body") && parts.all(|part| part.starts_with("sdt"))
}

#[derive(Clone)]
struct Target {
    paragraph: String,
    offset: u32,
}

struct Entry {
    bookmark: String,
    instruction: String,
    cached: String,
}

pub(crate) type Labels = BTreeMap<String, String>;

impl Entry {
    fn new(instruction: &str, cached: String) -> Option<Self> {
        let field = docx_parse::parse_field_instruction(instruction);
        if field.field_type != "PAGEREF"
            || field.switches.iter().any(|switch| {
                !matches!(switch.switch_name.as_str(), "h" | "H") || switch.value.is_some()
            })
            || cached.is_empty()
        {
            return None;
        }
        Some(Self {
            bookmark: field.argument?,
            instruction: field.raw,
            cached,
        })
    }

    fn from_field(field: &Value) -> Option<Self> {
        if field["fldLock"] == true || field["fieldType"] != "PAGEREF" {
            return None;
        }
        let runs = field["structuredResult"]
            .get("inline")
            .or_else(|| field.get("content"))?;
        let mut cached = String::new();
        for run in runs.as_array()? {
            for item in run["content"].as_array()? {
                if item["type"] != "text" {
                    return None;
                }
                cached.push_str(item["text"].as_str()?);
            }
        }
        Self::new(field["instruction"].as_str()?, cached)
    }

    fn from_link(link: &Value) -> Option<Self> {
        let anchor = link["anchor"].as_str()?;
        let children = link
            .get("structuredChildren")
            .or_else(|| link.get("children"))?
            .as_array()?;
        if let Some(entry) = children.last().and_then(Self::from_field) {
            return (entry.bookmark == anchor).then_some(entry);
        }
        let mut parts = children
            .iter()
            .filter(|child| child["type"] == "run")
            .flat_map(|run| run["content"].as_array().into_iter().flatten())
            .rev();
        let boundary = |v: &Value, kind: &str| v["type"] == "fieldChar" && v["charType"] == kind;
        let end = parts.next()?;
        if !boundary(end, "end") {
            return None;
        }
        let mut parts = parts.peekable();
        let mut result = Vec::new();
        while let Some(part) = parts.next_if(|item| item["type"] == "text") {
            result.push(part["text"].as_str()?);
        }
        let cached = result.into_iter().rev().collect();
        if !boundary(parts.next()?, "separate") {
            return None;
        }
        let mut code = Vec::new();
        while let Some(part) = parts.next_if(|item| item["type"] == "instrText") {
            code.push(part["text"].as_str()?);
        }
        let begin = parts.next()?;
        if !boundary(begin, "begin") || begin["fldLock"] == true || parts.next()?["type"] != "tab" {
            return None;
        }
        let entry = Self::new(&code.into_iter().rev().collect::<String>(), cached)?;
        (entry.bookmark == anchor).then_some(entry)
    }

    fn from_paragraph(paragraph: &Value) -> Option<Self> {
        let mut content = paragraph["content"].as_array()?;
        if let Some(toc) = content.iter().find(|item| item["fieldType"] == "TOC") {
            if toc["fldLock"] == true {
                return None;
            }
            content = toc["structuredResult"]["inline"].as_array()?;
        }
        let mut entries = content.iter().filter_map(|item| {
            if item["type"] == "hyperlink" {
                Self::from_link(item)
            } else {
                Self::from_field(item)
            }
        });
        let entry = entries.next()?;
        entries.next().is_none().then_some(entry)
    }

    fn display(&self, runs: &mut [Run], label: &str) {
        let Some(tab) = runs.iter().rposition(|r| matches!(r, Run::Tab(_))) else {
            return;
        };
        match runs.get_mut(tab + 1) {
            Some(Run::Field(field))
                if !field.locked
                    && field.fallback.as_deref() == Some(self.cached.as_str())
                    && (field.instruction.as_deref() == Some(self.instruction.as_str())
                        || field.raw_type.as_deref() == Some("TOC")) =>
            {
                field.fallback = Some(label.to_owned());
            }
            Some(Run::Text(text))
                if text.text == self.cached
                    && text
                        .fmt
                        .hyperlink
                        .as_ref()
                        .and_then(|link| link.href.strip_prefix('#'))
                        == Some(self.bookmark.as_str()) =>
            {
                runs[tab + 1] = Run::Field(FieldRun {
                    fmt: text.fmt.clone(),
                    field_type: "OTHER".to_owned(),
                    raw_type: Some("PAGEREF".to_owned()),
                    instruction: Some(self.instruction.clone()),
                    fallback: Some(label.to_owned()),
                    locked: false,
                    nested_sequences: Vec::new(),
                    pm_start: text.pm_start,
                    pm_end: text.pm_end,
                });
            }
            _ => {}
        }
    }
}

/// The page numbers shown in contents entries, held between refreshes.
#[derive(Default)]
pub(crate) struct ShownLabels {
    pub(crate) labels: Labels,
    /// The refresh request, measurement and fonts the labels were resolved for.
    pub(crate) resolved_for: Option<(Option<u32>, u64, (u64, usize))>,
}

impl PageReferences {
    fn target(&mut self, key: &str, mark: &Value, offset: u32) {
        if let Some(name) = mark["name"].as_str().filter(|name| !name.is_empty()) {
            self.targets
                .entry(name.to_owned())
                .and_modify(|stored| *stored = None)
                .or_insert_with(|| {
                    Some(Target {
                        paragraph: key.to_owned(),
                        offset,
                    })
                });
        }
    }

    fn link_targets(&mut self, key: &str, link: &Value, mut offset: u32) {
        let children = link
            .get("structuredChildren")
            .or_else(|| link.get("children"));
        for node in children.and_then(Value::as_array).into_iter().flatten() {
            match node["type"].as_str() {
                Some("bookmarkStart") => self.target(key, node, offset),
                Some("bookmarkEnd") => {}
                Some("run") => {
                    for item in node["content"].as_array().into_iter().flatten() {
                        offset += crate::seed::run_content_width(item);
                    }
                }
                Some("simpleField" | "complexField" | "mathEquation") => offset += 1,
                _ => break,
            }
        }
    }

    pub(crate) fn record(
        &mut self,
        key: &str,
        paragraph: &Value,
        widths: impl Iterator<Item = u32>,
    ) {
        let Some(nodes) = paragraph["content"].as_array() else {
            return;
        };
        let mut offset = 0;
        for (item, width) in nodes.iter().zip(widths) {
            match item["type"].as_str() {
                Some("bookmarkStart") => self.has_bookmarks = true,
                Some("hyperlink") => self.link_targets(key, item, offset),
                _ => {}
            }
            offset += width;
        }
        if let Some(entry) = Entry::from_paragraph(paragraph) {
            self.entries.insert(key.to_owned(), entry);
        }
    }

    pub(crate) fn active(&self) -> bool {
        !self.entries.is_empty() && (self.has_bookmarks || !self.targets.is_empty())
    }

    fn current_targets(&self, doc: &crate::EditingDoc) -> HashMap<String, Option<Target>> {
        use yrs::{Any, Map, Out, ReadTxn, Transact};
        let mut targets = self.targets.clone();
        let txn = doc.doc.transact();
        let Some(stories) = txn.get_map(crate::STORIES) else {
            return targets;
        };
        for (id, value) in crate::live_stories(&stories, &txn) {
            let Out::YText(story) = value else {
                continue;
            };
            if !in_body(id) {
                continue;
            }
            for (_, mark) in crate::pilcrows(&story, &txn) {
                let Some(Out::Any(Any::Array(values))) = mark.get(&txn, "bookmarks") else {
                    continue;
                };
                for value in values.iter() {
                    let Any::Map(entry) = value else {
                        continue;
                    };
                    let Some(Any::String(name)) = entry.get("name") else {
                        continue;
                    };
                    let Some(paragraph) = crate::map_string(&mark, &txn, crate::PARA_ID) else {
                        continue;
                    };
                    let offset = entry
                        .get("offset")
                        .and_then(|n| u32::try_from(n.clone()).ok())
                        .unwrap_or_default();
                    targets
                        .entry(name.to_string())
                        .and_modify(|stored| *stored = None)
                        .or_insert(Some(Target { paragraph, offset }));
                }
            }
        }
        targets
    }

    pub(crate) fn resolve(&self, doc: &crate::EditingDoc, layout: &Layout) -> Labels {
        let targets = self.current_targets(doc);
        let mut requests = HashMap::new();
        for (key, entry) in &self.entries {
            if let Some(Some(target)) = targets.get(&entry.bookmark) {
                requests
                    .entry(target.paragraph.as_str())
                    .or_insert_with(Vec::new)
                    .push((key, target.offset, entry));
            }
        }
        let mut labels = Labels::new();
        let mut starts = HashMap::new();
        for page in &layout.pages {
            for fragment in &page.fragments {
                let Fragment::Paragraph(p) = fragment else {
                    continue;
                };
                let BlockId::Str(key) = &p.block_id else {
                    continue;
                };
                let Some(pending) = requests.get_mut(key.as_str()) else {
                    continue;
                };
                let start = *starts.entry(key).or_insert(p.pm_start.unwrap_or_default());
                pending.retain(|(source, offset, entry)| {
                    if *offset > 0
                        && p.carried_to_next == Some(true)
                        && p.pm_end
                            .is_some_and(|end| start + 1.0 + f64::from(*offset) >= end)
                    {
                        return true;
                    }
                    let label = page.page_label.clone().unwrap_or_else(|| {
                        page.section_page_number
                            .unwrap_or(u64::from(page.number))
                            .to_string()
                    });
                    if label != entry.cached {
                        labels.insert((*source).clone(), label);
                    }
                    false
                });
            }
        }
        labels
    }

    pub(crate) fn apply(&self, blocks: &mut [LayoutBlock], labels: &Labels) {
        for block in blocks {
            if let LayoutBlock::Paragraph(p) = block
                && let BlockId::Str(key) = &p.id
                && let Some(label) = labels.get(key)
                && let Some(entry) = self.entries.get(key)
            {
                entry.display(&mut p.runs, label);
            }
        }
    }
}

pub(crate) enum Step {
    Settled,
    Remeasure(Labels),
    RestoreCache,
}

#[derive(Default)]
pub(crate) struct Resolution {
    history: Vec<Labels>,
    restored: bool,
}

impl Resolution {
    /// Starts from the numbers already shown.
    pub(crate) fn showing(labels: &Labels) -> Self {
        Self {
            history: (!labels.is_empty())
                .then(|| labels.clone())
                .into_iter()
                .collect(),
            restored: false,
        }
    }

    pub(crate) fn update(&mut self, next: Labels) -> Step {
        if self.restored
            || self
                .history
                .last()
                .map_or(next.is_empty(), |current| *current == next)
        {
            return Step::Settled;
        }
        if next.is_empty() || self.history.contains(&next) || self.history.len() >= 4 {
            self.restored = true;
            return Step::RestoreCache;
        }
        self.history.push(next.clone());
        Step::Remeasure(next)
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn ambiguous_marks_and_relative_references_keep_cached_results() {
        let mut refs = PageReferences::default();
        let link = serde_json::json!({"children": [
            {"type": "run", "content":[{"type":"text","text":"A😀"}]},
            {"type":"bookmarkStart","name":"Silver"}
        ]});
        refs.link_targets("p", &link, 4);
        assert_eq!(refs.targets["Silver"].as_ref().unwrap().offset, 7);
        refs.target("q", &serde_json::json!({"name":"Silver"}), 0);
        assert!(refs.targets["Silver"].is_none());
        assert!(Entry::new(r" PAGEREF Silver \p ", "Ox".into()).is_none());
        assert!(Entry::new(r" PAGEREF Silver \* ROMAN ", "Ox".into()).is_none());
        assert!(Entry::new(r" PAGEREF Silver \h ", "Ox".into()).is_some());
    }

    #[test]
    fn repeating_number_widths_restore_the_stored_result_and_stop() {
        let labels = |n: u32| Labels::from([("entry".to_owned(), n.to_string())]);
        let mut state = Resolution::default();
        assert!(matches!(state.update(labels(9)), Step::Remeasure(_)));
        assert!(matches!(state.update(labels(10)), Step::Remeasure(_)));
        assert!(matches!(state.update(labels(9)), Step::RestoreCache));
        let mut stable = Resolution::default();
        assert!(matches!(stable.update(labels(99)), Step::Remeasure(_)));
        assert!(matches!(stable.update(labels(99)), Step::Settled));
        let mut growing = Resolution::default();
        for n in 1..=4 {
            assert!(matches!(growing.update(labels(n)), Step::Remeasure(_)));
        }
        assert!(matches!(growing.update(labels(5)), Step::RestoreCache));
    }
}
