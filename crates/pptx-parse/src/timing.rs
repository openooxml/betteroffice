//! Takes shapes out of a slide's `p:timing` the way PowerPoint does.

use std::collections::HashSet;

use crate::xml::{XmlElement, XmlNode, alternate_content_branch_index};

/// The ids of the drawings in `tree`, in the branches the parser reads.
pub(crate) fn drawing_ids(tree: &XmlElement) -> HashSet<String> {
    fn collect(element: &XmlElement, ids: &mut HashSet<String>) {
        if element.local_name() == "cNvPr" {
            ids.extend(element.attribute("id").map(str::to_owned));
        }
        if element.local_name() == "AlternateContent" {
            if let Some(XmlNode::Element(branch)) =
                alternate_content_branch_index(element).map(|index| &element.children[index])
            {
                collect(branch, ids);
            }
            return;
        }
        for child in element.child_elements() {
            collect(child, ids);
        }
    }
    let mut ids = HashSet::new();
    collect(tree, &mut ids);
    ids
}

/// Removes the effects on `shapes`. Effects that followed one of them join what plays
/// before it; effects a click on one of them started move to the main sequence.
pub(crate) fn remove_animations(root: &mut XmlElement, shapes: &HashSet<String>) {
    if !shapes.is_empty() {
        let targets = Targets { shapes };
        retain_elements(root, |element| targets.keep_timing(element));
    }
}

struct Targets<'a> {
    shapes: &'a HashSet<String>,
}

/// Effects that start at the same time, how long they take, and how long the first of a
/// group waits.
struct Step {
    element: XmlElement,
    length: u64,
    wait: u64,
}

fn retain_elements(parent: &mut XmlElement, mut keep: impl FnMut(&mut XmlElement) -> bool) {
    parent.children.retain_mut(|node| match node {
        XmlNode::Element(element) => keep(element),
        XmlNode::Text(_) => true,
    });
}

fn is_empty(element: &XmlElement) -> bool {
    element.child_elements().next().is_none()
}

fn time_node(element: &XmlElement) -> Option<&XmlElement> {
    element
        .child("cTn")
        .or_else(|| element.child("cMediaNode")?.child("cTn"))
        .or_else(|| element.child("cBhvr")?.child("cTn"))
}

fn node_type(element: &XmlElement) -> Option<&str> {
    time_node(element)?.attribute("nodeType")
}

fn nodes(element: &XmlElement) -> Option<&XmlElement> {
    element.child("cTn")?.child("childTnLst")
}

fn nodes_mut(element: &mut XmlElement) -> Option<&mut XmlElement> {
    element.child_mut("cTn")?.child_mut("childTnLst")
}

fn children(element: &XmlElement) -> impl Iterator<Item = &XmlElement> {
    nodes(element)
        .into_iter()
        .flat_map(XmlElement::child_elements)
}

fn carry_namespaces(element: &XmlElement, child: &mut XmlElement) {
    let parents = nodes(element)
        .into_iter()
        .chain(element.child("cTn"))
        .chain([element]);
    for (name, value) in parents.flat_map(|parent| &parent.attributes) {
        if name == "xmlns" || name.starts_with("xmlns:") {
            child
                .attributes
                .entry(name.clone())
                .or_insert_with(|| value.clone());
        }
    }
}

fn delay(element: &XmlElement) -> Option<u64> {
    let start = time_node(element)?.child("stCondLst")?.child("cond")?;
    start.attribute("delay")?.parse().ok()
}

fn set_delay(element: &mut XmlElement, delay: &str) {
    if let Some(start) = element
        .child_mut("cTn")
        .and_then(|node| node.child_mut("stCondLst"))
        .and_then(|conditions| conditions.child_mut("cond"))
        && start.attribute("delay") != Some(delay)
    {
        start.set_attribute("delay", delay);
    }
}

fn starts_on_click(group: &XmlElement) -> bool {
    children(group)
        .flat_map(children)
        .any(|effect| node_type(effect) == Some("clickEffect"))
}

fn starts_with_previous(step: &XmlElement) -> bool {
    children(step).next().and_then(node_type) == Some("withEffect")
}

/// Whether `sequence` holds clicks, steps and effects as PowerPoint nests them.
fn is_regular(sequence: &XmlElement) -> bool {
    let par = |element: &XmlElement| element.local_name() == "par" && nodes(element).is_some();
    sequence.local_name() == "seq"
        && nodes(sequence).is_some()
        && children(sequence).all(|group| {
            par(group)
                && children(group).all(|step| {
                    par(step)
                        && delay(step).is_some()
                        && children(step).all(|effect| effect.local_name() == "par")
                })
        })
}

/// When `effect` ends, counted from the start of its step.
fn effect_end(effect: &XmlElement) -> u64 {
    let Some(node) = time_node(effect) else {
        return 0;
    };
    let number = |name: &str| node.attribute(name)?.parse::<u64>().ok();
    let inner = node.child("childTnLst").into_iter();
    let once = number("dur").unwrap_or_else(|| {
        let ends = inner.flat_map(XmlElement::child_elements).map(effect_end);
        ends.max().unwrap_or(0)
    });
    let reversed = matches!(node.attribute("autoRev"), Some("1" | "true"));
    once.saturating_mul(number("repeatCount").unwrap_or(1000))
        .saturating_div(1000)
        .saturating_mul(if reversed { 2 } else { 1 })
        .saturating_add(delay(effect).unwrap_or(0))
}

fn step_length(step: &XmlElement) -> u64 {
    children(step).map(effect_end).max().unwrap_or(0)
}

fn take_steps(group: &mut XmlElement) -> Vec<Step> {
    let Some(list) = nodes_mut(group) else {
        return Vec::new();
    };
    let steps: Vec<XmlElement> = std::mem::take(&mut list.children)
        .into_iter()
        .filter_map(|node| match node {
            XmlNode::Element(step) => Some(step),
            XmlNode::Text(_) => None,
        })
        .collect();
    let starts: Vec<Option<u64>> = steps.iter().map(delay).collect();
    steps
        .into_iter()
        .enumerate()
        .map(|(index, element)| {
            let next = starts.get(index + 1).copied().flatten();
            let until_next = next.zip(starts[index]).and_then(|(b, a)| b.checked_sub(a));
            let length = until_next.unwrap_or_else(|| step_length(&element));
            let wait = starts[0].filter(|_| index == 0).unwrap_or(0);
            Step {
                element,
                length,
                wait,
            }
        })
        .collect()
}

fn join_step(steps: &mut Vec<Step>, mut step: Step) {
    if starts_with_previous(&step.element)
        && let Some(last) = steps.last_mut()
        && let Some(list) = nodes_mut(&mut last.element)
        && let Some(joining) = nodes_mut(&mut step.element)
    {
        for mut node in std::mem::take(&mut joining.children) {
            if let XmlNode::Element(effect) = &mut node {
                carry_namespaces(&step.element, effect);
            }
            list.children.push(node);
        }
        last.length = last.length.max(step.length);
        last.wait = 0;
        return;
    }
    steps.push(step);
}

fn put_steps(group: &mut XmlElement, steps: Vec<Step>) {
    let Some(list) = nodes_mut(group) else {
        return;
    };
    let mut start = steps.first().map_or(0, |step| step.wait);
    for mut step in steps {
        set_delay(&mut step.element, &start.to_string());
        start = start.saturating_add(step.length);
        list.children.push(XmlNode::Element(step.element));
    }
}

fn join_groups(groups: &mut XmlElement, previous: Option<(usize, Vec<Step>)>) {
    if let Some((index, joining)) = previous
        && !joining.is_empty()
        && let XmlNode::Element(group) = &mut groups.children[index]
    {
        let mut steps = take_steps(group);
        for step in joining {
            join_step(&mut steps, step);
        }
        put_steps(group, steps);
    }
}

/// Changes what starts `group`, which then no longer waits.
fn restart(group: &mut XmlElement, start: &str) {
    set_delay(group, start);
    let mut steps = take_steps(group);
    if let Some(first) = steps.first_mut() {
        first.wait = 0;
    }
    put_steps(group, steps);
}

/// An empty main sequence, named like its parent.
fn main_sequence(parent: &XmlElement, id: &str) -> XmlElement {
    let element = |local: &str| {
        XmlElement::new(match parent.name.rsplit_once(':') {
            Some((prefix, _)) => format!("{prefix}:{local}"),
            None => local.to_owned(),
        })
    };
    let turn = |list: &str, event: &str| {
        element(list).with_child(
            element("cond")
                .with_attribute("evt", event)
                .with_attribute("delay", "0")
                .with_child(element("tgtEl").with_child(element("sldTgt"))),
        )
    };
    element("seq")
        .with_attribute("concurrent", "1")
        .with_attribute("nextAc", "seek")
        .with_child(
            element("cTn")
                .with_attribute("id", id)
                .with_attribute("dur", "indefinite")
                .with_attribute("nodeType", "mainSeq")
                .with_child(element("childTnLst")),
        )
        .with_child(turn("prevCondLst", "onPrev"))
        .with_child(turn("nextCondLst", "onNext"))
}

/// Lets `group` start by itself when the main sequence `id` does.
fn start_with_slide(group: &mut XmlElement, id: &str) {
    let name = |local: &str| match group.name.rsplit_once(':') {
        Some((prefix, _)) => format!("{prefix}:{local}"),
        None => local.to_owned(),
    };
    let begin = XmlElement::new(name("cond"))
        .with_attribute("evt", "onBegin")
        .with_attribute("delay", "0")
        .with_child(XmlElement::new(name("tn")).with_attribute("val", id));
    if let Some(conditions) = group
        .child_mut("cTn")
        .and_then(|node| node.child_mut("stCondLst"))
    {
        conditions.children.push(XmlNode::Element(begin));
    }
}

impl Targets<'_> {
    fn lists(&self, element: &XmlElement) -> bool {
        element
            .attribute("spid")
            .is_some_and(|id| self.shapes.contains(id))
    }

    fn mentions(&self, element: &XmlElement) -> bool {
        self.lists(element) || element.child_elements().any(|child| self.mentions(child))
    }

    /// Whether `element` acts on a listed shape.
    fn acts(&self, element: &XmlElement) -> bool {
        match element.local_name() {
            "spTgt" | "inkTgt" => self.lists(element),
            "stCondLst" | "endCondLst" | "prevCondLst" | "nextCondLst" | "endSync" => false,
            _ => element.child_elements().any(|child| self.acts(child)),
        }
    }

    /// Whether a click on a listed shape starts `element`.
    fn starts(&self, element: &XmlElement) -> bool {
        time_node(element)
            .and_then(|node| node.child("stCondLst"))
            .is_some_and(|conditions| {
                let targets = conditions.descendants_named("spTgt");
                targets.iter().any(|target| self.lists(target))
            })
    }

    fn keep_timing(&self, element: &mut XmlElement) -> bool {
        match element.local_name() {
            "timing" if !self.mentions(element) => return true,
            "timing" => {}
            "AlternateContent" => {
                let filled = |element: &XmlElement| element.child_elements().any(|b| !is_empty(b));
                let before = filled(element);
                retain_elements(element, |branch| {
                    retain_elements(branch, |child| self.keep_timing(child));
                    true
                });
                return !before || filled(element);
            }
            _ => return true,
        }
        if let Some(list) = element.child_mut("tnLst") {
            retain_elements(list, |node| {
                if node_type(node) == Some("tmRoot")
                    && let Some(sequences) = nodes_mut(node)
                {
                    self.patch_sequences(sequences);
                    return !is_empty(sequences);
                }
                self.keep_node(node)
            });
        }
        if let Some(builds) = element.child_mut("bldLst") {
            retain_elements(builds, |build| !self.lists(build));
        }
        retain_elements(element, |child| match child.local_name() {
            "tnLst" | "bldLst" => !is_empty(child),
            _ => true,
        });
        !is_empty(element)
    }

    fn patch_sequences(&self, sequences: &mut XmlElement) {
        self.release(sequences);
        retain_elements(sequences, |sequence| {
            if is_regular(sequence) {
                self.patch_sequence(sequence);
                children(sequence).next().is_some()
            } else {
                self.keep_node(sequence)
            }
        });
    }

    /// Moves what a click on a listed shape started to the end of the main sequence.
    fn release(&self, sequences: &mut XmlElement) {
        let mut released = Vec::new();
        let mut spare = None;
        retain_elements(sequences, |sequence| {
            if !self.starts(sequence) || !is_regular(sequence) {
                return true;
            }
            let id = time_node(sequence).and_then(|node| node.attribute("id"));
            spare = Some(id.unwrap_or("2").to_owned());
            if let Some(groups) = nodes_mut(sequence) {
                for mut node in std::mem::take(&mut groups.children) {
                    if let XmlNode::Element(group) = &mut node {
                        carry_namespaces(sequence, group);
                        restart(group, "indefinite");
                    }
                    released.push(node);
                }
            }
            false
        });
        let Some(spare) = spare else {
            return;
        };
        let main = |node: &XmlNode| {
            matches!(node, XmlNode::Element(sequence)
            if node_type(sequence) == Some("mainSeq") && nodes(sequence).is_some())
        };
        let index = sequences.children.iter().position(main).unwrap_or_else(|| {
            let sequence = main_sequence(sequences, &spare);
            sequences.children.insert(0, XmlNode::Element(sequence));
            0
        });
        if let XmlNode::Element(sequence) = &mut sequences.children[index]
            && let Some(groups) = nodes_mut(sequence)
        {
            groups.children.append(&mut released);
        }
    }

    fn patch_sequence(&self, sequence: &mut XmlElement) {
        let id = time_node(sequence)
            .and_then(|node| node.attribute("id"))
            .unwrap_or_default()
            .to_owned();
        let is_main = node_type(sequence) == Some("mainSeq");
        let changes = self.acts(sequence);
        let Some(groups) = nodes_mut(sequence).filter(|_| changes) else {
            return;
        };
        let mut previous: Option<(usize, Vec<Step>)> = None;
        for node in std::mem::take(&mut groups.children) {
            let XmlNode::Element(mut group) = node else {
                groups.children.push(node);
                continue;
            };
            if self.acts(&group) {
                let clicked = starts_on_click(&group);
                let mut steps = Vec::new();
                for step in take_steps(&mut group) {
                    if let Some(step) = self.patch_step(step) {
                        join_step(&mut steps, step);
                    }
                }
                if steps.is_empty() {
                    continue;
                }
                put_steps(&mut group, steps);
                if clicked && !starts_on_click(&group) {
                    if let Some((_, joining)) = &mut previous {
                        for mut step in take_steps(&mut group) {
                            carry_namespaces(&group, &mut step.element);
                            joining.push(step);
                        }
                        continue;
                    }
                    if is_main {
                        start_with_slide(&mut group, &id);
                    }
                }
            }
            join_groups(groups, previous);
            previous = Some((groups.children.len(), Vec::new()));
            groups.children.push(XmlNode::Element(group));
        }
        join_groups(groups, previous);
        if !is_main
            && let Some(XmlNode::Element(first)) = groups
                .children
                .iter_mut()
                .find(|node| matches!(node, XmlNode::Element(_)))
            && delay(first) != Some(0)
        {
            restart(first, "0");
        }
    }

    fn patch_step(&self, mut step: Step) -> Option<Step> {
        if !self.acts(&step.element) {
            return Some(step);
        }
        let known = step_length(&step.element) == step.length;
        let mut first = true;
        retain_elements(nodes_mut(&mut step.element)?, |effect| {
            let keep = self.keep_node(effect);
            if first && !keep {
                step.wait = 0;
            }
            first = false;
            keep
        });
        children(&step.element).next()?;
        if known {
            step.length = step_length(&step.element);
        }
        Some(step)
    }

    /// Drops what acts on a listed shape from timing nested another way.
    fn keep_node(&self, element: &mut XmlElement) -> bool {
        if element.local_name() == "AlternateContent" {
            retain_elements(element, |branch| {
                retain_elements(branch, |child| self.keep_node(child));
                true
            });
            return element.child_elements().any(|branch| !is_empty(branch));
        }
        if self.starts(element) {
            return false;
        }
        let effect = time_node(element).is_some_and(|node| node.attribute("presetClass").is_some());
        if effect || !matches!(element.local_name(), "par" | "seq" | "excl") {
            return !self.acts(element);
        }
        let Some(list) = nodes_mut(element).filter(|list| !is_empty(list)) else {
            return true;
        };
        retain_elements(list, |child| self.keep_node(child));
        !is_empty(list)
    }
}
