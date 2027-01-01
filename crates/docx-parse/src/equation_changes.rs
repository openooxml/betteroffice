//! The tracked changes inside an equation, as Word writes them: in each run, and in the properties
//! of each fraction, root and other object.

use std::collections::{BTreeMap, HashMap};
use std::iter::successors;
use std::ops::Range;

use crate::paragraph::{TrackedChangeInfo, tracked_change_info};
use crate::paragraph_identity::{Tag, attribute, tags, unescaped};

/// What one person inserted or struck at one place of an equation, with the numbers it has there.
/// Word tells such a place by what stands side by side or in an object that is new or struck
/// itself, whenever it was written; what carries one number is one change here too.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct EquationChange {
    pub inserted: bool,
    pub ids: Vec<String>,
    pub author: String,
    /// The time of its first part.
    pub date: String,
    /// The words that go with it, as [`listed`] tells them.
    pub words: String,
}

struct Element<'x> {
    tag: Tag<'x>,
    /// Its end tag.
    end: Range<usize>,
    parent: Option<usize>,
    /// The part of the equation right ahead of it, in the line ahead at the start of a line.
    ahead: Option<usize>,
}

/// A `w:ins` or `w:del` of the change `change`, and the run or object that goes with it. An argument
/// of an object cannot go.
struct Mark {
    element: usize,
    change: usize,
    owner: Option<usize>,
}

impl Mark {
    fn place(&self) -> usize {
        self.owner.unwrap_or(self.element)
    }
}

struct Changes<'x> {
    elements: Vec<Element<'x>>,
    marks: Vec<Mark>,
    changes: Vec<EquationChange>,
    /// The marks of each run and object.
    marked: HashMap<usize, Vec<usize>>,
}

impl Changes<'_> {
    /// The marks of what stands around the element `at`, from the inside.
    fn around(&self, at: usize) -> impl Iterator<Item = &Mark> {
        let outer = successors(self.elements[at].parent, |&at| self.elements[at].parent);
        let marks = outer.filter_map(|at| self.marked.get(&at)).flatten();
        marks.map(|&mark| &self.marks[mark])
    }

    /// Whether `mark` stands in an object of another change of its kind, and so goes with it.
    fn hidden(&self, mark: &Mark) -> bool {
        let inserted = |mark: &Mark| self.changes[mark.change].inserted;
        self.around(mark.place())
            .any(|other| other.change != mark.change && inserted(other) == inserted(mark))
    }
}

/// The changes inside the equation `xml` that a list of changes shows. Those in an object that is
/// new or struck by another person go with it.
pub fn listed(xml: &str) -> Vec<EquationChange> {
    let Some(mut read) = read(xml) else {
        return Vec::new();
    };
    // Struck words are told with the change that struck them, and with another only if it has no
    // others.
    let (mut words, mut struck) = (BTreeMap::<usize, String>::new(), BTreeMap::new());
    for (at, element) in read.elements.iter().enumerate() {
        if !is_text(element) {
            continue;
        }
        let word = unescaped(xml, element.tag.range.end..element.end.start).unwrap_or_default();
        let mut around: Vec<usize> = read.around(at).map(|mark| mark.change).collect();
        around.sort_unstable();
        around.dedup();
        let inserted = |change: &usize| read.changes[*change].inserted;
        let gone = !around.iter().all(inserted);
        for change in around {
            let words = match gone && read.changes[change].inserted {
                true => &mut struck,
                false => &mut words,
            };
            words.entry(change).or_default().push_str(&word);
        }
    }
    let mut shown = vec![false; read.changes.len()];
    for mark in &read.marks {
        shown[mark.change] |= !read.hidden(mark);
    }
    for (at, change) in read.changes.iter_mut().enumerate() {
        let words = words.remove(&at).or_else(|| struck.remove(&at));
        change.words = words.unwrap_or_default();
    }
    let changes = read.changes.into_iter().zip(shown);
    changes
        .filter_map(|(change, shown)| shown.then_some(change))
        .collect()
}

/// The XML and the words of the equation `xml` with its changes accepted or rejected, all or the one
/// with the number `id`, `None` when nothing of it is left, and a number of each of these changes.
#[allow(clippy::type_complexity)]
pub fn decided(
    xml: &str,
    accept: bool,
    id: Option<&str>,
) -> Option<(Option<(String, String)>, Vec<String>)> {
    // A change without a number has the number 0.
    id.is_none_or(|id| id == "0" || xml.contains(id))
        .then_some(())?;
    let Changes {
        elements,
        marks,
        changes,
        ..
    } = read(xml)?;
    let number = |change: &EquationChange| match id {
        Some(id) => change.ids.iter().find(|own| *own == id).cloned(),
        None => change.ids.first().cloned(),
    };
    let numbers: Vec<_> = changes.iter().map(number).collect();
    let (mut cuts, mut gone) = (Vec::new(), vec![false; elements.len()]);
    for mark in marks.iter().filter(|mark| numbers[mark.change].is_some()) {
        match mark.owner {
            Some(owner) if changes[mark.change].inserted != accept => gone[owner] = true,
            _ => {
                let Element { tag, end, .. } = &elements[mark.element];
                cuts.extend([tag.range.clone(), end.clone()]);
            }
        }
    }
    // An equation goes with the last part of it, and so does a mark around parts.
    let mut left = vec![(0, 0); elements.len()];
    for (at, element) in elements.iter().enumerate().rev() {
        let (parts, stay) = left[at];
        gone[at] |=
            matches!(element.tag.name, "m:oMath" | "w:ins" | "w:del") && parts > 0 && stay == 0;
        if let Some(parent) = element.parent {
            left[parent].0 += 1;
            left[parent].1 += usize::from(!gone[at]);
        }
    }
    let whole = elements.iter().zip(&gone).filter(|(_, gone)| **gone);
    cuts.extend(whole.map(|(element, _)| element.tag.range.start..element.end.end));
    let numbers: Vec<String> = numbers.into_iter().flatten().collect();
    (!numbers.is_empty()).then_some(())?;
    cuts.sort_by_key(|cut| (cut.start, std::cmp::Reverse(cut.end)));
    let (mut left, mut from) = (String::with_capacity(xml.len()), 0);
    for cut in cuts {
        left.push_str(xml.get(from..cut.start).unwrap_or_default());
        from = from.max(cut.end);
    }
    left.push_str(&xml[from..]);
    let elements = self::elements(&left)?;
    let held = |element: &Element<'_>| {
        let around = element.parent.map(|at| elements[at].tag.name);
        around == Some("m:oMath")
    };
    let words = elements.iter().filter(|element| is_text(element));
    let words = words.map(|word| unescaped(&left, word.tag.range.end..word.end.start));
    let words = words.collect::<Option<String>>()?;
    Some((elements.iter().any(held).then_some((left, words)), numbers))
}

fn is_text(element: &Element<'_>) -> bool {
    matches!(element.tag.name, "m:t" | "w:t")
}

fn elements(xml: &str) -> Option<Vec<Element<'_>>> {
    let mut elements: Vec<Element<'_>> = Vec::new();
    let mut open: Vec<usize> = Vec::new();
    // The last part in each element.
    let mut last: Vec<Option<usize>> = Vec::new();
    for tag in tags(xml)? {
        if tag.end {
            let at = open.pop()?;
            (elements[at].tag.name == tag.name).then_some(())?;
            elements[at].end = tag.range;
            continue;
        }
        let (parent, end) = (open.last().copied(), tag.range.end);
        if !tag.empty {
            open.push(elements.len());
        }
        let line = |at: &usize| elements[*at].tag.name == "m:oMath";
        let ahead = parent.and_then(|parent| {
            let before = || elements[parent].ahead.filter(line).and_then(|at| last[at]);
            last[parent].or_else(|| line(&parent).then(before).flatten())
        });
        if let Some(parent) = parent
            && (tag.name.starts_with("m:") || matches!(tag.name, "w:ins" | "w:del"))
        {
            last[parent] = Some(elements.len());
        }
        last.push(None);
        elements.push(Element {
            tag,
            end: end..end,
            parent,
            ahead,
        });
    }
    open.is_empty().then_some(elements)
}

/// The changes of the equation `xml`, `None` without any.
fn read(xml: &str) -> Option<Changes<'_>> {
    (xml.contains("<w:ins") || xml.contains("<w:del")).then_some(())?;
    let elements = elements(xml)?;
    let (mut marks, mut told) = (Vec::new(), Vec::new());
    let mut marked = HashMap::<usize, Vec<usize>>::new();
    for (element, Element { tag, .. }) in elements.iter().enumerate() {
        if !matches!(tag.name, "w:ins" | "w:del") {
            continue;
        }
        let value = |name| unescaped(xml, attribute(tag, name)?);
        let (id, author, date) = (value("w:id"), value("w:author"), value("w:date"));
        let (author, date) = (author.unwrap_or_default(), date.unwrap_or_default());
        let info = tracked_change_info(id.as_deref(), &author, &date);
        let (change, owner) = (marks.len(), owner(&elements, element));
        let mark = Mark {
            element,
            change,
            owner,
        };
        marked.entry(mark.place()).or_default().push(change);
        marks.push(mark);
        told.push((tag.name == "w:ins", info));
    }
    (!marks.is_empty()).then_some(())?;
    let mut read = Changes {
        elements,
        marks,
        changes: Vec::new(),
        marked,
    };
    // The mark each one is of one change with, itself at first.
    let mut first: Vec<usize> = (0..told.len()).collect();
    let root = |first: &[usize], at: usize| {
        let before = |&at: &usize| (first[at] != at).then(|| first[at]);
        successors(Some(at), before).last().unwrap_or(at)
    };
    let one = |a: usize, b: usize| {
        let ((kind, a), (other, b)) = (&told[a], &told[b]);
        kind == other && a.author == b.author
    };
    let mut numbered = HashMap::new();
    for (at, mark) in read.marks.iter().enumerate() {
        let place = mark.place();
        let beside = read.elements[place].ahead;
        let beside = [Some(place), beside].into_iter().flatten();
        let beside = beside.filter_map(|at| read.marked.get(&at)).flatten();
        let around = read.around(place).map(|mark| &mark.change);
        let number = (told[at].0, &told[at].1.author, told[at].1.id.to_string());
        let same = *numbered.entry(number).or_insert(at);
        for &other in beside.chain(around).chain([&same]) {
            if one(at, other) {
                let (a, b) = (root(&first, at), root(&first, other));
                first[a.max(b)] = a.min(b);
            }
        }
    }
    let mut places = HashMap::new();
    for (at, mark) in read.marks.iter_mut().enumerate() {
        let (inserted, TrackedChangeInfo { id, author, date }) = &told[at];
        mark.change = *places.entry(root(&first, at)).or_insert_with(|| {
            read.changes.push(EquationChange {
                inserted: *inserted,
                author: author.clone(),
                date: date.clone().unwrap_or_default(),
                ..Default::default()
            });
            read.changes.len() - 1
        });
        let (ids, id) = (&mut read.changes[mark.change].ids, id.to_string());
        if !ids.contains(&id) {
            ids.push(id);
        }
    }
    Some(read)
}

/// The run or object the mark `at` speaks of: the one it stands in, or whose properties hold it.
fn owner(elements: &[Element<'_>], at: usize) -> Option<usize> {
    let name = |at: usize| elements[at].tag.name;
    let mut around = successors(Some(at), |&at| elements[at].parent);
    let outer = around.find(|&at| !matches!(name(at), "w:ins" | "w:del" | "w:rPr"))?;
    match name(outer) {
        "m:r" => Some(outer),
        "m:ctrlPr" => {
            let properties = around.next().filter(|&at| name(at).ends_with("Pr"))?;
            elements[properties].parent
        }
        _ => Some(at),
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const ADA: &str = r#"w:id="4" w:author="Ada" w:date="2026-01-01T00:00:00Z""#;

    #[test]
    fn a_letter_one_inserted_and_another_struck_goes_either_way() {
        let xml = format!(
            r#"<m:oMath><m:r><w:ins {ADA}><w:del w:id="5" w:author="Ben"><m:t>x</m:t></w:del></w:ins></m:r><m:r><m:t>y</m:t></m:r></m:oMath>"#
        );
        let left = |accept, id| decided(&xml, accept, id).unwrap().0.unwrap().1;
        assert_eq!(
            (listed(&xml).len(), left(true, None), left(false, None)),
            (2, "y".into(), "y".into())
        );
        assert_eq!(
            (left(true, Some("4")), left(false, Some("5"))),
            ("xy".into(), "xy".into())
        );
        assert_eq!(decided(&xml, true, Some("6")), None);
    }

    #[test]
    fn one_number_is_one_change_wherever_it_stands() {
        let xml = format!(
            r#"<m:oMath><m:r><w:del {ADA}><m:t>x</m:t></w:del></m:r><m:r><m:t>y</m:t></m:r><m:f><m:fPr><m:ctrlPr><w:rPr><w:del {ADA}/></w:rPr></m:ctrlPr></m:fPr><m:num/><m:den/></m:f></m:oMath>"#
        );
        let changes = listed(&xml);
        assert_eq!(
            (changes.len(), changes[0].ids.as_slice()),
            (1, ["4".to_owned()].as_slice())
        );
        let (left, numbers) = decided(&xml, true, Some("4")).unwrap();
        assert_eq!((left.unwrap().1, numbers), ("y".into(), vec!["4".into()]));
        assert!(
            decided(&xml, true, None)
                .unwrap()
                .0
                .unwrap()
                .0
                .ends_with("</m:t></m:r></m:oMath>")
        );
    }

    #[test]
    fn an_equation_without_a_change_or_end_is_left_alone() {
        for xml in [
            "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>".to_owned(),
            format!("<m:oMath><m:r><w:ins {ADA}>"),
        ] {
            assert_eq!(
                (listed(&xml), decided(&xml, true, None)),
                (Vec::new(), None)
            );
        }
    }
}
