//! An equation somebody inserted or struck, as Word writes it: the change stands inside it, around
//! what each run holds and in the properties of each fraction, root and other object.

use std::ops::Range;

use crate::paragraph_identity::{Tag, tags};

/// The objects of an equation that have properties of their own.
const OBJECTS: [&str; 19] = [
    "m:acc",
    "m:bar",
    "m:borderBox",
    "m:box",
    "m:d",
    "m:eqArr",
    "m:f",
    "m:func",
    "m:groupChr",
    "m:limLow",
    "m:limUpp",
    "m:m",
    "m:nary",
    "m:phant",
    "m:rad",
    "m:sPre",
    "m:sSub",
    "m:sSubSup",
    "m:sSup",
];
const LOOK: &str = r#"<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr>"#;

/// The equation `xml` with the change between `open` and `close` around all it holds. What an `m:r`
/// has in a change of the same kind already stays as it is. `None` where nothing in it holds or can
/// take one.
pub(super) fn tracked(xml: &str, open: &str, close: &str) -> Option<String> {
    let tags = tags(xml)?;
    let ends = ends(&tags)?;
    let mut equation = Equation {
        tags,
        ends,
        open,
        close,
        edits: Vec::new(),
        held: false,
    };
    for at in 0..equation.tags.len() {
        let Tag {
            name, end, empty, ..
        } = equation.tags[at];
        if end || empty {
            continue;
        }
        if name == "m:r" {
            equation.surround(at);
        } else if OBJECTS.contains(&name) {
            equation.mark_object(at);
        }
    }
    let mut edits = equation.edits;
    (equation.held || !edits.is_empty()).then_some(())?;
    edits.sort_by_key(|(range, _)| range.start);
    let (mut output, mut from) = (String::with_capacity(xml.len() * 2), 0);
    for (range, text) in edits {
        output.push_str(&xml[from..range.start]);
        output.push_str(&text);
        from = range.end;
    }
    output.push_str(&xml[from..]);
    Some(output)
}

/// The place of the end tag of each start tag.
fn ends(tags: &[Tag<'_>]) -> Option<Vec<usize>> {
    let mut ends: Vec<usize> = (0..tags.len()).collect();
    let mut open = Vec::new();
    for (at, tag) in tags.iter().enumerate() {
        if tag.end {
            let start: usize = open.pop()?;
            (tags[start].name == tag.name).then_some(())?;
            ends[start] = at;
        } else if !tag.empty {
            open.push(at);
        }
    }
    open.is_empty().then_some(ends)
}

struct Equation<'x> {
    tags: Vec<Tag<'x>>,
    ends: Vec<usize>,
    open: &'x str,
    close: &'x str,
    edits: Vec<(Range<usize>, String)>,
    /// Whether a part of it stood in a change of the same kind before.
    held: bool,
}

impl Equation<'_> {
    /// The elements right inside the one at `at`.
    fn children(&self, at: usize) -> impl Iterator<Item = usize> {
        let next = |&child: &usize| Some(self.ends[child] + 1);
        std::iter::successors(Some(at + 1), next).take_while(move |&child| child < self.ends[at])
    }

    /// Puts the change around what the element at `at` holds, inside an insertion it stands in.
    fn surround(&mut self, at: usize) {
        let inner = self.tags[at].range.end..self.tags[self.ends[at]].range.start;
        let first = self.children(at).next();
        if let Some(first) = first {
            let (struck, name) = (self.open.starts_with("<w:del"), self.tags[first].name);
            if name == "w:del" && struck || name == "w:ins" && !struck {
                self.held = true;
                return;
            }
            if name == "w:ins" && !self.tags[first].empty {
                return self.surround(first);
            }
        }
        self.insert(inner.start, self.open.to_owned());
        self.insert(inner.end, self.close.to_owned());
    }

    /// Puts the change into the properties of the object at `at`, where its own look stands.
    fn mark_object(&mut self, at: usize) {
        let name = self.tags[at].name;
        let look = format!("<m:ctrlPr>{}{LOOK}{}</m:ctrlPr>", self.open, self.close);
        let properties = self.children(at).next().filter(|&first| {
            let own = self.tags[first].name.strip_suffix("Pr");
            own == Some(name)
        });
        let Some(properties) = properties else {
            let start = self.tags[at].range.end;
            return self.insert(start, format!("<{name}Pr>{look}</{name}Pr>"));
        };
        if self.tags[properties].empty {
            let range = self.tags[properties].range.clone();
            return self
                .edits
                .push((range, format!("<{name}Pr>{look}</{name}Pr>")));
        }
        let own = self
            .children(properties)
            .find(|&child| self.tags[child].name == "m:ctrlPr");
        match own {
            Some(own) if self.tags[own].empty => {
                self.edits.push((self.tags[own].range.clone(), look));
            }
            Some(own) => self.surround(own),
            None => self.insert(self.tags[self.ends[properties]].range.start, look),
        }
    }

    fn insert(&mut self, at: usize, text: String) {
        self.edits.push((at..at, text));
    }
}

#[cfg(test)]
mod tests {
    use super::tracked;

    const DEL: &str = r#"<w:del w:id="5" w:author="Ada">"#;

    /// `[` and `]` stand for the change, `~` for the look it is given.
    fn struck(xml: &str) -> Option<String> {
        let xml = tracked(xml, DEL, "</w:del>")?;
        Some((xml.replace(DEL, "[").replace("</w:del>", "]")).replace(super::LOOK, "~"))
    }

    #[test]
    fn each_run_and_each_object_takes_the_change() {
        for (equation, expected) in [
            (
                "<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>",
                "<m:oMath><m:r>[<m:t>x</m:t>]</m:r></m:oMath>",
            ),
            (
                "<m:oMath><m:f><m:num><m:r><m:t>p</m:t></m:r></m:num><m:den/></m:f></m:oMath>",
                "<m:oMath><m:f><m:fPr><m:ctrlPr>[~]</m:ctrlPr></m:fPr><m:num><m:r>[<m:t>p</m:t>]</m:r></m:num><m:den/></m:f></m:oMath>",
            ),
            (
                "<m:oMath><m:rad><m:radPr><m:degHide m:val=\"1\"/></m:radPr><m:deg/><m:e/></m:rad></m:oMath>",
                "<m:oMath><m:rad><m:radPr><m:degHide m:val=\"1\"/><m:ctrlPr>[~]</m:ctrlPr></m:radPr><m:deg/><m:e/></m:rad></m:oMath>",
            ),
            (
                "<m:oMath><m:d><m:dPr/><m:e/></m:d><m:d><m:dPr><m:ctrlPr/></m:dPr><m:e/></m:d></m:oMath>",
                "<m:oMath><m:d><m:dPr><m:ctrlPr>[~]</m:ctrlPr></m:dPr><m:e/></m:d><m:d><m:dPr><m:ctrlPr>[~]</m:ctrlPr></m:dPr><m:e/></m:d></m:oMath>",
            ),
            (
                "<m:oMath><m:sSup><m:sSupPr><m:ctrlPr><w:rPr/></m:ctrlPr></m:sSupPr><m:e/><m:sup/></m:sSup></m:oMath>",
                "<m:oMath><m:sSup><m:sSupPr><m:ctrlPr>[<w:rPr/>]</m:ctrlPr></m:sSupPr><m:e/><m:sup/></m:sSup></m:oMath>",
            ),
        ] {
            assert_eq!(struck(equation).as_deref(), Some(expected));
        }
    }

    #[test]
    fn a_letter_somebody_inserted_is_struck_inside_and_a_struck_one_stays() {
        let of = |change: &str| {
            format!(
                "<m:oMath><m:r><w:{change} w:id=\"4\"><m:t>x</m:t></w:{change}></m:r><m:r><m:t>y</m:t></m:r></m:oMath>"
            )
        };
        let y = "<m:r>[<m:t>y</m:t>]</m:r>";
        assert_eq!(
            struck(&of("ins")).unwrap(),
            format!("<m:oMath><m:r><w:ins w:id=\"4\">[<m:t>x</m:t>]</w:ins></m:r>{y}</m:oMath>")
        );
        let (old, xml) = ("<w:del w:id=\"4\"><m:t>x</m:t></w:del>", of("del"));
        let xml = tracked(&xml, DEL, "</w:del>").unwrap();
        assert!(xml.contains(old) && xml.matches("<w:del ").count() == 2);
        let whole = format!("<m:oMath><m:r>{old}</m:r></m:oMath>");
        assert_eq!(tracked(&whole, DEL, "</w:del>").as_deref(), Some(&*whole));
    }

    #[test]
    fn nothing_to_mark_is_told() {
        for xml in [
            "<m:oMath/>",
            "<m:oMath></m:oMath>",
            "<m:oMath><m:r/></m:oMath>",
            "<m:oMath><m:r>",
        ] {
            assert_eq!(struck(xml), None);
        }
    }
}
