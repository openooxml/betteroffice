use std::borrow::Cow;

use docx_parse::{XmlElement, XmlNode};

use super::format::View;
use super::xml::{Namespaces, canonical_string, read_paragraph};
use super::{package, xml};

pub(super) fn matches(output: &[u8], original: &[u8], revised: &[u8], part: &str) -> bool {
    [(View::Original, original), (View::Accepted, revised)]
        .into_iter()
        .all(|(view, input)| matches_view(output, input, part, view) == Some(true))
}

struct Body<'a> {
    frame: String,
    blocks: Vec<(Cow<'a, XmlElement>, bool)>,
    ns: Namespaces,
}

fn matches_view(output: &[u8], input: &[u8], part: &str, view: View) -> Option<bool> {
    let mut output = package::parse(output, part)?;
    let mut input = package::parse(input, part)?;
    let mut a = body(output.roots.first_mut()?, view)?;
    let mut b = body(input.roots.first_mut()?, View::Plain)?;
    if a.frame != b.frame || a.blocks.len() != b.blocks.len() {
        return Some(false);
    }
    for ((block, left_space), (target, right_space)) in a.blocks.into_iter().zip(b.blocks) {
        a.ns.preserve_space = left_space;
        b.ns.preserve_space = right_space;
        let (x, y) = (block.as_ref(), target.as_ref());
        let same = match (is_paragraph(&mut a.ns, x), is_paragraph(&mut b.ns, y)) {
            (true, true) => {
                if matches!(block, Cow::Owned(_)) && empty_runs(x) > empty_runs(y) {
                    return Some(false);
                }
                let mut restored;
                let x = if tracked_mark(x).is_some() {
                    if x.has_child("w", "r") != y.has_child("w", "r") {
                        return Some(false);
                    }
                    restored = x.clone();
                    remove_mark(&mut restored, y)?;
                    &restored
                } else {
                    x
                };
                let left = read_paragraph(x, &mut a.ns, true);
                left.same_content(&read_paragraph(y, &mut b.ns, true))
            }
            (true, false) | (false, true) => false,
            (false, false) => canonical_string(x, &mut a.ns) == canonical_string(y, &mut b.ns),
        };
        if !same {
            return Some(false);
        }
    }
    Some(true)
}

fn is_paragraph(ns: &mut Namespaces, block: &XmlElement) -> bool {
    let depth = ns.enter(block);
    let paragraph = ns.w_local(block) == Some("p");
    ns.leave(depth);
    paragraph
}

fn empty_runs(p: &XmlElement) -> usize {
    p.child_elements()
        .filter(|r| r.matches_name("w", "r") && r.child_elements().next().is_none())
        .count()
}

fn body(root: &mut XmlElement, view: View) -> Option<Body<'_>> {
    let mut ns = Namespaces::default();
    ns.enter(root);
    resolve(root, &mut ns, view, false)?;
    let (index, body) = root
        .child_elements()
        .enumerate()
        .find(|(_, element)| ns.w_local(element) == Some("body"))?;
    ns.enter(body);
    let physical = docx_parse::story_block_elements(body);
    let (skeleton, spaces) = xml::body_skeleton(root, index, &physical);
    if spaces.len() != physical.len() {
        return None;
    }
    let mut pieces = skeleton.split("<#block/>");
    let mut frame = pieces.next()?.to_owned();
    let mut blocks = Vec::new();
    let mut pending = None;
    for ((_, block), space) in physical.into_iter().zip(spaces) {
        let paragraph = is_paragraph(&mut ns, block);
        if !paragraph && pending.is_some() {
            return None;
        }
        let removed = paragraph
            && tracked_mark(block)
                .is_some_and(|mark| (view == View::Original) == mark.matches_name("w", "ins"));
        if removed {
            let runs = pending.get_or_insert_with(Vec::new);
            let mut source = ns.clone();
            source.enter(block);
            for child in block
                .child_elements()
                .filter(|e| !e.matches_name("w", "pPr"))
            {
                let mut run = child.clone();
                super::compose::bind(&mut run, &source, &Namespaces::default());
                runs.push(XmlNode::Element(run));
            }
        } else {
            let mut kept = Cow::Borrowed(block);
            if let Some(runs) = pending.take()
                && !runs.is_empty()
            {
                let at = block
                    .children
                    .iter()
                    .position(
                        |node| matches!(node, XmlNode::Element(e) if e.matches_name("w", "pPr")),
                    )
                    .map_or(0, |i| i + 1);
                kept.to_mut().children.splice(at..at, runs);
            }
            blocks.push((kept, space));
            frame.push_str("<#block/>");
        }
        let piece = pieces.next()?;
        if !piece.is_empty() && pending.as_ref().is_some_and(|runs| !runs.is_empty()) {
            return None;
        }
        frame.push_str(piece);
    }
    if pending.is_some() || pieces.next().is_some() {
        return None;
    }
    Some(Body { frame, blocks, ns })
}

pub(super) fn tracked_mark(p: &XmlElement) -> Option<&XmlElement> {
    let first = p
        .child("w", "pPr")?
        .child("w", "rPr")?
        .child_elements()
        .next()?;
    (first.matches_name("w", "ins") || first.matches_name("w", "del")).then_some(first)
}

fn remove_mark(p: &mut XmlElement, input: &XmlElement) -> Option<()> {
    fn child<'a>(parent: &'a mut XmlElement, name: &str) -> Option<&'a mut XmlElement> {
        parent.children.iter_mut().find_map(|node| match node {
            XmlNode::Element(e) if e.matches_name("w", name) => Some(e),
            _ => None,
        })
    }
    fn empty(e: &XmlElement) -> bool {
        e.children
            .iter()
            .all(|n| matches!(n, XmlNode::Text(s) if s.trim().is_empty()))
            && e.attributes
                .keys()
                .all(|k| k == "xmlns" || k.starts_with("xmlns:"))
    }
    let expected = input.child("w", "pPr");
    let ppr = child(p, "pPr")?;
    let rpr = child(ppr, "rPr")?;
    let index = rpr
        .children
        .iter()
        .position(|n| matches!(n, XmlNode::Element(_)))?;
    rpr.children.remove(index);
    if expected.and_then(|e| e.child("w", "rPr")).is_none() && empty(rpr) {
        ppr.children
            .retain(|n| !matches!(n, XmlNode::Element(e) if e.matches_name("w", "rPr")));
    }
    if expected.is_none() && empty(ppr) {
        p.children
            .retain(|n| !matches!(n, XmlNode::Element(e) if e.matches_name("w", "pPr")));
    }
    Some(())
}

fn check_mark(p: &XmlElement, mark: &XmlElement, ns: &mut Namespaces) -> Option<()> {
    let mut children = p.child_elements();
    let ppr = children.next()?;
    if !ppr.matches_name("w", "pPr")
        || ppr.has_child("w", "sectPr")
        || !mark.children.is_empty()
        || p.children.iter().any(
            |node| matches!(node, XmlNode::Text(s) | XmlNode::CData(s) if !s.trim().is_empty()),
        )
    {
        return None;
    }
    let id = mark.attribute(Some("w"), "id")?;
    let author = mark.attribute(Some("w"), "author")?;
    let date = mark.attribute(Some("w"), "date")?;
    let depth = ns.enter(ppr);
    ns.enter(ppr.child("w", "rPr")?);
    ns.enter(mark);
    ns.w_local(mark)?;
    ns.leave(depth);
    for content in children {
        let depth = ns.enter(content);
        let local = ns.w_local(content);
        let valid = content.child_elements().all(|child| {
            let at = ns.enter(child);
            let local = ns.w_local(child);
            ns.leave(at);
            local == Some("r") || xml::is_bookkeeping_element(local)
        });
        ns.leave(depth);
        if local == Some("r") || xml::is_bookkeeping_element(local) {
            continue;
        }
        if !matches!(local, Some("ins" | "del"))
            || !valid
            || !content.has_child("w", "r")
            || id == content.attribute(Some("w"), "id")?
            || author != content.attribute(Some("w"), "author")?
            || date != content.attribute(Some("w"), "date")?
            || content.children.iter().any(
                |node| matches!(node, XmlNode::Text(s) | XmlNode::CData(s) if !s.trim().is_empty()),
            )
        {
            return None;
        }
    }
    Some(())
}

fn resolve(parent: &mut XmlElement, ns: &mut Namespaces, view: View, deleted: bool) -> Option<()> {
    let paragraph = ns.w_local(parent) == Some("p");
    let marked = paragraph && tracked_mark(parent).is_some();
    for node in std::mem::take(&mut parent.children) {
        let XmlNode::Element(mut child) = node else {
            parent.children.push(node);
            continue;
        };
        let mark = ns.enter(&child);
        let local = ns.w_local(&child);
        match local {
            Some("p") if tracked_mark(&child).is_some() => {
                if view == View::Plain {
                    return None;
                }
                check_mark(&child, tracked_mark(&child)?, ns)?;
            }
            Some("pPr") if marked => {
                ns.leave(mark);
                parent.children.push(XmlNode::Element(child));
                continue;
            }
            Some("ins" | "del") => {
                if view == View::Plain || !paragraph {
                    return None;
                }
                let deletion = local == Some("del");
                if (view == View::Original) == deletion {
                    resolve(&mut child, ns, view, deletion)?;
                    parent.children.extend(child.children);
                }
                ns.leave(mark);
                continue;
            }
            Some("t") if deleted => return None,
            Some("delText") => {
                if !deleted || ns.w_local(parent) != Some("r") {
                    return None;
                }
                child.name = format!("{}t", child.name.strip_suffix("delText")?);
            }
            Some("rPr") if child.has_child("w", "rPrChange") => {
                if view == View::Plain || ns.w_local(parent) != Some("r") {
                    return None;
                }
                let change = child.child_elements().last()?;
                if !change.matches_name("w", "rPrChange") || change.child_elements().count() != 1 {
                    return None;
                }
                let old = change.child("w", "rPr")?;
                if view == View::Original {
                    child = old.clone();
                } else {
                    let index = child
                        .children
                        .iter()
                        .rposition(|n| matches!(n, XmlNode::Element(_)))?;
                    child.children.remove(index);
                }
                ns.leave(mark);
                ns.enter(&child);
                if child.children.is_empty()
                    && child
                        .attributes
                        .keys()
                        .all(|k| k == "xmlns" || k.starts_with("xmlns:"))
                {
                    ns.leave(mark);
                    continue;
                }
            }
            Some(name) if xml::is_revision(name) => return None,
            _ => {}
        }
        resolve(&mut child, ns, view, deleted)?;
        ns.leave(mark);
        parent.children.push(XmlNode::Element(child));
    }
    Some(())
}
