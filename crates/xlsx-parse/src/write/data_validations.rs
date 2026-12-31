//! Data validation edits over the validations a worksheet part holds. The model keeps only what a
//! session changed; this lays it over the preserved `dataValidations` and the x14 ones in
//! `extLst`, taking the edited cells from the rules that had them. Only those rules change, and
//! reading goes through the same markup a save writes.

use std::borrow::Cow;
use std::collections::{BTreeMap, BTreeSet};
use std::ops::Range;

use quick_xml::events::{BytesStart, Event};
use xlsx_calc::{ColumnRange, RowRange, rebased_formula};
use xlsx_model::{
    CellRange, CellRef, DataValidationEdit, DataValidationErrorStyle, DataValidationOperator,
    DataValidationRule, DataValidationType,
};

use super::annotations::{attribute_span, splice, xml_reader};
use super::worksheet_child_rank;
use crate::formula::translate_formula;
use crate::future_functions::{FormulaNames, excel_formula};
use crate::package::{XmlChild, XmlTemplate};
use crate::read::unescape_name;
use crate::xml::{
    attr, formula_text, local_name, resolve_entity, xml_err, xstring_attribute_value,
};
use crate::{MAX_DEPTH, ParseError};

/// A data validation as a save would write it: the cells it covers and its
/// rule, whose relative references are read from the top left corner of the
/// rectangle around `ranges`.
#[derive(Clone, Debug, PartialEq, Eq)]
pub struct SheetDataValidation {
    pub ranges: Vec<CellRange>,
    pub rule: DataValidationRule,
    /// Kept in the worksheet's extension list, as Excel does for a rule that
    /// refers to another sheet.
    pub extension: bool,
}

const ELEMENT: &str = "dataValidations";

fn unreadable() -> ParseError {
    ParseError::UnsupportedEdit("the sheet's data validations cannot be read".into())
}

/// The attribute that numbers a rule while the others follow rows and columns; no file gets it.
const NUMBER: &str = "betterofficeRule";

/// Whether `child` of `template` is an element that holds data validations, and the extension list
/// among them.
fn holds_rules(template: &XmlTemplate, child: &XmlChild) -> Option<bool> {
    let extension = child.local_name == "extLst";
    ((extension || child.local_name == ELEMENT)
        && !child.bytes.is_empty()
        && template.is_root_child_named(child, &child.local_name))
    .then_some(extension)
}

/// `template` with an empty element in place of each rule the session took over. It keeps the
/// rule's place and number while the others follow rows and columns; `all` numbers those as well.
pub(super) fn numbered(
    template: &XmlTemplate,
    edits: &[DataValidationEdit],
    all: bool,
) -> Result<XmlTemplate, ParseError> {
    let taken: BTreeSet<u32> = edits
        .iter()
        .filter(|edit| edit.only_holds())
        .filter_map(|edit| edit.source)
        .collect();
    let mut numbered = template.clone();
    let mut number = 0;
    for (index, child) in template.children.iter().enumerate() {
        let Some(extension) = holds_rules(template, child) else {
            continue;
        };
        let source = std::str::from_utf8(&child.bytes).map_err(|_| unreadable())?;
        let mut marks = Vec::new();
        for rule in &Fragment::read(source, extension)?.rules {
            let name = rule.span.start + 1..rule.name_end;
            if taken.contains(&number) {
                let empty = format!("<{} {NUMBER}=\"{number}\"/>", &source[name]);
                marks.push((rule.span.clone(), empty));
            } else if all {
                marks.push((name.end..name.end, format!(" {NUMBER}=\"{number}\"")));
            }
            number += 1;
        }
        if let Some(bytes) = splice(source, marks) {
            numbered.children[index].bytes = bytes;
        }
    }
    Ok(numbered)
}

/// The rules a [`numbered`] template still has of the file, each with its number.
pub(super) fn untaken(
    template: &XmlTemplate,
) -> Result<Vec<(u32, SheetDataValidation)>, ParseError> {
    let mut found = Vec::new();
    for child in &template.children {
        if let Some(extension) = holds_rules(template, child) {
            let source = std::str::from_utf8(&child.bytes).map_err(|_| unreadable())?;
            found.extend(Fragment::read(source, extension)?.numbered_validations());
        }
    }
    Ok(found)
}

/// How many elements are left of each rule of `template` the session took over, and their markup:
/// the rule's own, on the cells and with the formulas the session gives it.
fn left_of_taken(
    template: &XmlTemplate,
    edits: &[DataValidationEdit],
    names: FormulaNames<'_>,
) -> Result<BTreeMap<u32, (usize, String)>, ParseError> {
    let mut blocks: BTreeMap<u32, Vec<DataValidationEdit>> = BTreeMap::new();
    for edit in edits {
        if let Some(number) = edit.source {
            let blocks = blocks.entry(number).or_default();
            blocks.extend(edit.rule.is_some().then(|| edit.clone()));
        }
    }
    let mut left = BTreeMap::new();
    let mut number = 0;
    for child in &template.children {
        let Some(extension) = holds_rules(template, child) else {
            continue;
        };
        let source = std::str::from_utf8(&child.bytes).map_err(|_| unreadable())?;
        for rule in &Fragment::read(source, extension)?.rules {
            if let Some(blocks) = blocks.remove(&number) {
                left.insert(number, rule.on_blocks(source, &settled(&blocks)?, names)?);
            }
            number += 1;
        }
    }
    match blocks.is_empty() {
        true => Ok(left),
        false => Err(unreadable()),
    }
}

/// `template` with `edits` laid over its data validations. It is `opened`, the one of the file,
/// [`numbered`] and with rows and columns followed.
pub(super) fn edited_template(
    template: &XmlTemplate,
    opened: &XmlTemplate,
    edits: &[DataValidationEdit],
    names: FormulaNames<'_>,
) -> Result<Option<XmlTemplate>, ParseError> {
    if edits.is_empty() {
        return Ok(None);
    }
    let left = left_of_taken(opened, edits, names)?;
    let own = edits.iter().filter(|edit| edit.source.is_none());
    let own: Vec<_> = own.cloned().collect();
    let cuts = own.iter().map(|edit| edit.range).collect::<Vec<_>>();
    let mut added = settled(&own)?;
    let holder = template
        .children
        .iter()
        .rposition(|child| template.is_root_child_named(child, ELEMENT));
    let mut edited = template.clone();
    for (index, child) in template.children.iter().enumerate() {
        let extension = child.local_name == "extLst";
        if !(extension || child.local_name == ELEMENT)
            || !template.is_root_child_named(child, &child.local_name)
        {
            continue;
        }
        let source = std::str::from_utf8(&child.bytes).map_err(|_| unreadable())?;
        let added = if holder == Some(index) {
            std::mem::take(&mut added)
        } else {
            Vec::new()
        };
        if source.is_empty() {
            if let Some(fragment) = fragment(&added, names) {
                edited.children[index].bytes = template.qualify_fragment(&fragment)?;
            }
        } else if let Some(bytes) =
            Fragment::read(source, extension)?.edited(&cuts, &added, &left, names)?
        {
            edited.children[index].bytes = bytes;
        }
    }
    if let Some(fragment) = fragment(&added, names) {
        let bytes = edited.render(vec![(ELEMENT, Some(fragment))], worksheet_child_rank)?;
        edited = XmlTemplate::capture(&bytes)?;
    }
    Ok(Some(edited))
}

/// The `dataValidations` element of a sheet no file holds yet.
pub(super) fn new_validations(
    edits: &[DataValidationEdit],
    names: FormulaNames<'_>,
) -> Result<Option<Vec<u8>>, ParseError> {
    Ok(fragment(&settled(edits)?, names))
}

/// Every data validation `template` holds, in file order.
pub(super) fn validations(template: &XmlTemplate) -> Result<Vec<SheetDataValidation>, ParseError> {
    let mut found = Vec::new();
    for child in &template.children {
        let extension = child.local_name == "extLst";
        if (extension || child.local_name == ELEMENT)
            && template.is_root_child_named(child, &child.local_name)
        {
            let source = std::str::from_utf8(&child.bytes).map_err(|_| unreadable())?;
            found.extend(Fragment::read(source, extension)?.validations());
        }
    }
    Ok(found)
}

/// [`validations`] of a sheet no file holds yet.
pub(super) fn new_sheet_validations(
    edits: &[DataValidationEdit],
    names: FormulaNames<'_>,
) -> Result<Vec<SheetDataValidation>, ParseError> {
    let Some(bytes) = new_validations(edits, names)? else {
        return Ok(Vec::new());
    };
    let source = std::str::from_utf8(&bytes).map_err(|_| unreadable())?;
    Ok(Fragment::read(source, false)?.validations())
}

#[derive(Clone)]
struct Placed {
    ranges: Vec<CellRange>,
    /// The cell the formulas of `rule` count from.
    first: CellRef,
    rule: DataValidationRule,
}

impl Placed {
    /// The rule as read from `cell`, `None` where it would lose a reference.
    fn read_from(&self, cell: CellRef) -> Option<DataValidationRule> {
        let mut rule = self.rule.clone();
        for formula in rule.formulas_mut() {
            match rebased_formula(formula, self.first, cell) {
                Some((moved, true)) => *formula = moved,
                _ => return None,
            }
        }
        Some(rule)
    }

    /// Takes in the cells of `next` where it is this rule on more cells, as the blocks around a
    /// cleared cell are.
    fn takes_in(&mut self, next: &Self) -> bool {
        let row = self.first.row.min(next.first.row);
        let first = CellRef::new(row, self.first.col.min(next.first.col));
        let Some(rule) = self.read_from(first) else {
            return false;
        };
        if next.read_from(first).as_ref() != Some(&rule) {
            return false;
        }
        self.ranges.extend(&next.ranges);
        lead_with(&mut self.ranges, first);
        (self.first, self.rule) = (first, rule);
        true
    }
}

/// The rules the edits leave, each on the cells no later edit takes.
fn settled(edits: &[DataValidationEdit]) -> Result<Vec<Placed>, ParseError> {
    let mut placed: Vec<Placed> = Vec::new();
    for edit in edits.iter().filter(|edit| !edit.only_holds()) {
        if placed
            .iter()
            .any(|rule| touches(&rule.ranges, &[edit.range]))
        {
            let mut kept = Vec::with_capacity(placed.len() + 1);
            for placed in placed {
                let formulas = placed
                    .rule
                    .formulas()
                    .map(String::as_str)
                    .collect::<Vec<_>>();
                let Some(pieces) = carve(&placed.ranges, &[edit.range], &formulas) else {
                    kept.push(placed);
                    continue;
                };
                for piece in pieces {
                    let mut rule = placed.rule.clone();
                    for formula in rule.formulas_mut() {
                        if let Some(moved) = piece.formula(formula)? {
                            *formula = moved;
                        }
                    }
                    let first = piece.moved.map_or(placed.first, |(_, to)| to);
                    kept.push(Placed {
                        ranges: piece.ranges,
                        first,
                        rule,
                    });
                }
            }
            placed = kept;
        }
        if let Some(rule) = &edit.rule {
            placed.push(Placed {
                ranges: vec![edit.range],
                first: edit.range.start,
                rule: rule.clone(),
            });
        }
    }
    let mut joined: Vec<Placed> = Vec::with_capacity(placed.len());
    for next in placed {
        if !joined.last_mut().is_some_and(|last| last.takes_in(&next)) {
            joined.push(next);
        }
    }
    Ok(joined)
}

/// Cells a carved rule keeps, and how far its formulas move when their first
/// cell is another one than before.
struct Piece {
    ranges: Vec<CellRange>,
    moved: Option<(CellRef, CellRef)>,
}

impl Piece {
    fn formula(&self, formula: &str) -> Result<Option<String>, ParseError> {
        let Some((from, to)) = self.moved else {
            return Ok(None);
        };
        let moved = translate_formula(formula, from, to)?;
        Ok((moved != formula).then_some(moved))
    }
}

fn touches(ranges: &[CellRange], cuts: &[CellRange]) -> bool {
    ranges
        .iter()
        .any(|range| cuts.iter().any(|cut| cut.overlaps(range)))
}

/// `ranges` without the cells of `cuts`; `None` when they share none. A rule
/// whose relative references are read from another corner then is split, so each
/// piece reads them from its own first cell.
fn carve(ranges: &[CellRange], cuts: &[CellRange], formulas: &[&str]) -> Option<Vec<Piece>> {
    if !touches(ranges, cuts) {
        return None;
    }
    let anchor = CellRange::corner_of(ranges)?;
    let mut rest = ranges.to_vec();
    for cut in cuts {
        if rest.iter().any(|range| range.overlaps(cut)) {
            rest = rest
                .into_iter()
                .flat_map(|range| range.without(*cut))
                .collect();
        }
    }
    if rest.is_empty() {
        return Some(Vec::new());
    }
    lead_with(&mut rest, anchor);
    let moves = CellRange::corner_of(&rest) != Some(anchor);
    if moves && formulas.iter().any(|formula| is_relative(formula)) {
        return Some(
            rest.into_iter()
                .map(|range| Piece {
                    ranges: vec![range],
                    moved: Some((anchor, range.start)),
                })
                .collect(),
        );
    }
    Some(vec![Piece {
        ranges: rest,
        moved: None,
    }])
}

/// Puts the range that starts at `first`, where there is one, before the others: some programs count
/// the formulas of a rule from the first range.
fn lead_with(ranges: &mut [CellRange], first: CellRef) {
    if let Some(at) = ranges.iter().position(|range| range.start == first) {
        ranges[..=at].rotate_right(1);
    }
}

fn is_relative(formula: &str) -> bool {
    let from = CellRef::new(0, 0);
    [CellRef::new(1, 0), CellRef::new(0, 1)]
        .into_iter()
        .any(|to| translate_formula(formula, from, to).is_ok_and(|moved| moved != formula))
}

fn sqref(ranges: &[CellRange]) -> String {
    ranges
        .iter()
        .map(CellRange::to_a1)
        .collect::<Vec<_>>()
        .join(" ")
}

fn fragment(rules: &[Placed], names: FormulaNames<'_>) -> Option<Vec<u8>> {
    if rules.is_empty() {
        return None;
    }
    let mut out = format!("<{ELEMENT} count=\"{}\">", rules.len());
    for rule in rules {
        out.push_str(&rule_xml(rule, "", names));
    }
    out.push_str(&format!("</{ELEMENT}>"));
    Some(out.into_bytes())
}

fn rule_xml(placed: &Placed, prefix: &str, names: FormulaNames<'_>) -> String {
    let rule = &placed.rule;
    let mut out = format!("<{prefix}dataValidation");
    let mut attribute = |name: &str, value: &str| {
        out.push_str(&format!(" {name}=\"{value}\""));
    };
    if rule.kind != DataValidationType::Any {
        attribute("type", rule.kind.as_str());
    }
    if rule.error_style != DataValidationErrorStyle::Stop {
        attribute("errorStyle", rule.error_style.as_str());
    }
    if let Some(operator) = rule
        .operator
        .filter(|operator| *operator != DataValidationOperator::Between)
    {
        attribute("operator", operator.as_str());
    }
    for (name, on) in [
        ("allowBlank", rule.allow_blank),
        // the attribute hides the arrow
        ("showDropDown", !rule.in_cell_dropdown),
        ("showInputMessage", rule.show_input_message),
        ("showErrorMessage", rule.show_error_message),
    ] {
        if on {
            attribute(name, "1");
        }
    }
    for (name, text) in [
        ("errorTitle", &rule.error_title),
        ("error", &rule.error),
        ("promptTitle", &rule.prompt_title),
        ("prompt", &rule.prompt),
    ] {
        if let Some(text) = text {
            attribute(name, &xstring_attribute_value(text));
        }
    }
    attribute("sqref", &sqref(&placed.ranges));
    let typed = (!rule.values.is_empty()).then(|| {
        Cow::Owned(format!(
            "\"{}\"",
            rule.values.join(",").replace('"', "\"\"")
        ))
    });
    let formula1 = typed.or_else(|| {
        rule.formula1
            .as_deref()
            .map(|formula| excel_formula(formula, names))
    });
    let formula2 = rule
        .formula2
        .as_deref()
        .map(|formula| excel_formula(formula, names));
    if formula1.is_none() && formula2.is_none() {
        out.push_str("/>");
        return out;
    }
    out.push('>');
    for (name, formula) in [("formula1", formula1), ("formula2", formula2)] {
        if let Some(formula) = formula {
            out.push_str(&format!(
                "<{prefix}{name}>{}</{prefix}{name}>",
                formula_text(&formula)
            ));
        }
    }
    out.push_str(&format!("</{prefix}dataValidation>"));
    out
}

/// A `dataValidations` or `extLst` element with where its validations sit.
struct Fragment<'s> {
    source: &'s str,
    extension: bool,
    groups: Vec<Group>,
    rules: Vec<Rule>,
    /// Children of the root, which are the `ext` of an extension list.
    children: usize,
}

struct Group {
    span: Range<usize>,
    /// Where the end tag starts; the end of `span` for an element without one.
    content_end: usize,
    prefix: String,
    count: Option<Range<usize>>,
    /// The `ext` around it, when it holds nothing else.
    ext: Option<Range<usize>>,
}

/// Cells of a rule and, where they differ, the formulas it has there.
type Part<'a> = (&'a [CellRange], Vec<Option<Cow<'a, str>>>);

struct Rule {
    group: usize,
    span: Range<usize>,
    /// Where the element's name ends, and the number [`numbered`] gave it.
    name_end: usize,
    number: Option<u32>,
    uid: Option<Range<usize>>,
    sqref: Option<(Range<usize>, String)>,
    formulas: Vec<Text>,
    /// Typed entries Excel writes apart, since one of them holds a comma.
    listed: Option<String>,
    options: DataValidationRule,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum Content {
    First,
    Second,
    Sqref,
    Listed,
}

struct Text {
    content: Content,
    span: Range<usize>,
    value: String,
}

impl<'s> Fragment<'s> {
    fn read(source: &'s str, extension: bool) -> Result<Self, ParseError> {
        let mut fragment = Self {
            source,
            extension,
            groups: Vec::new(),
            rules: Vec::new(),
            children: 0,
        };
        let (mut reader, offset) = xml_reader(source);
        let mut stack: Vec<Vec<u8>> = Vec::new();
        let mut text: Option<Text> = None;
        let mut group: Option<Group> = None;
        let mut rule: Option<Rule> = None;
        // the `ext` being read: where it starts, its children and its first group
        let mut ext = (0, 0, 0);
        loop {
            let start = offset + reader.buffer_position() as usize;
            let event = reader.read_event().map_err(xml_err)?;
            let end = offset + reader.buffer_position() as usize;
            match event {
                Event::Start(ref element) | Event::Empty(ref element) => {
                    if text.is_some() {
                        return Err(unreadable());
                    }
                    let empty = matches!(event, Event::Empty(_));
                    let name = local_name(element);
                    match stack.len() {
                        1 => {
                            fragment.children += 1;
                            ext = (start, 0, fragment.groups.len());
                        }
                        2 => ext.1 += 1,
                        _ => {}
                    }
                    if name == ELEMENT.as_bytes() && group.is_none() {
                        group = Some(Group {
                            span: start..end,
                            content_end: end,
                            prefix: prefix_of(element),
                            count: span_of(source, element, b"count")?,
                            ext: None,
                        });
                        if empty {
                            fragment.groups.extend(group.take());
                        }
                    } else if name == b"dataValidation" && group.is_some() && rule.is_none() {
                        rule = Some(Rule::open(
                            source,
                            element,
                            fragment.groups.len(),
                            start..end,
                            extension,
                        )?);
                        if empty {
                            fragment.rules.extend(rule.take());
                        }
                    }
                    if empty {
                        continue;
                    }
                    let parent = |name: &[u8]| stack.last().is_some_and(|last| last == name);
                    let content = match name.as_slice() {
                        _ if rule.is_none() => None,
                        b"formula1" if !extension => Some(Content::First),
                        b"formula2" if !extension => Some(Content::Second),
                        b"f" if parent(b"formula1") => Some(Content::First),
                        b"f" if parent(b"formula2") => Some(Content::Second),
                        b"sqref" if extension => Some(Content::Sqref),
                        b"list" => Some(Content::Listed),
                        _ => None,
                    };
                    text = content.map(|content| Text {
                        content,
                        span: end..end,
                        value: String::new(),
                    });
                    stack.push(name);
                    if stack.len() > MAX_DEPTH {
                        return Err(ParseError::DepthExceeded);
                    }
                }
                Event::Text(value) => {
                    if let Some(text) = &mut text {
                        text.value
                            .push_str(&value.xml10_content().map_err(xml_err)?);
                    }
                }
                Event::CData(value) => {
                    if let Some(text) = &mut text {
                        text.value
                            .push_str(&value.xml10_content().map_err(xml_err)?);
                    }
                }
                Event::GeneralRef(reference) => {
                    if let Some(text) = &mut text {
                        let name = reference.decode().map_err(xml_err)?;
                        text.value.push_str(&resolve_entity(&name)?);
                    }
                }
                Event::End(element) => {
                    let name = element.local_name();
                    if stack.pop().as_deref() != Some(name.as_ref()) {
                        return Err(unreadable());
                    }
                    if let (Some(mut text), Some(rule)) = (text.take(), rule.as_mut()) {
                        text.span.end = start;
                        match text.content {
                            Content::Sqref => rule.sqref = Some((text.span, text.value)),
                            Content::Listed => rule.listed = Some(text.value),
                            Content::First | Content::Second => rule.formulas.push(text),
                        }
                    }
                    if name.as_ref() == b"dataValidation"
                        && let Some(mut rule) = rule.take()
                    {
                        rule.span.end = end;
                        fragment.rules.push(rule);
                    } else if name.as_ref() == ELEMENT.as_bytes()
                        && let Some(mut group) = group.take()
                    {
                        group.content_end = start;
                        group.span.end = end;
                        fragment.groups.push(group);
                    }
                    if stack.len() == 1 && ext.1 == 1 && fragment.groups.len() == ext.2 + 1 {
                        fragment.groups[ext.2].ext = Some(ext.0..end);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        if !stack.is_empty() || rule.is_some() || group.is_some() {
            return Err(unreadable());
        }
        Ok(fragment)
    }

    fn validations(&self) -> Vec<SheetDataValidation> {
        self.rules
            .iter()
            .filter_map(|rule| self.validation(rule))
            .collect()
    }

    fn numbered_validations(&self) -> Vec<(u32, SheetDataValidation)> {
        self.rules
            .iter()
            .filter_map(|rule| Some((rule.number?, self.validation(rule)?)))
            .collect()
    }

    fn validation(&self, rule: &Rule) -> Option<SheetDataValidation> {
        let ranges = rule
            .sqref
            .iter()
            .flat_map(|(_, text)| text.split_whitespace())
            .filter_map(cells)
            .collect::<Vec<_>>();
        (!ranges.is_empty()).then(|| SheetDataValidation {
            ranges,
            rule: rule.read(),
            extension: self.extension,
        })
    }

    /// The element without the cells of `cuts` in its rules, with what is `left`
    /// of a numbered one in its place and with `added` after them; empty when
    /// nothing is left, `None` when it stays as it is.
    fn edited(
        &self,
        cuts: &[CellRange],
        added: &[Placed],
        taken: &BTreeMap<u32, (usize, String)>,
        names: FormulaNames<'_>,
    ) -> Result<Option<Vec<u8>>, ParseError> {
        let mut edits: Vec<(Range<usize>, String)> = Vec::new();
        let mut left = vec![0_usize; self.groups.len()];
        let mut changed = vec![false; self.groups.len()];
        for rule in &self.rules {
            let edited = match rule.number {
                Some(number) => Some(taken.get(&number).cloned().ok_or_else(unreadable)?),
                None => rule.carved(self.source, cuts)?,
            };
            match edited {
                None => left[rule.group] += 1,
                Some((pieces, text)) => {
                    left[rule.group] += pieces;
                    changed[rule.group] = true;
                    edits.push((rule.span.clone(), text));
                }
            }
        }
        let last = self.groups.len().checked_sub(1);
        if !added.is_empty()
            && let Some(last) = last
        {
            left[last] += added.len();
            changed[last] = true;
        }
        let mut dropped = 0;
        for (index, group) in self.groups.iter().enumerate() {
            if !changed[index] {
                continue;
            }
            if left[index] == 0 {
                let span = group.ext.as_ref().unwrap_or(&group.span);
                edits.retain(|(edit, _)| edit.start < span.start || edit.end > span.end);
                dropped += usize::from(!self.extension || group.ext.is_some());
                edits.push((span.clone(), String::new()));
                continue;
            }
            let rules = if Some(index) == last {
                added
                    .iter()
                    .map(|rule| rule_xml(rule, &group.prefix, names))
                    .collect::<String>()
            } else {
                String::new()
            };
            if let Some(count) = &group.count {
                edits.push((count.clone(), left[index].to_string()));
            }
            if group.content_end == group.span.end {
                edits.push((
                    group.span.end - "/>".len()..group.span.end,
                    format!(">{rules}</{}{ELEMENT}>", group.prefix),
                ));
            } else if !rules.is_empty() {
                edits.push((group.content_end..group.content_end, rules));
            }
        }
        if dropped > 0 && (!self.extension || dropped == self.children) {
            return Ok(Some(Vec::new()));
        }
        Ok(splice(self.source, edits))
    }
}

impl Rule {
    fn open(
        source: &str,
        element: &BytesStart<'_>,
        group: usize,
        span: Range<usize>,
        extension: bool,
    ) -> Result<Self, ParseError> {
        let sqref = if extension {
            None
        } else {
            span_of(source, element, b"sqref")?.map(|span| (span.clone(), source[span].to_owned()))
        };
        // the attribute with its name and the space before it
        let uid = span_of(source, element, b"uid")?.and_then(|value| {
            let start = source[span.start..value.start].rfind(char::is_whitespace)?;
            Some(span.start + start..value.end + 1)
        });
        let text = |name: &[u8]| -> Result<Option<String>, ParseError> {
            Ok(attr(element, name)?
                .map(|text| unescape_name(&text))
                .filter(|text| !text.is_empty()))
        };
        let flag = |name: &[u8]| -> Result<bool, ParseError> {
            Ok(attr(element, name)?.is_some_and(|value| matches!(value.trim(), "1" | "true")))
        };
        let kind = attr(element, b"type")?
            .and_then(|kind| DataValidationType::parse(&kind))
            .unwrap_or(DataValidationType::Any);
        let number = attr(element, NUMBER.as_bytes())?.and_then(|number| number.parse().ok());
        Ok(Self {
            group,
            name_end: span.start + 1 + element.name().as_ref().len(),
            number,
            span,
            uid,
            sqref,
            formulas: Vec::new(),
            listed: None,
            options: DataValidationRule {
                kind,
                operator: if kind.compares() {
                    attr(element, b"operator")?
                        .and_then(|operator| DataValidationOperator::parse(&operator))
                        .or(Some(DataValidationOperator::Between))
                } else {
                    None
                },
                values: Vec::new(),
                formula1: None,
                formula2: None,
                allow_blank: flag(b"allowBlank")?,
                in_cell_dropdown: !flag(b"showDropDown")?,
                show_input_message: flag(b"showInputMessage")?,
                show_error_message: flag(b"showErrorMessage")?,
                error_style: attr(element, b"errorStyle")?
                    .and_then(|style| DataValidationErrorStyle::parse(&style))
                    .unwrap_or_default(),
                error_title: text(b"errorTitle")?,
                error: text(b"error")?,
                prompt_title: text(b"promptTitle")?,
                prompt: text(b"prompt")?,
            },
        })
    }

    fn read(&self) -> DataValidationRule {
        let mut rule = self.options.clone();
        let formula = |content: Content| {
            self.formulas
                .iter()
                .find(|text| text.content == content && !text.value.trim().is_empty())
                .map(|text| text.value.trim().to_owned())
        };
        rule.formula1 = formula(Content::First);
        rule.formula2 = formula(Content::Second);
        if rule.kind == DataValidationType::List {
            if let Some(listed) = &self.listed {
                rule.values = quoted_entries(listed);
            } else if let Some(text) = rule.formula1.as_deref().and_then(quoted) {
                rule.values = text
                    .split(',')
                    .map(|value| value.trim().to_owned())
                    .collect();
            }
            if !rule.values.is_empty() {
                rule.formula1 = None;
            }
        }
        rule
    }

    /// How many elements the rule is without the cells of `cuts`, and their
    /// markup; `None` when it shares no cell with them.
    fn carved(
        &self,
        source: &str,
        cuts: &[CellRange],
    ) -> Result<Option<(usize, String)>, ParseError> {
        let Some((_, text)) = &self.sqref else {
            return Ok(None);
        };
        let ranges = text
            .split_whitespace()
            .map(cells)
            .collect::<Option<Vec<_>>>()
            .ok_or_else(unreadable)?;
        let formulas = self
            .formulas
            .iter()
            .map(|text| text.value.as_str())
            .collect::<Vec<_>>();
        let Some(pieces) = carve(&ranges, cuts, &formulas) else {
            return Ok(None);
        };
        let mut parts = Vec::with_capacity(pieces.len());
        for piece in &pieces {
            let mut formulas = Vec::with_capacity(self.formulas.len());
            for text in &self.formulas {
                formulas.push(piece.formula(&text.value)?.map(Cow::Owned));
            }
            parts.push((piece.ranges.as_slice(), formulas));
        }
        self.repeated(source, &parts).map(Some)
    }

    /// The rule's element once for each of `blocks`, of this rule as the session has it now.
    fn on_blocks(
        &self,
        source: &str,
        blocks: &[Placed],
        names: FormulaNames<'_>,
    ) -> Result<(usize, String), ParseError> {
        let blocks = blocks.iter().map(|block| {
            let texts = self.formulas.iter();
            let moved = texts.map(|text| {
                let now = match text.content {
                    Content::First => block.rule.formula1.as_deref(),
                    _ => block.rule.formula2.as_deref(),
                };
                now.filter(|now| *now != text.value.trim())
                    .map(|now| excel_formula(now, names))
            });
            (block.ranges.as_slice(), moved.collect::<Vec<_>>())
        });
        self.repeated(source, &blocks.collect::<Vec<_>>())
    }

    /// The rule's element once for each of `pieces`: the ranges it has there, and in place of its
    /// formulas those that are given.
    fn repeated(&self, source: &str, pieces: &[Part<'_>]) -> Result<(usize, String), ParseError> {
        let (sqref_span, _) = self.sqref.as_ref().ok_or_else(unreadable)?;
        let element = &source[self.span.clone()];
        let within = |span: &Range<usize>| span.start - self.span.start..span.end - self.span.start;
        let mut out = String::new();
        for (index, (ranges, formulas)) in pieces.iter().enumerate() {
            let mut edits = vec![(within(sqref_span), sqref(ranges))];
            for (text, moved) in self.formulas.iter().zip(formulas) {
                if let Some(moved) = moved {
                    edits.push((within(&text.span), formula_text(moved)));
                }
            }
            if index > 0
                && let Some(uid) = &self.uid
            {
                edits.push((within(uid), String::new()));
            }
            let bytes = splice(element, edits).unwrap_or_default();
            out.push_str(std::str::from_utf8(&bytes).map_err(|_| unreadable())?);
        }
        Ok((pieces.len(), out))
    }
}

/// The cells `text` names: `A1`, `A1:B4`, or the whole columns `A:B` or rows `1:4`.
fn cells(text: &str) -> Option<CellRange> {
    CellRange::parse_a1(text)
        .ok()
        .or_else(|| Some(ColumnRange::parse_a1(text).ok()?.cell_range()))
        .or_else(|| Some(RowRange::parse_a1(text).ok()?.cell_range()))
        .map(plain)
}

fn plain(range: CellRange) -> CellRange {
    CellRange::new(
        CellRef::new(range.start.row, range.start.col),
        CellRef::new(range.end.row, range.end.col),
    )
}

fn prefix_of(element: &BytesStart<'_>) -> String {
    let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
    match name.split_once(':') {
        Some((prefix, _)) => format!("{prefix}:"),
        None => String::new(),
    }
}

fn span_of(
    source: &str,
    element: &BytesStart<'_>,
    name: &[u8],
) -> Result<Option<Range<usize>>, ParseError> {
    Ok(attribute_span(source, element, name)
        .map_err(|_| unreadable())?
        .map(|(span, _)| span))
}

/// The content of a formula that is one quoted text.
fn quoted(formula: &str) -> Option<String> {
    let inner = formula.strip_prefix('"')?.strip_suffix('"')?;
    let text = inner.replace("\"\"", "\u{0}");
    (!text.contains('"')).then(|| text.replace('\u{0}', "\""))
}

/// Comma separated entries, where a quoted one may hold a comma.
fn quoted_entries(text: &str) -> Vec<String> {
    let mut entries = vec![String::new()];
    let mut chars = text.chars().peekable();
    let mut inside = false;
    while let Some(ch) = chars.next() {
        let entry = entries.last_mut().expect("never empty");
        match ch {
            '"' if inside && chars.peek() == Some(&'"') => {
                chars.next();
                entry.push('"');
            }
            '"' => inside = !inside,
            ',' if !inside => entries.push(String::new()),
            _ => entry.push(ch),
        }
    }
    entries
        .into_iter()
        .map(|entry| entry.trim().to_owned())
        .collect()
}

#[cfg(test)]
#[path = "data_validations_tests.rs"]
mod tests;
