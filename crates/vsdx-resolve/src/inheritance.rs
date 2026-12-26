use std::cell::RefCell;
use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use vsdx_parse::{
    Cell, Row, Section, Shape, ShapeChild, Sheet, SheetChild, TextToken, VsdxPackage,
};

use crate::text::row_cells;
use crate::{
    Lookup, Provenance, ResolveError, ResolvedCell, ResolvedRow, ResolvedSection, ResolvedShape,
    ResolvedTextToken,
};

const MAX_INHERITANCE_DEPTH: usize = 64;
const GEOMETRY_SECTION_CONTROLS: [&str; 3] = ["NoFill", "NoLine", "NoShow"];
/// Documented Geometry cells that steer editing gestures, not rendering.
const GEOMETRY_SECTION_EDITING_CELLS: [&str; 2] = ["NoSnap", "NoQuickDrag"];

pub struct Resolver<'a> {
    package: &'a VsdxPackage,
    defaults: BTreeMap<String, Cell>,
    /// Per-page `shape id -> shape`, built on the first `resolve_shape` for a page
    /// so repeated lookups do not re-walk the page's shape tree.
    shape_index: RefCell<HashMap<String, HashMap<u32, &'a Shape>>>,
}
impl<'a> Resolver<'a> {
    pub fn new(package: &'a VsdxPackage) -> Self {
        Self {
            package,
            defaults: documented_display_defaults(),
            shape_index: RefCell::new(HashMap::new()),
        }
    }
    pub fn with_defaults(mut self, defaults: impl IntoIterator<Item = Cell>) -> Self {
        self.defaults
            .extend(defaults.into_iter().map(|c| (c.name.clone(), c)));
        self
    }
    pub fn package(&self) -> &'a VsdxPackage {
        self.package
    }
    pub fn resolve_shape(
        &self,
        page_part: &str,
        shape_id: u32,
    ) -> Result<ResolvedShape, ResolveError> {
        let page_contents = self
            .package
            .page_contents
            .get(page_part)
            .ok_or_else(|| ResolveError::MissingPage(page_part.into()))?;
        let shape = self
            .indexed_shape(page_part, page_contents, shape_id)
            .ok_or(ResolveError::MissingShape(shape_id))?;
        let page = self
            .package
            .page_part_ids
            .get(page_part)
            .and_then(|id| self.package.page_sheets.get(id))
            .unwrap_or(page_contents);
        self.resolve_shape_ref(shape, page, page_contents)
    }
    fn indexed_shape(
        &self,
        page_part: &str,
        page_contents: &'a Sheet,
        shape_id: u32,
    ) -> Option<&'a Shape> {
        if let Some(shapes) = self.shape_index.borrow().get(page_part) {
            return shapes.get(&shape_id).copied();
        }
        let mut index = self.shape_index.borrow_mut();
        let shapes = index
            .entry(page_part.to_owned())
            .or_insert_with(|| index_shape_tree(page_contents));
        shapes.get(&shape_id).copied()
    }
    pub fn resolve_shape_in_sheet(
        &self,
        shape: &Shape,
        sheet: &Sheet,
    ) -> Result<ResolvedShape, ResolveError> {
        self.resolve_shape_ref(shape, sheet, sheet)
    }
    /// Resolves a page or document ShapeSheet with document-level inheritance.
    pub fn resolve_sheet(&self, sheet: &Sheet) -> Result<ResolvedShape, ResolveError> {
        let shape = Shape {
            id: 0,
            name: None,
            name_u: None,
            shape_type: None,
            master: None,
            master_shape: None,
            line_style: style_attribute(sheet, "LineStyle"),
            fill_style: style_attribute(sheet, "FillStyle"),
            text_style: style_attribute(sheet, "TextStyle"),
            children: sheet
                .children
                .iter()
                .filter_map(|child| match child {
                    SheetChild::Cell(cell) => Some(ShapeChild::Cell(cell.clone())),
                    SheetChild::Section(section) => Some(ShapeChild::Section(section.clone())),
                    _ => None,
                })
                .collect(),
            del: false,
            other_attrs: Vec::new(),
        };
        self.resolve_shape_ref(&shape, sheet, sheet)
    }
    pub fn resolve_page_shapes(
        &self,
        page_part: &str,
    ) -> Result<BTreeMap<u32, ResolvedShape>, ResolveError> {
        let page_contents = self
            .package
            .page_contents
            .get(page_part)
            .ok_or_else(|| ResolveError::MissingPage(page_part.into()))?;
        let page = self
            .package
            .page_part_ids
            .get(page_part)
            .and_then(|id| self.package.page_sheets.get(id))
            .unwrap_or(page_contents);
        let mut shapes = BTreeMap::new();
        for shape in page_contents.shapes() {
            self.resolve_page_shape_tree(shape, page, page_contents, &mut shapes)?;
        }
        Ok(shapes)
    }
    fn resolve_page_shape_tree(
        &self,
        shape: &Shape,
        page: &Sheet,
        lookup: &Sheet,
        shapes: &mut BTreeMap<u32, ResolvedShape>,
    ) -> Result<(), ResolveError> {
        shapes.insert(shape.id, self.resolve_shape_ref(shape, page, lookup)?);
        for child in shape.shapes() {
            self.resolve_page_shape_tree(child, page, lookup, shapes)?;
        }
        Ok(())
    }
    /// `lookup` locates enclosing groups for `MasterShape=` resolution.
    pub fn resolve_text_in_context(
        &self,
        shape: &Shape,
        lookup: &Sheet,
        resolved: &ResolvedShape,
    ) -> Result<Vec<ResolvedTextToken>, ResolveError> {
        let masters = self.master_chain(shape, lookup)?;
        let tokens = shape
            .text()
            .or_else(|| masters.iter().find_map(|(_, master)| master.text()));
        Ok(tokens
            .unwrap_or_default()
            .iter()
            .map(|token| match token {
                TextToken::Literal(value) => ResolvedTextToken::Literal(value.clone()),
                TextToken::CharacterRun(index) => ResolvedTextToken::CharacterRun {
                    index: *index,
                    properties: row_cells(resolved, "Character", *index),
                },
                TextToken::ParagraphRun(index) => ResolvedTextToken::ParagraphRun {
                    index: *index,
                    properties: row_cells(resolved, "Paragraph", *index),
                },
                TextToken::Tab(index) => ResolvedTextToken::Tab {
                    index: *index,
                    properties: row_cells(resolved, "Tabs", *index),
                },
                TextToken::Field(index) => ResolvedTextToken::Field {
                    index: *index,
                    properties: row_cells(resolved, "Field", *index),
                },
            })
            .collect())
    }
    /// `page` supplies inherited cell values, `lookup` locates enclosing groups.
    fn resolve_shape_ref(
        &self,
        shape: &Shape,
        page: &Sheet,
        lookup: &Sheet,
    ) -> Result<ResolvedShape, ResolveError> {
        if shape.del {
            return Ok(ResolvedShape {
                deleted: true,
                ..Default::default()
            });
        }
        let masters = self.master_chain(shape, lookup)?;
        let styles = self.style_chains(shape, &masters)?;
        let mut names = HashSet::new();
        for source in std::iter::once(shape as &dyn HasCells)
            .chain(masters.iter().map(|(_, s)| *s as &dyn HasCells))
            .chain(
                styles
                    .iter()
                    .flat_map(|(_, sheets)| sheets.iter().map(|s| *s as &dyn HasCells)),
            )
            .chain(std::iter::once(page as &dyn HasCells))
            .chain(
                self.package
                    .document_sheet
                    .iter()
                    .map(|s| s as &dyn HasCells),
            )
        {
            names.extend(source.cells().map(|c| c.name.clone()));
        }
        names.extend(self.defaults.keys().cloned());
        let mut out = ResolvedShape::default();
        for name in names {
            out.cells.insert(
                name.clone(),
                self.resolve_cell(shape, &masters, &styles, page, &name),
            );
        }
        let mut sections = HashSet::new();
        for source in std::iter::once(shape as &dyn HasSections)
            .chain(masters.iter().map(|(_, s)| *s as &dyn HasSections))
            .chain(
                styles
                    .iter()
                    .flat_map(|(_, sheets)| sheets.iter().map(|s| *s as &dyn HasSections)),
            )
            .chain(std::iter::once(page as &dyn HasSections))
            .chain(
                self.package
                    .document_sheet
                    .iter()
                    .map(|s| s as &dyn HasSections),
            )
        {
            sections.extend(
                source
                    .sections()
                    .map(|s| (s.name.clone(), s.index.unwrap_or(0))),
            );
        }
        for (section, index) in sections {
            out.sections.insert(
                crate::section_key(&section, Some(index)),
                self.resolve_section(shape, &masters, &styles, page, &section, index),
            );
        }
        Ok(out)
    }
    /// `lookup` is the shape-lookup sheet holding `shape` for group traversal.
    fn master_chain(
        &self,
        shape: &Shape,
        lookup: &Sheet,
    ) -> Result<Vec<(Provenance, &'a Shape)>, ResolveError> {
        let mut out = Vec::new();
        let mut current = shape;
        let mut current_sheet = lookup;
        let mut seen = HashSet::new();
        for depth in 0..MAX_INHERITANCE_DEPTH {
            let (master_id, master_shape, own_master) = match (current.master, current.master_shape)
            {
                (Some(master_id), master_shape) => (master_id, master_shape, true),
                (None, Some(master_shape)) => {
                    let Some(master_id) = enclosing_master(current_sheet, current.id)? else {
                        return Ok(out);
                    };
                    (master_id, Some(master_shape), false)
                }
                (None, None) => return Ok(out),
            };
            let Some(path) = self
                .package
                .master_part_ids
                .iter()
                .find_map(|(path, id)| (*id == master_id).then_some(path))
            else {
                return Err(ResolveError::MissingMaster(master_id));
            };
            let Some(sheet) = self.package.master_contents.get(path) else {
                return Err(ResolveError::MissingMaster(master_id));
            };
            let (next, provenance) = if own_master {
                let root = sheet.shapes().next();
                match master_shape.and_then(|id| root.and_then(|root| find_shape_in(root, id))) {
                    Some(shape) => (Some(shape), Provenance::MasterShape),
                    None => (root, Provenance::Master),
                }
            } else {
                (
                    master_shape.and_then(|id| find_shape(sheet, id)),
                    Provenance::MasterShape,
                )
            };
            let Some(next) = next else {
                return Err(ResolveError::MissingMaster(master_id));
            };
            if !seen.insert((master_id, next.id)) {
                return Err(ResolveError::Cycle(format!(
                    "master {master_id}/{}",
                    next.id
                )));
            }
            out.push((provenance, next));
            current = next;
            current_sheet = sheet;
            if depth + 1 == MAX_INHERITANCE_DEPTH {
                return Err(ResolveError::Cycle("maximum inheritance depth".into()));
            }
        }
        unreachable!()
    }
    fn style_chains(
        &self,
        shape: &Shape,
        masters: &[(Provenance, &'a Shape)],
    ) -> Result<Vec<(Provenance, Vec<&'a Sheet>)>, ResolveError> {
        let inherited = |select: fn(&Shape) -> Option<u32>| {
            select(shape).or_else(|| masters.iter().find_map(|(_, master)| select(master)))
        };
        [
            (inherited(|shape| shape.line_style), Provenance::StyleLine),
            (inherited(|shape| shape.fill_style), Provenance::StyleFill),
            (inherited(|shape| shape.text_style), Provenance::StyleText),
        ]
        .into_iter()
        .map(|(id, provenance)| self.style_chain(id).map(|chain| (provenance, chain)))
        .collect()
    }
    fn style_chain(&self, mut id: Option<u32>) -> Result<Vec<&'a Sheet>, ResolveError> {
        let mut out = Vec::new();
        let mut seen = HashSet::new();
        while let Some(current) = id {
            if !seen.insert(current) {
                return Err(ResolveError::Cycle(format!("style {current}")));
            }
            let Some(sheet) = self
                .package
                .style_sheets
                .iter()
                .find(|s| s.id == Some(current))
            else {
                break;
            };
            out.push(sheet);
            id = based_on(sheet);
        }
        Ok(out)
    }
    fn resolve_cell(
        &self,
        shape: &Shape,
        masters: &[(Provenance, &'a Shape)],
        styles: &[(Provenance, Vec<&'a Sheet>)],
        page: &Sheet,
        name: &str,
    ) -> Lookup {
        let mut sources: Vec<(Provenance, Option<&Cell>)> =
            vec![(Provenance::Local, shape.cells().find(|c| c.name == name))];
        sources.extend(
            masters
                .iter()
                .map(|(p, s)| (*p, s.cells().find(|c| c.name == name))),
        );
        if let Some(owner) = style_owner(name)
            && let Some((p, chain)) = styles.iter().find(|(p, _)| *p == owner)
        {
            sources.extend(
                chain
                    .iter()
                    .map(|s| (*p, s.cells().find(|c| c.name == name))),
            );
        }
        sources.push((Provenance::Page, page.cells().find(|c| c.name == name)));
        sources.push((
            Provenance::Document,
            self.package
                .document_sheet
                .as_ref()
                .and_then(|s| s.cells().find(|c| c.name == name)),
        ));
        let mut inherited = None;
        for (provenance, cell) in sources {
            if let Some(cell) = cell {
                if cell
                    .formula
                    .as_deref()
                    .is_some_and(|formula| formula.eq_ignore_ascii_case("Inh"))
                {
                    inherited.get_or_insert_with(|| ResolvedCell {
                        cell: cell.clone(),
                        provenance,
                    });
                    continue;
                }
                return found(cell, provenance);
            }
        }
        self.defaults
            .get(name)
            .map(|cell| ResolvedCell {
                cell: cell.clone(),
                provenance: Provenance::Default,
            })
            .map(Lookup::Found)
            .or_else(|| inherited.map(Lookup::Found))
            .unwrap_or(Lookup::Absent)
    }
    fn resolve_section(
        &self,
        shape: &Shape,
        masters: &[(Provenance, &'a Shape)],
        styles: &[(Provenance, Vec<&'a Sheet>)],
        page: &Sheet,
        name: &str,
        index: u32,
    ) -> ResolvedSection {
        let mut sources: Vec<(Provenance, Option<&Section>)> = vec![(
            Provenance::Local,
            shape
                .sections()
                .find(|s| s.name == name && s.index.unwrap_or(0) == index),
        )];
        sources.extend(masters.iter().map(|(p, s)| {
            (
                *p,
                s.sections()
                    .find(|v| v.name == name && v.index.unwrap_or(0) == index),
            )
        }));
        if (name == "Character" || name == "Paragraph" || name == "Tabs" || name == "Field")
            && let Some((p, chain)) = styles.iter().find(|(p, _)| *p == Provenance::StyleText)
        {
            sources.extend(chain.iter().map(|s| {
                (
                    *p,
                    s.sections()
                        .find(|v| v.name == name && v.index.unwrap_or(0) == index),
                )
            }));
        }
        sources.push((
            Provenance::Page,
            page.sections()
                .find(|s| s.name == name && s.index.unwrap_or(0) == index),
        ));
        sources.push((
            Provenance::Document,
            self.package.document_sheet.as_ref().and_then(|s| {
                s.sections()
                    .find(|s| s.name == name && s.index.unwrap_or(0) == index)
            }),
        ));
        if let Some(position) = sources
            .iter()
            .position(|(_, section)| section.is_some_and(|section| section.del))
        {
            if position == 0 {
                return ResolvedSection {
                    name: name.into(),
                    index: sources
                        .iter()
                        .find_map(|(_, section)| section.and_then(|section| section.index)),
                    deleted: true,
                    ..Default::default()
                };
            }
            sources.truncate(position);
        }
        let source_keys: Vec<Vec<String>> = sources
            .iter()
            .map(|(_, section)| section.map(row_keys).unwrap_or_default())
            .collect();
        let mut keys = Vec::new();
        for section_keys in &source_keys {
            for key in section_keys {
                if !keys.contains(key) {
                    keys.push(key.clone());
                }
            }
        }
        let (controls, unsupported_controls) = resolve_geometry_controls(name, &sources);
        let mut out = ResolvedSection {
            name: name.into(),
            index: sources
                .iter()
                .find_map(|(_, section)| section.and_then(|section| section.index)),
            unsupported_controls,
            controls,
            ..Default::default()
        };
        for key in keys {
            let rows: Vec<(Provenance, Option<&Row>)> = sources
                .iter()
                .zip(source_keys.iter())
                .map(|((p, section), section_keys)| {
                    (
                        *p,
                        section.and_then(|s| {
                            section_keys
                                .iter()
                                .zip(s.rows())
                                .find(|(row_key, _)| row_key.as_str() == key.as_str())
                                .map(|(_, row)| row)
                        }),
                    )
                })
                .collect();
            let row = rows.iter().find_map(|(_, row)| *row);
            let Some(row) = row else { continue };
            let resolved_key = resolved_row_key(&key, &out.rows);
            if row.del {
                out.rows.insert(
                    resolved_key.clone(),
                    ResolvedRow {
                        key: resolved_key.clone(),
                        deleted: true,
                        ..Default::default()
                    },
                );
                out.row_order.push(resolved_key);
                continue;
            }
            let mut names = HashSet::new();
            for (_, row) in rows
                .iter()
                .filter(|(_, row)| row.is_none_or(|row| !row.del))
            {
                if let Some(row) = row {
                    names.extend(row.cells().map(|c| c.name.clone()));
                }
            }
            let mut cells = BTreeMap::new();
            for cell_name in names {
                let mut inherited = None;
                let mut lookup = None;
                for (provenance, row) in rows
                    .iter()
                    .filter(|(_, row)| row.is_none_or(|row| !row.del))
                {
                    let Some(cell) =
                        row.and_then(|row| row.cells().find(|cell| cell.name == cell_name))
                    else {
                        continue;
                    };
                    if cell
                        .formula
                        .as_deref()
                        .is_some_and(|formula| formula.eq_ignore_ascii_case("Inh"))
                    {
                        inherited.get_or_insert_with(|| found(cell, *provenance));
                        continue;
                    }
                    lookup = Some(found(cell, *provenance));
                    break;
                }
                let lookup = lookup.or(inherited);
                cells.insert(cell_name, lookup.unwrap_or(Lookup::Absent));
            }
            out.rows.insert(
                resolved_key.clone(),
                ResolvedRow {
                    key: resolved_key.clone(),
                    deleted: false,
                    row_type: row.row_type.clone(),
                    cells,
                },
            );
            out.row_order.push(resolved_key);
        }
        out
    }
}

fn resolve_geometry_controls(
    name: &str,
    sources: &[(Provenance, Option<&Section>)],
) -> (crate::GeometrySectionControls, Vec<String>) {
    if name != "Geometry" {
        return (crate::GeometrySectionControls::default(), Vec::new());
    }
    let names = sources
        .iter()
        .filter_map(|(_, section)| *section)
        .flat_map(|section| &section.children)
        .filter_map(|child| match child {
            vsdx_parse::SectionChild::Unknown(cell)
                if cell.name.rsplit(':').next() == Some("Cell") =>
            {
                cell.attributes
                    .iter()
                    .find_map(|(name, value)| (name == "N").then_some(value.as_str()))
            }
            _ => None,
        })
        .collect::<BTreeSet<_>>();
    let mut active = [false; GEOMETRY_SECTION_CONTROLS.len()];
    let mut unsupported = Vec::new();
    for control in names {
        for (_, section) in sources {
            let Some(section) = section else { continue };
            let Some(cell) = section.children.iter().find_map(|child| match child {
                vsdx_parse::SectionChild::Unknown(cell)
                    if cell.name.rsplit(':').next() == Some("Cell")
                        && cell
                            .attributes
                            .iter()
                            .any(|(key, value)| key == "N" && value == control) =>
                {
                    Some(cell)
                }
                _ => None,
            }) else {
                continue;
            };
            let attribute = |name: &str| {
                cell.attributes
                    .iter()
                    .find_map(|(key, value)| (key == name).then_some(value.as_str()))
            };
            if attribute("F").is_some_and(|formula| formula.eq_ignore_ascii_case("Inh")) {
                continue;
            }
            if attribute("Del") == Some("1") {
                break;
            }
            if let Some(index) = GEOMETRY_SECTION_CONTROLS
                .iter()
                .position(|name| *name == control)
            {
                match evaluate_control(attribute("F").or_else(|| attribute("V"))) {
                    Some(value) => active[index] = value,
                    None => unsupported.push(control.to_owned()),
                }
            } else if !GEOMETRY_SECTION_EDITING_CELLS.contains(&control) {
                unsupported.push(control.to_owned());
            }
            break;
        }
    }
    let [no_fill, no_line, no_show] = active;
    (
        crate::GeometrySectionControls {
            no_fill,
            no_line,
            no_show,
        },
        unsupported,
    )
}

/// Evaluates a section control to active/inactive, or `None` when unevaluable.
fn evaluate_control(formula: Option<&str>) -> Option<bool> {
    let formula = formula?;
    if formula.eq_ignore_ascii_case("FALSE") {
        return Some(false);
    }
    if formula.eq_ignore_ascii_case("TRUE") {
        return Some(true);
    }
    vsdx_formula::evaluate_number(
        formula,
        vsdx_formula::Limits {
            max_depth: 256,
            max_nodes: 8192,
            max_tokens: 16384,
        },
        &mut |_| None,
    )
    .map(|value| value != 0.0)
}

/// Documented transform defaults: https://learn.microsoft.com/en-us/office/client-developer/visio/cells-visio-shapesheet-reference
fn documented_display_defaults() -> BTreeMap<String, Cell> {
    [
        ("LocPinX", "Width * 0.5"),
        ("LocPinY", "Height * 0.5"),
        ("TxtPinX", "Width * 0.5"),
        ("TxtPinY", "Height * 0.5"),
    ]
    .into_iter()
    .map(|(name, formula)| {
        (
            name.into(),
            Cell {
                name: name.into(),
                formula: Some(formula.into()),
                value: None,
                unit: None,
                del: false,
                other_attrs: Vec::new(),
            },
        )
    })
    .collect()
}

fn found(cell: &Cell, provenance: Provenance) -> Lookup {
    if cell.del {
        Lookup::Deleted
    } else {
        Lookup::Found(ResolvedCell {
            cell: cell.clone(),
            provenance,
        })
    }
}
/// Depth-first pre-order walk, first occurrence wins, matching `find_shape`.
fn index_shape_tree(sheet: &Sheet) -> HashMap<u32, &Shape> {
    fn visit<'s>(shape: &'s Shape, shapes: &mut HashMap<u32, &'s Shape>) {
        shapes.entry(shape.id).or_insert(shape);
        for child in shape.shapes() {
            visit(child, shapes);
        }
    }
    let mut shapes = HashMap::new();
    for shape in sheet.shapes() {
        visit(shape, &mut shapes);
    }
    shapes
}
fn find_shape(sheet: &Sheet, id: u32) -> Option<&Shape> {
    sheet.shapes().find_map(|shape| find_shape_in(shape, id))
}
fn find_shape_in(shape: &Shape, id: u32) -> Option<&Shape> {
    if shape.id == id {
        return Some(shape);
    }
    shape.shapes().find_map(|child| find_shape_in(child, id))
}
fn enclosing_master(sheet: &Sheet, shape_id: u32) -> Result<Option<u32>, ResolveError> {
    let mut parent = enclosing_shape(sheet, shape_id);
    let mut parents = None;
    let mut seen = HashSet::new();
    while let Some(group) = parent {
        if let Some(master) = group.master {
            return Ok(Some(master));
        }
        if !seen.insert(group.id) {
            return Err(ResolveError::Cycle(format!("group {}", group.id)));
        }
        parent = if seen.len() < MAX_INHERITANCE_DEPTH {
            enclosing_shape(sheet, group.id)
        } else {
            let index = parents.get_or_insert_with(|| enclosing_shapes(sheet));
            index.get(&group.id).copied()
        };
    }
    Ok(None)
}
fn enclosing_shapes(sheet: &Sheet) -> HashMap<u32, &Shape> {
    let mut parents = HashMap::new();
    let mut stack: Vec<_> = sheet.shapes().collect();
    stack.reverse();
    while let Some(shape) = stack.pop() {
        let start = stack.len();
        for child in shape.shapes() {
            parents.entry(child.id).or_insert(shape);
            stack.push(child);
        }
        stack[start..].reverse();
    }
    parents
}
fn enclosing_shape(sheet: &Sheet, id: u32) -> Option<&Shape> {
    sheet
        .shapes()
        .find_map(|shape| enclosing_shape_in(shape, id))
}
fn enclosing_shape_in(shape: &Shape, id: u32) -> Option<&Shape> {
    if shape.shapes().any(|child| child.id == id) {
        return Some(shape);
    }
    shape
        .shapes()
        .find_map(|child| enclosing_shape_in(child, id))
}
fn based_on(sheet: &Sheet) -> Option<u32> {
    sheet
        .other_attrs
        .iter()
        .find(|(name, _)| name == "BasedOn")
        .and_then(|(_, value)| value.parse().ok())
}
fn style_attribute(sheet: &Sheet, attribute: &str) -> Option<u32> {
    sheet
        .other_attrs
        .iter()
        .find(|(name, _)| name.eq_ignore_ascii_case(attribute))
        .and_then(|(_, value)| value.parse().ok())
}
/// Classifies style-owned cells per MS-VSDX 2.2.5; Geometry never inherits styles.
fn style_owner(name: &str) -> Option<Provenance> {
    const LINE: &[&str] = &[
        "LineColor",
        "LinePattern",
        "LineWeight",
        "LineCap",
        "BeginArrow",
        "EndArrow",
        "BeginArrowSize",
        "EndArrowSize",
        "LineColorTrans",
        "LinePatternTrans",
        "CompoundType",
        "Rounding",
        "LineGradientDir",
        "LineGradientAngle",
        "LineGradientEnabled",
    ];
    const FILL: &[&str] = &[
        "FillForegnd",
        "FillBkgnd",
        "FillPattern",
        "FillForegndTrans",
        "FillBkgndTrans",
        "FillGradientDir",
        "FillGradientAngle",
        "FillGradientEnabled",
        "FillGradientStops",
        "FillGradientStopCount",
        "ShdwForegnd",
        "ShdwForegndTrans",
        "ShdwBkgnd",
        "ShdwBkgndTrans",
        "ShdwPattern",
        "ShdwOffsetX",
        "ShdwOffsetY",
        "ShdwType",
        "ShdwObliqueAngle",
        "ShdwScaleFactor",
        "ShapeShdwType",
        "ShapeShdwOffsetX",
        "ShapeShdwOffsetY",
    ];
    const TEXT: &[&str] = &[
        "Char",
        "Para",
        "Text",
        "Font",
        "Color",
        "Size",
        "Style",
        "Case",
        "Pos",
        "FontScale",
        "Letterspace",
        "ColorTrans",
        "Locale",
        "HorzAlign",
        "IndFirst",
        "IndLeft",
        "IndRight",
        "SpLine",
        "SpBefore",
        "SpAfter",
        "BulletStr",
        "Bullet",
        "Flags",
        "VerticalAlign",
        "TxtPinX",
        "TxtPinY",
        "TxtWidth",
        "TxtHeight",
        "TxtAngle",
        "TxtLocPinX",
        "TxtLocPinY",
        "LeftMargin",
        "RightMargin",
        "TopMargin",
        "BottomMargin",
        "TextBkgnd",
        "DefaultTabStop",
        "TextDirection",
        "TextBlockVerticalAlign",
    ];
    if LINE.contains(&name) {
        Some(Provenance::StyleLine)
    } else if FILL.contains(&name) {
        Some(Provenance::StyleFill)
    } else if TEXT.contains(&name) {
        Some(Provenance::StyleText)
    } else {
        None
    }
}
trait HasCells {
    fn cells(&self) -> Box<dyn Iterator<Item = &Cell> + '_>;
}
impl HasCells for Shape {
    fn cells(&self) -> Box<dyn Iterator<Item = &Cell> + '_> {
        Box::new(self.cells())
    }
}
impl HasCells for Sheet {
    fn cells(&self) -> Box<dyn Iterator<Item = &Cell> + '_> {
        Box::new(self.cells())
    }
}
trait HasSections {
    fn sections(&self) -> Box<dyn Iterator<Item = &Section> + '_>;
}
impl HasSections for Shape {
    fn sections(&self) -> Box<dyn Iterator<Item = &Section> + '_> {
        Box::new(self.sections())
    }
}
impl HasSections for Sheet {
    fn sections(&self) -> Box<dyn Iterator<Item = &Section> + '_> {
        Box::new(self.sections())
    }
}
fn row_base_key(row: &Row) -> String {
    row.name
        .clone()
        .map(|name| format!("N:{name}"))
        .or_else(|| row.index.map(|index| format!("IX:{index}")))
        .unwrap_or_else(|| "row".into())
}

fn row_keys(section: &Section) -> Vec<String> {
    let mut occurrences = BTreeMap::new();
    section
        .rows()
        .map(|row| {
            let key = row_base_key(row);
            let occurrence = occurrences.entry(key.clone()).or_insert(0usize);
            let identity = format!("{key}\u{1f}{occurrence}");
            *occurrence += 1;
            identity
        })
        .collect()
}
fn resolved_row_key(identity: &str, rows: &BTreeMap<String, ResolvedRow>) -> String {
    let (key, occurrence) = identity.rsplit_once('\u{1f}').unwrap_or((identity, "0"));
    if !rows.contains_key(key) {
        key.into()
    } else {
        format!("{key}\u{1f}{occurrence}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use vsdx_parse::ShapesChild;

    fn shape(id: u32, master: Option<u32>, children: Vec<Shape>) -> Shape {
        let mut shape = Shape {
            id,
            name: None,
            name_u: None,
            shape_type: None,
            master,
            master_shape: None,
            line_style: None,
            fill_style: None,
            text_style: None,
            children: Vec::new(),
            del: false,
            other_attrs: Vec::new(),
        };
        if !children.is_empty() {
            shape.children.push(ShapeChild::Shapes(
                children.into_iter().map(ShapesChild::Shape).collect(),
            ));
        }
        shape
    }

    fn sheet(shapes: impl IntoIterator<Item = Shape>) -> Sheet {
        Sheet {
            children: vec![SheetChild::Shapes(
                shapes.into_iter().map(ShapesChild::Shape).collect(),
            )],
            ..Sheet::default()
        }
    }

    #[test]
    fn enclosing_group_shares_the_child_id() {
        let page = sheet([shape(1, None, vec![shape(1, None, vec![])])]);
        assert!(matches!(
            enclosing_master(&page, 1),
            Err(ResolveError::Cycle(_))
        ));
    }

    #[test]
    fn enclosing_groups_reference_each_other() {
        let page = sheet([
            shape(1, None, vec![shape(2, None, vec![])]),
            shape(2, None, vec![shape(1, None, vec![])]),
        ]);
        assert!(matches!(
            enclosing_master(&page, 2),
            Err(ResolveError::Cycle(_))
        ));
    }

    #[test]
    fn enclosing_master_follows_flat_groups() {
        std::thread::Builder::new()
            .stack_size(256 * 1024)
            .spawn(|| {
                let page = sheet((1..=100_000).rev().map(|id| {
                    let master = (id == 1).then_some(7);
                    shape(id, master, vec![shape(id + 1, None, vec![])])
                }));
                assert_eq!(enclosing_master(&page, 100_001), Ok(Some(7)));
            })
            .unwrap()
            .join()
            .unwrap();
    }

    #[test]
    fn duplicate_ids_follow_enclosing_shape_order() {
        let end = 10 + MAX_INHERITANCE_DEPTH as u32;
        let prefix = (10..end).map(|id| shape(id + 1, None, vec![shape(id, None, vec![])]));
        let group = shape(2, None, vec![shape(end, None, vec![])]);
        let nested = shape(3, Some(30), vec![group.clone()]);
        let first = shape(4, Some(40), vec![nested, group.clone()]);
        let second = shape(5, Some(50), vec![group]);
        let page = sheet(prefix.chain([shape(6, None, vec![first]), second]));
        assert_eq!(enclosing_shape(&page, 2).unwrap().master, Some(40));
        assert_eq!(enclosing_master(&page, 10), Ok(Some(40)));
    }

    #[test]
    fn duplicate_ids_follow_enclosing_shape_order_among_siblings() {
        let end = 10 + MAX_INHERITANCE_DEPTH as u32;
        let prefix = (10..end).map(|id| shape(id + 1, None, vec![shape(id, None, vec![])]));
        let group = shape(2, None, vec![shape(end, None, vec![])]);
        let first = shape(4, Some(40), vec![group.clone()]);
        let second = shape(5, Some(50), vec![group]);
        let page = sheet(prefix.chain([shape(6, None, vec![first, second])]));
        assert_eq!(enclosing_shape(&page, 2).unwrap().master, Some(40));
        assert_eq!(enclosing_master(&page, 10), Ok(Some(40)));
    }
}
