use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};
use std::ops::Range;
use std::sync::{Arc, OnceLock};

use quick_xml::events::{BytesEnd, BytesStart, Event};
use quick_xml::name::ResolveResult;
use quick_xml::{NsReader, Reader, Writer};
use xlsx_model::sort::sort_by_shared;
use xlsx_model::{CellRange, CellRef, RowId, SheetId, Workbook};

use crate::read::{
    IndexedWorkbook, SharedStringCells, SourceCellFacts, WorksheetCellFacts, is_truthy,
    row_position, unescape_name, without_cells, workbook_style_and_string_parts,
};
use crate::reference::UnpatchableReference;
use crate::tree::Part;
use crate::write::{NS_MAIN, NS_STRICT_MAIN};
use crate::xml::{
    PartNames, attr, collect_text, find_entry, find_exact, find_part, in_own_case, local_name,
    next_event, own_part_name, reader, resolve_part_name, resolve_part_path, text_attribute,
    utf8_bom_len, xml_err,
};
use crate::{MAX_DEPTH, ParseError};

/// Source package data retained for ownership-aware writes.
#[derive(Clone, Debug)]
pub struct PreservedPackage {
    pub(crate) parts: Vec<(String, Vec<u8>)>,
    pub(crate) content_types: Vec<ContentTypeEntry>,
    pub(crate) root_relationships: Vec<Relationship>,
    pub(crate) workbook_relationships: Vec<Relationship>,
    pub(crate) workbook_template: XmlTemplate,
    pub(crate) workbook_pr_attributes: Option<Vec<XmlAttribute>>,
    pub(crate) workbook_sheets_attributes: Vec<XmlAttribute>,
    pub(crate) calc_pr_attributes: Option<Vec<XmlAttribute>>,
    pub(crate) sheets: Vec<PreservedSheet>,
    pub(crate) shared_strings: Option<PartReference>,
    pub(crate) shared_strings_template: Option<XmlTemplate>,
    pub(crate) styles: Option<PartReference>,
    pub(crate) theme: Option<PartReference>,
    pub(crate) calc_chains: Vec<PartReference>,
    pub(crate) stylesheet_template: Option<XmlTemplate>,
    pub(crate) original_workbook: Workbook,
    pub(crate) table_parts: Vec<String>,
    pub(crate) active_sheet: SheetId,
    pub(crate) unpatchable_references: Vec<UnpatchableReference>,
    /// Per source sheet, the drawings holding anchors no chart claims; read on first use.
    pub(crate) drawing_anchors: Arc<OnceLock<Vec<Vec<crate::drawing_anchors::SheetDrawing>>>>,
    /// Per source sheet, the parts whose shapes name cells; read on first use.
    linked_parts: Arc<OnceLock<Vec<Vec<crate::write::cell_links::LinkedPart>>>>,
    /// Per source sheet, its form controls; read on first use.
    form_controls: Arc<OnceLock<Vec<crate::write::controls::FormControls>>>,
    pub(crate) rich_shared_strings: BTreeSet<usize>,
    pub(crate) text_runs: Arc<OnceLock<crate::rich_text::RichTextIndex>>,
    /// The table whose part [`crate::table_names_cells`]; read on first use.
    pub(crate) cell_formula_table: Arc<OnceLock<Option<usize>>>,
    /// Whether a shared string or an inline string of a source sheet carried
    /// formatted runs.
    pub(crate) holds_text_runs: bool,
}

impl PreservedPackage {
    /// `parts` moves into the package: the inflated archive is retained once,
    /// and the save path borrows from it rather than holding a second copy.
    pub(crate) fn capture(
        parts: Vec<(String, Vec<u8>)>,
        parsed: &mut IndexedWorkbook,
    ) -> Result<Self, ParseError> {
        let workbook = &parsed.workbook;
        let active_sheet = parsed.active_sheet;
        let shared_string_cells = &parsed.shared_string_cells;
        let declined_parts = &parsed.declined_parts;
        let rich_shared_strings = std::mem::take(&mut parsed.rich_shared_strings);
        let mut cell_facts = std::mem::take(&mut parsed.cell_facts).into_iter();
        let workbook_xml = find_part(&parts, "xl/workbook.xml")
            .ok_or_else(|| ParseError::MissingPart("xl/workbook.xml".into()))?;
        let workbook_template = XmlTemplate::capture(workbook_xml)?;
        let workbook_pr_attributes = workbook_template
            .child("workbookPr")
            .map(|child| attributes_from_fragment(&child.bytes))
            .transpose()?;
        let workbook_sheets_attributes = workbook_template
            .child("sheets")
            .map(|child| attributes_from_fragment(&child.bytes))
            .transpose()?
            .unwrap_or_default();
        let calc_pr_attributes = workbook_template
            .child("calcPr")
            .map(|child| attributes_from_fragment(&child.bytes))
            .transpose()?;

        let workbook_relationships = find_part(&parts, "xl/_rels/workbook.xml.rels")
            .map(parse_relationships)
            .transpose()?
            .unwrap_or_default();
        let relationship_by_id = relationships_by_id(&workbook_relationships);

        let sheet_entries = parse_sheet_entries(workbook_xml)?;
        let mut sheets = Vec::with_capacity(sheet_entries.len());
        for (index, entry) in sheet_entries.into_iter().enumerate() {
            xlsx_model::progress::pulse();
            let relationship = entry
                .relationship_id
                .as_deref()
                .and_then(|id| relationship_by_id.get(id).copied());
            let path = relationship
                .and_then(Relationship::target)
                .map(|target| resolve_part_path("xl", target))
                .unwrap_or_else(|| format!("xl/worksheets/sheet{}.xml", index + 1));
            let (own, bytes) =
                find_entry(&parts, &path).ok_or_else(|| ParseError::MissingPart(path.clone()))?;
            let relationship_type = relationship
                .and_then(|relationship| relationship.attribute("Type"))
                .map(str::to_owned);
            let mut facts = cell_facts.next().unwrap_or_default();
            let cells = facts.cells.take().filter(|_| facts.part == own);
            let template = XmlTemplate::capture_sheet(bytes, cells)?;
            template.capture_sheet_data_alternates(bytes, &mut facts.source)?;
            sheets.push(PreservedSheet {
                path: in_own_case(own, path),
                relationship_id: entry.relationship_id,
                relationship_type,
                sheet_id: entry.sheet_id.unwrap_or((index + 1) as u32),
                attributes: entry.attributes,
                template,
                shared_string_cells: shared_string_cells.get(index).cloned().unwrap_or_default(),
                cell_facts: facts,
            });
        }

        let shared_strings = part_reference(
            &parts,
            &workbook_relationships,
            "sharedStrings",
            "xl/sharedStrings.xml",
        );
        let styles = part_reference(&parts, &workbook_relationships, "styles", "xl/styles.xml");
        let theme = part_reference(
            &parts,
            &workbook_relationships,
            "theme",
            "xl/theme/theme1.xml",
        );
        let shared_strings_template = shared_strings
            .as_ref()
            .and_then(|part| find_part(&parts, &part.path))
            .map(XmlTemplate::capture)
            .transpose()?;
        // a part a sheet resolves to is never a calc chain an edited save drops
        let sheet_paths = sheets
            .iter()
            .map(|sheet| normalized_part_name(&sheet.path))
            .collect::<HashSet<_>>();
        let mut calc_chains = workbook_relationships
            .iter()
            .filter(|relationship| relationship.has_type("calcChain"))
            .filter_map(|relationship| {
                relationship.target().map(|target| PartReference {
                    path: own_part_name(&parts, resolve_part_path("xl", target)),
                    relationship_id: relationship.id().map(str::to_owned),
                })
            })
            .collect::<Vec<_>>();
        if calc_chains.is_empty() && find_exact(&parts, "xl/calcChain.xml").is_some() {
            calc_chains.push(PartReference {
                path: "xl/calcChain.xml".to_owned(),
                relationship_id: None,
            });
        }
        calc_chains.retain(|chain| !sheet_paths.contains(&normalized_part_name(&chain.path)));
        let stylesheet_template = styles
            .as_ref()
            .and_then(|part| find_part(&parts, &part.path))
            .map(XmlTemplate::capture)
            .transpose()?;

        let content_types = find_part(&parts, "[Content_Types].xml")
            .map(parse_content_types)
            .transpose()?
            .unwrap_or_default();
        let unpatchable_references = crate::reference::unpatchable_references(
            &parts,
            &part_content_types(&content_types, &parts),
            workbook,
            &sheets
                .iter()
                .map(|sheet| sheet.path.clone())
                .collect::<Vec<_>>(),
            declined_parts,
        )?;

        let root_relationships = find_part(&parts, "_rels/.rels")
            .map(parse_relationships)
            .transpose()?
            .unwrap_or_default();
        let holds_text_runs = !rich_shared_strings.is_empty()
            || sheets
                .iter()
                .any(|sheet| !sheet.cell_facts.source.rich_inline.is_empty());

        Ok(Self {
            parts,
            content_types,
            root_relationships,
            workbook_relationships,
            workbook_template,
            workbook_pr_attributes,
            workbook_sheets_attributes,
            calc_pr_attributes,
            sheets,
            shared_strings,
            shared_strings_template,
            styles,
            theme,
            calc_chains,
            stylesheet_template,
            original_workbook: workbook.clone(),
            table_parts: std::mem::take(&mut parsed.table_parts),
            active_sheet,
            unpatchable_references,
            drawing_anchors: Arc::new(OnceLock::new()),
            linked_parts: Arc::new(OnceLock::new()),
            form_controls: Arc::new(OnceLock::new()),
            rich_shared_strings,
            text_runs: Arc::new(OnceLock::new()),
            cell_formula_table: Arc::new(OnceLock::new()),
            holds_text_runs,
        })
    }

    /// the source normal family and custom rows eligible for print rules.
    #[doc(hidden)]
    pub fn source_print_custom_rows(
        &self,
        origin: usize,
    ) -> Option<(&'static str, BTreeSet<RowId>)> {
        let sheet = self
            .sheets
            .get(origin)
            .filter(|sheet| sheet.is_worksheet())?;
        if let Some(id) = sheet.relationship_id.as_deref() {
            let relationship = self
                .workbook_relationships
                .iter()
                .rev()
                .find(|relationship| {
                    relationship.id() == Some(id) && relationship.target().is_some()
                })?;
            if !relationship.is_internal() {
                return None;
            }
        }
        let default_scaling = has_default_print_scaling(&sheet.template).ok()?;
        let family = print_normal_family(self)?;
        if family != "Arial" && !default_scaling {
            return None;
        }
        let rows = read_custom_rows(self.part_bytes(&sheet.path)?).ok()?;
        Some((family, rows))
    }

    /// The part the workbook relates to as the metadata of its cells.
    pub(crate) fn cell_metadata(&self) -> Option<&[u8]> {
        let target = self
            .workbook_relationships
            .iter()
            .find(|relationship| relationship.has_type("sheetMetadata"))?
            .target()?;
        self.part_bytes(&resolve_part_path("xl", target))
    }

    /// Returns retained bytes for a package part.
    pub fn part_bytes(&self, path: &str) -> Option<&[u8]> {
        find_part(&self.parts, path)
    }

    #[doc(hidden)]
    pub fn legacy_style_readings(&self) -> Result<crate::LegacyStyleReadings, ParseError> {
        let parsed = crate::read::parse_workbook_indexed(&self.parts)?;
        let styles = crate::read::legacy_style_readings(
            &self.parts,
            &parsed.workbook,
            parsed.legacy_styles.as_ref(),
        )?;
        Ok(crate::LegacyStyleReadings {
            workbook: parsed.workbook,
            dimensions: parsed.legacy_dimensions,
            styles,
        })
    }

    #[doc(hidden)]
    pub fn source_sheet_count(&self) -> usize {
        self.sheets.len()
    }

    /// Whether the source asks spreadsheet applications to recalculate every formula on
    /// open (`calcPr` `fullCalcOnLoad` or `forceFullCalc`), so its cached results are not
    /// meant to be kept.
    #[doc(hidden)]
    pub fn requests_full_calculation(&self) -> bool {
        self.calc_pr_attributes.iter().flatten().any(|attribute| {
            matches!(attribute.local_name(), "fullCalcOnLoad" | "forceFullCalc")
                && matches!(attribute.value.trim(), "1" | "true")
        })
    }

    /// Every preserved part whose references cannot be patched, with the cells
    /// each one names.
    #[doc(hidden)]
    pub fn unpatchable_references(&self) -> &[UnpatchableReference] {
        &self.unpatchable_references
    }

    /// What a row or column `shift` on the source sheet `sheet` does to the pictures and shapes
    /// of its drawings, with the sheet's rows and columns where `axes` says they are now: `Err`
    /// names a drawing a save could not place, `Ok(true)` says something moves.
    #[doc(hidden)]
    pub fn drawings_after_shift(
        &self,
        sheet: usize,
        axes: Option<&crate::SheetAxes>,
        shift: crate::GridShift,
        edits: &xlsx_model::workbook::PictureEdits,
        pictures: &[xlsx_model::SheetPicture],
    ) -> Result<bool, &str> {
        let mut moves = false;
        for drawing in self.sheet_drawings().get(sheet).into_iter().flatten() {
            let part = drawing.part.as_str();
            let filtered;
            let drawing = if edits.changed.is_empty() {
                drawing
            } else {
                let anchors = self.part_bytes(&drawing.part).and_then(|bytes| {
                    let controls = self.form_controls().get(sheet)?;
                    crate::drawing_anchors::unclaimed_except(bytes, controls, |index| {
                        edits
                            .changed
                            .contains_key(&format!("{}#{index}", drawing.part))
                    })
                    .ok()
                });
                filtered = crate::drawing_anchors::SheetDrawing {
                    part: drawing.part.clone(),
                    shared: drawing.shared,
                    anchors,
                };
                &filtered
            };
            for picture in pictures
                .iter()
                .filter(|picture| picture.drawing == drawing.part)
            {
                if edits
                    .changed
                    .contains_key(&format!("{}#{}", drawing.part, picture.anchor_index))
                    && crate::drawing_anchors::loses_edited(&picture.anchor, shift)
                {
                    return Err(part);
                }
            }
            match crate::drawing_anchors::verdict(drawing, axes, shift) {
                crate::drawing_anchors::Verdict::Refused => return Err(part),
                crate::drawing_anchors::Verdict::Moves => moves = true,
                crate::drawing_anchors::Verdict::Still => {}
            }
        }
        Ok(moves)
    }

    /// How many parts the source file has, and their unpacked size.
    #[doc(hidden)]
    pub fn part_totals(&self) -> (usize, usize) {
        let bytes = self.parts.iter().map(|(_, bytes)| bytes.len()).sum();
        (self.parts.len(), bytes)
    }

    /// The first drawing of the source sheet `sheet` that holds pictures or shapes.
    #[doc(hidden)]
    pub fn drawing_part(&self, sheet: usize) -> Option<&str> {
        self.sheet_drawings()
            .get(sheet)?
            .first()
            .map(|drawing| drawing.part.as_str())
    }

    pub(crate) fn linked_parts(&self) -> &[Vec<crate::write::cell_links::LinkedPart>] {
        self.linked_parts
            .get_or_init(|| crate::write::cell_links::linked_parts(self))
    }

    pub(crate) fn form_controls(&self) -> &[crate::write::controls::FormControls] {
        self.form_controls.get_or_init(|| {
            let of = |sheet| crate::write::controls::form_controls(self, sheet);
            self.sheets.iter().map(of).collect()
        })
    }

    pub(crate) fn sheet_drawings(&self) -> &[Vec<crate::drawing_anchors::SheetDrawing>] {
        self.drawing_anchors.get_or_init(|| {
            let mut drawings = self
                .sheets
                .iter()
                .zip(self.form_controls())
                .map(|(sheet, controls)| {
                    crate::drawing_anchors::sheet_drawing_anchors(
                        &self.parts,
                        &sheet.path,
                        controls,
                    )
                })
                .collect::<Vec<_>>();
            let mut owners: HashMap<String, usize> = HashMap::new();
            for drawing in drawings.iter().flatten() {
                *owners.entry(drawing.part.clone()).or_default() += 1;
            }
            for drawing in drawings.iter_mut().flatten() {
                drawing.shared = owners.get(&drawing.part).is_some_and(|owners| *owners > 1);
            }
            drawings
        })
    }

    /// Returns a preserved part whose references cannot be patched.
    #[doc(hidden)]
    pub fn unpatchable_reference_part(&self) -> Option<&str> {
        self.unpatchable_references
            .first()
            .map(UnpatchableReference::part)
    }

    /// The formulas this package keeps as the file wrote them (data
    /// validations and extension formulas) that cannot follow the sheet
    /// renames `wb` holds since the package was read, sheets mapped by
    /// `origins`.
    #[doc(hidden)]
    pub fn fragments_not_following_renames(
        &self,
        wb: &Workbook,
        origins: &[Option<usize>],
    ) -> Vec<crate::write::PreservedFragmentFailure> {
        crate::write::preserved_fragment_failures(wb, self, origins)
    }

    /// Whether the comments and data validations the package keeps move with the row and
    /// column edits `axes` records for `wb`'s sheets, mapped by `origins`. An error names what
    /// a save could not place: an extension validation group with every cell deleted, a range a
    /// track move splits, or markup that does not read.
    #[doc(hidden)]
    pub fn annotations_follow(
        &self,
        wb: &Workbook,
        origins: &[Option<usize>],
        axes: &[Option<crate::SheetAxes>],
    ) -> Result<bool, ParseError> {
        crate::write::annotations_follow(wb, self, origins, axes)
    }

    /// The data validations a save writes on `wb`'s sheet at `index`: the ones this package
    /// keeps, moved with the edits since it was read, under the session's own.
    #[doc(hidden)]
    pub fn data_validations(
        &self,
        wb: &Workbook,
        index: usize,
        origins: &[Option<usize>],
        axes: &[Option<crate::SheetAxes>],
    ) -> Result<Vec<crate::SheetDataValidation>, ParseError> {
        crate::write::sheet_data_validations(wb, index, Some(self), origins, axes)
    }

    /// Those of [`Self::data_validations`] that no edit of the session has touched, each with its
    /// number in the sheet's part.
    #[doc(hidden)]
    pub fn file_data_validations(
        &self,
        wb: &Workbook,
        index: usize,
        origins: &[Option<usize>],
        axes: &[Option<crate::SheetAxes>],
    ) -> Result<Vec<(u32, crate::SheetDataValidation)>, ParseError> {
        crate::write::file_data_validations(wb, index, self, origins, axes)
    }

    /// Returns a preserved part that renaming, dropping or reordering `sheet`
    /// would strand.
    #[doc(hidden)]
    pub fn reference_naming_sheet(&self, sheet: &str) -> Option<&str> {
        self.stranded(|reference| reference.names_sheet(sheet))
    }

    /// Returns a preserved part that inserting or deleting rows at `at` on
    /// `sheet` would strand.
    #[doc(hidden)]
    pub fn reference_moved_by_rows(&self, sheet: &str, at: u32) -> Option<&str> {
        self.stranded(|reference| reference.moved_by_rows(sheet, at))
    }

    /// The column-wise counterpart of [`Self::reference_moved_by_rows`].
    #[doc(hidden)]
    pub fn reference_moved_by_cols(&self, sheet: &str, at: u32) -> Option<&str> {
        self.stranded(|reference| reference.moved_by_cols(sheet, at))
    }

    /// A worksheet part whose preserved features cannot follow a cell move.
    #[doc(hidden)]
    pub fn range_move_unsupported_part(
        &self,
        cell_moved: impl Fn(usize, CellRef) -> bool,
        comment_affected: impl Fn(usize, CellRef) -> bool,
        formula_affected: impl Fn(usize, &str) -> bool,
    ) -> Option<&str> {
        for (index, sheet) in self.sheets.iter().enumerate() {
            if sheet
                .cell_facts
                .source
                .rich_inline
                .keys()
                .any(|&(row, col)| cell_moved(index, CellRef::new(row, col)))
                || sheet
                    .shared_string_cells
                    .iter()
                    .any(|(&(row, col), entry)| {
                        self.shared_string_is_rich(*entry)
                            && cell_moved(index, CellRef::new(row, col))
                    })
            {
                return Some(&sheet.path);
            }
            let Some(bytes) = find_part(&self.parts, &sheet.path) else {
                return Some(&sheet.path);
            };
            let mut xml = Reader::from_reader(bytes);
            let mut buffer = Vec::new();
            loop {
                match xml.read_event_into(&mut buffer) {
                    Ok(Event::Start(start) | Event::Empty(start)) => {
                        let name = local_name(&start);
                        if matches!(
                            name.as_slice(),
                            b"conditionalFormatting"
                                | b"dataValidations"
                                | b"sheetProtection"
                                | b"protectedRanges"
                                | b"autoFilter"
                                | b"sortState"
                                | b"drawing"
                                | b"legacyDrawing"
                                | b"picture"
                                | b"extLst"
                                | b"pivotTableParts"
                                | b"controls"
                                | b"oleObjects"
                        ) {
                            return Some(&sheet.path);
                        }
                    }
                    Ok(Event::Eof) => break,
                    Err(_) => return Some(&sheet.path),
                    _ => {}
                }
                buffer.clear();
            }
            let relationships = match find_part(&self.parts, &relationship_part_path(&sheet.path)) {
                Some(bytes) => match parse_relationships(bytes) {
                    Ok(relationships) => relationships,
                    Err(_) => return Some(&sheet.path),
                },
                None => continue,
            };
            let mut table_parts = PartNames::default();
            let mut comment_parts = PartNames::default();
            for relationship in relationships {
                let table = relationship.has_type("table");
                let comments =
                    relationship.has_type("comments") || relationship.has_type("threadedComment");
                if !table && !comments {
                    continue;
                }
                let Some(target) = relationship.target() else {
                    return Some(&sheet.path);
                };
                if relationship
                    .attribute("TargetMode")
                    .is_some_and(|mode| mode.eq_ignore_ascii_case("external"))
                {
                    return Some(&sheet.path);
                }
                let base = sheet.path.rsplit_once('/').map_or("", |(base, _)| base);
                let path = resolve_part_name(base, target);
                let seen = if table {
                    &mut table_parts
                } else {
                    &mut comment_parts
                };
                if !seen.push(path.clone()) {
                    continue;
                }
                let Some(bytes) = find_part(&self.parts, &path) else {
                    return Some(&sheet.path);
                };
                #[cfg(test)]
                MOVE_GUARD_READS.set(MOVE_GUARD_READS.get() + 1);
                let unsupported = if table {
                    contains_formula(
                        bytes,
                        &[b"calculatedColumnFormula", b"totalsRowFormula"],
                        |formula| formula_affected(index, formula),
                    )
                } else {
                    comment_move_unsupported(bytes, |at| comment_affected(index, at))
                };
                if unsupported.unwrap_or(true) {
                    return Some(&sheet.path);
                }
            }
        }
        None
    }

    #[doc(hidden)]
    pub fn validate_table_header_cell(&self, origin: usize, at: CellRef) -> Result<(), ParseError> {
        if let Some(sheet) = self.sheets.get(origin)
            && sheet.cell_facts.alternate_cells.contains(&(at.row, at.col))
        {
            return Err(ParseError::UnsupportedEdit(format!(
                "table header {} in {} is inside AlternateContent",
                at.to_a1(),
                sheet.path
            )));
        }
        Ok(())
    }

    #[doc(hidden)]
    pub fn table_header_reference(
        &self,
        origin: Option<usize>,
        range: CellRange,
        matches: impl Fn(&str, bool) -> bool,
        rewrites_sheet: impl Fn(usize) -> bool,
    ) -> Result<Option<&str>, ParseError> {
        for (index, sheet) in self.sheets.iter().enumerate() {
            for child in &sheet.template.children {
                if child.local_name == "sheetData" {
                    let local = origin == Some(index);
                    let alternate = b"AlternateContent";
                    let has_alternate = child
                        .bytes
                        .windows(alternate.len())
                        .any(|bytes| bytes == alternate);
                    if (has_alternate
                        && rewrites_sheet(index)
                        && crate::patch::alternate_content_matches(&child.bytes, |_| Ok(true))?)
                        || (has_alternate
                            && contains_formula_in(
                                &child.bytes,
                                &[b"f", b"formula"],
                                Some(alternate),
                                |formula| matches(formula, local),
                            )?)
                        || crate::patch::table_formula_rename_unsupported(
                            &child.bytes,
                            &self.original_workbook.sheets[index],
                            sheet.cell_facts.source.dropped_array_ranges,
                            has_alternate,
                            |formula, at| matches(formula, local && range.contains(at)),
                        )?
                    {
                        return Ok(Some(&sheet.path));
                    }
                    continue;
                }
                if !matches!(
                    child.local_name.as_str(),
                    "dataValidations" | "extLst" | "AlternateContent"
                ) {
                    continue;
                }
                if contains_formula(
                    &child.bytes,
                    &[b"formula1", b"formula2", b"formula", b"f"],
                    |formula| matches(formula, origin == Some(index)),
                )? {
                    return Ok(Some(&sheet.path));
                }
            }
        }
        let model_charts = self
            .original_workbook
            .sheets
            .iter()
            .flat_map(|sheet| &sheet.charts)
            .map(|chart| normalized_part_name(&chart.part))
            .collect::<HashSet<_>>();
        for (path, bytes) in &self.parts {
            let Some(kind) = effective_content_type(&self.content_types, path)
                .map(|resolved| resolved.value.to_ascii_lowercase())
            else {
                continue;
            };
            if !kind.ends_with("+xml") && !matches!(kind.as_str(), "application/xml" | "text/xml") {
                continue;
            }
            let normalized = normalized_part_name(path);
            let affected = |formula: &str| matches(formula, false);
            let referenced = if model_charts.contains(&normalized) {
                crate::chart::extension_formula_reference(bytes, affected)?
            } else {
                (normalized.starts_with("xl/charts/")
                    || kind.ends_with(".chart+xml")
                    || kind.ends_with(".chartex+xml"))
                    && contains_formula(bytes, &[b"f", b"formula", b"sqref"], affected)?
            };
            if referenced {
                return Ok(Some(path));
            }
        }
        Ok(None)
    }

    /// What of source sheet `index` a fill cannot keep, if anything.
    #[doc(hidden)]
    pub fn fill_unsupported_feature(&self, index: usize, exact: bool) -> Option<&'static str> {
        let sheet = self.sheets.get(index)?;
        let Some(bytes) = find_part(&self.parts, &sheet.path).filter(|bytes| !bytes.contains(&0))
        else {
            return Some("data validations");
        };
        match source_fill_blocker(bytes, exact) {
            Ok(None) => {}
            Ok(Some(feature)) => return Some(feature),
            Err(_) => return Some("data validations"),
        }
        let relationships = match find_part(&self.parts, &relationship_part_path(&sheet.path)) {
            Some(bytes) if bytes.contains(&0) => return Some("comments"),
            Some(bytes) => match parse_relationships(bytes) {
                Ok(relationships) => relationships,
                Err(_) => return Some("comments"),
            },
            None => return None,
        };
        relationships
            .iter()
            .any(|relationship| {
                relationship.has_type("comments") || relationship.has_type("threadedComment")
            })
            .then_some("comments")
    }

    fn stranded(&self, disturbed: impl Fn(&UnpatchableReference) -> bool) -> Option<&str> {
        self.unpatchable_references
            .iter()
            .find(|reference| disturbed(reference))
            .map(UnpatchableReference::part)
    }

    /// The shared-string entries a source sheet's cells were authored against.
    #[doc(hidden)]
    pub fn source_shared_string_cells(&self, index: usize) -> SharedStringCells {
        self.sheets
            .get(index)
            .map(|sheet| sheet.shared_string_cells.clone())
            .unwrap_or_default()
    }

    /// False for chartsheets, dialogsheets and any other non-worksheet sheet.
    #[doc(hidden)]
    pub fn source_sheet_is_worksheet(&self, index: usize) -> bool {
        self.sheets
            .get(index)
            .is_none_or(PreservedSheet::is_worksheet)
    }

    /// The workbook as the package was opened.
    #[doc(hidden)]
    pub fn original_workbook(&self) -> &Workbook {
        &self.original_workbook
    }

    /// The original name of a source sheet.
    #[doc(hidden)]
    pub fn source_sheet_name(&self, index: usize) -> Option<&str> {
        self.original_workbook
            .sheets
            .get(index)
            .map(|sheet| sheet.name.as_str())
    }

    /// The part path of a source sheet.
    pub fn source_sheet_part(&self, index: usize) -> Option<&str> {
        self.sheets.get(index).map(|sheet| sheet.path.as_str())
    }

    /// The `state` a source sheet's `<sheet>` entry declares; absent reads as visible.
    pub fn source_sheet_visibility(&self, index: usize) -> Option<SheetVisibility> {
        let sheet = self.sheets.get(index)?;
        let state = sheet
            .attributes
            .iter()
            .find(|attribute| attribute.local_name() == "state")
            .map(|attribute| attribute.value.as_str());
        Some(match state {
            None | Some("visible") => SheetVisibility::Visible,
            Some("hidden") => SheetVisibility::Hidden,
            Some("veryHidden") => SheetVisibility::VeryHidden,
            Some(_) => SheetVisibility::Unknown,
        })
    }

    /// What kind of sheet a source sheet's relationship names.
    pub fn source_sheet_kind(&self, index: usize) -> Option<SourceSheetKind> {
        let sheet = self.sheets.get(index)?;
        Some(
            match sheet
                .relationship_type
                .as_deref()
                .and_then(|kind| kind.rsplit('/').next())
            {
                None | Some("worksheet") => SourceSheetKind::Worksheet,
                Some("chartsheet") => SourceSheetKind::Chartsheet,
                Some("dialogsheet") => SourceSheetKind::Dialogsheet,
                Some("xlMacrosheet" | "xlIntlMacrosheet") => SourceSheetKind::Macrosheet,
                Some(_) => SourceSheetKind::Other,
            },
        )
    }

    #[doc(hidden)]
    pub fn source_sheet_header_footer(&self, index: usize) -> Option<Option<&[u8]>> {
        self.sheets.get(index).map(|sheet| {
            sheet
                .template
                .child("headerFooter")
                .map(|element| element.bytes.as_slice())
        })
    }

    /// Reads print setup from the source worksheet at `index`.
    pub fn source_sheet_page_setup(&self, index: usize) -> Option<crate::SheetPageSetup> {
        let sheet = self
            .sheets
            .get(index)
            .filter(|sheet| sheet.is_worksheet())?;
        crate::page_setup::from_template(&sheet.template).ok()
    }

    /// Cell facts of source sheet `index` the model does not keep.
    pub fn source_cell_facts(&self, index: usize) -> Option<&SourceCellFacts> {
        self.sheets.get(index).map(|sheet| &sheet.cell_facts.source)
    }

    /// Whether source shared string `index` carried formatted runs, which the model
    /// reads as plain text.
    pub fn shared_string_is_rich(&self, index: usize) -> bool {
        self.rich_shared_strings.contains(&index)
    }

    /// Whether any source string carried formatted runs: `false` means no
    /// cell has runs to report, known without reading a part.
    #[doc(hidden)]
    pub fn holds_text_runs(&self) -> bool {
        self.holds_text_runs
    }

    /// Whether a source sheet enables `sheetProtection`. A declaration that cannot be read
    /// counts as enabled.
    #[doc(hidden)]
    pub fn source_sheet_is_protected(&self, index: usize) -> bool {
        self.sheets
            .get(index)
            .and_then(|sheet| sheet.template.child("sheetProtection"))
            .is_some_and(|protection| {
                attributes_from_fragment(&protection.bytes).map_or(true, |attributes| {
                    attributes.iter().any(|attribute| {
                        attribute.local_name() == "sheet"
                            && matches!(attribute.value.as_str(), "1" | "true")
                    })
                })
            })
    }

    #[doc(hidden)]
    pub fn source_sheet_allows_chart_edits(&self, index: usize) -> bool {
        match self.source_sheet_kind(index) {
            Some(SourceSheetKind::Worksheet) => !self.source_sheet_is_protected(index),
            Some(SourceSheetKind::Chartsheet) => self.sheets[index]
                .template
                .child("sheetProtection")
                .is_none_or(|protection| {
                    attributes_from_fragment(&protection.bytes).is_ok_and(|attributes| {
                        attributes
                            .iter()
                            .filter(|attribute| {
                                matches!(attribute.name.as_str(), "content" | "objects")
                            })
                            .all(|attribute| matches!(attribute.value.as_str(), "0" | "false"))
                    })
                }),
            _ => false,
        }
    }

    /// Whether a protected source sheet still lets users format cells (`formatCells="0"`).
    /// A declaration that cannot be read allows nothing.
    #[doc(hidden)]
    pub fn source_sheet_allows_format_cells(&self, index: usize) -> bool {
        self.source_sheet_protection_allows(index, "formatCells")
    }

    /// Whether a protected source sheet still allows `action`, a `sheetProtection` attribute
    /// such as `insertRows` that locks the action unless it reads `0`. A declaration that cannot
    /// be read allows nothing.
    #[doc(hidden)]
    pub fn source_sheet_protection_allows(&self, index: usize, action: &str) -> bool {
        self.source_sheet_is_protected(index)
            && self
                .sheets
                .get(index)
                .and_then(|sheet| sheet.template.child("sheetProtection"))
                .and_then(|protection| attributes_from_fragment(&protection.bytes).ok())
                .is_some_and(|attributes| {
                    attributes.iter().any(|attribute| {
                        attribute.local_name() == action
                            && matches!(attribute.value.as_str(), "0" | "false")
                    })
                })
    }

    /// Whether the workbook locks its structure, as [`workbook_xml_locks_structure`] reads it.
    #[doc(hidden)]
    pub fn structure_is_locked(&self) -> bool {
        locks_structure(&self.workbook_template)
    }
}

/// Whether the workbook part `xml` locks the structure: the sheets stay as they are, with or
/// without a password. One that cannot be read locks it.
#[doc(hidden)]
pub fn workbook_xml_locks_structure(xml: &[u8]) -> bool {
    XmlTemplate::capture(xml).map_or(true, |template| locks_structure(&template))
}

fn locks_structure(workbook: &XmlTemplate) -> bool {
    workbook
        .child("workbookProtection")
        .is_some_and(|protection| {
            attributes_from_fragment(&protection.bytes).map_or(true, |attributes| {
                attributes.iter().any(|attribute| {
                    attribute.name == "lockStructure"
                        && crate::read::is_truthy(attribute.value.trim())
                })
            })
        })
}

#[cfg(test)]
thread_local! {
    static MOVE_GUARD_READS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

/// Table and comments parts the cell-move guard read since the last call.
#[cfg(test)]
pub(crate) fn take_move_guard_reads() -> usize {
    MOVE_GUARD_READS.replace(0)
}

fn contains_formula(
    bytes: &[u8],
    elements: &[&[u8]],
    affected: impl Fn(&str) -> bool,
) -> Result<bool, ParseError> {
    contains_formula_in(bytes, elements, None, affected)
}

fn contains_formula_in(
    bytes: &[u8],
    elements: &[&[u8]],
    ancestor: Option<&[u8]>,
    affected: impl Fn(&str) -> bool,
) -> Result<bool, ParseError> {
    let mut xml = reader(bytes);
    let mut depth = 0;
    let mut ancestor_depth = None;
    loop {
        match next_event(&mut xml, &mut depth)? {
            Event::Start(start)
                if ancestor_depth.is_none() && ancestor == Some(start.local_name().as_ref()) =>
            {
                ancestor_depth = Some(depth);
            }
            Event::End(_) if ancestor_depth.is_some_and(|start| depth < start) => {
                ancestor_depth = None;
            }
            Event::Start(start)
                if (ancestor.is_none() || ancestor_depth.is_some())
                    && elements.contains(&b"formula".as_slice())
                    && start.local_name().as_ref() == b"cfvo"
                    && attr(&start, b"type")?.as_deref() == Some("formula")
                    && attr(&start, b"val")?.as_deref().is_some_and(&affected) =>
            {
                return Ok(true);
            }
            Event::Start(start)
                if (ancestor.is_none() || ancestor_depth.is_some())
                    && elements.contains(&start.local_name().as_ref()) =>
            {
                let formula = collect_text(&mut xml, &mut depth)?;
                if affected(&formula) {
                    return Ok(true);
                }
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

fn comment_move_unsupported(
    bytes: &[u8],
    affected: impl Fn(CellRef) -> bool,
) -> Result<bool, ParseError> {
    let mut xml = reader(bytes);
    let mut depth = 0;
    loop {
        match next_event(&mut xml, &mut depth)? {
            Event::Start(start)
                if matches!(
                    local_name(&start).as_slice(),
                    b"comment" | b"threadedComment"
                ) =>
            {
                let Some(at) =
                    attr(&start, b"ref")?.and_then(|reference| CellRef::parse_a1(&reference).ok())
                else {
                    return Ok(true);
                };
                if affected(at) {
                    return Ok(true);
                }
            }
            Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

/// The first worksheet element that refuses a fill, named as its feature.
fn source_fill_blocker(bytes: &[u8], exact: bool) -> Result<Option<&'static str>, ParseError> {
    let mut xml = reader(bytes);
    let mut depth = 0;
    loop {
        match next_event(&mut xml, &mut depth)? {
            Event::Start(start) => match local_name(&start).as_slice() {
                b"dataValidations" | b"dataValidation" => return Ok(Some("data validations")),
                b"extLst" | b"AlternateContent" => return Ok(Some("conditional formats")),
                b"conditionalFormatting" if !exact => return Ok(Some("conditional formats")),
                _ => {}
            },
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// A sheet's `state` in the workbook part.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SheetVisibility {
    Visible,
    Hidden,
    VeryHidden,
    /// A value outside the schema.
    Unknown,
}

/// What a workbook `<sheet>` entry's relationship names.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SourceSheetKind {
    Worksheet,
    Chartsheet,
    Dialogsheet,
    Macrosheet,
    Other,
}

#[derive(Clone, Debug)]
pub(crate) struct PreservedSheet {
    pub(crate) path: String,
    pub(crate) relationship_id: Option<String>,
    pub(crate) relationship_type: Option<String>,
    pub(crate) sheet_id: u32,
    pub(crate) attributes: Vec<XmlAttribute>,
    pub(crate) template: XmlTemplate,
    pub(crate) shared_string_cells: SharedStringCells,
    pub(crate) cell_facts: WorksheetCellFacts,
}

impl PreservedSheet {
    pub(crate) fn is_worksheet(&self) -> bool {
        self.relationship_type
            .as_deref()
            .and_then(|relationship_type| relationship_type.rsplit('/').next())
            .is_none_or(|kind| kind == "worksheet")
    }
}

pub(crate) const SPREADSHEET: &[&str] = &[NS_MAIN, NS_STRICT_MAIN];
const DRAWING: &[&str] = &[
    "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/main",
];

fn has_default_print_scaling(sheet: &XmlTemplate) -> Result<bool, ParseError> {
    let mut default_scale = true;
    if let Some(setup) = single_print_child(sheet, "pageSetup")?
        && let Some(scale) = attributes_from_fragment(&setup.bytes)?
            .into_iter()
            .find(|attr| attr.name == "scale")
    {
        default_scale = scale
            .value
            .trim()
            .parse::<u32>()
            .map_err(|_| ParseError::Malformed("invalid print scale".into()))?
            == 100;
    }
    if let Some(properties) = single_print_child(sheet, "sheetPr")? {
        let properties = sheet.capture_child(properties)?;
        if let Some(setup) = single_print_child(&properties, "pageSetUpPr")?
            && let Some(fit) = attributes_from_fragment(&setup.bytes)?
                .into_iter()
                .find(|attr| attr.name == "fitToPage")
        {
            return match fit.value.trim() {
                "0" | "false" | "off" => Ok(default_scale),
                "1" | "true" | "on" => Ok(false),
                _ => Err(ParseError::Malformed("invalid fitToPage value".into())),
            };
        }
    }
    Ok(default_scale)
}

fn single_print_child<'a>(
    template: &'a XmlTemplate,
    name: &str,
) -> Result<Option<&'a XmlChild>, ParseError> {
    if template.children.iter().any(|child| {
        child.local_name == "AlternateContent"
            && child.namespace.as_deref()
                == Some("http://schemas.openxmlformats.org/markup-compatibility/2006")
    }) {
        return Err(ParseError::UnsupportedEdit(format!(
            "{name} may be inside an mc:AlternateContent branch"
        )));
    }
    template.require_unwrapped_child(name)?;
    let mut matching = template.children.iter().filter(|child| {
        child.local_name == name
            && child
                .namespace
                .as_deref()
                .is_some_and(|namespace| SPREADSHEET.contains(&namespace))
    });
    let first = matching.next();
    if matching.next().is_some() {
        return Err(ParseError::Malformed(format!("multiple {name} elements")));
    }
    Ok(first)
}

fn print_normal_family(package: &PreservedPackage) -> Option<&'static str> {
    let rels = package.part_bytes("xl/_rels/workbook.xml.rels");
    let [_, styles, theme] = workbook_style_and_string_parts(rels)
        .ok()?
        .map(|part| part.find(&package.parts));
    for (suffix, part) in [("/styles", styles), ("/theme", theme)] {
        if package
            .workbook_relationships
            .iter()
            .find(|relationship| {
                relationship
                    .attribute("Type")
                    .is_some_and(|kind| kind.ends_with(suffix))
            })
            .is_some_and(|relationship| !relationship.is_internal() || part.is_none())
        {
            return None;
        }
    }
    let styles = Part::decode(styles?).ok()?.tree().ok()?;
    let normal = styles
        .children_in(SPREADSHEET, "cellStyles")
        .next()?
        .children_in(SPREADSHEET, "cellStyle")
        .find(|style| {
            style
                .attribute(None, "builtinId")
                .and_then(|id| id.trim().parse::<u32>().ok())
                == Some(0)
        })?;
    let xf_index = normal.attribute(None, "xfId")?.trim().parse().ok()?;
    let xf = styles
        .children_in(SPREADSHEET, "cellStyleXfs")
        .next()?
        .children_in(SPREADSHEET, "xf")
        .nth(xf_index)?;
    let font_index = xf.attribute(None, "fontId")?.trim().parse().ok()?;
    let font = styles
        .children_in(SPREADSHEET, "fonts")
        .next()?
        .children_in(SPREADSHEET, "font")
        .nth(font_index)?;
    let size = font
        .children_in(SPREADSHEET, "sz")
        .next()?
        .attribute(None, "val")?;
    let family = match size.trim().parse::<f64>().ok()? {
        11.0 => "Calibri",
        10.0 => "Arial",
        _ => return None,
    };
    let scheme = font.children_in(SPREADSHEET, "scheme").next();
    let group = match scheme.map(|scheme| scheme.attribute(None, "val")) {
        None | Some(Some("none")) => {
            let name = font
                .children_in(SPREADSHEET, "name")
                .next()?
                .attribute(None, "val")?;
            return (unescape_name(name) == family).then_some(family);
        }
        Some(Some("major")) => "majorFont",
        Some(Some("minor")) => "minorFont",
        _ => return None,
    };
    let theme = Part::decode(theme?).ok()?.tree().ok()?;
    let latin = theme
        .children_in(DRAWING, "themeElements")
        .next()?
        .children_in(DRAWING, "fontScheme")
        .next()?
        .children_in(DRAWING, group)
        .next()?
        .children_in(DRAWING, "latin")
        .next()?;
    (latin.attribute(None, "typeface")? == family).then_some(family)
}

fn read_custom_rows(data: &[u8]) -> Result<BTreeSet<RowId>, ParseError> {
    let mut rows = BTreeSet::new();
    let mut reader = NsReader::from_reader(&data[utf8_bom_len(data)..]);
    reader.config_mut().expand_empty_elements = true;
    let mut depth = 0_usize;
    let mut in_sheet_data = false;
    let mut previous = None;
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(e) => {
                if depth == 1 {
                    in_sheet_data = e.local_name().as_ref() == b"sheetData"
                        && is_spreadsheet_namespace(reader.resolver().resolve_element(e.name()).0);
                } else if depth == 2
                    && in_sheet_data
                    && e.local_name().as_ref() == b"row"
                    && is_spreadsheet_namespace(reader.resolver().resolve_element(e.name()).0)
                {
                    let row = row_position(&e, previous)?;
                    previous = Some(row);
                    if attr(&e, b"ht")?.is_some_and(|height| height.parse::<f64>().is_ok()) {
                        if has_custom_height(&reader, &e)? {
                            rows.insert(row);
                        } else {
                            rows.remove(&row);
                        }
                    }
                }
                depth += 1;
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 1 && in_sheet_data {
                    return Ok(rows);
                }
            }
            Event::Eof => return Ok(rows),
            _ => {}
        }
    }
}

fn has_custom_height(reader: &NsReader<&[u8]>, row: &BytesStart<'_>) -> Result<bool, ParseError> {
    for attribute in row.attributes() {
        let attribute = attribute.map_err(xml_err)?;
        let (namespace, name) = reader.resolver().resolve_attribute(attribute.key);
        if name.as_ref() == b"customHeight"
            && (matches!(namespace, ResolveResult::Unbound) || is_spreadsheet_namespace(namespace))
        {
            let value = attribute
                .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                .map_err(xml_err)?;
            return Ok(is_truthy(value.trim()));
        }
    }
    Ok(false)
}

fn is_spreadsheet_namespace(namespace: ResolveResult<'_>) -> bool {
    matches!(namespace, ResolveResult::Bound(ns) if SPREADSHEET.iter().any(|main| ns.as_ref() == main.as_bytes()))
}

#[test]
fn page_setup_trims_print_scale() {
    for (scale, expected) in [(" 85 ", false), (" 100 ", true)] {
        let xml =
            format!(r#"<worksheet xmlns="{NS_MAIN}"><pageSetup scale="{scale}"/></worksheet>"#);
        let template = XmlTemplate::capture(xml.as_bytes()).unwrap();
        assert_eq!(has_default_print_scaling(&template).unwrap(), expected);
    }
}

#[test]
fn a_sheet_read_without_its_cells_is_kept_as_if_read_whole() {
    let mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    let row = r#"<row r="1"><c r="A1"><v>7</v></c></row>"#;
    let kept = |sheet: &str| {
        let parts = [
            ("xl/workbook.xml", r#"<workbook xmlns:r="urn:r"><sheets><sheet name="A" r:id="1"/></sheets></workbook>"#),
            ("xl/_rels/workbook.xml.rels", r#"<Relationships><Relationship Id="1" Type="x/worksheet" Target="s.xml"/></Relationships>"#),
            ("xl/s.xml", sheet),
        ]
        .map(|(path, xml)| (path.to_owned(), xml.as_bytes().to_vec()));
        crate::parse_workbook_with_package(&parts).map(|parsed| {
            assert_eq!(parsed.workbook.sheets.len(), 1);
            format!("{:?}", parsed.package.sheets[0].template)
        })
    };
    for data in [
        format!("<sheetData>{row}</sheetData>"),
        format!("<sheetData >{row}</sheetData >"),
        "<sheetData/>".to_owned(),
        "<sheetData></sheetData>".to_owned(),
        format!("<sheetData><!-- </sheetData> --><![CDATA[<x>]]>{row}</sheetData>"),
        format!("<sheetData>{row}</sheetData><sheetData><row r=\"2\"/></sheetData>"),
        format!("<sheetData><row xmlns:q=\"urn:q\"/>{row}</sheetData>"),
        format!(
            "<sheetData><mc:AlternateContent><mc:Choice Requires=\"a\">{row}</mc:Choice></mc:AlternateContent></sheetData>"
        ),
        String::new(),
    ] {
        for sheet in [
            format!(
                r#"<worksheet xmlns="{NS_MAIN}" xmlns:mc="{mc}"><dimension ref="A1"/> {data} <pageMargins left="1"/><!-- end --></worksheet>"#
            ),
            format!(
                "\u{feff}<?xml version=\"1.0\"?><worksheet xmlns=\"{NS_MAIN}\" xmlns:mc=\"{mc}\">{data}</worksheet>\n"
            ),
        ] {
            let whole = XmlTemplate::capture(sheet.as_bytes()).unwrap();
            assert_eq!(kept(&sheet).unwrap(), format!("{whole:?}"), "{sheet}");
        }
    }
    assert!(
        kept("<worksheet><sheetData><row xmlns:xml=\"urn:wrong\"/></sheetData></worksheet>")
            .is_err()
    );
}

#[derive(Clone, Debug)]
pub(crate) struct PartReference {
    pub(crate) path: String,
    pub(crate) relationship_id: Option<String>,
}

#[derive(Clone, Debug)]
pub(crate) struct Relationship {
    pub(crate) attributes: Vec<XmlAttribute>,
}

impl Relationship {
    pub(crate) fn id(&self) -> Option<&str> {
        self.attribute("Id")
    }

    pub(crate) fn target(&self) -> Option<&str> {
        self.attribute("Target")
    }

    fn is_internal(&self) -> bool {
        self.target().is_some()
            && self
                .attributes
                .iter()
                .filter(|attribute| attribute.local_name() == "TargetMode")
                .all(|attribute| attribute.value == "Internal")
    }

    pub(crate) fn is_hyperlink(&self) -> bool {
        self.has_type("hyperlink")
    }

    pub(crate) fn has_type(&self, suffix: &str) -> bool {
        self.attribute("Type")
            .and_then(|value| value.rsplit('/').next())
            == Some(suffix)
    }

    pub(crate) fn attribute(&self, local_name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|attribute| attribute.local_name() == local_name)
            .map(|attribute| attribute.value.as_str())
    }
}

#[derive(Clone, Debug)]
pub(crate) struct ContentTypeEntry {
    pub(crate) element: String,
    pub(crate) attributes: Vec<XmlAttribute>,
}

impl ContentTypeEntry {
    pub(crate) fn attribute(&self, local_name: &str) -> Option<&str> {
        self.attributes
            .iter()
            .find(|attribute| attribute.local_name() == local_name)
            .map(|attribute| attribute.value.as_str())
    }
}

pub(crate) struct ResolvedContentType<'a> {
    pub(crate) value: &'a str,
}

/// Resolves a part's effective content type.
pub(crate) fn effective_content_type<'a>(
    entries: &'a [ContentTypeEntry],
    path: &str,
) -> Option<ResolvedContentType<'a>> {
    let normalized = normalized_part_name(path);
    entries
        .iter()
        .find_map(|entry| {
            (entry.element == "Override"
                && entry
                    .attribute("PartName")
                    .is_some_and(|part| normalized_part_name(part) == normalized))
            .then(|| entry.attribute("ContentType"))
            .flatten()
        })
        .map(|value| ResolvedContentType { value })
        .or_else(|| default_content_type(entries, path).map(|value| ResolvedContentType { value }))
}

fn default_content_type<'a>(entries: &'a [ContentTypeEntry], path: &str) -> Option<&'a str> {
    let extension = path.rsplit_once('.')?.1;
    entries.iter().find_map(|entry| {
        (entry.element == "Default"
            && entry
                .attribute("Extension")
                .is_some_and(|value| value.eq_ignore_ascii_case(extension)))
        .then(|| entry.attribute("ContentType"))
        .flatten()
    })
}

pub(crate) fn normalized_part_name(path: &str) -> String {
    path.trim_start_matches('/').to_ascii_lowercase()
}

#[derive(Clone, Debug)]
pub(crate) struct XmlAttribute {
    pub(crate) name: String,
    pub(crate) value: String,
}

impl XmlAttribute {
    pub(crate) fn local_name(&self) -> &str {
        self.name.rsplit(':').next().unwrap_or(&self.name)
    }
}

#[derive(Clone, Debug)]
pub(crate) struct XmlTemplate {
    prefix: Vec<u8>,
    pub(crate) children: Vec<XmlChild>,
    trailing: Vec<u8>,
    suffix: Vec<u8>,
    root_name: String,
    root_prefix: Option<String>,
    root_namespace: Option<String>,
    namespaces: Vec<(Option<String>, String)>,
    has_sheet_data_alternates: bool,
}

#[derive(Clone, Debug)]
pub(crate) struct XmlChild {
    before: Vec<u8>,
    pub(crate) local_name: String,
    pub(crate) bytes: Vec<u8>,
    namespace: Option<String>,
}

#[doc(hidden)]
pub fn worksheet_has_alternate_content(bytes: &[u8]) -> Result<bool, ParseError> {
    let bytes = &bytes[utf8_bom_len(bytes)..];
    let mut reader = NsReader::from_reader(bytes);
    let mut root_namespace = None;
    loop {
        let (namespace, event) = reader.read_resolved_event().map_err(xml_err)?;
        let namespace = match namespace {
            ResolveResult::Bound(ns) if ns.as_ref() == NS_MAIN.as_bytes() => Some(NS_MAIN),
            ResolveResult::Bound(ns) if ns.as_ref() == NS_STRICT_MAIN.as_bytes() => {
                Some(NS_STRICT_MAIN)
            }
            _ => None,
        };
        match event {
            Event::Start(_) if root_namespace.is_none() => {
                if namespace.is_none() {
                    return Ok(false);
                }
                root_namespace = namespace;
            }
            Event::Start(element) => {
                if element.local_name().as_ref() == b"sheetData" && namespace == root_namespace {
                    let offset = reader.buffer_position() as usize;
                    return Ok(grid_has_alternate_content(
                        &bytes[offset..],
                        element.name().as_ref(),
                    ));
                }
                reader.read_to_end(element.name()).map_err(xml_err)?;
            }
            Event::Empty(element)
                if root_namespace.is_none()
                    || (element.local_name().as_ref() == b"sheetData"
                        && namespace == root_namespace) =>
            {
                return Ok(false);
            }
            Event::End(_) | Event::Eof => return Ok(false),
            _ => {}
        }
    }
}

fn grid_has_alternate_content(mut bytes: &[u8], grid_name: &[u8]) -> bool {
    while let Some(start) = memchr::memchr(b'<', bytes) {
        bytes = &bytes[start + 1..];
        let special = if let Some(rest) = bytes.strip_prefix(b"!--") {
            Some((rest, b"-->".as_slice()))
        } else if let Some(rest) = bytes.strip_prefix(b"![CDATA[") {
            Some((rest, b"]]>".as_slice()))
        } else {
            bytes
                .strip_prefix(b"?")
                .map(|rest| (rest, b"?>".as_slice()))
        };
        if let Some((rest, end)) = special {
            let Some(position) = memchr::memmem::find(rest, end) else {
                return false;
            };
            bytes = &rest[position + end.len()..];
            continue;
        }
        let closing = bytes.first() == Some(&b'/');
        let name = bytes[usize::from(closing)..]
            .split(|&byte| byte.is_ascii_whitespace() || matches!(byte, b'>' | b'/'))
            .next()
            .unwrap_or_default();
        if closing && name == grid_name {
            return false;
        }
        if !closing && name.rsplit(|&byte| byte == b':').next() == Some(b"AlternateContent") {
            return true;
        }
    }
    false
}

impl XmlTemplate {
    pub(crate) fn render_with_attributes(
        &self,
        replacements: Vec<(&'static str, Option<Vec<u8>>)>,
        rank: fn(&str) -> usize,
        changes: &[(&str, Option<String>)],
    ) -> Result<Vec<u8>, ParseError> {
        let mut template = self.clone();
        let bom = utf8_bom_len(&self.prefix);
        let mut reader = Reader::from_reader(&self.prefix[bom..]);
        let mut writer = Writer::new(self.prefix[..bom].to_vec());
        loop {
            match reader.read_event().map_err(xml_err)? {
                Event::Start(element) => {
                    let mut values = attributes(&element)?;
                    for (name, value) in changes {
                        match value {
                            Some(value) => set_attribute(&mut values, name, name, value.clone()),
                            None => remove_attribute(&mut values, name),
                        }
                    }
                    let mut root = BytesStart::new(self.root_name.as_str());
                    for value in &values {
                        root.push_attribute(text_attribute(&value.name, &value.value));
                    }
                    writer.write_event(Event::Start(root)).map_err(xml_err)?;
                    break;
                }
                Event::Eof => return Err(ParseError::Malformed("missing template root".into())),
                event => writer.write_event(event).map_err(xml_err)?,
            }
        }
        template.prefix = writer.into_inner();
        template.render(replacements, rank)
    }

    pub(crate) fn capture(data: &[u8]) -> Result<Self, ParseError> {
        let bom = utf8_bom_len(data);
        Self::capture_from_reader(data, NsReader::from_reader(&data[bom..]), 0)
    }

    /// [`Self::capture`] of a sheet, not walking through the cells that stand at `cells`.
    fn capture_sheet(data: &[u8], cells: Option<Range<usize>>) -> Result<Self, ParseError> {
        let cells = cells.filter(|cells| {
            memchr::memmem::find(&data[cells.clone()], b"AlternateContent").is_none()
        });
        let mut template = Self::capture(&without_cells(data, &cells))?;
        let Some(cells) = cells else {
            return Ok(template);
        };
        let mut start = template.prefix.len();
        for child in &mut template.children {
            start += child.before.len();
            let end = start + child.bytes.len();
            if (start..end).contains(&cells.start) {
                let (open, close) = child.bytes.split_at(cells.start - start);
                child.bytes = [open, &data[cells], close].concat();
                return Ok(template);
            }
            start = end;
        }
        Self::capture(data)
    }

    pub(crate) fn capture_child(&self, child: &XmlChild) -> Result<Self, ParseError> {
        let mut writer = Writer::new(Vec::new());
        let mut root = BytesStart::new("context");
        for (prefix, namespace) in &self.namespaces {
            let name = match prefix {
                Some(prefix) => format!("xmlns:{prefix}"),
                None => "xmlns".to_owned(),
            };
            root.push_attribute((name.as_str(), namespace.as_str()));
        }
        writer.write_event(Event::Start(root)).map_err(xml_err)?;
        let mut document = writer.into_inner();
        let context_len = document.len();
        document.extend_from_slice(&child.bytes);
        document.extend_from_slice(b"</context>");
        let mut reader = NsReader::from_reader(document.as_slice());
        reader.read_event().map_err(xml_err)?;
        let mut template = Self::capture_from_reader(&child.bytes, reader, context_len)?;
        let local_namespaces = std::mem::take(&mut template.namespaces);
        template.namespaces = self.namespaces.clone();
        for binding in local_namespaces {
            template
                .namespaces
                .retain(|(prefix, _)| *prefix != binding.0);
            template.namespaces.push(binding);
        }
        Ok(template)
    }

    fn capture_from_reader(
        data: &[u8],
        mut reader: NsReader<&[u8]>,
        context_len: usize,
    ) -> Result<Self, ParseError> {
        let bom = utf8_bom_len(data);
        let config = reader.config_mut();
        config.expand_empty_elements = false;
        config.check_end_names = true;

        let mut depth = 0_usize;
        let mut root_start = None;
        let mut root_end = None;
        let mut root_name = None;
        let mut root_prefix = None;
        let mut root_namespace = None;
        let mut namespaces = Vec::new();
        let mut active_child: Option<(usize, String, Option<String>)> = None;
        let mut spans = Vec::new();
        let mut has_sheet_data_alternates = false;

        loop {
            let before = bom + reader.buffer_position() as usize - context_len;
            let (namespace, event) = reader.read_resolved_event().map_err(xml_err)?;
            xlsx_model::progress::tick();
            let namespace = (depth <= 1)
                .then(|| resolved_namespace(namespace))
                .flatten();
            let after = bom + reader.buffer_position() as usize - context_len;
            if active_child
                .as_ref()
                .is_some_and(|(_, name, _)| name == "sheetData")
                && matches!(&event, Event::Start(element) | Event::Empty(element)
                    if element.local_name().as_ref() == b"AlternateContent")
            {
                has_sheet_data_alternates = true;
            }
            match event {
                Event::Start(element) => {
                    if depth == 0 {
                        root_start = Some(after);
                        let name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
                        root_prefix = name.rsplit_once(':').map(|(prefix, _)| prefix.to_owned());
                        root_name = Some(name);
                        root_namespace = namespace.clone();
                        namespaces = namespace_bindings(&element)?;
                    } else if depth == 1 {
                        active_child = Some((
                            before,
                            String::from_utf8_lossy(element.name().local_name().as_ref())
                                .into_owned(),
                            namespace,
                        ));
                    }
                    depth += 1;
                    if depth > MAX_DEPTH {
                        return Err(ParseError::DepthExceeded);
                    }
                }
                Event::Empty(element) if depth == 0 => {
                    return Self::empty_root(data, &element, namespace, before, after);
                }
                Event::Empty(element) if depth == 1 => {
                    spans.push((
                        before,
                        after,
                        String::from_utf8_lossy(element.name().local_name().as_ref()).into_owned(),
                        namespace,
                    ));
                }
                Event::End(_) if depth == 1 => {
                    root_end = Some(before);
                    break;
                }
                Event::End(_) => {
                    depth = depth.saturating_sub(1);
                    if depth == 1
                        && let Some((start, name, namespace)) = active_child.take()
                    {
                        spans.push((start, after, name, namespace));
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }

        let root_start =
            root_start.ok_or_else(|| ParseError::Malformed("xml part has no root".into()))?;
        let root_end =
            root_end.ok_or_else(|| ParseError::Malformed("xml root is not closed".into()))?;
        let mut cursor = root_start;
        let mut children = Vec::with_capacity(spans.len());
        for (start, end, local_name, namespace) in spans {
            if start < cursor || end > root_end {
                return Err(ParseError::Malformed("overlapping xml child spans".into()));
            }
            children.push(XmlChild {
                before: data[cursor..start].to_vec(),
                local_name,
                bytes: data[start..end].to_vec(),
                namespace,
            });
            cursor = end;
        }

        Ok(Self {
            prefix: data[..root_start].to_vec(),
            children,
            trailing: data[cursor..root_end].to_vec(),
            suffix: data[root_end..].to_vec(),
            root_name: root_name
                .ok_or_else(|| ParseError::Malformed("xml part has no root name".into()))?,
            root_prefix,
            root_namespace,
            namespaces,
            has_sheet_data_alternates,
        })
    }

    /// A schema-valid self-closing root (`<sst/>`) becomes an empty template
    /// whose expanded start and end tags bracket the insertion point.
    fn empty_root(
        data: &[u8],
        element: &BytesStart<'_>,
        namespace: Option<String>,
        before: usize,
        after: usize,
    ) -> Result<Self, ParseError> {
        let root_name = String::from_utf8_lossy(element.name().as_ref()).into_owned();
        let mut writer = Writer::new(data[..before].to_vec());
        writer
            .write_event(Event::Start(element.clone()))
            .map_err(xml_err)?;
        let mut suffix = format!("</{root_name}>").into_bytes();
        suffix.extend_from_slice(&data[after..]);
        Ok(Self {
            prefix: writer.into_inner(),
            children: Vec::new(),
            trailing: Vec::new(),
            suffix,
            root_prefix: root_name
                .rsplit_once(':')
                .map(|(prefix, _)| prefix.to_owned()),
            root_name,
            root_namespace: namespace,
            namespaces: namespace_bindings(element)?,
            has_sheet_data_alternates: false,
        })
    }

    pub(crate) fn capture_sheet_data_alternates(
        &self,
        bytes: &[u8],
        facts: &mut SourceCellFacts,
    ) -> Result<(), ParseError> {
        if self.has_sheet_data_alternates {
            crate::patch::scan_alternate_content(
                bytes,
                self.sheet_data_namespace_stable()?,
                facts,
            )?;
            if !facts.non_inert_alternate {
                facts.non_inert_alternate = match self.child("sheetData") {
                    Some(child) => !crate::patch::patchable_alternate_grid(
                        &child.bytes,
                        facts.alternate_spans.len(),
                    )?,
                    None => true,
                };
            }
        }
        Ok(())
    }

    fn sheet_data_namespace_stable(&self) -> Result<bool, ParseError> {
        let Some(grid) = self.child("sheetData") else {
            return Ok(false);
        };
        let mut reader = Reader::from_reader(grid.bytes.as_slice());
        let Event::Start(tag) = reader.read_event().map_err(xml_err)? else {
            return Ok(false);
        };
        let local = namespace_bindings(&tag)?;
        let default = local
            .iter()
            .chain(&self.namespaces)
            .find(|(prefix, _)| prefix.is_none())
            .map(|(_, namespace)| namespace.as_str())
            .filter(|namespace| !namespace.is_empty());
        Ok(self.root_namespace.as_deref() == default
            && self.root_prefix.as_ref().is_none_or(|_| default.is_some()))
    }

    /// Replaces modeled children in place; children outside the root namespace
    /// (`mc:AlternateContent` and friends) keep their position and are never
    /// used as ordering anchors.
    pub(crate) fn render(
        &self,
        replacements: Vec<(&'static str, Option<Vec<u8>>)>,
        rank: fn(&str) -> usize,
    ) -> Result<Vec<u8>, ParseError> {
        let mut replacements = replacements
            .into_iter()
            .map(|(name, bytes)| (name.to_owned(), bytes))
            .fold(BTreeMap::new(), |mut replacements, (name, bytes)| {
                replacements.insert(name, bytes);
                replacements
            });
        for (name, bytes) in &mut replacements {
            if let Some(bytes) = bytes
                && !(name == "sheetData" && self.has_sheet_data_alternates)
            {
                *bytes = self.qualify_fragment(bytes)?;
            }
        }
        let source_names = self
            .children
            .iter()
            .filter(|child| self.is_root_child(child))
            .map(|child| child.local_name.as_str())
            .collect::<HashSet<_>>();
        let mut child_ranks = Vec::with_capacity(self.children.len());
        for child in &self.children {
            if self.is_root_child(child) {
                child_ranks.push(rank(&child.local_name));
                continue;
            }
            let covered = self.alternate_content_names(child)?;
            if let Some(owned) = covered
                .iter()
                .find(|name| replacements.contains_key(name.as_str()))
            {
                return Err(ParseError::UnsupportedEdit(format!(
                    "{owned} lives inside an mc:AlternateContent branch"
                )));
            }
            child_ranks.push(
                covered
                    .iter()
                    .map(|name| rank(name))
                    .min()
                    .unwrap_or(usize::MAX),
            );
        }
        let last_ranked_child = child_ranks.iter().rposition(|rank| *rank != usize::MAX);
        let mut emitted = HashSet::new();
        let mut output = Vec::new();
        output.extend_from_slice(&self.prefix);

        for (index, child) in self.children.iter().enumerate() {
            output.extend_from_slice(&child.before);
            let modeled = self.is_root_child(child);
            let child_rank = child_ranks[index];
            if child_rank != usize::MAX {
                let mut pending = replacements
                    .iter()
                    .filter(|(name, _)| {
                        !source_names.contains(name.as_str())
                            && !emitted.contains(name.as_str())
                            && rank(name) < child_rank
                    })
                    .collect::<Vec<_>>();
                sort_by_shared(&mut pending, |(left, _), (right, _)| {
                    rank(left).cmp(&rank(right))
                });
                for (name, bytes) in pending {
                    emitted.insert(name.clone());
                    if let Some(bytes) = bytes {
                        output.extend_from_slice(bytes);
                    }
                }
            }

            if modeled && let Some(bytes) = replacements.get(&child.local_name) {
                if emitted.insert(child.local_name.clone())
                    && let Some(bytes) = bytes
                {
                    output.extend_from_slice(bytes);
                }
            } else {
                output.extend_from_slice(&child.bytes);
            }

            if Some(index) == last_ranked_child {
                emit_pending(&replacements, &mut emitted, rank, &mut output);
            }
        }

        output.extend_from_slice(&self.trailing);
        emit_pending(&replacements, &mut emitted, rank, &mut output);
        output.extend_from_slice(&self.suffix);
        Ok(output)
    }

    /// The root-namespace elements each `mc:Choice`/`mc:Fallback` branch stands
    /// in for. They decide where the branch sits in child order and whether it
    /// hides an element the caller wants to replace.
    fn alternate_content_names(&self, child: &XmlChild) -> Result<Vec<String>, ParseError> {
        if child.local_name != "AlternateContent" {
            return Ok(Vec::new());
        }
        let mut writer = Writer::new(Vec::new());
        let mut root = BytesStart::new("mcRoot");
        for (prefix, namespace) in &self.namespaces {
            let name = match prefix {
                Some(prefix) => format!("xmlns:{prefix}"),
                None => "xmlns".to_owned(),
            };
            root.push_attribute((name.as_str(), namespace.as_str()));
        }
        writer.write_event(Event::Start(root)).map_err(xml_err)?;
        let mut document = writer.into_inner();
        document.extend_from_slice(&child.bytes);
        document.extend_from_slice(b"</mcRoot>");

        let mut reader = NsReader::from_reader(document.as_slice());
        reader.config_mut().expand_empty_elements = false;
        let mut depth = 0_usize;
        let mut names = Vec::new();
        let mut wrappers = Vec::new();
        let mut logical_depth = 0_usize;
        loop {
            let (namespace, event) = reader.read_resolved_event().map_err(xml_err)?;
            let namespace = resolved_namespace(namespace);
            let branch_content =
                logical_depth == 1 && namespace.as_deref() == self.root_namespace();
            match event {
                Event::Start(element) => {
                    let wrapper = matches!(
                        element.local_name().as_ref(),
                        b"AlternateContent" | b"Choice" | b"Fallback"
                    );
                    wrappers.push(wrapper);
                    if !wrapper && branch_content {
                        names.push(
                            String::from_utf8_lossy(element.name().local_name().as_ref())
                                .into_owned(),
                        );
                    }
                    logical_depth += usize::from(!wrapper);
                    depth += 1;
                    if depth > MAX_DEPTH {
                        return Err(ParseError::DepthExceeded);
                    }
                }
                Event::Empty(element) => {
                    if branch_content {
                        names.push(
                            String::from_utf8_lossy(element.name().local_name().as_ref())
                                .into_owned(),
                        );
                    }
                }
                Event::End(_) => {
                    if wrappers.pop() == Some(false) {
                        logical_depth = logical_depth.saturating_sub(1);
                    }
                    depth = depth.saturating_sub(1);
                }
                Event::Eof => break,
                _ => {}
            }
        }
        Ok(names)
    }

    pub(crate) fn require_unwrapped_child(&self, name: &str) -> Result<(), ParseError> {
        for child in &self.children {
            if self
                .alternate_content_names(child)?
                .iter()
                .any(|covered| covered == name)
            {
                return Err(ParseError::UnsupportedEdit(format!(
                    "{name} lives inside an mc:AlternateContent branch"
                )));
            }
        }
        Ok(())
    }

    /// Replaces every child with `local_name` by the supplied fragments, in
    /// order, keeping surrounding children untouched.
    pub(crate) fn render_repeated(
        &self,
        local_name: &str,
        replacements: &[Vec<u8>],
        root_attributes: &[(&str, String)],
    ) -> Result<Vec<u8>, ParseError> {
        let mut output = self.prefix_with_attributes(root_attributes)?;
        let last_repeated = self
            .children
            .iter()
            .rposition(|child| self.is_root_child_named(child, local_name));
        let mut replacement_index = 0;
        let mut emitted_without_source = false;

        for (index, child) in self.children.iter().enumerate() {
            output.extend_from_slice(&child.before);
            if last_repeated.is_none() && !emitted_without_source {
                for replacement in replacements {
                    output.extend_from_slice(replacement);
                }
                replacement_index = replacements.len();
                emitted_without_source = true;
            }
            if self.is_root_child_named(child, local_name) {
                if let Some(replacement) = replacements.get(replacement_index) {
                    output.extend_from_slice(replacement);
                }
                replacement_index += 1;
            } else {
                output.extend_from_slice(&child.bytes);
            }
            if Some(index) == last_repeated {
                for replacement in &replacements[replacement_index.min(replacements.len())..] {
                    output.extend_from_slice(replacement);
                }
                replacement_index = replacements.len();
            }
        }

        output.extend_from_slice(&self.trailing);
        for replacement in &replacements[replacement_index.min(replacements.len())..] {
            output.extend_from_slice(replacement);
        }
        output.extend_from_slice(&self.suffix);
        Ok(output)
    }

    /// Puts a generated fragment in the root's namespace. One default-namespace
    /// declaration beats repeating a caller-controlled prefix on every element,
    /// which turns a long prefix into quadratic output.
    pub(crate) fn qualify_fragment(&self, fragment: &[u8]) -> Result<Vec<u8>, ParseError> {
        let Some(prefix) = &self.root_prefix else {
            return Ok(fragment.to_vec());
        };
        if let Some(namespace) = self.root_namespace.as_deref().filter(is_bound_namespace) {
            return bind_default_namespace(fragment, namespace);
        }
        let mut reader = Reader::from_reader(fragment);
        let mut writer = Writer::new(Vec::new());
        loop {
            let event = reader.read_event().map_err(xml_err)?;
            let event = match event {
                Event::Start(mut element) if !element.name().as_ref().contains(&b':') => {
                    let name = format!(
                        "{prefix}:{}",
                        String::from_utf8_lossy(element.name().as_ref())
                    );
                    element.set_name(name.as_bytes());
                    Event::Start(element)
                }
                Event::Empty(mut element) if !element.name().as_ref().contains(&b':') => {
                    let name = format!(
                        "{prefix}:{}",
                        String::from_utf8_lossy(element.name().as_ref())
                    );
                    element.set_name(name.as_bytes());
                    Event::Empty(element)
                }
                Event::End(element) if !element.name().as_ref().contains(&b':') => {
                    let name = format!(
                        "{prefix}:{}",
                        String::from_utf8_lossy(element.name().as_ref())
                    );
                    Event::End(BytesEnd::new(name))
                }
                Event::Eof => break,
                event => event,
            };
            writer.write_event(event).map_err(xml_err)?;
        }
        Ok(writer.into_inner())
    }

    pub(crate) fn root_namespace(&self) -> Option<&str> {
        self.root_namespace.as_deref()
    }

    /// Finds the prefix the source bound to a namespace ending in `suffix`.
    pub(crate) fn namespace_binding(&self, suffix: &str) -> Option<(&str, &str)> {
        self.namespaces.iter().find_map(|(prefix, namespace)| {
            (namespace.ends_with(suffix))
                .then(|| prefix.as_deref().map(|prefix| (prefix, namespace.as_str())))
                .flatten()
        })
    }

    pub(crate) fn declares_namespace(&self, prefix: &str, namespace: &str) -> bool {
        self.namespaces
            .iter()
            .any(|(candidate, value)| candidate.as_deref() == Some(prefix) && value == namespace)
    }

    pub(crate) fn child(&self, local_name: &str) -> Option<&XmlChild> {
        self.children
            .iter()
            .find(|child| self.is_root_child_named(child, local_name))
    }

    pub(crate) fn children_named<'a>(
        &'a self,
        local_name: &'a str,
    ) -> impl Iterator<Item = &'a XmlChild> {
        self.children
            .iter()
            .filter(move |child| self.is_root_child_named(child, local_name))
    }

    fn prefix_with_attributes(&self, changes: &[(&str, String)]) -> Result<Vec<u8>, ParseError> {
        if changes.is_empty() {
            return Ok(self.prefix.clone());
        }
        let bom = utf8_bom_len(&self.prefix);
        let mut reader = Reader::from_reader(&self.prefix[bom..]);
        loop {
            let before = bom + reader.buffer_position() as usize;
            match reader.read_event().map_err(xml_err)? {
                Event::Start(element) => {
                    let after = bom + reader.buffer_position() as usize;
                    let mut attributes = attributes(&element)?;
                    for (name, value) in changes {
                        set_attribute(&mut attributes, name, name, value.clone());
                    }
                    let mut root = BytesStart::new(self.root_name.as_str());
                    for attribute in &attributes {
                        root.push_attribute(text_attribute(&attribute.name, &attribute.value));
                    }
                    let mut writer = Writer::new(Vec::new());
                    writer.write_event(Event::Start(root)).map_err(xml_err)?;
                    let mut output = self.prefix[..before].to_vec();
                    output.extend_from_slice(&writer.into_inner());
                    output.extend_from_slice(&self.prefix[after..]);
                    return Ok(output);
                }
                Event::Eof => {
                    return Err(ParseError::Malformed(
                        "xml template root start is missing".to_owned(),
                    ));
                }
                _ => {}
            }
        }
    }

    pub(crate) fn is_root_child_named(&self, child: &XmlChild, local_name: &str) -> bool {
        child.local_name == local_name && self.is_root_child(child)
    }

    fn is_root_child(&self, child: &XmlChild) -> bool {
        child.namespace.as_deref() == self.root_namespace()
    }
}

fn emit_pending(
    replacements: &BTreeMap<String, Option<Vec<u8>>>,
    emitted: &mut HashSet<String>,
    rank: fn(&str) -> usize,
    output: &mut Vec<u8>,
) {
    let mut pending = replacements
        .iter()
        .filter(|(name, _)| !emitted.contains(name.as_str()))
        .collect::<Vec<_>>();
    sort_by_shared(&mut pending, |(left, _), (right, _)| {
        rank(left).cmp(&rank(right))
    });
    for (name, bytes) in pending {
        emitted.insert(name.clone());
        if let Some(bytes) = bytes {
            output.extend_from_slice(bytes);
        }
    }
}

fn namespace_bindings(
    element: &BytesStart<'_>,
) -> Result<Vec<(Option<String>, String)>, ParseError> {
    element
        .attributes()
        .filter_map(|attribute| match attribute {
            Ok(attribute) => {
                let name = String::from_utf8_lossy(attribute.key.as_ref()).into_owned();
                let prefix = if name == "xmlns" {
                    Some(None)
                } else {
                    name.strip_prefix("xmlns:")
                        .map(|prefix| Some(prefix.to_owned()))
                }?;
                Some(
                    attribute
                        .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                        .map(|value| (prefix, value.into_owned()))
                        .map_err(xml_err),
                )
            }
            Err(error) => Some(Err(xml_err(error))),
        })
        .collect()
}

/// `resolved_namespace` marks prefixes with no in-scope declaration, which
/// happens whenever a captured fragment is re-read on its own.
fn is_bound_namespace(namespace: &&str) -> bool {
    !namespace.starts_with('\0')
}

fn bind_root(element: &mut BytesStart<'_>, namespace: &str) -> Result<(), ParseError> {
    if element
        .try_get_attribute("xmlns")
        .map_err(xml_err)?
        .is_none()
    {
        element.push_attribute(("xmlns", namespace));
    }
    Ok(())
}

fn bind_default_namespace(fragment: &[u8], namespace: &str) -> Result<Vec<u8>, ParseError> {
    let mut reader = Reader::from_reader(fragment);
    let mut writer = Writer::new(Vec::new());
    let mut depth = 0_usize;
    loop {
        let event = match reader.read_event().map_err(xml_err)? {
            Event::Start(mut element) => {
                if depth == 0 {
                    bind_root(&mut element, namespace)?;
                }
                depth += 1;
                Event::Start(element)
            }
            Event::Empty(mut element) => {
                if depth == 0 {
                    bind_root(&mut element, namespace)?;
                }
                Event::Empty(element)
            }
            Event::End(element) => {
                depth = depth.saturating_sub(1);
                Event::End(element)
            }
            Event::Eof => break,
            event => event,
        };
        writer.write_event(event).map_err(xml_err)?;
    }
    Ok(writer.into_inner())
}

fn resolved_namespace(namespace: ResolveResult<'_>) -> Option<String> {
    match namespace {
        ResolveResult::Unbound => None,
        ResolveResult::Bound(namespace) => {
            Some(String::from_utf8_lossy(namespace.as_ref()).into_owned())
        }
        ResolveResult::Unknown(prefix) => Some(format!("\0{}", String::from_utf8_lossy(&prefix))),
    }
}

pub(crate) fn set_attribute(
    attributes: &mut Vec<XmlAttribute>,
    local_name: &str,
    name: &str,
    value: String,
) {
    if let Some(attribute) = attributes
        .iter_mut()
        .find(|attribute| attribute.local_name() == local_name)
    {
        attribute.value = value;
    } else {
        attributes.push(XmlAttribute {
            name: name.to_owned(),
            value,
        });
    }
}

pub(crate) fn remove_attribute(attributes: &mut Vec<XmlAttribute>, local_name: &str) {
    attributes.retain(|attribute| attribute.local_name() != local_name);
}

pub(crate) fn relationship_part_path(part_path: &str) -> String {
    match part_path.rsplit_once('/') {
        Some((directory, filename)) => format!("{directory}/_rels/{filename}.rels"),
        None => format!("_rels/{part_path}.rels"),
    }
}

pub(crate) fn parse_relationships(data: &[u8]) -> Result<Vec<Relationship>, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut relationships = Vec::new();
    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(element) if local_name(&element) == b"Relationship" => {
                relationships.push(Relationship {
                    attributes: attributes(&element)?,
                });
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(relationships)
}

fn parse_content_types(data: &[u8]) -> Result<Vec<ContentTypeEntry>, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut entries = Vec::new();
    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(element) => {
                let name = local_name(&element);
                if matches!(name.as_slice(), b"Default" | b"Override") {
                    entries.push(ContentTypeEntry {
                        element: String::from_utf8_lossy(&name).into_owned(),
                        attributes: attributes(&element)?,
                    });
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(entries)
}

fn part_content_types(
    entries: &[ContentTypeEntry],
    parts: &[(String, Vec<u8>)],
) -> Vec<PartContentType> {
    parts
        .iter()
        .filter_map(|(path, _)| {
            let resolved = effective_content_type(entries, path)?;
            Some(PartContentType {
                path: normalized_part_name(path),
                content_type: resolved.value.to_owned(),
            })
        })
        .collect()
}

pub(crate) struct PartContentType {
    pub(crate) path: String,
    pub(crate) content_type: String,
}

struct SheetEntry {
    name: Option<String>,
    relationship_id: Option<String>,
    sheet_id: Option<u32>,
    attributes: Vec<XmlAttribute>,
}

/// The names of the sheets `workbook_xml` lists, in the order of its source sheets.
#[doc(hidden)]
pub fn source_sheet_names(workbook_xml: &[u8]) -> Vec<String> {
    let entries = parse_sheet_entries(workbook_xml).unwrap_or_default();
    let names = entries.into_iter().map(|entry| entry.name);
    names.map(Option::unwrap_or_default).collect()
}

fn parse_sheet_entries(data: &[u8]) -> Result<Vec<SheetEntry>, ParseError> {
    let mut reader = reader(data);
    let mut depth = 0;
    let mut sheets_depth = None;
    let mut entries = Vec::new();
    loop {
        match next_event(&mut reader, &mut depth)? {
            Event::Start(element) if local_name(&element) == b"sheets" && depth == 2 => {
                sheets_depth = Some(depth);
            }
            Event::Start(element)
                if local_name(&element) == b"sheet"
                    && sheets_depth.is_some_and(|sheets| depth == sheets + 1) =>
            {
                entries.push(SheetEntry {
                    name: attr(&element, b"name")?,
                    relationship_id: attr(&element, b"id")?,
                    sheet_id: attr(&element, b"sheetId")?.and_then(|id| id.parse().ok()),
                    attributes: attributes(&element)?,
                });
            }
            Event::End(element)
                if local_name_from_end(&element) == b"sheets"
                    && sheets_depth.is_some_and(|sheets| depth < sheets) =>
            {
                sheets_depth = None;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(entries)
}

/// The relationship each id names, read as the reader reads it: the last one
/// with that id that has a target, so duplicate ids resolve the same way on
/// open, on save and on reopen.
pub(crate) fn relationships_by_id(relationships: &[Relationship]) -> HashMap<&str, &Relationship> {
    relationships
        .iter()
        .filter(|relationship| relationship.target().is_some())
        .filter_map(|relationship| relationship.id().map(|id| (id, relationship)))
        .collect()
}

fn part_reference(
    parts: &[(String, Vec<u8>)],
    relationships: &[Relationship],
    relationship_type: &str,
    fallback: &str,
) -> Option<PartReference> {
    if let Some(relationship) = relationships
        .iter()
        .find(|relationship| relationship.has_type(relationship_type))
        && let Some(target) = relationship.target()
        && let path = resolve_part_path("xl", target)
        && let Some((own, _)) = find_entry(parts, &path)
    {
        return Some(PartReference {
            path: in_own_case(own, path),
            relationship_id: relationship.id().map(str::to_owned),
        });
    }
    find_exact(parts, fallback).map(|_| PartReference {
        path: fallback.to_owned(),
        relationship_id: None,
    })
}

pub(crate) fn attributes(element: &BytesStart<'_>) -> Result<Vec<XmlAttribute>, ParseError> {
    element
        .attributes()
        .map(|attribute| {
            let attribute = attribute.map_err(xml_err)?;
            Ok(XmlAttribute {
                name: String::from_utf8_lossy(attribute.key.as_ref()).into_owned(),
                value: attribute
                    .normalized_value(quick_xml::XmlVersion::Implicit1_0)
                    .map_err(xml_err)?
                    .into_owned(),
            })
        })
        .collect()
}

pub(crate) fn attributes_from_fragment(fragment: &[u8]) -> Result<Vec<XmlAttribute>, ParseError> {
    let mut reader = Reader::from_reader(fragment);
    loop {
        match reader.read_event().map_err(xml_err)? {
            Event::Start(element) | Event::Empty(element) => return attributes(&element),
            Event::Eof => {
                return Err(ParseError::Malformed(
                    "xml fragment has no element".to_owned(),
                ));
            }
            _ => {}
        }
    }
}

fn local_name_from_end(element: &quick_xml::events::BytesEnd<'_>) -> Vec<u8> {
    element.name().local_name().as_ref().to_vec()
}
