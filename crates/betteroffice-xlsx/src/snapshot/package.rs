use std::collections::HashSet;
use std::sync::OnceLock;

use ooxml_opc::SourceContainer;
use xlsx_model::styles::Theme;
use xlsx_model::{SheetPicture, Stylesheet, Workbook as WorkbookModel, Xf};
use xlsx_parse::{
    AlternateContentSources, PackageFacts, PackageFactsEncoder, PackageFactsView, PreservedPackage,
    SheetAxes,
};

use super::{SnapshotError, SnapshotResult};
use crate::{CellAddress, Error, Result};

const PACKAGE_DEFERRED: bool = true;

type SheetAlternates = OnceLock<std::result::Result<Option<Box<AlternateContentSources>>, String>>;

pub(crate) enum PackageSlot {
    Present(PreservedPackage),
    Deferred {
        source: SourceContainer,
        facts: PackageFacts,
        rebuilt: OnceLock<std::result::Result<PreservedPackage, String>>,
        sheet_alternates: Vec<SheetAlternates>,
        unchecked_calculation_origins: HashSet<usize>,
        implicit_default_style: bool,
        answers: Box<PackedAnswers>,
    },
}

/// What a packed source was asked before.
#[derive(Default)]
pub(crate) struct PackedAnswers {
    annotations: OnceLock<bool>,
    table_formulas: OnceLock<bool>,
    structure_locked: OnceLock<bool>,
}

impl PackageSlot {
    pub(crate) fn deferred(
        source: SourceContainer,
        facts: PackageFacts,
        styles: &Stylesheet,
    ) -> Self {
        let sheet_alternates = (0..PackageFactsView::from_facts(&facts).source_sheet_count())
            .map(|_| OnceLock::new())
            .collect();
        Self::Deferred {
            source,
            facts,
            rebuilt: OnceLock::new(),
            sheet_alternates,
            unchecked_calculation_origins: HashSet::new(),
            implicit_default_style: styles.cell_xfs.first() == Some(&Xf::default()),
            answers: Box::default(),
        }
    }

    pub(crate) fn from_snapshot(
        source: SourceContainer,
        facts: PackageFacts,
        styles: &Stylesheet,
    ) -> SnapshotResult<Self> {
        if PACKAGE_DEFERRED {
            Ok(Self::deferred(source, facts, styles))
        } else {
            rebuild(&source)
                .map(Self::Present)
                .map_err(SnapshotError::new)
        }
    }

    pub(crate) fn facts(&self) -> PackageFactsView<'_> {
        match self {
            Self::Present(package) => PackageFactsView::from_package(package),
            Self::Deferred { facts, .. } => PackageFactsView::from_facts(facts),
        }
    }

    pub(crate) fn next_facts(
        &self,
        encoder: &mut PackageFactsEncoder,
        max_bytes: usize,
        retained: bool,
    ) -> SnapshotResult<Option<Vec<u8>>> {
        match self {
            Self::Present(package) => encoder.next(package, max_bytes),
            Self::Deferred { facts, .. } if retained => encoder.next_from_facts(facts, max_bytes),
            Self::Deferred { .. } => encoder.next(
                self.materialize()
                    .map_err(|failure| SnapshotError::new(failure.to_string()))?,
                max_bytes,
            ),
        }
        .map_err(|failure| SnapshotError::new(failure.to_string()))
    }

    /// Whether a row or column edit on the source sheet `sheet` may have to move or refuse a
    /// picture or shape. A deferred package answers without being rebuilt: it inflates only the
    /// sheet's relationship part and the drawing parts it names, and reads them with the parsers
    /// a save uses, so a drawing holding only charts leaves it deferred. Anything those parts
    /// cannot settle answers yes, which rebuilds the package and lets the full check decide.
    pub(crate) fn sheet_may_hold_drawing(&self, sheet: usize) -> bool {
        let Self::Deferred {
            source,
            facts,
            rebuilt,
            ..
        } = self
        else {
            return true;
        };
        if rebuilt.get().is_some() {
            return true;
        }
        let Some(path) = PackageFactsView::from_facts(facts).source_sheet_part(sheet) else {
            return true;
        };
        let rels = xlsx_parse::relationship_part_of(path);
        let inflate = |keep: &dyn Fn(&str) -> bool| {
            ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, keep)
        };
        let Ok(mut parts) = inflate(&|name| same_part(name, &rels)) else {
            return true;
        };
        let Some((_, rels_bytes)) = parts.first() else {
            return false;
        };
        let Some(targets) = xlsx_parse::sheet_drawing_targets(rels_bytes, path) else {
            return true;
        };
        if targets.is_empty() {
            return false;
        }
        match inflate(&|name| targets.iter().any(|target| same_part(name, target))) {
            Ok(drawings) => parts.extend(drawings),
            Err(_) => return true,
        }
        xlsx_parse::sheet_drawings_may_move(&parts, path)
    }

    /// Whether a row or column edit may have to move or refuse a comment or data validation. A
    /// deferred package answers once without being rebuilt, from its worksheets and their
    /// relationship parts, since a validation on any sheet may read the edited one. Anything it
    /// cannot inflate answers yes, which rebuilds the package and lets the full check decide.
    pub(crate) fn may_hold_annotations(&self) -> bool {
        let Self::Deferred {
            source,
            facts,
            rebuilt,
            answers,
            ..
        } = self
        else {
            return true;
        };
        if rebuilt.get().is_some() {
            return true;
        }
        *answers.annotations.get_or_init(|| {
            let facts = PackageFactsView::from_facts(facts);
            let wanted = (0..facts.source_sheet_count())
                .filter_map(|sheet| facts.source_sheet_part(sheet))
                .flat_map(|path| [path.to_owned(), xlsx_parse::relationship_part_of(path)])
                .map(|path| path.trim_start_matches('/').to_ascii_lowercase())
                .collect::<HashSet<_>>();
            let Ok(parts) = ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| {
                let name = name.trim_start_matches('/').to_ascii_lowercase();
                wanted.contains(&name) || name.contains("drawing") && name.ends_with(".xml")
            }) else {
                return true;
            };
            let holds = |bytes: &[u8], needle: &[u8]| {
                bytes.windows(needle.len()).any(|window| window == needle)
            };
            parts.iter().any(|(name, bytes)| {
                holds(bytes, b"dataValidation")
                    || holds(bytes, b"comments")
                    || holds(bytes, b"threadedComment")
                    || holds(bytes, b"vmlDrawing")
                    || name.ends_with(".rels") && holds(bytes, b"ctrlProp")
                    || name.to_ascii_lowercase().contains("drawing")
                        && xlsx_parse::names_cells(bytes)
            })
        })
    }

    /// Whether a source table may keep a formula with cell addresses, answered once. A deferred
    /// package is not rebuilt for it: it reads the relationship parts of its sheets and the tables
    /// they name. Anything it cannot read answers yes, which lets the rebuilt package decide.
    pub(crate) fn tables_may_name_cells(&self) -> bool {
        let (source, facts, answers) = match self {
            Self::Present(package) => return package.table_with_cell_formula().is_some(),
            Self::Deferred {
                source,
                facts,
                rebuilt,
                answers,
                ..
            } => match rebuilt.get() {
                Some(Ok(package)) => return package.table_with_cell_formula().is_some(),
                _ => (source, facts, answers),
            },
        };
        *answers.table_formulas.get_or_init(|| {
            let facts = PackageFactsView::from_facts(facts);
            let inflate = |names: &[String]| {
                ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| {
                    names.iter().any(|wanted| same_part(name, wanted))
                })
                .ok()
            };
            let sheets = (0..facts.source_sheet_count())
                .filter_map(|sheet| facts.source_sheet_part(sheet))
                .map(|path| (path, xlsx_parse::relationship_part_of(path)))
                .collect::<Vec<_>>();
            let wanted = sheets.iter().map(|(_, rels)| rels.clone());
            let Some(rels) = inflate(&wanted.collect::<Vec<_>>()) else {
                return true;
            };
            let mut tables = Vec::new();
            for (name, bytes) in &rels {
                for (path, _) in sheets.iter().filter(|(_, rels)| same_part(name, rels)) {
                    let Some(targets) = xlsx_parse::sheet_table_targets(bytes, path) else {
                        return true;
                    };
                    tables.extend(targets);
                }
            }
            !tables.is_empty()
                && inflate(&tables).is_none_or(|parts| {
                    parts
                        .iter()
                        .any(|(_, part)| xlsx_parse::table_names_cells(part))
                })
        })
    }

    /// The pictures and other drawn objects of source sheet `sheet`, those in its cells first. A
    /// deferred package inflates only the parts they are read from.
    pub(crate) fn source_sheet_pictures(&self, sheet: usize, theme: &Theme) -> Vec<SheetPicture> {
        let (source, facts) = match self {
            Self::Present(package) => return package.source_sheet_pictures(sheet, theme),
            Self::Deferred {
                source,
                facts,
                rebuilt,
                ..
            } => match rebuilt.get() {
                Some(Ok(package)) => return package.source_sheet_pictures(sheet, theme),
                _ => (source, facts),
            },
        };
        let Some(path) = PackageFactsView::from_facts(facts).source_sheet_part(sheet) else {
            return Vec::new();
        };
        let inflate = |names: &[String]| {
            ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| {
                names.iter().any(|wanted| same_part(name, wanted))
            })
            .unwrap_or_default()
        };
        let sheet_rels = xlsx_parse::relationship_part_of(path);
        let mut wanted = xlsx_parse::CELL_PICTURE_PARTS.map(str::to_owned).to_vec();
        wanted.push(sheet_rels.clone());
        let mut parts = inflate(&wanted);

        let mut pictures = if xlsx_parse::cell_picture_media(&parts).is_empty() {
            Vec::new()
        } else {
            parts.extend(inflate(&[path.to_owned()]));
            let media = xlsx_parse::sheet_cell_media(&parts, path);
            if !media.is_empty() {
                parts.extend(inflate(&media));
            }
            xlsx_parse::sheet_cell_pictures(&parts, path)
        };

        let Some(rels) = parts
            .iter()
            .find(|(name, _)| same_part(name, &sheet_rels))
            .map(|(_, rels)| rels)
        else {
            return pictures;
        };
        let Some(drawings) =
            xlsx_parse::sheet_drawing_targets(rels, path).filter(|drawings| !drawings.is_empty())
        else {
            return pictures;
        };
        let mut wanted = xlsx_parse::picture_source_parts(rels, path);
        for drawing in &drawings {
            wanted.push(drawing.clone());
            wanted.push(xlsx_parse::relationship_part_of(drawing));
        }
        parts.extend(inflate(&wanted));
        let charts: Vec<String> = drawings
            .iter()
            .flat_map(|drawing| {
                let rels = xlsx_parse::relationship_part_of(drawing);
                parts
                    .iter()
                    .find(|(name, _)| same_part(name, &rels))
                    .map(|(_, rels)| xlsx_parse::picture_source_parts(rels, drawing))
                    .unwrap_or_default()
            })
            .collect();
        if !charts.is_empty() {
            parts.extend(inflate(&charts));
        }
        pictures.extend(xlsx_parse::sheet_pictures(&parts, path, theme));
        pictures
    }

    /// Whether the whole file has been read.
    pub(crate) fn is_parsed(&self) -> bool {
        match self {
            Self::Present(_) => true,
            Self::Deferred { rebuilt, .. } => rebuilt.get().is_some(),
        }
    }

    /// Whether the pictures on source sheet `sheet` can be edited. A deferred package answers from
    /// the links between its parts; the edit itself reads the whole file and can still refuse.
    pub(crate) fn edits_drawing(&self, sheet: usize) -> bool {
        let edits = |package: &PreservedPackage| {
            PreservedPackage::picture_drawing(Some(package), Some(sheet), &Default::default(), true)
                .is_ok()
        };
        let (source, facts) = match self {
            Self::Present(package) => return edits(package),
            Self::Deferred {
                source,
                facts,
                rebuilt,
                ..
            } => match rebuilt.get() {
                Some(package) => return package.as_ref().is_ok_and(edits),
                None => (source, PackageFactsView::from_facts(facts)),
            },
        };
        let sheets = (0..facts.source_sheet_count()).filter_map(|at| facts.source_sheet_part(at));
        let links: Vec<(&str, String)> = sheets
            .map(|path| (path, xlsx_parse::relationship_part_of(path)))
            .collect();
        let rels = ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| {
            links.iter().any(|(_, rels)| same_part(name, rels))
        })
        .unwrap_or_default();
        let drawings = |path: &str, link: &str| {
            let (_, rels) = rels.iter().find(|(name, _)| same_part(name, link))?;
            xlsx_parse::sheet_drawing_targets(rels, path)
        };
        let Some(own) = facts.source_sheet_part(sheet) else {
            return false;
        };
        let (mut held, mut others) = (Vec::new(), Vec::new());
        for (path, link) in &links {
            let found = drawings(path, link).unwrap_or_default();
            if *path == own { &mut held } else { &mut others }.extend(found);
        }
        held.len() < 2 && !held.iter().any(|drawing| others.contains(drawing))
    }

    /// The bytes of source part `path`.
    /// The names the file gives its source sheets.
    pub(crate) fn source_sheet_names(&self) -> Vec<String> {
        self.part_bytes("xl/workbook.xml")
            .map(|bytes| xlsx_parse::source_sheet_names(&bytes))
            .unwrap_or_default()
    }

    pub(crate) fn part_bytes(&self, path: &str) -> Option<Vec<u8>> {
        match self {
            Self::Present(package) => package.part_bytes(path).map(<[u8]>::to_vec),
            Self::Deferred {
                source, rebuilt, ..
            } => match rebuilt.get() {
                Some(Ok(package)) => package.part_bytes(path).map(<[u8]>::to_vec),
                _ => ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| {
                    same_part(name, path)
                })
                .ok()?
                .pop()
                .map(|(_, bytes)| bytes),
            },
        }
    }

    pub(crate) fn materialize(&self) -> Result<&PreservedPackage> {
        match self {
            Self::Present(package) => Ok(package),
            Self::Deferred {
                source, rebuilt, ..
            } => rebuilt
                .get_or_init(|| rebuild(source))
                .as_ref()
                .map_err(|message| Error::Package(message.clone())),
        }
    }

    pub(crate) fn validate_defined_name_edits(
        &self,
        workbook: &WorkbookModel,
        origins: &[Option<usize>],
    ) -> Result<()> {
        if let Some(package) = self.materialized() {
            xlsx_parse::validate_defined_name_edits(workbook, package, origins)?;
        } else {
            let path = "xl/workbook.xml";
            let source = self
                .part_bytes(path)
                .ok_or_else(|| xlsx_parse::ParseError::MissingPart(path.into()))?;
            xlsx_parse::validate_defined_name_edits_from_workbook_xml(workbook, &source, origins)?;
        }
        Ok(())
    }

    /// Whether the workbook locks its structure. A packed file is not unpacked for the answer.
    pub(crate) fn structure_is_locked(&self) -> Result<bool> {
        let known = match self {
            Self::Present(package) => return Ok(package.structure_is_locked()),
            Self::Deferred { answers, .. } => &answers.structure_locked,
        };
        if let Some(locked) = known.get() {
            return Ok(*locked);
        }
        let locked = if let Some(package) = self.materialized() {
            package.structure_is_locked()
        } else {
            let path = "xl/workbook.xml";
            let source = self
                .part_bytes(path)
                .ok_or_else(|| xlsx_parse::ParseError::MissingPart(path.into()))?;
            xlsx_parse::workbook_xml_locks_structure(&source)
        };
        Ok(*known.get_or_init(|| locked))
    }

    pub(crate) fn sheet_may_have_alternate_content(&self, sheet: usize) -> bool {
        if let Some(package) = self.materialized() {
            return package
                .source_cell_facts(sheet)
                .is_some_and(|facts| facts.has_sheet_data_alternates());
        }
        let Self::Deferred {
            sheet_alternates, ..
        } = self
        else {
            unreachable!("a present package is materialized");
        };
        self.facts().source_sheet_is_worksheet(sheet)
            && sheet_alternates
                .get(sheet)
                .is_some_and(|cached| !matches!(cached.get(), Some(Ok(None))))
    }

    pub(crate) fn sheet_has_alternate_content(&self, sheet: usize) -> Result<bool> {
        if self.materialized().is_some() {
            return Ok(self.sheet_may_have_alternate_content(sheet));
        }
        Ok(self.sheet_alternate_source(sheet)?.is_some())
    }

    pub(crate) fn record_unchecked_calculation(
        &mut self,
        origins: &[Option<usize>],
        changed: &[CellAddress],
    ) {
        if let Self::Deferred {
            unchecked_calculation_origins,
            ..
        } = self
        {
            unchecked_calculation_origins.extend(
                changed
                    .iter()
                    .filter_map(|address| origins.get(address.sheet.0 as usize).copied().flatten()),
            );
        }
    }

    pub(crate) fn sheet_needs_alternate_validation(
        &self,
        sheet: usize,
        styles_changed: bool,
    ) -> bool {
        let Self::Deferred {
            unchecked_calculation_origins,
            sheet_alternates,
            ..
        } = self
        else {
            return false;
        };
        unchecked_calculation_origins.contains(&sheet)
            || (styles_changed
                && sheet_alternates
                    .get(sheet)
                    .is_some_and(|cached| matches!(cached.get(), Some(Ok(Some(_))))))
    }

    fn sheet_alternate_source(&self, sheet: usize) -> Result<Option<&AlternateContentSources>> {
        let Self::Deferred {
            source,
            facts,
            sheet_alternates,
            implicit_default_style,
            ..
        } = self
        else {
            unreachable!("a present package is materialized");
        };
        let facts = PackageFactsView::from_facts(facts);
        let Some((cached, path)) = sheet_alternates
            .get(sheet)
            .zip(facts.source_sheet_part(sheet))
            .filter(|_| facts.source_sheet_is_worksheet(sheet))
        else {
            return Ok(None);
        };
        cached
            .get_or_init(|| {
                load_sheet_alternates(source, sheet, path, *implicit_default_style)
                    .map_err(|error| error.to_string())
            })
            .as_ref()
            .map(|source| source.as_deref())
            .map_err(|error| Error::Package(error.clone()))
    }

    pub(crate) fn validate_alternate_content(
        &self,
        workbook: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<SheetAxes>],
        changed_origins: impl Iterator<Item = usize>,
    ) -> Result<()> {
        if let Some(package) = self.materialized() {
            return Ok(xlsx_parse::validate_alternate_content(
                workbook, package, origins, axes, false,
            )?);
        }
        for origin in changed_origins {
            if let Some(sources) = self.sheet_alternate_source(origin)? {
                sources.validate(workbook, origins, axes, false)?;
            }
        }
        Ok(())
    }

    #[cfg(test)]
    pub(crate) fn sheet_alternates_cached(&self, sheet: usize) -> bool {
        matches!(self, Self::Deferred { sheet_alternates, .. } if sheet_alternates[sheet].get().is_some())
    }

    /// The parsed package, without parsing a deferred one.
    pub(crate) fn materialized(&self) -> Option<&PreservedPackage> {
        match self {
            Self::Present(package) => Some(package),
            Self::Deferred { rebuilt, .. } => rebuilt.get()?.as_ref().ok(),
        }
    }
}

/// Whether two names are one package part: ASCII case does not tell parts apart.
pub(crate) fn same_part(left: &str, right: &str) -> bool {
    left.trim_start_matches('/')
        .eq_ignore_ascii_case(right.trim_start_matches('/'))
}

fn load_sheet_alternates(
    source: &SourceContainer,
    sheet: usize,
    path: &str,
    implicit_default_style: bool,
) -> std::result::Result<Option<Box<AlternateContentSources>>, xlsx_parse::ParseError> {
    let path = path.trim_start_matches('/');
    let mut worksheet =
        ooxml_opc::unzip_parts_where(source.as_bytes(), u64::MAX, |name| same_part(name, path))
            .map_err(xlsx_parse::ParseError::Malformed)?
            .pop();
    let (_, bytes) = worksheet
        .as_ref()
        .ok_or_else(|| xlsx_parse::ParseError::MissingPart(path.to_owned()))?;
    if !xlsx_parse::worksheet_has_alternate_content(bytes)? {
        return Ok(None);
    }
    let mut loaded = HashSet::from([path.to_ascii_lowercase()]);
    let mut remaining = ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES - bytes.len() as u64;
    let sources =
        AlternateContentSources::from_source(&[(sheet, path)], implicit_default_style, |paths| {
            let paths = paths
                .into_iter()
                .map(|path| path.trim_start_matches('/').to_ascii_lowercase())
                .filter(|path| loaded.insert(path.clone()))
                .collect::<HashSet<_>>();
            let mut parts = if paths.is_empty() {
                Vec::new()
            } else {
                ooxml_opc::unzip_parts_where(source.as_bytes(), remaining, |name| {
                    paths.contains(&name.trim_start_matches('/').to_ascii_lowercase())
                })
                .map_err(xlsx_parse::ParseError::Malformed)?
            };
            remaining -= parts
                .iter()
                .map(|(_, bytes)| bytes.len() as u64)
                .sum::<u64>();
            parts.extend(worksheet.take());
            Ok(parts)
        })?;
    Ok(Some(Box::new(sources)))
}

fn rebuild(source: &SourceContainer) -> std::result::Result<PreservedPackage, String> {
    #[cfg(test)]
    REBUILDS.set(REBUILDS.get() + 1);
    let parts = ooxml_opc::unzip_parts(source.as_bytes())?;
    xlsx_parse::parse_workbook_with_owned_package(parts)
        .map(|parsed| parsed.package)
        .map_err(|error| error.to_string())
}

#[cfg(test)]
thread_local! {
    static REBUILDS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

#[cfg(test)]
pub(crate) fn rebuild_count() -> usize {
    REBUILDS.get()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::{
        CalculationOptions, CalculationRequest, Cell, CellRef, CellValue, EditFailureCode,
        EditOperation, EditRequest, EditStep, ProposalEditInput, ProposalRequest, RangeAddress,
        RangeTarget, Sheet, SheetId, Viewport, Workbook, XlsxExportOptions,
    };
    use xlsx_ops::Op;

    fn source(protected: bool, unpatchable: bool) -> Vec<u8> {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        sheet.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number { value: 2.0 },
                formula: None,
                style: None,
            },
        );
        sheet.set_cell(
            CellRef::new(0, 1),
            Cell {
                value: CellValue::Number { value: 3.0 },
                formula: Some("A1+1".to_owned()),
                style: None,
            },
        );
        model.sheets = vec![sheet, Sheet::new("Other")];
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let worksheet = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        worksheet.1 = String::from_utf8(std::mem::take(&mut worksheet.1))
            .unwrap()
            .replace(
                "</worksheet>",
                r#"<drawing
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                r:id="draw"/></worksheet>"#,
            )
            .into_bytes();
        if protected {
            let worksheet = parts
                .iter_mut()
                .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
                .unwrap();
            worksheet.1 = String::from_utf8(std::mem::take(&mut worksheet.1))
                .unwrap()
                .replace(
                    "</worksheet>",
                    r#"<sheetProtection sheet="1"/></worksheet>"#,
                )
                .into_bytes();
        }
        parts.extend([
            (
                "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
                br#"<Relationships
                    xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                    <Relationship Id="draw" Target="../drawings/drawing1.xml"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"/>
                    </Relationships>"#
                    .to_vec(),
            ),
            (
                "xl/drawings/drawing1.xml".to_owned(),
                br#"<xdr:wsDr
                    xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                    <xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>
                    <xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:ext cx="914400" cy="914400"/>
                    <xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="chart"/>
                    </a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>
                    </xdr:oneCellAnchor></xdr:wsDr>"#
                    .to_vec(),
            ),
            (
                "xl/drawings/_rels/drawing1.xml.rels".to_owned(),
                br#"<Relationships
                    xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                    <Relationship Id="chart" Target="../charts/chart1.xml"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"/>
                    </Relationships>"#
                    .to_vec(),
            ),
            (
                "xl/charts/chart1.xml".to_owned(),
                br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart">
                    <c:chart><c:plotArea><c:barChart><c:ser><c:idx val="0"/>
                    <c:cat><c:numRef><c:f>Data!$A$1</c:f><c:numCache>
                    <c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:cat>
                    <c:val><c:numRef><c:f>Data!$A$1</c:f><c:numCache>
                    <c:pt idx="0"><c:v>2</c:v></c:pt></c:numCache></c:numRef></c:val>
                    </c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
                    .to_vec(),
            ),
        ]);
        if unpatchable {
            parts.push((
                "xl/pivotcache/pivotCacheDefinition1.xml".to_owned(),
                br#"<pivotCacheDefinition><cacheSource>
                    <worksheetSource sheet="Data" ref="A1:B4"/>
                    </cacheSource></pivotCacheDefinition>"#
                    .to_vec(),
            ));
        }
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    fn request(workbook: &Workbook, sheet: usize) -> EditRequest {
        EditRequest {
            expect_version: workbook.version(),
            source: Default::default(),
            history: Default::default(),
            calculation: CalculationRequest::default(),
            steps: vec![EditStep::new(EditOperation::SetCellInputs {
                target: RangeTarget {
                    sheet_id: format!("sheet:{sheet}"),
                    range: RangeAddress::A1 {
                        a1: "A1".to_owned(),
                    },
                },
                inputs: vec![vec!["5".to_owned()]],
            })],
        }
    }

    #[test]
    fn deferred_edit_ignores_wrappers_outside_the_grid() {
        let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        let (_, bytes) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        let xml = String::from_utf8(std::mem::take(bytes)).unwrap();
        *bytes = xml.replace(
            "</worksheet>",
            concat!(
                "<extLst><ext uri=\"urn:test\">",
                "<mc:AlternateContent xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\">",
                "<mc:Choice Requires=\"x\" xmlns:x=\"urn:test:ext\"><x:item/></mc:Choice>",
                "</mc:AlternateContent></ext></extLst></worksheet>",
            ),
        ).into_bytes();
        let mut workbook = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
        workbook.defer_source_package_for_test().unwrap();
        let before = rebuild_count();
        let result = workbook
            .edit_cell(
                SheetId(0),
                CellRef::new(0, 0),
                "5",
                CalculationOptions::default(),
            )
            .unwrap();
        assert!(result.applied);
        assert_eq!(rebuild_count(), before);
        assert!(workbook.source_package_is_unmaterialized_for_test());
        let parts = ooxml_opc::unzip_parts(&workbook.save().unwrap()).unwrap();
        let reopened = xlsx_parse::parse_workbook(&parts).unwrap();
        assert_eq!(
            reopened.sheets[0].cell(CellRef::new(0, 0)).unwrap().value,
            CellValue::Number { value: 5.0 }
        );
        assert_eq!(
            reopened.sheets[0].cell(CellRef::new(0, 1)).unwrap().value,
            CellValue::Number { value: 6.0 }
        );
    }

    #[test]
    fn deferred_slot_draws_pictures_without_parsing() {
        let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        for (path, bytes) in &mut parts {
            let (from, to) = match path.as_str() {
                "xl/drawings/drawing1.xml" => (
                    "</xdr:wsDr>",
                    r#"<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="952500" cy="952500"/>
                    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="3" name="Picture"/><xdr:cNvPicPr/>
                    </xdr:nvPicPr><xdr:blipFill><a:blip r:embed="image"/></xdr:blipFill>
                    <xdr:spPr/></xdr:pic><xdr:clientData/></xdr:absoluteAnchor>
                    <xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>
                    <xdr:row>1</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>
                    <xdr:ext cx="190500" cy="95250"/>
                    <xdr:pic><xdr:nvPicPr><xdr:cNvPr id="4" name="Logo" descr="Our logo"/>
                    <xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="image"/>
                    </xdr:blipFill><xdr:spPr><a:xfrm rot="5400000"/></xdr:spPr></xdr:pic>
                    <xdr:clientData/></xdr:oneCellAnchor></xdr:wsDr>"#,
                ),
                "xl/drawings/_rels/drawing1.xml.rels" => (
                    "</Relationships>",
                    r#"<Relationship Id="image" Target="../media/image1.png"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"/></Relationships>"#,
                ),
                _ => continue,
            };
            *bytes = String::from_utf8(std::mem::take(bytes))
                .unwrap()
                .replace(from, to)
                .into_bytes();
        }
        parts.push(("xl/media/image1.png".to_owned(), b"image".to_vec()));
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut workbook = Workbook::open(&bytes).unwrap();
        let present = Workbook::open(&bytes).unwrap();
        workbook.defer_source_package_for_test().unwrap();
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        };
        let deferred = workbook.display_list(&viewport).unwrap();
        assert!(deferred.commands.iter().any(|command| matches!(
            command,
            xlsx_render::DrawCmd::Image { asset_id, .. } if &**asset_id == "xl/media/image1.png"
        )));
        let regions: Vec<_> = deferred.pictures.iter().collect();
        let can: Vec<_> = regions.iter().map(|r| (r.movable, r.resizable)).collect();
        assert_eq!(can, [(false, false), (true, true)]);
        assert_eq!(regions[1].label, "Our logo");
        assert!(regions[0].order < regions[1].order);
        assert_eq!(deferred, present.display_list(&viewport).unwrap());
        assert_eq!(
            workbook.media_bytes("xl/media/image1.png").unwrap(),
            b"image"
        );
        assert!(workbook.source_package_is_unmaterialized_for_test());
    }

    #[test]
    fn deferred_slot_does_not_parse_until_save() {
        let bytes = source(true, true);
        let mut workbook = Workbook::open(&bytes).unwrap();
        let mut present = Workbook::open(&bytes).unwrap();
        assert_eq!(workbook.model().sheets[0].charts.len(), 1);
        workbook.defer_source_package_for_test().unwrap();
        assert!(workbook.source_package_is_unmaterialized_for_test());
        let viewport = Viewport {
            x: 0.0,
            y: 0.0,
            width: 600.0,
            height: 400.0,
        };
        let initial = workbook.display_list(&viewport).unwrap();
        assert_eq!(initial.charts.len(), 1);
        assert_eq!(initial, present.display_list(&viewport).unwrap());
        for workbook in [&mut workbook, &mut present] {
            workbook
                .edit_cell(
                    SheetId(0),
                    CellRef::new(0, 0),
                    "4",
                    CalculationOptions::default(),
                )
                .unwrap();
        }
        let repainted = workbook.display_list(&viewport).unwrap();
        assert_eq!(repainted.charts.len(), 1);
        assert_eq!(repainted, present.display_list(&viewport).unwrap());
        assert_ne!(initial, repainted);
        workbook.sheet_info().unwrap();
        workbook.sheet_info_for(SheetId(1)).unwrap();
        let _ = workbook.version();
        assert!(
            workbook
                .validate_edits(&request(&workbook, 0))
                .unwrap()
                .is_ok()
        );
        let refused = workbook
            .validate_edits(&request(&workbook, 1))
            .unwrap()
            .unwrap_err();
        assert_eq!(refused.failure.code, EditFailureCode::LockedTarget);
        assert_eq!(
            refused.failure.message,
            r#"A1 is locked on protected sheet "Other""#
        );
        let error = workbook
            .apply_ops(
                vec![Op::RenameSheet {
                    sheet: SheetId(0),
                    name: "Renamed".to_owned(),
                }],
                CalculationOptions::default(),
            )
            .unwrap_err();
        assert!(error.to_string().contains("cannot be rewritten"));
        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at: 10,
                    count: 1,
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        workbook
            .propose(
                ProposalRequest {
                    agent_id: "test".to_owned(),
                    note: Some(String::new()),
                    edits: vec![ProposalEditInput {
                        sheet: SheetId(0),
                        cell: CellRef::new(0, 0),
                        input: "6".to_owned(),
                        number_format: None,
                    }],
                },
                CalculationOptions::default(),
            )
            .unwrap();
        workbook.display_list(&viewport).unwrap();
        assert!(workbook.source_package_is_unmaterialized_for_test());
        workbook.save().unwrap();
        assert!(!workbook.source_package_is_unmaterialized_for_test());
    }

    /// A validation on another sheet reads the edited one, so a deferred package rebuilds for a
    /// row insert and saves what a present one saves.
    #[test]
    fn deferred_row_insert_moves_a_validation_another_sheet_reads() {
        let mut parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        let other = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
            .unwrap();
        other.1 = String::from_utf8(std::mem::take(&mut other.1))
            .unwrap()
            .replace(
                "</worksheet>",
                r#"<dataValidations count="1"><dataValidation type="list" sqref="A1"><formula1>Data!$A$1:$A$3</formula1></dataValidation></dataValidations></worksheet>"#,
            )
            .into_bytes();
        let bytes = ooxml_opc::rezip_parts(&parts).unwrap();
        let mut present = Workbook::open(&bytes).unwrap();
        let mut deferred = Workbook::open(&bytes).unwrap();
        deferred.defer_source_package_for_test().unwrap();
        for workbook in [&mut present, &mut deferred] {
            workbook
                .apply_ops(
                    vec![Op::InsertRows {
                        sheet: SheetId(0),
                        at: 1,
                        count: 1,
                    }],
                    CalculationOptions::default(),
                )
                .unwrap();
        }
        assert!(!deferred.source_package_is_unmaterialized_for_test());
        let saved = present.save().unwrap();
        assert_eq!(deferred.save().unwrap(), saved);
        let other = ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "xl/worksheets/sheet2.xml")
            .unwrap();
        assert!(
            String::from_utf8(other.1)
                .unwrap()
                .contains("<formula1>Data!$A$1:$A$4</formula1>")
        );
    }

    #[test]
    fn rebuilt_package_save_matches_present() {
        let bytes = source(false, false);
        let mut present = Workbook::open(&bytes).unwrap();
        let mut deferred = Workbook::open(&bytes).unwrap();
        deferred.defer_source_package_for_test().unwrap();
        assert_eq!(present.save().unwrap(), deferred.save().unwrap());
        assert!(!deferred.source_package_is_unmaterialized_for_test());
        for workbook in [&mut present, &mut deferred] {
            workbook
                .edit_cell(
                    SheetId(0),
                    CellRef::new(0, 0),
                    "7",
                    CalculationOptions::default(),
                )
                .unwrap();
        }
        assert_eq!(present.save().unwrap(), deferred.save().unwrap());
        for workbook in [&mut present, &mut deferred] {
            workbook.recalculate_all(CalculationOptions::default());
        }
        assert_eq!(present.save().unwrap(), deferred.save().unwrap());
        for workbook in [&mut present, &mut deferred] {
            workbook.set_active_sheet(SheetId(1)).unwrap();
        }
        assert_eq!(present.save().unwrap(), deferred.save().unwrap());
        for workbook in [&mut present, &mut deferred] {
            workbook
                .apply_ops(
                    vec![Op::InsertRows {
                        sheet: SheetId(0),
                        at: 0,
                        count: 1,
                    }],
                    CalculationOptions::default(),
                )
                .unwrap();
        }
        assert_eq!(present.save().unwrap(), deferred.save().unwrap());
    }

    #[test]
    fn deferred_structured_export_materializes_and_matches_present() {
        let bytes = source(true, true);
        let present = Workbook::open_for_read(&bytes).unwrap();
        let mut deferred = Workbook::open_for_read(&bytes).unwrap();
        deferred.defer_source_package_for_test().unwrap();
        assert!(deferred.source_package_is_unmaterialized_for_test());
        let options = XlsxExportOptions::default();
        let present = present
            .export_structured(&options)
            .unwrap()
            .unwrap()
            .content;
        let deferred_content = deferred
            .export_structured(&options)
            .unwrap()
            .unwrap()
            .content;
        assert_eq!(
            serde_json::to_value(present).unwrap(),
            serde_json::to_value(deferred_content).unwrap()
        );
        assert!(!deferred.source_package_is_unmaterialized_for_test());
    }

    #[test]
    fn deferred_rebuild_failure_is_cached() {
        let parts = ooxml_opc::unzip_parts(&source(false, false)).unwrap();
        let package = xlsx_parse::parse_workbook_with_owned_package(parts)
            .unwrap()
            .package;
        let slot = PackageSlot::deferred(
            SourceContainer::new(b"invalid zip".to_vec()),
            PackageFacts::from_package(&package),
            &package.original_workbook().styles,
        );
        let first = slot.materialize().unwrap_err().to_string();
        let PackageSlot::Deferred { rebuilt, .. } = &slot else {
            panic!("expected deferred package");
        };
        let cached = rebuilt.get().unwrap();
        assert!(cached.is_err());
        assert_eq!(slot.materialize().unwrap_err().to_string(), first);
        assert!(std::ptr::eq(cached, rebuilt.get().unwrap()));
    }

    #[test]
    fn snapshot_package_policy_uses_the_selected_mode() {
        let source = SourceContainer::new(source(false, false));
        let package = rebuild(&source).unwrap();
        let slot = PackageSlot::from_snapshot(
            source,
            PackageFacts::from_package(&package),
            &package.original_workbook().styles,
        )
        .unwrap();
        if PACKAGE_DEFERRED {
            let PackageSlot::Deferred { rebuilt, .. } = slot else {
                panic!("expected deferred package");
            };
            assert!(rebuilt.get().is_none());
        } else {
            assert!(matches!(slot, PackageSlot::Present(_)));
        }
    }

    #[test]
    fn deferred_slot_remains_send_and_sync() {
        fn assert_send_sync<T: Send + Sync>() {}
        assert_send_sync::<PackageSlot>();
        assert_send_sync::<Workbook>();
    }

    /// A sheet whose relationship names its drawing through a character reference: the parser a
    /// save uses still finds the drawing, so a deferred package is rebuilt and the edit judged
    /// as it would be on an open one.
    fn escaped_drawing_source() -> Vec<u8> {
        let mut model = xlsx_model::Workbook::default();
        let mut sheet = Sheet::new("Data");
        for row in 0..12 {
            sheet.set_cell(
                CellRef::new(row, 0),
                Cell {
                    value: CellValue::Number { value: 1.0 },
                    formula: None,
                    style: None,
                },
            );
        }
        model.sheets = vec![sheet];
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        let worksheet = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/worksheets/sheet1.xml")
            .unwrap();
        worksheet.1 = String::from_utf8(std::mem::take(&mut worksheet.1))
            .unwrap()
            .replace(
                "</worksheet>",
                r#"<drawing xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="draw"/></worksheet>"#,
            )
            .into_bytes();
        parts.extend([
            (
                "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
                br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="draw" Target="../drawings/drawing1.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/draw&#x69;ng"/></Relationships>"#
                    .to_vec(),
            ),
            (
                "xl/drawings/drawing1.xml".to_owned(),
                br#"<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"><xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>4</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>3</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>6</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="2" name="Box"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>"#
                    .to_vec(),
            ),
        ]);
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn an_escaped_drawing_relationship_is_judged_like_any_other_on_a_deferred_package() {
        let bytes = escaped_drawing_source();
        let mut workbook = Workbook::open(&bytes).unwrap();
        workbook.defer_source_package_for_test().unwrap();
        let error = workbook
            .apply_ops(
                vec![Op::DeleteRows {
                    sheet: SheetId(0),
                    at: 3,
                    count: 5,
                }],
                CalculationOptions::default(),
            )
            .unwrap_err();
        assert!(
            error.to_string().contains("xl/drawings/drawing1.xml"),
            "{error}"
        );
        workbook
            .apply_ops(
                vec![Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 2,
                }],
                CalculationOptions::default(),
            )
            .unwrap();
        let saved = workbook.save().unwrap();
        let drawing = ooxml_opc::unzip_parts(&saved)
            .unwrap()
            .into_iter()
            .find(|(path, _)| path == "xl/drawings/drawing1.xml")
            .map(|(_, bytes)| String::from_utf8(bytes).unwrap())
            .unwrap();
        assert!(drawing.contains("<xdr:row>6</xdr:row>"), "{drawing}");
        assert!(drawing.contains("<xdr:row>8</xdr:row>"), "{drawing}");
    }

    /// `Data` with the table `Amounts`, whose part `xl/{part}` keeps the formula `kept`, and
    /// `Other` with the formula `read`.
    fn table_source(part: &str, kept: &str, read: &str) -> Vec<u8> {
        let mut data = Sheet::new("Data");
        let cells = [
            CellValue::Text {
                value: "Amt".to_owned(),
            },
            CellValue::Number { value: 1.0 },
            CellValue::Number { value: 2.0 },
        ];
        for (row, value) in cells.into_iter().enumerate() {
            data.set_cell(
                CellRef::new(row as u32, 0),
                Cell {
                    value,
                    formula: None,
                    style: None,
                },
            );
        }
        let mut other = Sheet::new("Other");
        other.set_cell(
            CellRef::new(0, 0),
            Cell {
                value: CellValue::Number { value: 3.0 },
                formula: Some(read.to_owned()),
                style: None,
            },
        );
        let model = WorkbookModel {
            sheets: vec![data, other],
            ..Default::default()
        };
        let mut parts = xlsx_parse::serialize_workbook(&model).unwrap();
        parts.push((
            "xl/worksheets/_rels/sheet1.xml.rels".to_owned(),
            format!(
                r#"<Relationships
                xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="table" Target="../{part}"
Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"/>
                </Relationships>"#
            )
            .into_bytes(),
        ));
        parts.push((
            format!("xl/{part}"),
            format!(
                r#"<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1"
                name="Amounts" displayName="Amounts" ref="A1:A3"><tableColumns count="1">
                <tableColumn id="1" name="Amt"><calculatedColumnFormula>{kept}</calculatedColumnFormula>
                </tableColumn></tableColumns></table>"#
            )
            .into_bytes(),
        ));
        ooxml_opc::rezip_parts(&parts).unwrap()
    }

    #[test]
    fn a_deferred_package_keeps_the_sheets_of_a_locked_structure_without_a_rebuild() {
        let free = source(false, false);
        let mut parts = ooxml_opc::unzip_parts(&free).unwrap();
        let (_, xml) = parts
            .iter_mut()
            .find(|(path, _)| path == "xl/workbook.xml")
            .unwrap();
        *xml = String::from_utf8(std::mem::take(xml))
            .unwrap()
            .replace(
                "<sheets>",
                r#"<workbookProtection lockStructure="1"/><sheets>"#,
            )
            .into_bytes();
        let locked = ooxml_opc::rezip_parts(&parts).unwrap();
        for (path, bytes) in &mut parts {
            *path = path.replace("workbook.xml", "workbook2.xml");
            if matches!(path.as_str(), "[Content_Types].xml" | "_rels/.rels") {
                let text = String::from_utf8(std::mem::take(bytes)).unwrap();
                assert!(text.contains("xl/workbook.xml"));
                *bytes = text
                    .replace("xl/workbook.xml", "xl/workbook2.xml")
                    .into_bytes();
            }
        }
        let locked_elsewhere = ooxml_opc::rezip_parts(&parts).unwrap();
        for (bytes, refused) in [(free, false), (locked, true), (locked_elsewhere, true)] {
            let mut workbook = Workbook::open(&bytes).unwrap();
            workbook.defer_source_package_for_test().unwrap();
            let rename = Op::RenameSheet {
                sheet: SheetId(1),
                name: "Renamed".into(),
            };
            let edit = workbook.apply_ops(vec![rename], CalculationOptions::default());
            assert_eq!(edit.is_err(), refused);
            if refused {
                assert!(workbook.source_package_is_unmaterialized_for_test());
            }
        }
    }

    #[test]
    fn a_deferred_package_is_rebuilt_only_to_refuse_a_table_formula_that_names_cells() {
        for part in ["tables/table1.xml", "amounts.xml"] {
            for (kept, read, refused) in [
                ("Amounts[[#This Row],[Amt]]*2", "SUM(Amounts[Amt])", false),
                ("A2*$D$20", "SUM(Data!A2:A3)", false),
                ("A2*$D$20", "SUM(Amounts[Amt])", true),
            ] {
                let mut workbook = Workbook::open(&table_source(part, kept, read)).unwrap();
                workbook.defer_source_package_for_test().unwrap();
                let insert = Op::InsertRows {
                    sheet: SheetId(0),
                    at: 0,
                    count: 1,
                };
                let edit = workbook.apply_ops(vec![insert], CalculationOptions::default());
                assert_eq!(edit.is_err(), refused, "{part} {kept} {read}");
                assert_eq!(
                    workbook.source_package_is_unmaterialized_for_test(),
                    !refused,
                    "{part} {kept} {read}"
                );
            }
        }
    }
}
