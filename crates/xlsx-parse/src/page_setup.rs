use std::str::FromStr;

use serde::{Deserialize, Serialize};
use xlsx_model::sheet_qualifier::{
    parse_sheet_token, qualified_target, sheet_names_equal, skip_string,
};
use xlsx_model::{CellRange, CellRef, DefinedName, MAX_COLS, MAX_ROWS, SheetId};

use crate::ParseError;
use crate::header_footer::bool_attribute;
use crate::package::{XmlAttribute, XmlTemplate, attributes_from_fragment};
use crate::read::parse_index;

#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum PageOrientation {
    #[default]
    Default,
    Portrait,
    Landscape,
}

#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum PageOrder {
    #[default]
    DownThenOver,
    OverThenDown,
}

/// Page margins in inches.
#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PageMargins {
    pub left: f64,
    pub right: f64,
    pub top: f64,
    pub bottom: f64,
    pub header: f64,
    pub footer: f64,
}

#[derive(Clone, Debug, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct PageBreak {
    pub id: u32,
    pub min: Option<u32>,
    pub max: Option<u32>,
    pub manual: bool,
    pub pt: bool,
}

#[derive(Clone, Debug, Deserialize, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetPageSetup {
    pub paper_size: Option<u32>,
    pub paper_width: Option<String>,
    pub paper_height: Option<String>,
    pub orientation: PageOrientation,
    pub scale: Option<u32>,
    pub first_page_number: Option<u32>,
    pub use_first_page_number: bool,
    pub fit_to_width: Option<u32>,
    pub fit_to_height: Option<u32>,
    pub page_order: PageOrder,
    pub black_and_white: bool,
    pub draft: bool,
    pub horizontal_dpi: Option<u32>,
    pub vertical_dpi: Option<u32>,
    pub cell_comments: Option<String>,
    pub errors: Option<String>,
    pub fit_to_page: bool,
    pub margins: Option<PageMargins>,
    pub horizontal_centered: bool,
    pub vertical_centered: bool,
    pub headings: bool,
    pub grid_lines: bool,
    pub grid_lines_set: bool,
    pub row_breaks: Vec<PageBreak>,
    pub col_breaks: Vec<PageBreak>,
}

impl Default for SheetPageSetup {
    fn default() -> Self {
        Self {
            paper_size: None,
            paper_width: None,
            paper_height: None,
            orientation: PageOrientation::default(),
            scale: None,
            first_page_number: None,
            use_first_page_number: false,
            fit_to_width: None,
            fit_to_height: None,
            page_order: PageOrder::default(),
            black_and_white: false,
            draft: false,
            horizontal_dpi: None,
            vertical_dpi: None,
            cell_comments: None,
            errors: None,
            fit_to_page: false,
            margins: None,
            horizontal_centered: false,
            vertical_centered: false,
            headings: false,
            grid_lines: false,
            grid_lines_set: true,
            row_breaks: Vec::new(),
            col_breaks: Vec::new(),
        }
    }
}

impl SheetPageSetup {
    /// Returns fit width and height in pages, defaulting each to one.
    pub fn fit_dimensions(&self) -> (u32, u32) {
        (
            self.fit_to_width.unwrap_or(1),
            self.fit_to_height.unwrap_or(1),
        )
    }
}

/// Reads print setup from worksheet XML.
pub fn parse_page_setup(source: &[u8]) -> Option<SheetPageSetup> {
    from_template(&XmlTemplate::capture(source).ok()?).ok()
}

pub(crate) fn from_template(template: &XmlTemplate) -> Result<SheetPageSetup, ParseError> {
    let mut setup = SheetPageSetup::default();
    if let Some(attributes) = child_attributes(template, "pageSetup")? {
        setup.paper_size = number(&attributes, "paperSize");
        setup.paper_width = attribute(&attributes, "paperWidth").map(str::to_owned);
        setup.paper_height = attribute(&attributes, "paperHeight").map(str::to_owned);
        setup.orientation = match attribute(&attributes, "orientation") {
            Some("portrait") => PageOrientation::Portrait,
            Some("landscape") => PageOrientation::Landscape,
            _ => PageOrientation::Default,
        };
        setup.scale = number(&attributes, "scale");
        setup.first_page_number = number(&attributes, "firstPageNumber");
        setup.use_first_page_number = bool_attribute(&attributes, "useFirstPageNumber", false);
        setup.fit_to_width = number(&attributes, "fitToWidth");
        setup.fit_to_height = number(&attributes, "fitToHeight");
        if attribute(&attributes, "pageOrder") == Some("overThenDown") {
            setup.page_order = PageOrder::OverThenDown;
        }
        setup.black_and_white = bool_attribute(&attributes, "blackAndWhite", false);
        setup.draft = bool_attribute(&attributes, "draft", false);
        setup.horizontal_dpi = number(&attributes, "horizontalDpi");
        setup.vertical_dpi = number(&attributes, "verticalDpi");
        setup.cell_comments = attribute(&attributes, "cellComments").map(str::to_owned);
        setup.errors = attribute(&attributes, "errors").map(str::to_owned);
    }
    if let Some(properties) = template.child("sheetPr")
        && let Some(attributes) =
            child_attributes(&template.capture_child(properties)?, "pageSetUpPr")?
    {
        setup.fit_to_page = bool_attribute(&attributes, "fitToPage", false);
    }
    if let Some(attributes) = child_attributes(template, "pageMargins")? {
        setup.margins = margins(&attributes);
    }
    if let Some(attributes) = child_attributes(template, "printOptions")? {
        setup.horizontal_centered = bool_attribute(&attributes, "horizontalCentered", false);
        setup.vertical_centered = bool_attribute(&attributes, "verticalCentered", false);
        setup.headings = bool_attribute(&attributes, "headings", false);
        setup.grid_lines = bool_attribute(&attributes, "gridLines", false);
        setup.grid_lines_set = bool_attribute(&attributes, "gridLinesSet", true);
    }
    setup.row_breaks = breaks(template, "rowBreaks")?;
    setup.col_breaks = breaks(template, "colBreaks")?;
    Ok(setup)
}

fn child_attributes(
    template: &XmlTemplate,
    name: &str,
) -> Result<Option<Vec<XmlAttribute>>, ParseError> {
    template
        .child(name)
        .map(|child| attributes_from_fragment(&child.bytes))
        .transpose()
}

fn attribute<'a>(attributes: &'a [XmlAttribute], name: &str) -> Option<&'a str> {
    attributes
        .iter()
        .find(|attribute| attribute.local_name() == name)
        .map(|attribute| attribute.value.as_str())
}

fn number<T: FromStr>(attributes: &[XmlAttribute], name: &str) -> Option<T> {
    attribute(attributes, name)?.trim().parse().ok()
}

fn margins(attributes: &[XmlAttribute]) -> Option<PageMargins> {
    let inches = |name| number::<f64>(attributes, name).filter(|value| value.is_finite());
    Some(PageMargins {
        left: inches("left")?,
        right: inches("right")?,
        top: inches("top")?,
        bottom: inches("bottom")?,
        header: inches("header")?,
        footer: inches("footer")?,
    })
}

fn breaks(template: &XmlTemplate, name: &str) -> Result<Vec<PageBreak>, ParseError> {
    let mut breaks = Vec::new();
    if let Some(container) = template.child(name) {
        let container = template.capture_child(container)?;
        for child in container.children_named("brk") {
            let attributes = attributes_from_fragment(&child.bytes)?;
            if let Some(id) = number(&attributes, "id") {
                breaks.push(PageBreak {
                    id,
                    min: number(&attributes, "min"),
                    max: number(&attributes, "max"),
                    manual: bool_attribute(&attributes, "man", false),
                    pt: bool_attribute(&attributes, "pt", false),
                });
            }
        }
    }
    Ok(breaks)
}

/// Print areas and titles with zero-based, inclusive row and column coordinates.
#[derive(Clone, Debug, Default, Deserialize, Eq, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub struct SheetPrintRanges {
    pub print_area: Vec<CellRange>,
    pub title_rows: Option<(u32, u32)>,
    pub title_cols: Option<(u32, u32)>,
}

/// Reads the sheet-scoped print area and titles from workbook defined names.
pub fn parse_print_ranges(
    names: &[DefinedName],
    sheet: SheetId,
    sheet_name: &str,
) -> SheetPrintRanges {
    let mut ranges = SheetPrintRanges::default();
    for name in names.iter().filter(|name| name.local_sheet == Some(sheet)) {
        let is_area = name.name.eq_ignore_ascii_case("_xlnm.Print_Area");
        if !is_area && !name.name.eq_ignore_ascii_case("_xlnm.Print_Titles") {
            continue;
        }
        let references =
            union_parts(&name.formula).filter_map(|part| print_reference(part, sheet_name));
        if is_area {
            ranges
                .print_area
                .extend(references.map(PrintReference::area));
        } else {
            for reference in references {
                match reference {
                    PrintReference::Rows(rows) => {
                        ranges.title_rows.get_or_insert(rows);
                    }
                    PrintReference::Cols(cols) => {
                        ranges.title_cols.get_or_insert(cols);
                    }
                    PrintReference::Cells(_) => {}
                }
            }
        }
    }
    ranges
}

enum PrintReference {
    Cells(CellRange),
    Rows((u32, u32)),
    Cols((u32, u32)),
}

impl PrintReference {
    fn area(self) -> CellRange {
        match self {
            Self::Cells(range) => range,
            Self::Rows((start, end)) => {
                CellRange::new(CellRef::new(start, 0), CellRef::new(end, MAX_COLS - 1))
            }
            Self::Cols((start, end)) => {
                CellRange::new(CellRef::new(0, start), CellRef::new(MAX_ROWS - 1, end))
            }
        }
    }
}

fn print_reference(part: &str, sheet_name: &str) -> Option<PrintReference> {
    let address = on_sheet(part, sheet_name)?;
    let Some((first, last)) = address.split_once(':') else {
        return CellRange::parse_a1(&address.to_ascii_uppercase())
            .ok()
            .map(PrintReference::Cells);
    };
    let first = first.trim().to_ascii_uppercase();
    let last = on_sheet(last, sheet_name)?.to_ascii_uppercase();
    if let (Ok(first), Ok(last)) = (CellRef::parse_a1(&first), CellRef::parse_a1(&last)) {
        return Some(PrintReference::Cells(CellRange::new(first, last)));
    }
    if let (Some(first), Some(last)) = (row_index(&first), row_index(&last)) {
        return Some(PrintReference::Rows((first.min(last), first.max(last))));
    }
    let first = column_index(&first)?;
    let last = column_index(&last)?;
    Some(PrintReference::Cols((first.min(last), first.max(last))))
}

fn row_index(address: &str) -> Option<u32> {
    let digits = address.strip_prefix('$').unwrap_or(address);
    if !digits.bytes().all(|byte| byte.is_ascii_digit()) {
        return None;
    }
    parse_index(digits, MAX_ROWS).ok()
}

fn column_index(letters: &str) -> Option<u32> {
    CellRef::parse_a1(&format!("{letters}$1"))
        .ok()
        .map(|cell| cell.col)
}

fn on_sheet<'a>(part: &'a str, sheet_name: &str) -> Option<&'a str> {
    let part = part.trim();
    if let Some(token) = parse_sheet_token(part, 0)
        && let Some(start) = qualified_target(part, token.end)
    {
        return sheet_names_equal(&token.name, sheet_name).then_some(&part[start..]);
    }
    Some(part)
}

fn union_parts(formula: &str) -> impl Iterator<Item = &str> {
    let formula = formula.trim();
    let mut remaining = formula.strip_prefix('=').unwrap_or(formula);
    std::iter::from_fn(move || {
        if remaining.is_empty() {
            return None;
        }
        let mut depth = 0usize;
        let mut quoted_end = 0;
        for (index, byte) in remaining.bytes().enumerate() {
            if index < quoted_end {
                continue;
            }
            match byte {
                b'\'' => {
                    if let Some(token) = parse_sheet_token(remaining, index) {
                        quoted_end = token.end;
                    }
                }
                b'"' => quoted_end = skip_string(remaining, index),
                b'(' | b'[' | b'{' => depth += 1,
                b')' | b']' | b'}' => depth = depth.saturating_sub(1),
                b',' if depth == 0 => {
                    let (part, rest) = remaining.split_at(index);
                    remaining = &rest[1..];
                    return Some(part);
                }
                _ => {}
            }
        }
        Some(std::mem::take(&mut remaining))
    })
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn reads_all_page_setup_fields_and_preserves_source_parts() {
        let body = concat!(
            r#"<sheetPr><pageSetUpPr fitToPage="true"/></sheetPr><sheetData/>"#,
            r#"<printOptions horizontalCentered="1" verticalCentered="true" "#,
            r#"headings="true" gridLines="1" gridLinesSet="0"/>"#,
            r#"<pageMargins left="0.5" right="0.6" top="0.7" bottom="0.8" "#,
            r#"header="0.2" footer="0.3"/>"#,
            r#"<pageSetup paperSize="9" paperWidth="210mm" paperHeight="297mm" "#,
            r#"orientation="landscape" scale="80" firstPageNumber="3" useFirstPageNumber="1" "#,
            r#"fitToWidth="2" fitToHeight="0" pageOrder="overThenDown" blackAndWhite="true" "#,
            r#"draft="1" horizontalDpi="600" verticalDpi="300" cellComments="asDisplayed" "#,
            r#"errors="dash"/>"#,
            r#"<rowBreaks count="2" manualBreakCount="1">"#,
            r#"<brk id="12" min="0" max="16383" man="1" pt="true"/><brk id="20"/>"#,
            r#"</rowBreaks><colBreaks><brk id="4" min="2" max="9" man="false" pt="0"/>"#,
            r#"</colBreaks>"#,
        );
        let parts = crate::tests::package(body, &[], false);
        let parsed = crate::parse_workbook_with_package(&parts).unwrap();
        let setup = parsed.package.source_sheet_page_setup(0).unwrap();
        assert_eq!(
            setup,
            SheetPageSetup {
                paper_size: Some(9),
                paper_width: Some("210mm".into()),
                paper_height: Some("297mm".into()),
                orientation: PageOrientation::Landscape,
                scale: Some(80),
                first_page_number: Some(3),
                use_first_page_number: true,
                fit_to_width: Some(2),
                fit_to_height: Some(0),
                page_order: PageOrder::OverThenDown,
                black_and_white: true,
                draft: true,
                horizontal_dpi: Some(600),
                vertical_dpi: Some(300),
                cell_comments: Some("asDisplayed".into()),
                errors: Some("dash".into()),
                fit_to_page: true,
                margins: Some(PageMargins {
                    left: 0.5,
                    right: 0.6,
                    top: 0.7,
                    bottom: 0.8,
                    header: 0.2,
                    footer: 0.3,
                }),
                horizontal_centered: true,
                vertical_centered: true,
                headings: true,
                grid_lines: true,
                grid_lines_set: false,
                row_breaks: vec![
                    PageBreak {
                        id: 12,
                        min: Some(0),
                        max: Some(16_383),
                        manual: true,
                        pt: true,
                    },
                    PageBreak {
                        id: 20,
                        min: None,
                        max: None,
                        manual: false,
                        pt: false,
                    },
                ],
                col_breaks: vec![PageBreak {
                    id: 4,
                    min: Some(2),
                    max: Some(9),
                    manual: false,
                    pt: false,
                }],
            }
        );
        assert_eq!(setup.fit_dimensions(), (2, 0));
        assert_eq!(parsed.package.source_sheet_page_setup(1), None);

        let saved =
            crate::write::serialize_workbook_with_package(&parsed.workbook, &parsed.package)
                .unwrap();
        assert_eq!(saved, parts);
    }

    #[test]
    fn absent_elements_use_defaults() {
        let setup = parse_page_setup(b"<worksheet><sheetData/></worksheet>").unwrap();
        assert_eq!(setup, SheetPageSetup::default());
        assert_eq!(setup.orientation, PageOrientation::Default);
        assert_eq!(setup.page_order, PageOrder::DownThenOver);
        assert_eq!(setup.margins, None);
        assert_eq!((setup.fit_to_width, setup.fit_to_height), (None, None));
        assert_eq!(setup.fit_dimensions(), (1, 1));
        assert!(setup.grid_lines_set);

        let setup = parse_page_setup(
            br#"<worksheet><pageSetup orientation="portrait" pageOrder="downThenOver"
                fitToHeight="2"/><printOptions/></worksheet>"#,
        )
        .unwrap();
        assert_eq!(setup.orientation, PageOrientation::Portrait);
        assert_eq!(setup.page_order, PageOrder::DownThenOver);
        assert_eq!(setup.fit_dimensions(), (1, 2));
        assert!(setup.grid_lines_set);
    }

    #[test]
    fn invalid_values_keep_defaults_and_raw_text() {
        let xml = br#"<worksheet>
            <sheetPr><pageSetUpPr fitToPage="bad"/></sheetPr>
            <pageSetup paperSize="foo" paperWidth="unknown-unit" paperHeight=""
                scale=" -1 " firstPageNumber="NaN" fitToWidth="1.2" fitToHeight="4294967296"
                orientation="bad" pageOrder="bad" useFirstPageNumber="bad" blackAndWhite="bad"
                draft="bad" horizontalDpi="bad" verticalDpi="bad" cellComments="custom"
                errors="custom &amp; raw"/>
            <printOptions horizontalCentered="bad" verticalCentered="bad" headings="bad"
                gridLines="bad" gridLinesSet="bad"/>
            <pageMargins left="bad" right="1" top="1" bottom="1" header="1" footer="1"/>
            <rowBreaks><brk/><brk id="-1"/><brk id="5" min="bad" max="-1" man="bad" pt="bad"/>
            </rowBreaks>
        </worksheet>"#;
        assert_eq!(
            parse_page_setup(xml),
            Some(SheetPageSetup {
                paper_width: Some("unknown-unit".into()),
                paper_height: Some(String::new()),
                cell_comments: Some("custom".into()),
                errors: Some("custom & raw".into()),
                row_breaks: vec![PageBreak {
                    id: 5,
                    min: None,
                    max: None,
                    manual: false,
                    pt: false,
                }],
                ..SheetPageSetup::default()
            })
        );
    }

    #[test]
    fn malformed_xml_returns_none() {
        for xml in [
            "<worksheet><pageSetup></worksheet>",
            "<worksheet><pageSetup scale='1' scale='2'/></worksheet>",
            "<worksheet><rowBreaks><brk id='&unknown;'/></rowBreaks></worksheet>",
        ] {
            assert_eq!(parse_page_setup(xml.as_bytes()), None);
        }
    }

    fn defined_name(name: &str, formula: &str, scope: Option<SheetId>) -> DefinedName {
        DefinedName {
            name: name.into(),
            formula: formula.into(),
            local_sheet: scope,
            hidden: false,
        }
    }

    #[test]
    fn reads_print_area_unions_and_ignores_invalid_parts() {
        let sheet = SheetId(0);
        let formula = concat!(
            "='My Sheet, O''Brien'!$A$1:$H$40,'My Sheet, O''Brien'!$J$1:$K$5,",
            "#REF!,Other!$R$7,OFFSET($A$1,$Z$1,0),'my sheet, o''brien'!$m$7,",
            "'My Sheet, O''Brien'!$3:$4,'My Sheet, O''Brien'!$Q:$Q,",
            "$A$0,$XFE$1,$A$1:Other!$D$3,$A:$2",
        );
        let names = [
            defined_name("_xlnm.Print_Area", formula, Some(sheet)),
            defined_name("_xlnm.Print_Area", "$P$5", Some(SheetId(1))),
            defined_name("_xlnm.Print_Area", "$P$6", None),
        ];
        let ranges = parse_print_ranges(&names, sheet, "My Sheet, O'Brien");
        assert_eq!(
            ranges.print_area,
            [
                CellRange::parse_a1("$A$1:$H$40").unwrap(),
                CellRange::parse_a1("$J$1:$K$5").unwrap(),
                CellRange::parse_a1("$M$7").unwrap(),
                CellRange::parse_a1("A3:XFD4").unwrap(),
                CellRange::parse_a1("Q1:Q1048576").unwrap(),
            ]
        );
    }

    #[test]
    fn reads_row_and_column_titles_independently() {
        let sheet = SheetId(0);
        for (formula, title_rows, title_cols) in [
            ("Sheet1!$2:$3", Some((1, 2)), None),
            ("Sheet1!$B:$D", None, Some((1, 3))),
            ("Sheet1!$1:$2,Sheet1!$A:$B", Some((0, 1)), Some((0, 1))),
            ("#REF!,$4:$4,$XFE:$XFE,Other!$E:$F", Some((3, 3)), None),
        ] {
            let names = [
                defined_name("_xlnm.Print_Titles", "$9:$10,$E:$F", Some(SheetId(1))),
                defined_name("_xlnm.Print_Titles", formula, Some(sheet)),
            ];
            assert_eq!(
                parse_print_ranges(&names, sheet, "Sheet1"),
                SheetPrintRanges {
                    print_area: Vec::new(),
                    title_rows,
                    title_cols,
                },
                "{formula}"
            );
        }
    }
}
