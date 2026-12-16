//! Input decoding and oracle of the `vsdx-parse` fuzz target.

use std::borrow::Cow;

use vsdx_parse::{
    ParseLimits, Section, Shape, Sheet, VsdxError, VsdxPackage, parse_vsdx_with_limits,
};

fn limits() -> ParseLimits {
    ParseLimits {
        max_expanded_bytes: 16 << 20,
        max_xml_bytes: 1 << 20,
        max_xml_events: 200_000,
        max_xml_text_bytes: 1 << 20,
        max_xml_depth: 48,
        max_attributes_per_element: 64,
        max_attribute_bytes: 16 << 10,
        max_relationships: 64,
        max_cells: 4_096,
        max_sections: 128,
        max_rows: 256,
        max_shapes: 96,
        max_formula_depth: 32,
        max_formula_nodes: 512,
        max_formula_tokens: 1_024,
        max_formula_steps: 2_048,
    }
}

/// Raw input when the first byte is odd, otherwise a NUL-separated list of
/// `path\ncontent` records that is rezipped — the same input protocol as `pptx-package-parse`.
fn package_bytes(data: &[u8]) -> Option<Cow<'_, [u8]>> {
    let (mode, payload) = data.split_first()?;
    if mode & 1 == 1 {
        return Some(Cow::Borrowed(payload));
    }
    let parts = payload
        .split(|byte| *byte == 0)
        .map(|record| {
            let split = record
                .iter()
                .position(|byte| *byte == b'\n')
                .unwrap_or(record.len());
            let (path, content) = record.split_at(split);
            (
                String::from_utf8_lossy(path).into_owned(),
                content.get(1..).unwrap_or_default().to_vec(),
            )
        })
        .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).ok().map(Cow::Owned)
}

#[derive(Default)]
struct Counts {
    shapes: usize,
    sections: usize,
    rows: usize,
    cells: usize,
}

impl Counts {
    fn add_sheet(&mut self, sheet: &Sheet) {
        self.cells += sheet.cells().count();
        for section in sheet.sections() {
            self.add_section(section);
        }
        for shape in sheet.shapes() {
            self.add_shape(shape);
        }
    }

    fn add_shape(&mut self, shape: &Shape) {
        self.shapes += 1;
        self.cells += shape.cells().count();
        for section in shape.sections() {
            self.add_section(section);
        }
        for child in shape.shapes() {
            self.add_shape(child);
        }
    }

    fn add_section(&mut self, section: &Section) {
        self.sections += 1;
        for row in section.rows() {
            self.rows += 1;
            self.cells += row.cells().count();
        }
    }
}

fn assert_within_limits(package: &VsdxPackage, limits: &ParseLimits) {
    let mut counts = Counts::default();
    for sheet in package
        .document_sheet
        .iter()
        .chain(&package.style_sheets)
        .chain(package.page_sheets.values())
        .chain(package.master_sheets.values())
        .chain(package.page_contents.values())
        .chain(package.master_contents.values())
    {
        counts.add_sheet(sheet);
    }
    let relationships = package.relationships.values().map(Vec::len).sum::<usize>();

    assert!(
        counts.shapes <= limits.max_shapes,
        "shapes {}",
        counts.shapes
    );
    assert!(
        counts.sections <= limits.max_sections,
        "sections {}",
        counts.sections
    );
    assert!(counts.rows <= limits.max_rows, "rows {}", counts.rows);
    assert!(counts.cells <= limits.max_cells, "cells {}", counts.cells);
    assert!(
        relationships <= limits.max_relationships,
        "relationships {relationships}"
    );
}

/// Parses one fuzz input; `None` when it does not decode to a package.
pub fn run(data: &[u8]) -> Option<Result<(), VsdxError>> {
    let bytes = package_bytes(data)?;
    let limits = limits();
    Some(
        parse_vsdx_with_limits(&bytes, &limits)
            .map(|package| assert_within_limits(&package, &limits)),
    )
}
