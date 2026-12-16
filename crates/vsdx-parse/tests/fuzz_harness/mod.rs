//! Input decoding and oracle of the `vsdx-parse` fuzz target.

use std::borrow::Cow;

use vsdx_parse::{
    ParseLimits, ShapeChild, ShapesChild, Sheet, SheetChild, VsdxError, VsdxPackage,
    parse_vsdx_with_limits,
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

/// Raw input when the first byte is odd, otherwise a `path\0content` record list
/// that is rezipped — the same input protocol as `pptx-package-parse`.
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

fn count_shapes(shapes: &[ShapesChild]) -> usize {
    shapes
        .iter()
        .map(|child| match child {
            ShapesChild::Shape(shape) => 1 + count_shape_children(&shape.children),
            ShapesChild::Unknown(_) => 0,
        })
        .sum()
}

fn count_shape_children(children: &[ShapeChild]) -> usize {
    children
        .iter()
        .map(|child| match child {
            ShapeChild::Shapes(shapes) => count_shapes(shapes),
            _ => 0,
        })
        .sum()
}

fn count_sheet_shapes(sheet: &Sheet) -> usize {
    sheet
        .children
        .iter()
        .map(|child| match child {
            SheetChild::Shapes(shapes) => count_shapes(shapes),
            _ => 0,
        })
        .sum()
}

fn assert_within_limits(package: &VsdxPackage, limits: &ParseLimits) {
    let shapes = package
        .page_contents
        .values()
        .chain(package.master_contents.values())
        .map(count_sheet_shapes)
        .sum::<usize>();
    assert!(shapes <= limits.max_shapes, "shapes {shapes}");
    let relationships = package.relationships.values().map(Vec::len).sum::<usize>();
    assert!(
        relationships <= limits.max_relationships,
        "relationships {relationships}"
    );
    assert!(
        package.page_contents.len() + package.master_contents.len() <= limits.max_sections,
        "parts {}",
        package.page_contents.len() + package.master_contents.len()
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
