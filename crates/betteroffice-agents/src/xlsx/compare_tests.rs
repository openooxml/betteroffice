use std::collections::BTreeSet;

use super::*;
use crate::xlsx::open_xlsx;

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const SEEDS: u64 = 32;

struct Random(u64);

impl Random {
    fn below(&mut self, end: u64) -> u64 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        self.0 % end
    }

    fn one_in(&mut self, count: u64) -> bool {
        self.below(count) == 0
    }

    fn pick<'a>(&mut self, of: &[&'a str]) -> &'a str {
        of[self.below(of.len() as u64) as usize]
    }

    /// A cell above `row`, so that formulas read each other in one direction.
    fn above(&mut self, row: u64) -> String {
        let column = self.pick(&["A", "B", "C", "D", "E", "F", "G", "H"]);
        format!("{column}{}", self.below(row - 1) + 1)
    }
}

/// What both files of a pair have, but for a few pairs.
struct Shape {
    protected: bool,
    merges: String,
    table: bool,
    array: bool,
    /// No formula of the second sheet, which has some, may give another result.
    alternates: bool,
}

impl Shape {
    fn new(random: &mut Random) -> Self {
        let merges = ["A2:B2", "C3:C5", "D7:E9", "A11:C12"];
        let merges = merges.into_iter().filter(|_| random.one_in(3));
        let merges = merges
            .map(|range| format!(r#"<mergeCell ref="{range}"/>"#))
            .collect();
        Self {
            protected: random.one_in(3),
            merges,
            table: random.one_in(2),
            array: random.one_in(2),
            alternates: random.one_in(8),
        }
    }
}

fn formula(random: &mut Random, at: &str, row: u64, header: &str) -> String {
    if random.one_in(12) {
        return format!("{at}+1");
    }
    if row == 1 {
        return "6*7".into();
    }
    let (a, b) = (random.above(row), random.above(row));
    match random.below(11) {
        0..=2 => format!("{a}+{b}"),
        3 => format!("SUM({a}:{b})"),
        4 => format!("1/{a}"),
        5 if row == 12 && at < "G" => format!("SUM(List[{header}])"),
        6 => "_xlfn.SEQUENCE(3)".into(),
        7 => format!("Other!A{}*2", random.below(4) + 1),
        8 => "Total+1".into(),
        9 => format!("_xlfn.IFS({a}&gt;3,{b},TRUE,_xlfn.LET(_xlpm.x,{a},_xlpm.x+1))"),
        _ => format!("IF({a}&gt;3,{b},NOW())"),
    }
}

fn cell(random: &mut Random, at: &str, row: u64, header: &str) -> String {
    let style = random.below(6);
    let text = |text: &str| format!(r#"<c r="{at}" s="{style}" t="str"><v>{text}</v></c>"#);
    match random.below(14) {
        0..=4 => format!(
            r#"<c r="{at}" s="{style}"><v>{}</v></c>"#,
            random.below(50_000)
        ),
        5 => text(random.pick(&["north", "=1+1", "007", "'x", "TRUE", " ", "1/2/2026"])),
        6 => format!(r#"<c r="{at}" s="{style}" t="b"><v>1</v></c>"#),
        7 if random.one_in(8) => text(&format!("={}", "x".repeat(32_766))),
        8 => format!(r#"<c r="{at}" s="{style}" t="e"><v>#N/A</v></c>"#),
        _ => format!(
            r#"<c r="{at}" s="{style}"><f>{}</f><v>1</v></c>"#,
            formula(random, at, row, header)
        ),
    }
}

fn file(random: &mut Random, shape: &Shape, first: bool) -> Vec<u8> {
    let long = "h".repeat(256);
    let header = if first {
        "One"
    } else {
        random.pick(&["One", "New", "Two", &long])
    };
    let mut rows = String::new();
    for row in 1..=12 {
        rows += &format!(r#"<row r="{row}">"#);
        for column in ["A", "B", "C", "D", "E", "F", "G", "H"] {
            let at = format!("{column}{row}");
            rows += &match &*at {
                "D1" if shape.alternates && first => r#"<c r="D1"><v>5</v></c>"#.into(),
                "G4" if shape.array => {
                    let of = random.pick(&["A1:A3*2", "_xlfn.SEQUENCE(3)", "A1:A3*2"]);
                    format!(r#"<c r="G4"><f t="array" ref="G4:G6">{of}</f><v>1</v></c>"#)
                }
                "G10" if shape.table && !first && random.one_in(3) => {
                    r#"<c r="G10"><f>A1</f><v>1</v></c>"#.into()
                }
                "G10" if shape.table => format!(r#"<c r="G10" t="str"><v>{header}</v></c>"#),
                "H10" if shape.table => r#"<c r="H10" t="str"><v>Two</v></c>"#.into(),
                _ if random.one_in(2) => cell(random, &at, row, header),
                _ => String::new(),
            };
        }
        rows += "</row>";
    }
    let kinds = if shape.alternates { 1 } else { 3 };
    let other: String = (1..=4)
        .map(|row| match random.below(kinds) {
            0 => format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#),
            1 => format!(r#"<row r="{row}"><c r="A{row}"><f>Data!A1</f><v>1</v></c></row>"#),
            _ => String::new(),
        })
        .collect();
    let wrapped = if shape.alternates {
        r#"<row r="9"><mc:AlternateContent><mc:Choice Requires="x"><c r="A9"><f>Data!D1</f><v>5</v></c></mc:Choice><mc:Fallback><c r="A9"><f>Data!D1</f><v>5</v></c></mc:Fallback></mc:AlternateContent><c r="B9"><f>A9*2</f><v>10</v></c></row>"#
    } else {
        ""
    };
    let [protection, merges] = [
        (
            shape.protected,
            r#"<sheetProtection sheet="1"/>"#.to_owned(),
        ),
        (
            !shape.merges.is_empty(),
            format!("<mergeCells>{}</mergeCells>", shape.merges),
        ),
    ]
    .map(|(on, xml)| if on { xml } else { String::new() });
    let part = |kind: &str, name: &str| {
        format!(
            r#"<Override PartName="/xl/{name}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.{kind}+xml"/>"#
        )
    };
    let rels = |links: &[(&str, &str)]| {
        let links = links.iter().map(|(kind, target)| {
            format!(
                r#"<Relationship Id="{kind}{}" Type="{RELS}/{kind}" Target="{target}"/>"#,
                target.len()
            )
        });
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>"#,
            links.collect::<String>()
        )
    };
    let table_part = if shape.table {
        r#"<tableParts count="1"><tablePart r:id="table19"/></tableParts>"#
    } else {
        ""
    };
    let mut parts = vec![
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{}{}{}{}{}</Types>"#,
                part("sheet.main", "workbook"),
                part("worksheet", "worksheets/data"),
                part("worksheet", "worksheets/other"),
                part("styles", "styles"),
                if shape.table {
                    part("table", "tables/table")
                } else {
                    String::new()
                },
            ),
        ),
        (
            "_rels/.rels",
            rels(&[("officeDocument", "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{RELS}"><sheets><sheet name="Data" sheetId="1" r:id="worksheet19"/><sheet name="Other" sheetId="2" r:id="worksheet20"/></sheets><definedNames><definedName name="Total">Data!$C$1</definedName></definedNames></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels(&[
                ("worksheet", "worksheets/data.xml"),
                ("worksheet", "worksheets/other.xml"),
                ("styles", "styles.xml"),
            ]),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><numFmts><numFmt numFmtId="164" formatCode="0.0&quot;t&quot;"/></numFmts><cellXfs><xf/><xf numFmtId="49" applyNumberFormat="1"/><xf applyProtection="1"><protection locked="0"/></xf><xf numFmtId="22" applyNumberFormat="1"/><xf numFmtId="9" applyNumberFormat="1" applyProtection="1"><protection locked="0"/></xf><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>"#
            ),
        ),
        (
            "xl/worksheets/data.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}" xmlns:r="{RELS}"><sheetData>{rows}</sheetData>{protection}{merges}{table_part}</worksheet>"#
            ),
        ),
        (
            "xl/worksheets/other.xml",
            format!(
                r#"<worksheet xmlns="{MAIN}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:x="urn:test" mc:Ignorable="x"><sheetData>{other}{wrapped}</sheetData></worksheet>"#
            ),
        ),
    ];
    if shape.table {
        parts.push((
            "xl/worksheets/_rels/data.xml.rels",
            rels(&[("table", "../tables/table.xml")]),
        ));
        parts.push((
            "xl/tables/table.xml",
            format!(
                r#"<table xmlns="{MAIN}" id="1" name="List" displayName="List" ref="G10:H12"><tableColumns count="2"><tableColumn id="1" name="{header}"/><tableColumn id="2" name="Two"/></tableColumns></table>"#
            ),
        ));
    }
    let parts = parts.into_iter();
    let parts: Vec<_> = parts
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// Planning a request, then writing it, refuses what a full check of every request does, and what
/// is left can be proposed and accepted.
#[test]
fn planned_requests_are_refused_as_fully_checked_ones() {
    let options = CompareOptions {
        author: "Agent".into(),
        note: None,
    };
    let (mut seen, mut requested) = (BTreeSet::new(), 0);
    for seed in 0..SEEDS {
        let mut random = Random(seed.wrapping_mul(0x9e37_79b9_7f4a_7c15) | 1);
        let mut shape = Shape::new(&mut random);
        let old = file(&mut random, &shape, true);
        if random.one_in(5) {
            shape = Shape::new(&mut random);
        }
        let new = open_xlsx(&file(&mut random, &shape, false)).unwrap();
        let mut book = open_xlsx(&old).unwrap();
        let quick = book.compare(&new, &options);
        let full = book.compare_with(&new, &options, |_| Ok(true));
        assert_eq!(quick, full, "seed {seed}");
        let found = quick.unwrap();
        let left = |found: &Comparison| -> Vec<_> {
            let cells = found.differences.iter();
            let cells = cells.filter(|d| d.code == "CELL_INPUT");
            cells.cloned().collect()
        };
        let named = left(&found);
        seen.extend(named.iter().map(|d| {
            let words = d.message.split_whitespace();
            let words = words.filter(|word| word.chars().all(|c| c.is_ascii_lowercase()));
            words.collect::<Vec<_>>().join(" ")
        }));
        for request in found.requests {
            requested += request.edits.len();
            let id = book.propose_cells(request).unwrap().id;
            book.accept(&id).unwrap();
        }
        let again = book.compare(&new, &options).unwrap();
        assert_eq!(left(&again), named, "seed {seed}");
        assert_eq!(again.requests, [], "seed {seed}");
    }
    println!("{requested} cells requested; refused: {seen:#?}");
    for reason in ["locked", "merged cell", "filled by", "header of"] {
        let found = seen.iter().any(|message| message.contains(reason));
        assert!(found, "no {reason}: {seen:#?}");
    }
    assert!(requested > 0);
}
