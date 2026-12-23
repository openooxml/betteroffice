//! Part names are equal without regard to ASCII case, so an entry may be spelled
//! differently from the relationships and content types that name it.

use std::collections::BTreeMap;

use betteroffice_xlsx::{
    CalculationOptions, CellRef, CellValue, DisplayList, DrawCmd, Op, SheetId, Viewport, Workbook,
    export_xlsx_structured_json,
};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPES: &str = "http://schemas.openxmlformats.org/package/2006/content-types";
const DRAWING: &str = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const CHART: &str = "http://schemas.openxmlformats.org/drawingml/2006/chart";
const DML: &str = "http://schemas.openxmlformats.org/drawingml/2006/main";
const OPTS: CalculationOptions = CalculationOptions { now_serial: None };

type Parts = Vec<(String, Vec<u8>)>;

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let entries = entries
        .iter()
        .map(|(id, kind, target)| {
            format!(r#"<Relationship Id="{id}" Type="{DOC_RELS}/{kind}" Target="{target}"/>"#)
        })
        .collect::<String>();
    format!(r#"<Relationships xmlns="{RELS}">{entries}</Relationships>"#)
}

fn anchor(row: u32, object: &str) -> String {
    let marker = |tag: &str, col: u32, row: u32| {
        format!(
            "<xdr:{tag}><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:{tag}>"
        )
    };
    format!(
        "<xdr:twoCellAnchor>{}{}{object}<xdr:clientData/></xdr:twoCellAnchor>",
        marker("from", 3, row),
        marker("to", 6, row + 4)
    )
}

fn drawing(anchors: &str) -> String {
    format!(
        r#"<xdr:wsDr xmlns:xdr="{DRAWING}" xmlns:a="{DML}" xmlns:r="{DOC_RELS}">{anchors}</xdr:wsDr>"#
    )
}

/// One workbook with every kind of part the engine reads or rewrites by name.
fn parts() -> Parts {
    let picture = r#"<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="2" name="Logo"/><xdr:cNvPicPr/></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId2"/></xdr:blipFill><xdr:spPr/></xdr:pic>"#;
    let frame = format!(
        r#"<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="3" name="Chart"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="{CHART}"><c:chart xmlns:c="{CHART}" r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame>"#
    );
    let sheet = |body: &str| {
        format!(r#"<worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}">{body}</worksheet>"#)
    };
    let kinds = [
        ("xl/workbook.xml", "spreadsheetml.sheet.main+xml"),
        ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet+xml"),
        ("xl/worksheets/sheet2.xml", "spreadsheetml.worksheet+xml"),
        ("xl/sharedStrings.xml", "spreadsheetml.sharedStrings+xml"),
        ("xl/styles.xml", "spreadsheetml.styles+xml"),
        ("xl/theme/theme1.xml", "theme+xml"),
        ("xl/calcChain.xml", "spreadsheetml.calcChain+xml"),
        ("xl/tables/table1.xml", "spreadsheetml.table+xml"),
        ("xl/comments1.xml", "spreadsheetml.comments+xml"),
        ("xl/drawings/drawing1.xml", "drawing+xml"),
        ("xl/drawings/drawing2.xml", "drawing+xml"),
        ("xl/charts/chart1.xml", "drawingml.chart+xml"),
        ("docProps/app.xml", "extended-properties+xml"),
    ]
    .map(|(name, kind)| {
        format!(r#"<Override PartName="/{name}" ContentType="application/vnd.openxmlformats-officedocument.{kind}"/>"#)
    })
    .concat();
    let text = [
        (
            "[Content_Types].xml",
            format!(
                r#"<Types xmlns="{TYPES}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>{kinds}</Types>"#
            ),
        ),
        (
            "_rels/.rels",
            relationships(&[
                ("rId1", "officeDocument", "xl/workbook.xml"),
                ("rId2", "extended-properties", "docProps/app.xml"),
            ]),
        ),
        (
            "docProps/app.xml",
            r#"<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"><HeadingPairs><vt:vector size="2" baseType="variant"><vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant><vt:variant><vt:i4>2</vt:i4></vt:variant></vt:vector></HeadingPairs><TitlesOfParts><vt:vector size="2" baseType="lpstr"><vt:lpstr>Data</vt:lpstr><vt:lpstr>Notes</vt:lpstr></vt:vector></TitlesOfParts></Properties>"#.to_owned(),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", "worksheet", "worksheets/sheet1.xml"),
                ("rId2", "worksheet", "worksheets/sheet2.xml"),
                ("rId3", "sharedStrings", "sharedStrings.xml"),
                ("rId4", "styles", "styles.xml"),
                ("rId5", "theme", "theme/theme1.xml"),
                ("rId6", "calcChain", "calcChain.xml"),
            ]),
        ),
        (
            "xl/sharedStrings.xml",
            format!(
                r#"<sst xmlns="{MAIN}" count="5" uniqueCount="5"><si><t>Region</t></si><si><t>Amount</t></si><si><t>North</t></si><si><r><rPr><b/></rPr><t>So</t></r><r><t>uth</t></r></si><si><t>Read me</t></si></sst>"#
            ),
        ),
        (
            "xl/styles.xml",
            format!(
                r#"<styleSheet xmlns="{MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0000"/></numFmts><fonts count="1"><font><sz val="11"/><color theme="4"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>"#
            ),
        ),
        (
            "xl/theme/theme1.xml",
            format!(
                r#"<a:theme xmlns:a="{DML}" name="Own"><a:themeElements><a:clrScheme name="Own"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="111111"/></a:dk2><a:lt2><a:srgbClr val="EEEEEE"/></a:lt2><a:accent1><a:srgbClr val="AA2211"/></a:accent1><a:accent2><a:srgbClr val="22AA11"/></a:accent2><a:accent3><a:srgbClr val="1122AA"/></a:accent3><a:accent4><a:srgbClr val="AAAA11"/></a:accent4><a:accent5><a:srgbClr val="11AAAA"/></a:accent5><a:accent6><a:srgbClr val="AA11AA"/></a:accent6><a:hlink><a:srgbClr val="0000FF"/></a:hlink><a:folHlink><a:srgbClr val="800080"/></a:folHlink></a:clrScheme><a:fontScheme name="Own"><a:majorFont><a:latin typeface="Calibri"/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme><a:fmtScheme name="Own"/></a:themeElements></a:theme>"#
            ),
        ),
        (
            "xl/calcChain.xml",
            format!(r#"<calcChain xmlns="{MAIN}"><c r="B5" i="1"/></calcChain>"#),
        ),
        (
            "xl/worksheets/sheet1.xml",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row><row r="2"><c r="A2" t="s"><v>2</v></c><c r="B2" s="1"><v>10</v></c></row><row r="3"><c r="A3" t="s"><v>3</v></c><c r="B3" s="1"><v>20</v></c></row><row r="5"><c r="B5"><f>SUM(B2:B3)</f><v>30</v></c></row></sheetData><drawing r:id="rId1"/><legacyDrawing r:id="rId2"/><tableParts count="1"><tablePart r:id="rId4"/></tableParts>"#,
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[
                ("rId1", "drawing", "../drawings/drawing1.xml"),
                ("rId2", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
                ("rId3", "comments", "../comments1.xml"),
                ("rId4", "table", "../tables/table1.xml"),
            ]),
        ),
        (
            "xl/worksheets/sheet2.xml",
            sheet(
                r#"<sheetData><row r="1"><c r="A1" t="s"><v>4</v></c></row></sheetData><drawing r:id="rId1"/>"#,
            ),
        ),
        (
            "xl/worksheets/_rels/sheet2.xml.rels",
            relationships(&[("rId1", "drawing", "../drawings/drawing2.xml")]),
        ),
        (
            "xl/drawings/drawing1.xml",
            drawing(&(anchor(8, &frame) + &anchor(14, picture))),
        ),
        (
            "xl/drawings/_rels/drawing1.xml.rels",
            relationships(&[
                ("rId1", "chart", "../charts/chart1.xml"),
                ("rId2", "image", "../media/image1.png"),
            ]),
        ),
        ("xl/drawings/drawing2.xml", drawing(&anchor(2, picture))),
        (
            "xl/drawings/_rels/drawing2.xml.rels",
            relationships(&[("rId2", "image", "../media/image1.png")]),
        ),
        (
            "xl/drawings/vmlDrawing1.vml",
            r#"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, 8, 2, 3, 15, 12, 4</x:Anchor><x:Row>8</x:Row><x:Column>0</x:Column></x:ClientData></v:shape></xml>"#.to_owned(),
        ),
        (
            "xl/comments1.xml",
            format!(
                r#"<comments xmlns="{MAIN}"><authors><author>A</author></authors><commentList><comment ref="A9" authorId="0"><text><t>Check</t></text></comment></commentList></comments>"#
            ),
        ),
        (
            "xl/charts/chart1.xml",
            format!(
                r#"<c:chartSpace xmlns:c="{CHART}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numRef><c:f>Data!$B$2:$B$3</c:f></c:numRef></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>"#
            ),
        ),
        (
            "xl/tables/table1.xml",
            format!(
                r#"<table xmlns="{MAIN}" id="1" name="Sales" displayName="Sales" ref="A1:B3"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Region"/><tableColumn id="2" name="Amount"/></tableColumns></table>"#
            ),
        ),
    ];
    text.into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .chain([(
            "xl/media/image1.png".to_owned(),
            vec![0x89, b'P', b'N', b'G', 0, 1, 2, 3],
        )])
        .collect()
}

fn open(parts: &Parts) -> Workbook {
    Workbook::open(&ooxml_opc::rezip_parts(parts).unwrap()).unwrap()
}

type Opened = fn(&[u8]) -> Workbook;
type Edit = fn(&mut Workbook) -> Result<(), String>;

const OPENED: [(&str, Opened); 3] = [
    ("opened", |source| Workbook::open(source).unwrap()),
    ("handed over", |source| {
        let hydration = Workbook::open(source)
            .unwrap()
            .peer_hydration_json()
            .unwrap();
        Workbook::open_with_peer_hydration_json(source, &hydration).unwrap()
    }),
    ("restored", |source| {
        let checkpoint = Workbook::open(source)
            .unwrap()
            .recovery_checkpoint_with_history(1, None, true)
            .unwrap();
        Workbook::restore_recovery_checkpoint(&checkpoint)
            .unwrap()
            .0
    }),
];

const EDITS: [(&str, Edit); 7] = [
    ("nothing", |_| Ok(())),
    ("a number", |book| type_in(book, "B2", "50")),
    ("a text", |book| type_in(book, "A3", "West")),
    ("a header", |book| type_in(book, "B1", "Total")),
    ("rows", |book| {
        let (sheet, at, count) = (SheetId(0), 5, 1);
        apply(book, Op::InsertRows { sheet, at, count })
    }),
    ("a sheet", |book| apply(book, Op::RemoveSheet { index: 1 })),
    ("undone", |book| {
        type_in(book, "A2", "East")?;
        book.undo(OPTS).map(drop).map_err(|e| e.to_string())
    }),
];

fn type_in(book: &mut Workbook, at: &str, input: &str) -> Result<(), String> {
    book.edit_cell(SheetId(0), CellRef::parse_a1(at).unwrap(), input, OPTS)
        .map(drop)
        .map_err(|error| error.to_string())
}

fn apply(book: &mut Workbook, op: Op) -> Result<(), String> {
    book.apply_ops(vec![op], OPTS)
        .map(drop)
        .map_err(|error| error.to_string())
}

fn drawn(book: &Workbook, sheet: u32) -> DisplayList {
    let viewport = Viewport {
        x: 0.0,
        y: 0.0,
        width: 1200.0,
        height: 900.0,
    };
    book.display_list_for(SheetId(sheet), &viewport).unwrap()
}

/// What a person sees, with part names in one case.
fn shown(book: &Workbook) -> String {
    let mut shown = format!("{:?}", book.model());
    for sheet in 0..book.model().sheets.len() as u32 {
        let list = drawn(book, sheet);
        for command in &list.commands {
            if let DrawCmd::Image { asset_id, .. } = command {
                shown += &format!("{:?}", book.media_bytes(asset_id).unwrap());
            }
        }
        shown += &format!("{list:?}");
    }
    shown.to_ascii_lowercase()
}

/// What an export reads, with part names in one case.
fn exported(bytes: &[u8]) -> String {
    export_xlsx_structured_json(bytes, "{}")
        .unwrap()
        .to_ascii_lowercase()
}

struct Outcome {
    case: String,
    refused: Option<String>,
    shown: String,
    saved: BTreeMap<String, (String, Vec<u8>)>,
}

fn outcomes(parts: &Parts) -> Vec<Outcome> {
    let source = ooxml_opc::rezip_parts(parts).unwrap();
    let mut outcomes = Vec::new();
    for (opened, route) in OPENED {
        for (edited, edit) in EDITS {
            if opened != "opened" && !matches!(edited, "a text" | "rows") {
                continue;
            }
            let case = format!("{opened}, {edited}");
            let mut book = route(&source);
            let refused = edit(&mut book).err().map(|e| e.to_ascii_lowercase());
            let saved = book.save().unwrap();
            let reopened = Workbook::open(&saved).unwrap();
            let exported = exported(&saved);
            let entries = ooxml_opc::unzip_parts(&saved).unwrap();
            let count = entries.len();
            let saved = entries
                .into_iter()
                .map(|(name, bytes)| (name.to_ascii_lowercase(), (name, bytes)))
                .collect::<BTreeMap<_, _>>();
            assert_eq!(saved.len(), count, "{case}: a part is written twice");
            outcomes.push(Outcome {
                case,
                refused,
                shown: shown(&book) + &shown(&reopened) + &exported,
                saved,
            });
        }
    }
    outcomes
}

fn assert_same(expected: &[Outcome], parts: &Parts, renamed: &str, same: fn(&[u8], &[u8]) -> bool) {
    for (expected, actual) in expected.iter().zip(outcomes(parts)) {
        let case = format!("{renamed}, {}", actual.case);
        assert_eq!(actual.refused, expected.refused, "{case}");
        assert!(
            actual.shown == expected.shown,
            "{case}: shows another workbook"
        );
        assert!(
            actual.saved.keys().eq(expected.saved.keys()),
            "{case}: saves {:?}",
            actual.saved.keys()
        );
        for (key, (name, bytes)) in &actual.saved {
            assert!(
                same(bytes, &expected.saved[key].1),
                "{case}: {name} differs"
            );
            let own = parts.iter().find(|(own, _)| own.eq_ignore_ascii_case(key));
            assert!(
                own.is_none_or(|(own, _)| own == name),
                "{case}: {name} is not the name the package gave it"
            );
        }
    }
}

/// The name with the first letter of its file name in the other case.
fn respelled(name: &str) -> String {
    let start = name.rfind('/').map_or(0, |slash| slash + 1);
    let at = start
        + name[start..]
            .find(|c: char| c.is_ascii_alphabetic())
            .unwrap();
    let letter = name.as_bytes()[at] as char;
    let other = if letter.is_ascii_lowercase() {
        letter.to_ascii_uppercase()
    } else {
        letter.to_ascii_lowercase()
    };
    format!("{}{other}{}", &name[..at], &name[at + 1..])
}

#[test]
fn a_part_spelled_in_another_case_opens_edits_and_saves_like_the_usual_name() {
    let source = parts();
    let expected = outcomes(&source);
    for outcome in &expected {
        assert_eq!(outcome.refused, None, "{}", outcome.case);
    }
    let usual = drawn(&open(&source), 0);
    assert_eq!(usual.charts.len(), 1);
    let picture = |command: &DrawCmd| matches!(command, DrawCmd::Image { .. });
    assert!(usual.commands.iter().any(picture));
    for index in 0..source.len() {
        let mut parts = source.clone();
        parts[index].0 = respelled(&parts[index].0);
        assert_same(&expected, &parts, &parts[index].0, |a, b| a == b);
    }
    for (label, spell) in [
        ("all respelled", respelled as fn(&str) -> String),
        ("all upper case", str::to_ascii_uppercase),
    ] {
        let parts = source
            .iter()
            .map(|(name, bytes)| (spell(name), bytes.clone()))
            .collect();
        assert_same(&expected, &parts, label, |a, b| a == b);
    }
}

/// Both sheets share a drawing, and one names its comments and its table twice.
#[test]
fn one_part_named_in_two_spellings_stays_one_part() {
    let shared = |comments: &str, table: &str, drawing: &str| {
        let mut parts = parts();
        for (name, bytes) in &mut parts {
            let rels = match name.as_str() {
                "xl/worksheets/_rels/sheet1.xml.rels" => relationships(&[
                    ("rId1", "drawing", "../drawings/drawing1.xml"),
                    ("rId2", "vmlDrawing", "../drawings/vmlDrawing1.vml"),
                    ("rId3", "comments", "../comments1.xml"),
                    ("rId4", "table", "../tables/table1.xml"),
                    ("rId5", "comments", comments),
                    ("rId6", "table", table),
                ]),
                "xl/worksheets/_rels/sheet2.xml.rels" => {
                    relationships(&[("rId1", "drawing", drawing)])
                }
                _ => continue,
            };
            *bytes = rels.into_bytes();
        }
        parts
    };
    let expected = outcomes(&shared(
        "../comments1.xml",
        "../tables/table1.xml",
        "../drawings/drawing1.xml",
    ));
    let respelled = shared(
        "../Comments1.xml",
        "../tables/TABLE1.xml",
        "../Drawings/drawing1.xml",
    );
    assert_same(&expected, &respelled, "two spellings", |a, b| {
        a.eq_ignore_ascii_case(b)
    });
}

#[test]
fn text_survives_an_edit_when_only_the_shared_strings_entry_is_respelled() {
    let mut parts = parts();
    for (name, _) in &mut parts {
        if name == "xl/sharedStrings.xml" {
            *name = "xl/SharedStrings.xml".to_owned();
        }
    }
    let mut book = open(&parts);
    type_in(&mut book, "B2", "50").unwrap();
    let saved = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    let strings = saved
        .iter()
        .find(|(name, _)| name == "xl/SharedStrings.xml");
    assert_eq!(
        strings.map(|(_, bytes)| bytes),
        parts
            .iter()
            .find(|(name, _)| name == "xl/SharedStrings.xml")
            .map(|(_, bytes)| bytes)
    );
}

/// `parts` with `from` replaced by `to` in the part `name`.
fn rewritten(mut parts: Parts, name: &str, from: &str, to: &str) -> Parts {
    let (_, bytes) = parts.iter_mut().find(|(own, _)| own == name).unwrap();
    let text = String::from_utf8(std::mem::take(bytes)).unwrap();
    assert!(text.contains(from), "{name} has no {from}");
    *bytes = text.replace(from, to).into_bytes();
    parts
}

#[test]
fn a_part_nothing_refers_to_is_not_taken_for_another_by_its_looks() {
    let rels = "xl/_rels/workbook.xml.rels";
    let mut source = rewritten(parts(), rels, "\"sharedStrings.xml", "\"gone.xml");
    source = rewritten(source, rels, "calcChain.xml", "gone2.xml");
    for (name, _) in &mut source {
        match name.as_str() {
            "xl/sharedStrings.xml" => *name = "xl/SharedStrings.xml".to_owned(),
            "xl/calcChain.xml" => *name = "xl/CalcChain.xml".to_owned(),
            _ => {}
        }
    }
    let mut book = open(&source);
    type_in(&mut book, "B2", "50").unwrap();
    let saved = ooxml_opc::unzip_parts(&book.save().unwrap()).unwrap();
    for name in ["xl/SharedStrings.xml", "xl/CalcChain.xml"] {
        let part = |parts: &Parts| parts.iter().find(|(own, _)| own == name).cloned();
        assert!(part(&saved).is_some(), "{name}");
        assert_eq!(part(&saved), part(&source), "{name}");
    }
}

/// Two sheets that hold only a number, the second in the part `name`.
fn two_sheets(name: &str, target: &str) -> Parts {
    let rels = "xl/_rels/workbook.xml.rels";
    let number = |value: u32| {
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" s="0"><v>{value}</v></c></row></sheetData></worksheet>"#
        )
        .into_bytes()
    };
    let targets = relationships(&[
        ("rId1", "worksheet", "worksheets/sheet1.xml"),
        ("rId2", "worksheet", target),
    ]);
    let mut parts = parts();
    parts.retain(|(own, _)| {
        ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml"].contains(&own.as_str())
    });
    parts.extend([
        (rels.to_owned(), targets.into_bytes()),
        ("xl/worksheets/sheet1.xml".to_owned(), number(1)),
        (name.to_owned(), number(2)),
    ]);
    parts
}

#[test]
fn a_sheet_with_a_name_usual_for_another_kind_is_kept() {
    for (name, target) in [
        ("xl/SharedStrings.xml", "SharedStrings.xml"),
        ("xl/Styles.xml", "Styles.xml"),
        ("xl/styles.xml", "styles.xml"),
        ("xl/theme/Theme1.xml", "theme/Theme1.xml"),
        ("XL/SharedStrings.xml", "SharedStrings.xml"),
    ] {
        for input in ["50", "West"] {
            let mut book = open(&two_sheets(name, target));
            type_in(&mut book, "B2", input).unwrap();
            let reopened = Workbook::open(&book.save().unwrap()).unwrap();
            for (sheet, value) in [(0, 1.0), (1, 2.0)] {
                let cell = reopened.model().sheets[sheet].cell(CellRef::new(0, 0));
                assert_eq!(
                    cell.map(|cell| &cell.value),
                    Some(&CellValue::Number { value }),
                    "{name}, {input}"
                );
            }
        }
    }
}

/// `parts` with one entry renamed, and its name in the relationships and types too.
fn moved(parts: Parts, rels: &str, from: &str, to: &str) -> Parts {
    let types = "[Content_Types].xml";
    let mut parts = rewritten(parts, rels, &format!("{from}\""), &format!("{to}\""));
    parts = rewritten(parts, types, &format!("/xl/{from}"), &format!("/xl/{to}"));
    for (name, _) in &mut parts {
        if *name == format!("xl/{from}") {
            *name = format!("xl/{to}");
        }
    }
    parts
}

#[test]
fn a_part_with_a_name_usual_for_another_kind_is_kept() {
    let workbook = "xl/_rels/workbook.xml.rels";
    let without = |name: &str, kind: &str| {
        let mut parts = parts();
        parts.retain(|(own, _)| own != &format!("xl/{name}"));
        let parts = rewritten(parts, workbook, kind, "unknown");
        rewritten(parts, "[Content_Types].xml", kind, "unknown")
    };
    let no_chain = || without("calcChain.xml", "calcChain");
    let sheet = "xl/worksheets/_rels/sheet1.xml.rels";
    for source in [
        moved(no_chain(), workbook, "sharedStrings.xml", "CalcChain.xml"),
        moved(no_chain(), workbook, "styles.xml", "CalcChain.xml"),
        moved(no_chain(), sheet, "comments1.xml", "CalcChain.xml"),
    ] {
        let kept = &source.iter().find(|(own, _)| own == "xl/CalcChain.xml");
        let mut book = open(&source);
        type_in(&mut book, "B2", "50").unwrap();
        let saved = book.save().unwrap();
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        assert_eq!(
            &parts.iter().find(|(own, _)| own == "xl/CalcChain.xml"),
            kept
        );
        assert_eq!(Workbook::open(&saved).unwrap().model(), book.model());
    }
}

#[test]
fn two_sheets_that_spell_one_part_differently_are_refused() {
    let rels = "xl/_rels/workbook.xml.rels";
    let usual = "worksheets/sheet1.xml";
    let odd = "worksheets/Sheet1.xml";
    let parts = |second: &str| two_sheets("xl/worksheets/sheet9.xml", second);
    let first_odd = |parts| {
        let first = |target: &str| format!(r#"/worksheet" Target="{target}"/><Relationship Id="rId2""#);
        rewritten(parts, rels, &first(usual), &first(odd))
    };
    let second_chart = rewritten(
        parts(odd),
        rels,
        &format!(r#"/worksheet" Target="{odd}""#),
        &format!(r#"/chartsheet" Target="{odd}""#),
    );
    for source in [parts(odd), first_odd(parts(usual)), first_odd(parts(odd)), second_chart] {
        let error = Workbook::open(&ooxml_opc::rezip_parts(&source).unwrap());
        let error = error.err().unwrap().to_string();
        assert!(error.contains("missing part: xl/worksheets/"), "{error}");
    }
    let mut book = open(&parts(usual));
    type_in(&mut book, "B2", "50").unwrap();
    assert!(Workbook::open(&book.save().unwrap()).is_ok());
}

#[test]
fn a_picture_is_fetched_under_the_name_of_its_entry_and_of_its_reference() {
    let mut parts = parts();
    parts.last_mut().unwrap().0 = "xl/media/Image1.png".to_owned();
    let book = open(&parts);
    for name in ["xl/media/Image1.png", "xl/media/image1.png"] {
        assert_eq!(&book.media_bytes(name).unwrap(), &parts[parts.len() - 1].1);
    }
    assert!(book.media_bytes("xl/media/image2.png").is_err());
}

#[test]
fn a_second_leading_slash_is_no_other_spelling() {
    let rels = "xl/_rels/workbook.xml.rels";
    let mut source = two_sheets("xl/worksheets/sheet9.xml", "//xl/worksheets/sheet1.xml");
    assert_eq!(open(&source).model().sheets.len(), 2);
    source = rewritten(parts(), rels, "\"worksheets/", "\"//xl/worksheets/");
    source = rewritten(
        source,
        "xl/drawings/_rels/drawing1.xml.rels",
        "\"../charts/",
        "\"//xl/charts/",
    );
    let book = open(&source);
    assert_eq!(book.model().sheets[0].charts[0].part, "/xl/charts/chart1.xml");
}
