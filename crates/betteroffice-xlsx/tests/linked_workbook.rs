//! A package names its workbook by a link and may call it anything.

use betteroffice_xlsx::{CalculationOptions, CellRef, SheetId, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE: &str = "http://schemas.openxmlformats.org/package/2006";
const ORDINARY: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const KINDS: [&str; 4] = [
    ORDINARY,
    "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    "application/vnd.ms-excel.sheet.macroEnabled.main+xml",
    "application/vnd.ms-excel.template.macroEnabled.main+xml",
];
/// A workbook that nothing links. It shows the second sheet under another name.
const UNLINKED: &str = r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Wrong" sheetId="1" r:id="rId1"/></sheets></workbook>"#;

fn package(main: &str, kind: &str, has_unlinked: bool) -> Vec<u8> {
    let (folder, file) = main.rsplit_once('/').map_or(("", main), |(folder, file)| {
        (&main[..folder.len() + 1], file)
    });
    let sheets = if folder.is_empty() {
        "xl/worksheets"
    } else {
        "worksheets"
    };
    let sheet = |text: &str| {
        format!(
            r#"<worksheet xmlns="{MAIN}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>{text}</t></is></c></row></sheetData></worksheet>"#
        )
    };
    let links = |links: &[(&str, &str)]| {
        let links = links.iter().enumerate().map(|(index, (kind, target))| {
            let id = index + 1;
            format!(r#"<Relationship Id="rId{id}" Type="{REL}/{kind}" Target="{target}"/>"#)
        });
        format!(
            r#"<Relationships xmlns="{PACKAGE}/relationships">{}</Relationships>"#,
            links.collect::<String>()
        )
    };
    let unlinked_type = if has_unlinked {
        format!(r#"<Override PartName="/xl/workbook.xml" ContentType="{ORDINARY}"/>"#)
    } else {
        String::new()
    };
    let sheet_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
    let mut parts = vec![
        (
            "[Content_Types].xml".to_owned(),
            format!(
                r#"<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/{main}" ContentType="{kind}"/>{unlinked_type}<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{sheet_type}"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="{sheet_type}"/></Types>"#
            ),
        ),
        ("_rels/.rels".to_owned(), links(&[("officeDocument", main)])),
        (
            main.to_owned(),
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets><sheet name="First" sheetId="1" r:id="rId1"/><sheet name="Second" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
        ),
        (
            format!("{folder}_rels/{file}.rels"),
            links(&[
                ("worksheet", &format!("{sheets}/sheet1.xml")),
                ("worksheet", &format!("{sheets}/sheet2.xml")),
            ]),
        ),
        ("xl/worksheets/sheet1.xml".to_owned(), sheet("one")),
        ("xl/worksheets/sheet2.xml".to_owned(), sheet("two")),
    ];
    if has_unlinked {
        parts.push(("xl/workbook.xml".to_owned(), UNLINKED.to_owned()));
        parts.push((
            "xl/_rels/workbook.xml.rels".to_owned(),
            links(&[("worksheet", "worksheets/sheet2.xml")]),
        ));
    }
    let parts: Vec<_> = (parts.into_iter())
        .map(|(name, xml)| (name, xml.into_bytes()))
        .collect();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// What each sheet shows in A1 and A2.
fn shown(workbook: &Workbook) -> Vec<(String, String, String)> {
    let input =
        |sheet: SheetId, row: u32| workbook.cell(sheet, CellRef::new(row, 0)).unwrap().input;
    let sheets = workbook.model().sheets.iter().enumerate();
    sheets
        .map(|(index, sheet)| {
            let id = SheetId(u32::try_from(index).unwrap());
            (sheet.name.clone(), input(id, 0), input(id, 1))
        })
        .collect()
}

#[test]
fn the_linked_workbook_opens_takes_an_edit_and_keeps_what_is_beside_it() {
    for kind in KINDS {
        for main in ["xl/workbook.xml", "xl/workbook2.xml", "book.xml"] {
            for has_unlinked in [false, main != "xl/workbook.xml"] {
                let source = package(main, kind, has_unlinked);
                let mut workbook = Workbook::open(&source).unwrap();
                assert_eq!(workbook.save().unwrap(), source, "{main}");
                workbook
                    .edit_cell(
                        SheetId(0),
                        CellRef::new(1, 0),
                        "typed",
                        CalculationOptions::default(),
                    )
                    .unwrap();
                let saved = workbook.save().unwrap();
                let expected = [("First", "one", "typed"), ("Second", "two", "")]
                    .map(|(name, a1, a2)| (name.to_owned(), a1.to_owned(), a2.to_owned()));
                assert_eq!(shown(&workbook), expected, "{main}");
                assert_eq!(shown(&Workbook::open(&saved).unwrap()), expected, "{main}");
                let parts = ooxml_opc::unzip_parts(&saved).unwrap();
                let text = |name: &str| {
                    let part = parts.iter().find(|(part, _)| part == name);
                    String::from_utf8(part.unwrap().1.clone()).unwrap()
                };
                assert!(text("[Content_Types].xml").contains(kind));
                let unlinked = parts
                    .iter()
                    .filter(|(_, bytes)| bytes == UNLINKED.as_bytes());
                assert_eq!(unlinked.count(), usize::from(has_unlinked), "{main}");
            }
        }
    }
}

#[test]
fn two_people_work_in_a_linked_workbook() {
    let source = package("xl/workbook2.xml", ORDINARY, true);
    let open = |client| Workbook::open_collaborative(&source, client).unwrap();
    let (mut first, mut second) = (open(1), open(2));
    let options = CalculationOptions::default();
    first
        .edit_cell(SheetId(0), CellRef::new(1, 0), "typed", options)
        .unwrap();
    let update = first
        .encode_diff_v1(&second.encode_state_vector_v1())
        .unwrap();
    second.apply_update_v1(&update, options).unwrap();
    assert_eq!(shown(&second), shown(&first));
    let (name, _, typed) = &shown(&second)[0];
    assert_eq!([name.as_str(), typed.as_str()], ["First", "typed"]);
}

#[test]
fn a_binary_workbook_is_refused_as_before() {
    let binary = "application/vnd.ms-excel.sheet.binary.macroEnabled.main";
    let opened = Workbook::open(&package("xl/workbook.bin", binary, false));
    let error = opened.err().unwrap().to_string();
    assert!(error.contains("xl/workbook.xml"), "{error}");
}
