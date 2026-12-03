//! Comments and data validations follow a row or column insert or delete on save, as pictures and
//! charts do, and a protected sheet refuses the edits its protection does not allow.

use std::collections::BTreeMap;

use betteroffice_xlsx::{CalculationOptions, Error, Op, SheetId, Workbook};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const RELS: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const DOC_RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const THREADED: &str = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
const SHEET: &str = "xl/worksheets/sheet1.xml";
const COMMENTS: &str = "xl/comments1.xml";
const VML: &str = "xl/drawings/vmlDrawing1.vml";
const THREADS: &str = "xl/threadedComments/threadedComment1.xml";
const DATA: SheetId = SheetId(0);
const LISTS: SheetId = SheetId(1);

const VALIDATIONS: &str = r#"<dataValidations count="3"><dataValidation type="whole" allowBlank="1" sqref="B2:B5 D7"><formula1>0</formula1><formula2>10</formula2></dataValidation><dataValidation type="custom" sqref="C3"><formula1>ISNUMBER(C3)</formula1></dataValidation><dataValidation type="list" sqref="E2"><formula1>$A$1:$A$3</formula1></dataValidation></dataValidations>"#;
const EXTENSION: &str = r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>Lists!$A$1:$A$3</xm:f></x14:formula1><xm:sqref>F2:F9</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#;

fn options() -> CalculationOptions {
    CalculationOptions::default()
}

fn relationships(entries: &[(&str, &str, &str)]) -> String {
    let mut xml =
        format!(r#"<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="{RELS}">"#);
    for (id, kind, target) in entries {
        xml.push_str(&format!(
            r#"<Relationship Id="{id}" Type="{kind}" Target="{target}"/>"#
        ));
    }
    xml + "</Relationships>"
}

fn comments(at: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><comments xmlns="{MAIN}"><authors><author>Author</author></authors><commentList><comment ref="{at}" authorId="0"><text><t>Note</t></text></comment></commentList></comments>"#
    )
}

fn vml(anchor: &str, row: u32, col: u32) -> String {
    format!(
        r##"<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025" type="#_x0000_t202" style="position:absolute;visibility:hidden" fillcolor="#ffffe1"><v:textbox/><x:ClientData ObjectType="Note"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>
    {anchor}</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>{row}</x:Row><x:Column>{col}</x:Column></x:ClientData></v:shape></xml>"##
    )
}

fn threads(at: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="{at}" dT="2026-01-01T00:00:00.00" personId="{{00000000-0000-0000-0000-000000000001}}" id="{{00000000-0000-0000-0000-000000000002}}"><text>Note</text></threadedComment></ThreadedComments>"#
    )
}

/// `Data` holds values in A1:A20, a note on B3 with its threaded comment, three data validations
/// and an extension one reading `Lists`; `protection` goes after its `sheetData`.
fn package(protection: &str) -> Vec<u8> {
    let rows = (1..=20)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#))
        .collect::<String>();
    let lists = (1..=3)
        .map(|row| format!(r#"<row r="{row}"><c r="A{row}"><v>{row}</v></c></row>"#))
        .collect::<String>();
    let parts = [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/><Override PartName="/xl/threadedComments/threadedComment1.xml" ContentType="application/vnd.ms-excel.threadedcomments+xml"/></Types>"#.to_owned(),
        ),
        (
            "_rels/.rels",
            relationships(&[("rId1", &format!("{DOC_RELS}/officeDocument"), "xl/workbook.xml")]),
        ),
        (
            "xl/workbook.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Lists" sheetId="2" r:id="rId2"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            relationships(&[
                ("rId1", &format!("{DOC_RELS}/worksheet"), "worksheets/sheet1.xml"),
                ("rId2", &format!("{DOC_RELS}/worksheet"), "worksheets/sheet2.xml"),
            ]),
        ),
        (
            SHEET,
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{MAIN}" xmlns:r="{DOC_RELS}"><sheetData>{rows}</sheetData>{protection}{VALIDATIONS}<legacyDrawing r:id="rIdVml"/>{EXTENSION}</worksheet>"#
            ),
        ),
        (
            "xl/worksheets/_rels/sheet1.xml.rels",
            relationships(&[
                ("rIdComments", &format!("{DOC_RELS}/comments"), "../comments1.xml"),
                ("rIdVml", &format!("{DOC_RELS}/vmlDrawing"), "../drawings/vmlDrawing1.vml"),
                ("rIdThreads", THREADED, "../threadedComments/threadedComment1.xml"),
            ]),
        ),
        (
            "xl/worksheets/sheet2.xml",
            format!(
                r#"<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="{MAIN}"><sheetData>{lists}</sheetData></worksheet>"#
            ),
        ),
        (COMMENTS, comments("B3")),
        (VML, vml("2, 15, 1, 10, 4, 31, 5, 9", 2, 1)),
        (THREADS, threads("B3")),
    ];
    let parts = parts
        .into_iter()
        .map(|(name, xml)| (name.to_owned(), xml.into_bytes()))
        .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, String> {
    ooxml_opc::unzip_parts(bytes)
        .unwrap()
        .into_iter()
        .map(|(name, bytes)| (name, String::from_utf8(bytes).unwrap()))
        .collect()
}

fn repack(parts: BTreeMap<String, String>) -> Vec<u8> {
    let parts = parts
        .into_iter()
        .map(|(name, xml)| (name, xml.into_bytes()))
        .collect::<Vec<_>>();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

fn insert_rows(sheet: SheetId, at: u32, count: u32) -> Op {
    Op::InsertRows { sheet, at, count }
}

/// Applies `ops`, saves, checks the saved file reopens, and returns its parts.
fn after(ops: Vec<Op>) -> BTreeMap<String, String> {
    let mut workbook = Workbook::open(&package("")).unwrap();
    workbook.apply_ops(ops, options()).unwrap();
    let saved = workbook.save().unwrap();
    Workbook::open(&saved).unwrap();
    parts(&saved)
}

/// The source sheet with each `(from, to)` replaced once.
fn source_sheet(replacements: &[(&str, &str)]) -> String {
    let mut xml = parts(&package(""))[SHEET].clone();
    for (from, to) in replacements {
        assert!(xml.contains(from), "{from} is not in the source sheet");
        xml = xml.replacen(from, to, 1);
    }
    xml
}

fn validations(xml: &str) -> &str {
    let start = xml.find("<dataValidations").unwrap();
    let end = xml.find("</dataValidations>").unwrap();
    &xml[start..end]
}

fn extension(xml: &str) -> &str {
    &xml[xml.find("<extLst>").unwrap()..]
}

#[test]
fn a_row_insert_above_moves_the_note_its_drawing_and_its_thread() {
    let saved = after(vec![insert_rows(DATA, 1, 2)]);
    assert_eq!(saved[COMMENTS], comments("B5"));
    assert_eq!(saved[VML], vml("2, 15, 3, 10, 4, 31, 7, 9", 4, 1));
    assert_eq!(saved[THREADS], threads("B5"));
}

#[test]
fn a_row_insert_below_leaves_the_note_where_it_was() {
    let saved = after(vec![insert_rows(DATA, 3, 1)]);
    let source = parts(&package(""));
    for part in [COMMENTS, VML, THREADS] {
        assert_eq!(saved[part], source[part], "{part}");
    }
}

#[test]
fn a_row_insert_shifts_validations_below_it_and_widens_those_it_falls_inside() {
    let above = after(vec![insert_rows(DATA, 1, 2)]);
    let expected = source_sheet(&[
        (r#"sqref="B2:B5 D7""#, r#"sqref="B4:B7 D9""#),
        (
            r#"sqref="C3"><formula1>ISNUMBER(C3)"#,
            r#"sqref="C5"><formula1>ISNUMBER(C5)"#,
        ),
        (
            r#"sqref="E2"><formula1>$A$1:$A$3"#,
            r#"sqref="E4"><formula1>$A$1:$A$5"#,
        ),
        ("<xm:sqref>F2:F9</xm:sqref>", "<xm:sqref>F4:F11</xm:sqref>"),
    ]);
    assert_eq!(validations(&above[SHEET]), validations(&expected));
    assert_eq!(extension(&above[SHEET]), extension(&expected));

    let inside = after(vec![insert_rows(DATA, 3, 1)]);
    let expected = source_sheet(&[
        (r#"sqref="B2:B5 D7""#, r#"sqref="B2:B6 D8""#),
        ("<xm:sqref>F2:F9</xm:sqref>", "<xm:sqref>F2:F10</xm:sqref>"),
    ]);
    assert_eq!(validations(&inside[SHEET]), validations(&expected));
    assert_eq!(extension(&inside[SHEET]), extension(&expected));
}

#[test]
fn a_validation_formula_follows_rows_inserted_on_the_sheet_it_reads() {
    let saved = after(vec![insert_rows(LISTS, 0, 1)]);
    let expected = source_sheet(&[("Lists!$A$1:$A$3", "Lists!$A$2:$A$4")]);
    assert_eq!(validations(&saved[SHEET]), validations(&expected));
    assert_eq!(extension(&saved[SHEET]), extension(&expected));
}

#[test]
fn a_column_insert_moves_notes_and_validations_right() {
    let saved = after(vec![Op::InsertCols {
        sheet: DATA,
        at: 0,
        count: 1,
    }]);
    assert_eq!(saved[COMMENTS], comments("C3"));
    assert_eq!(saved[VML], vml("3, 15, 1, 10, 5, 31, 5, 9", 2, 2));
    assert_eq!(saved[THREADS], threads("C3"));
    let expected = source_sheet(&[
        (r#"sqref="B2:B5 D7""#, r#"sqref="C2:C5 E7""#),
        (
            r#"sqref="C3"><formula1>ISNUMBER(C3)"#,
            r#"sqref="D3"><formula1>ISNUMBER(D3)"#,
        ),
        (
            r#"sqref="E2"><formula1>$A$1:$A$3"#,
            r#"sqref="F2"><formula1>$B$1:$B$3"#,
        ),
        ("<xm:sqref>F2:F9</xm:sqref>", "<xm:sqref>G2:G9</xm:sqref>"),
    ]);
    assert_eq!(validations(&saved[SHEET]), validations(&expected));
    assert_eq!(extension(&saved[SHEET]), extension(&expected));
}

#[test]
fn a_row_delete_narrows_validations_and_drops_the_notes_and_validations_it_deletes() {
    let saved = after(vec![Op::DeleteRows {
        sheet: DATA,
        at: 2,
        count: 1,
    }]);
    let expected = source_sheet(&[
        (
            "<dataValidations count=\"3\">",
            "<dataValidations count=\"2\">",
        ),
        (r#"sqref="B2:B5 D7""#, r#"sqref="B2:B4 D6""#),
        (
            r#"<dataValidation type="custom" sqref="C3"><formula1>ISNUMBER(C3)</formula1></dataValidation>"#,
            "",
        ),
        (
            "<formula1>$A$1:$A$3</formula1>",
            "<formula1>$A$1:$A$2</formula1>",
        ),
        ("<xm:sqref>F2:F9</xm:sqref>", "<xm:sqref>F2:F8</xm:sqref>"),
    ]);
    assert_eq!(validations(&saved[SHEET]), validations(&expected));
    assert_eq!(extension(&saved[SHEET]), extension(&expected));
    let source = parts(&package(""));
    let dropped = |part: &str, from: &str, to: &str| {
        let start = source[part].find(from).unwrap();
        let end = source[part].find(to).unwrap() + to.len();
        format!("{}{}", &source[part][..start], &source[part][end..])
    };
    assert_eq!(
        saved[COMMENTS],
        dropped(COMMENTS, "<comment ", "</comment>")
    );
    assert_eq!(
        saved[THREADS],
        dropped(THREADS, "<threadedComment ", "</threadedComment>")
    );
    assert_eq!(saved[VML], dropped(VML, "<v:shape ", "</v:shape>"));
}

#[test]
fn a_delete_that_leaves_an_extension_validation_no_cell_is_refused() {
    let mut workbook = Workbook::open(&package("")).unwrap();
    let version = workbook.version();
    let error = workbook
        .apply_ops(
            vec![Op::DeleteRows {
                sheet: DATA,
                at: 1,
                count: 8,
            }],
            options(),
        )
        .unwrap_err();
    assert!(
        matches!(&error, Error::InvalidOperation(message)
            if message == &format!("{SHEET} holds a data validation on cells this edit deletes")),
        "{error:?}"
    );
    assert_eq!(workbook.version(), version);
}

#[test]
fn undo_puts_notes_and_validations_back_byte_for_byte() {
    let mut workbook = Workbook::open(&package("")).unwrap();
    workbook
        .apply_ops(vec![insert_rows(DATA, 1, 2)], options())
        .unwrap();
    workbook.undo(options()).unwrap();
    let saved = parts(&workbook.save().unwrap());
    let source = parts(&package(""));
    for part in [SHEET, COMMENTS, VML, THREADS] {
        assert_eq!(saved[part], source[part], "{part}");
    }
}

#[test]
fn a_second_batch_reverses_an_annotation_only_row_insert() {
    let source = parts(&package(""));
    let sheet = &source[SHEET];
    let first_row_end = sheet.find("</row>").unwrap() + "</row>".len();
    let data_end = sheet.find("</sheetData>").unwrap();
    let mut sparse = sheet.clone();
    sparse.replace_range(first_row_end..data_end, "");
    let sparse = sparse
        .replace(EXTENSION, "")
        .replace(r#"<legacyDrawing r:id="rIdVml"/>"#, "");
    let validation = concat!(
        r#"<dataValidations count="1"><dataValidation type="whole" sqref="B3">"#,
        "<formula1>0</formula1></dataValidation></dataValidations>",
    );
    let rels = "xl/worksheets/_rels/sheet1.xml.rels";
    for (part, at_b3) in [(COMMENTS, comments("B3")), (SHEET, r#"sqref="B3""#.into())] {
        let mut source = source.clone();
        let worksheet = if part == COMMENTS {
            source.insert(
                rels.into(),
                relationships(&[(
                    "rIdComments",
                    &format!("{DOC_RELS}/comments"),
                    "../comments1.xml",
                )]),
            );
            sparse.replace(VALIDATIONS, "")
        } else {
            source.remove(rels);
            sparse.replace(VALIDATIONS, validation)
        };
        source.insert(SHEET.into(), worksheet);
        let mut workbook = Workbook::open(&repack(source)).unwrap();
        let version = workbook.version();
        workbook
            .apply_ops(vec![insert_rows(DATA, 1, 1)], options())
            .unwrap();
        assert_ne!(workbook.version(), version, "{part}");

        workbook
            .apply_ops(
                vec![Op::DeleteRows {
                    sheet: DATA,
                    at: 1,
                    count: 1,
                }],
                options(),
            )
            .unwrap();
        let saved = workbook.save().unwrap();
        Workbook::open(&saved).unwrap();
        let restored = parts(&saved);
        assert!(restored[part].contains(&at_b3), "{part}");
    }
}

#[test]
fn an_insert_that_would_push_an_annotation_off_the_sheet_is_refused() {
    let cases = [
        (COMMENTS, comments("A1048576"), insert_rows(DATA, 0, 1)),
        (THREADS, threads("A1048576"), insert_rows(DATA, 0, 1)),
        (
            VML,
            vml("0, 15, 1048574, 10, 2, 31, 1048575, 9", 1_048_575, 0),
            insert_rows(DATA, 0, 1),
        ),
        (
            SHEET,
            source_sheet(&[(r#"sqref="C3""#, r#"sqref="A1048576""#)]),
            insert_rows(DATA, 0, 1),
        ),
        (
            SHEET,
            source_sheet(&[(
                "<xm:sqref>F2:F9</xm:sqref>",
                "<xm:sqref>XFC2:XFD9</xm:sqref>",
            )]),
            Op::InsertCols {
                sheet: DATA,
                at: 0,
                count: 1,
            },
        ),
    ];
    for (part, xml, op) in cases {
        let mut source = parts(&package(""));
        source.insert(part.into(), xml);
        let mut workbook = Workbook::open(&repack(source)).unwrap();
        let version = workbook.version();
        let before = parts(&workbook.save().unwrap());
        let error = workbook.apply_ops(vec![op], options()).unwrap_err();
        let expected = format!("{part} holds an annotation this insert would push off the sheet");
        assert!(
            matches!(&error, Error::InvalidOperation(message) if message == &expected),
            "{error:?}"
        );
        assert_eq!(workbook.version(), version);
        assert_eq!(parts(&workbook.save().unwrap()), before);
    }
}

#[test]
fn a_saved_insert_reopens_with_its_notes_and_validations_in_place() {
    let mut workbook = Workbook::open(&package("")).unwrap();
    workbook
        .apply_ops(vec![insert_rows(DATA, 1, 2)], options())
        .unwrap();
    let mut reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
    reopened
        .apply_ops(vec![insert_rows(DATA, 0, 1)], options())
        .unwrap();
    let saved = parts(&reopened.save().unwrap());
    assert_eq!(saved[COMMENTS], comments("B6"));
    assert_eq!(saved[THREADS], threads("B6"));
    assert!(
        saved[SHEET].contains(r#"sqref="B5:B8 D10""#),
        "{}",
        saved[SHEET]
    );
}

#[test]
fn a_protected_sheet_refuses_the_structural_edits_it_does_not_allow() {
    let refused = [
        (insert_rows(DATA, 1, 1), "inserting rows"),
        (
            Op::InsertCols {
                sheet: DATA,
                at: 1,
                count: 1,
            },
            "inserting columns",
        ),
        (
            Op::DeleteRows {
                sheet: DATA,
                at: 10,
                count: 1,
            },
            "deleting rows",
        ),
        (
            Op::DeleteCols {
                sheet: DATA,
                at: 10,
                count: 1,
            },
            "deleting columns",
        ),
    ];
    let mut workbook = Workbook::open(&package(r#"<sheetProtection sheet="1"/>"#)).unwrap();
    let version = workbook.version();
    for (op, action) in refused {
        let error = workbook.apply_ops(vec![op], options()).unwrap_err();
        match error {
            Error::LockedTarget(message) => assert_eq!(
                message,
                format!(r#"sheet "Data" is protected against {action}"#)
            ),
            other => panic!("expected a protection refusal, got {other:?}"),
        }
    }
    assert_eq!(workbook.version(), version);
    workbook
        .apply_ops(vec![insert_rows(LISTS, 0, 1)], options())
        .unwrap();
}

#[test]
fn a_protected_sheet_that_allows_inserting_rows_takes_them() {
    let protection = r#"<sheetProtection sheet="1" insertRows="0" insertColumns="1"/>"#;
    let mut workbook = Workbook::open(&package(protection)).unwrap();
    workbook
        .apply_ops(vec![insert_rows(DATA, 1, 2)], options())
        .unwrap();
    assert!(matches!(
        workbook.apply_ops(
            vec![Op::InsertCols {
                sheet: DATA,
                at: 1,
                count: 1,
            }],
            options(),
        ),
        Err(Error::LockedTarget(_))
    ));
    let saved = parts(&workbook.save().unwrap());
    assert!(saved[SHEET].contains(protection));
    assert_eq!(saved[COMMENTS], comments("B5"));

    let unprotected = r#"<sheetProtection sheet="0"/>"#;
    let mut workbook = Workbook::open(&package(unprotected)).unwrap();
    workbook
        .apply_ops(vec![insert_rows(DATA, 1, 1)], options())
        .unwrap();
}
