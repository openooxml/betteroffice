//! The examples beside the schemas do what they say, on the files they were made for.

#![cfg(feature = "raster")]

use betteroffice_agents::{
    CheckRequest, CommentOptions, DocumentToolError, DryRunRequest, GrepOptions, ReadFrom,
    ReadOptions, RenderAround, RenderChange, RenderLabeled, VerifyOptions, XlsxAgentWorkbook,
};
use betteroffice_agents::{
    docx, docx_schemas, open_docx, open_pptx, open_xlsx, pptx, pptx_schemas, read_request, xlsx,
    xlsx_schemas,
};
use serde::de::DeserializeOwned;
use serde_json::{Value, json};

const RELS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPES: &str = "application/vnd.openxmlformats-officedocument";

/// A package of `parts`, each with its path, the end of its content type and its XML.
fn package(parts: &[(&str, &str, String)], relations: &[(&str, &[(&str, &str)])]) -> Vec<u8> {
    let types: String = (parts.iter())
        .map(|(path, kind, _)| {
            format!(r#"<Override PartName="/{path}" ContentType="{TYPES}.{kind}+xml"/>"#)
        })
        .collect();
    let types = format!(
        r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>{types}</Types>"#
    );
    let mut all = vec![("[Content_Types].xml".to_owned(), types.into_bytes())];
    all.extend(
        parts
            .iter()
            .map(|(path, _, xml)| (path.to_string(), xml.clone().into_bytes())),
    );
    for (path, targets) in relations {
        let one: String = (targets.iter().enumerate())
            .map(|(index, (kind, target))| {
                format!(r#"<Relationship Id="r{index}" Type="{RELS}/{kind}" Target="{target}"/>"#)
            })
            .collect();
        let xml = format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{one}</Relationships>"#
        );
        all.push((path.to_string(), xml.into_bytes()));
    }
    ooxml_opc::rezip_parts(&all).unwrap()
}

fn report() -> Vec<u8> {
    let lines = [
        "Quarterly report",
        "Revenue rose by 4 percent.",
        "Costs stayed flat.",
    ];
    let body: String = (lines.iter().enumerate())
        .map(|(index, text)| {
            let id = index + 1;
            format!(r#"<w:p w14:paraId="1A00000{id}"><w:r><w:t>{text}</w:t></w:r></w:p>"#)
        })
        .collect();
    let xml = format!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}<w:sectPr/></w:body></w:document>"#
    );
    let part = ("word/document.xml", "wordprocessingml.document.main", xml);
    package(
        &[part],
        &[("_rels/.rels", &[("officeDocument", "word/document.xml")])],
    )
}

fn budget() -> Vec<u8> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let text =
        |at: &str, text: &str| format!(r#"<c r="{at}" t="inlineStr"><is><t>{text}</t></is></c>"#);
    let row = |row: u32, name: &str, cell: &str| {
        let name = text(&format!("A{row}"), name);
        format!(r#"<row r="{row}">{name}<c r="B{row}">{cell}</c></row>"#)
    };
    let cells = [
        format!(
            r#"<row r="1">{}{}</row>"#,
            text("A1", "Item"),
            text("B1", "Amount")
        ),
        row(2, "Rent", "<v>1200</v>"),
        row(3, "Power", "<v>300</v>"),
        row(4, "Total", "<f>SUM(B2:B3)</f><v>1500</v>"),
    ];
    let sheet = format!(
        r#"<worksheet xmlns="{main}"><sheetData>{}</sheetData></worksheet>"#,
        cells.concat()
    );
    let book = format!(
        r#"<workbook xmlns="{main}" xmlns:r="{RELS}"><sheets><sheet name="Budget" sheetId="1" r:id="r0"/></sheets></workbook>"#
    );
    package(
        &[
            ("xl/workbook.xml", "spreadsheetml.sheet.main", book),
            ("xl/worksheets/sheet1.xml", "spreadsheetml.worksheet", sheet),
        ],
        &[
            ("_rels/.rels", &[("officeDocument", "xl/workbook.xml")]),
            (
                "xl/_rels/workbook.xml.rels",
                &[("worksheet", "worksheets/sheet1.xml")],
            ),
        ],
    )
}

fn deck() -> Vec<u8> {
    let names = format!(
        r#"xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{RELS}""#
    );
    let tree = |shapes: &str| {
        format!(
            r#"<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>{shapes}</p:spTree></p:cSld>"#
        )
    };
    let shape = r#"<p:sp><p:nvSpPr><p:cNvPr id="2" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="12700" y="25400"/><a:ext cx="1270000" cy="254000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>Old</a:t></a:r></a:p></p:txBody></p:sp>"#;
    let slide = || format!("<p:sld {names}>{}</p:sld>", tree(shape));
    let show = format!(
        r#"<p:presentation {names}><p:sldIdLst><p:sldId id="256" r:id="r0"/><p:sldId id="257" r:id="r1"/></p:sldIdLst><p:sldSz cx="6096000" cy="3429000"/></p:presentation>"#
    );
    let layout = format!("<p:sldLayout {names}>{}</p:sldLayout>", tree(""));
    let of_layout: &[(&str, &str)] = &[("slideLayout", "../slideLayouts/slideLayout1.xml")];
    package(
        &[
            (
                "ppt/presentation.xml",
                "presentationml.presentation.main",
                show,
            ),
            ("ppt/slides/slide1.xml", "presentationml.slide", slide()),
            ("ppt/slides/slide2.xml", "presentationml.slide", slide()),
            (
                "ppt/slideLayouts/slideLayout1.xml",
                "presentationml.slideLayout",
                layout,
            ),
        ],
        &[
            ("_rels/.rels", &[("officeDocument", "ppt/presentation.xml")]),
            (
                "ppt/_rels/presentation.xml.rels",
                &[
                    ("slide", "slides/slide1.xml"),
                    ("slide", "slides/slide2.xml"),
                ],
            ),
            ("ppt/slides/_rels/slide1.xml.rels", of_layout),
            ("ppt/slides/_rels/slide2.xml.rels", of_layout),
        ],
    )
}

fn each<T: DeserializeOwned>(schemas: &str, method: &str, mut run: impl FnMut(T)) {
    let file: Value = serde_json::from_str(schemas).unwrap();
    let examples = file["requests"][method]["examples"].as_array().unwrap();
    assert_eq!(examples.len(), 2, "{method}");
    for example in examples {
        run(read_request(schemas, method, example.clone()).unwrap());
    }
}

#[test]
fn the_examples_for_word_work() {
    let (file, schemas) = (open_docx(&report()).unwrap(), docx_schemas());
    each(schemas, "propose", |request: docx::ProposeRequest| {
        let mut file = open_docx(&report()).unwrap();
        let count = request.edits.len();
        let id = file.propose(request).unwrap().id;
        each(schemas, "accept", |options: docx::AcceptOptions| {
            let mut file = open_docx(&report()).unwrap();
            each(schemas, "propose", |request: docx::ProposeRequest| {
                let id = file.propose(request).unwrap().id;
                file.accept(&id, &options).unwrap();
                file = open_docx(&report()).unwrap();
            });
        });
        assert!(file.accept(&id, &Default::default()).unwrap().changes >= count);
    });
    each(
        schemas,
        "dryRun",
        |request: DryRunRequest<docx_edit::EditStep>| {
            file.dry_run(request.edits).unwrap();
        },
    );
    each(schemas, "comments", |options: CommentOptions| {
        assert_eq!(file.comments(&options).unwrap().total, 0);
    });
    each(schemas, "verify", |options: VerifyOptions| {
        let report = file.verify(None, &options).unwrap();
        assert_eq!(report.parts.is_some(), options.structure != Some(false));
    });
    each(schemas, "outline", |options: docx::OutlineOptions| {
        file.outline(&options).unwrap();
    });
    each(schemas, "overview", |options: docx::OverviewOptions| {
        assert!(file.overview(&options).unwrap().paragraphs > 0);
    });
    each(schemas, "list", |options: docx::ListOptions| {
        file.list(&options).unwrap();
    });
    each(schemas, "grep", |options: GrepOptions| {
        assert_eq!(file.grep(&options).unwrap().matches.len(), 1);
    });
    each(schemas, "read", |options: ReadOptions| {
        assert!(
            !file
                .read("1A000002", &options)
                .unwrap()
                .window
                .text
                .is_empty()
        );
    });
    each(schemas, "readFrom", |request: ReadFrom<docx::Anchor>| {
        file.read_from(&request).unwrap();
    });
    each(schemas, "check", |request: CheckRequest<docx::Anchor>| {
        file.check(&request).unwrap();
    });
    each(
        schemas,
        "renderAround",
        |request: RenderAround<docx::Anchor>| {
            assert!(!file.render_around(&request).unwrap().is_empty());
        },
    );
    each(
        schemas,
        "renderLabeled",
        |request: RenderLabeled<docx::LabelLevel>| {
            assert!(!file.render_labeled(&request).unwrap().area.png.is_empty());
        },
    );
    let mut proposed = open_docx(&report()).unwrap();
    let mut requests = Vec::new();
    each(schemas, "propose", |request: docx::ProposeRequest| {
        requests.push(request)
    });
    let id = proposed.propose(requests.swap_remove(0)).unwrap().id;
    each(
        schemas,
        "renderChange",
        |mut request: RenderChange<RenderAround<docx::Anchor>>| {
            request.proposal.clone_from(&id);
            assert!(!proposed.render_change(&request).unwrap().is_empty());
        },
    );
}

#[test]
fn the_examples_for_excel_work() {
    let (file, schemas) = (open_xlsx(&budget()).unwrap(), xlsx_schemas());
    each(
        schemas,
        "proposeCells",
        |request: xlsx::ProposeCellsRequest| {
            let mut file: XlsxAgentWorkbook = open_xlsx(&budget()).unwrap();
            let count = request.edits.len();
            let id = file.propose_cells(request).unwrap().id;
            assert_eq!(file.accept(&id).unwrap().changes, count);
            each(schemas, "compare", |options| {
                let found = open_xlsx(&budget()).unwrap().compare(&file, &options);
                assert_eq!(found.unwrap().requests.len(), 1);
            });
        },
    );
    each(
        schemas,
        "dryRun",
        |request: DryRunRequest<betteroffice_xlsx::EditStep>| {
            file.dry_run(request.edits).unwrap();
        },
    );
    each(schemas, "comments", |options: CommentOptions| {
        assert_eq!(file.comments(&options).unwrap().total, 0);
    });
    each(schemas, "outline", |options: xlsx::OutlineOptions| {
        file.outline(&options).unwrap();
    });
    each(schemas, "list", |options: xlsx::ListOptions| {
        file.list(&options).unwrap();
    });
    each(schemas, "grep", |options: GrepOptions| {
        assert_eq!(file.grep(&options).unwrap().matches.len(), 1);
    });
    each(schemas, "readFrom", |request: xlsx::ReadFrom| {
        file.read_from(&request).unwrap();
    });
    each(schemas, "check", |request: CheckRequest<xlsx::Anchor>| {
        file.check(&request).unwrap();
    });
    each(schemas, "renderAround", |request: xlsx::RenderAround| {
        assert!(!file.render_around(&request).unwrap().png.is_empty());
    });
    each(schemas, "renderLabeled", |request: xlsx::RenderLabeled| {
        assert!(!file.render_labeled(&request).unwrap().area.png.is_empty());
    });
    let mut proposed = open_xlsx(&budget()).unwrap();
    let mut requests = Vec::new();
    each(
        schemas,
        "proposeCells",
        |request: xlsx::ProposeCellsRequest| requests.push(request),
    );
    let id = proposed.propose_cells(requests.swap_remove(0)).unwrap().id;
    each(
        schemas,
        "renderChange",
        |mut request: RenderChange<xlsx::RenderAround>| {
            request.proposal.clone_from(&id);
            assert!(!proposed.render_change(&request).unwrap().png.is_empty());
        },
    );
}

#[test]
fn a_formula_is_copied_as_from_where_it_stood() {
    let file = open_xlsx(&budget()).unwrap();
    let from = json!({ "sheetId": "sheet:0", "row": 1, "col": 2, "a1": "C2" });
    let target = json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": "C3" } });
    let inputs =
        json!({ "op": "setCellInputs", "target": target, "inputs": [["=B2"]], "copyFrom": from });
    let formulas =
        json!({ "op": "setFormulas", "target": target, "formulas": [["B2"]], "copyFrom": from });
    for step in [inputs, formulas] {
        let request = json!({ "edits": [step] });
        let request: DryRunRequest<_> = read_request(xlsx_schemas(), "dryRun", request).unwrap();
        let tried = file.dry_run(request.edits).unwrap();
        assert_eq!(tried.changes[0].input_after, "=B3");
    }
}

#[test]
fn a_refused_step_is_named_where_the_request_holds_it() {
    let pointer = |error: DocumentToolError| error.details.unwrap()["pointer"].clone();
    let body = |id: &str| json!({ "kind": "paragraph", "story": "body", "paraId": id });
    let edit = |id: &str| json!({ "op": "replaceText", "target": body(id), "text": "New" });
    let edits = json!([edit("1A000001"), edit("1A0000FF")]);
    let mut word = open_docx(&report()).unwrap();
    let tried: DryRunRequest<_> = serde_json::from_value(json!({ "edits": edits })).unwrap();
    assert_eq!(pointer(word.dry_run(tried.edits).unwrap_err()), "/edits/1");
    let request = json!({ "author": "Ann Lee", "edits": edits });
    let refused = word.propose(serde_json::from_value(request).unwrap());
    assert_eq!(pointer(refused.unwrap_err()), "/edits/1");

    let after = json!({ "story": "body", "paraId": "1A000001" });
    let more = json!({ "op": "insertParagraphs", "target": after, "at": "end", "paragraphs": [{ "text": "New" }] });
    let request = json!({ "author": "Ann Lee", "edits": [more] });
    let id = word
        .propose(serde_json::from_value(request).unwrap())
        .unwrap()
        .id;
    let tracked = json!({ "tracked": true, "date": "2026-01-31T09:30:00Z" });
    let refused = word
        .accept(&id, &serde_json::from_value(tracked).unwrap())
        .unwrap_err();
    assert_eq!(refused.code, "unsupported");
    assert_eq!(pointer(refused), Value::Null);

    let sheet = |at: &str| json!({ "sheetId": "sheet:0", "range": { "kind": "a1", "a1": at } });
    let cell = |at: &str| json!({ "op": "setCellInputs", "target": sheet(at), "inputs": [["1"]] });
    let steps = json!({ "edits": [cell("A1"), cell("A1:B1")] });
    let tried: DryRunRequest<_> = serde_json::from_value(steps).unwrap();
    let refused = open_xlsx(&budget())
        .unwrap()
        .dry_run(tried.edits)
        .unwrap_err();
    assert_eq!(pointer(refused), "/edits/1");

    let slide =
        |id: &str| json!({ "op": "setSlideHidden", "target": { "slideId": id }, "hidden": true });
    let steps = json!({ "edits": [slide("slide:0:256"), slide("slide:9:9")] });
    let tried: DryRunRequest<_> = serde_json::from_value(steps).unwrap();
    let refused = open_pptx(&deck())
        .unwrap()
        .dry_run(tried.edits)
        .unwrap_err();
    assert_eq!(pointer(refused), "/edits/1");
}

#[test]
fn a_refused_cell_is_named_in_the_request() {
    let mut file = open_xlsx(&budget()).unwrap();
    let mut refused = |field: &str, value: &str| {
        let good = json!({ "sheet": "Budget", "cell": "B2", "input": "1" });
        let mut bad = good.clone();
        bad[field] = json!(value);
        let request = json!({ "author": "Ann Lee", "edits": [good, bad] });
        let request = read_request(xlsx_schemas(), "proposeCells", request).unwrap();
        let details = file.propose_cells(request).unwrap_err().details.unwrap();
        details["pointer"].clone()
    };
    assert_eq!(refused("sheet", "Budgets"), "/edits/1/sheet");
    assert_eq!(refused("cell", "B2:B3"), "/edits/1/cell");
    assert_eq!(refused("cell", "two"), "/edits/1/cell");
    assert_eq!(refused("input", "\u{1}"), "/edits/1/input");
}

#[test]
fn the_examples_for_powerpoint_work() {
    let (file, schemas) = (open_pptx(&deck()).unwrap(), pptx_schemas());
    each(schemas, "propose", |request: pptx::ProposeRequest| {
        let mut file = open_pptx(&deck()).unwrap();
        let id = file.propose(request).unwrap().id;
        file.accept(&id).unwrap();
        each(schemas, "compare", |options| {
            open_pptx(&deck())
                .unwrap()
                .compare(&file, &options)
                .unwrap();
        });
    });
    each(
        schemas,
        "dryRun",
        |request: DryRunRequest<betteroffice_pptx::EditStep>| {
            file.dry_run(request.edits).unwrap();
        },
    );
    each(schemas, "comments", |options: CommentOptions| {
        assert_eq!(file.comments(&options).unwrap().total, 0);
    });
    each(schemas, "addComment", |request: pptx::NewComment| {
        let mut file = open_pptx(&deck()).unwrap();
        file.add_comment(&request).unwrap();
        assert_eq!(file.comments(&Default::default()).unwrap().total, 1);
    });
    each(schemas, "outline", |options: pptx::OutlineOptions| {
        file.outline(&options).unwrap();
    });
    each(schemas, "list", |options: pptx::ListOptions| {
        file.list(&options).unwrap();
    });
    each(schemas, "grep", |options: GrepOptions| {
        assert_eq!(file.grep(&options).unwrap().matches.len(), 2);
    });
    each(schemas, "readFrom", |request: ReadFrom<pptx::Anchor>| {
        file.read_from(&request).unwrap();
    });
    each(schemas, "check", |request: CheckRequest<pptx::Anchor>| {
        file.check(&request).unwrap();
    });
    each(
        schemas,
        "renderAround",
        |request: RenderAround<pptx::Anchor>| {
            assert!(!file.render_around(&request).unwrap().png.is_empty());
        },
    );
    each(
        schemas,
        "renderLabeled",
        |request: RenderLabeled<pptx::LabelLevel>| {
            assert!(!file.render_labeled(&request).unwrap().area.png.is_empty());
        },
    );
    let mut proposed = open_pptx(&deck()).unwrap();
    let mut requests = Vec::new();
    each(schemas, "propose", |request: pptx::ProposeRequest| {
        requests.push(request)
    });
    let id = proposed.propose(requests.swap_remove(0)).unwrap().id;
    each(
        schemas,
        "renderChange",
        |mut request: RenderChange<RenderAround<pptx::Anchor>>| {
            request.proposal.clone_from(&id);
            assert!(!proposed.render_change(&request).unwrap().png.is_empty());
        },
    );
}
