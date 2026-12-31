use docx_parse::serializer::{S13SaveRequest, write_docx_s13};
use docx_parse::{S9ParseOptions, parse_docx_s9_wire};
use serde_json::{Value, json};

const W: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REVISIONS: [(&str, &str); 4] = [
    ("ins", "insertion"),
    ("del", "deletion"),
    ("moveFrom", "moveFrom"),
    ("moveTo", "moveTo"),
];

fn run(text: &str, deleted: bool) -> String {
    let tag = if deleted { "delText" } else { "t" };
    format!("<w:r><w:{tag}>{text}</w:{tag}></w:r>")
}

fn control(content: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="tracked"/><w:alias w:val="Tracked control"/><w:id w:val="42"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
    )
}

fn tracked(tag: &str, content: &str) -> String {
    format!(r#"<w:{tag} w:id="5" w:author="A" w:date="2024-01-01T00:00:00Z">{content}</w:{tag}>"#)
}

fn package(content: &str) -> Vec<u8> {
    ooxml_opc::rezip_parts(&[
        ("[Content_Types].xml".to_owned(), br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_vec()),
        ("word/document.xml".to_owned(), format!(r#"<w:document xmlns:w="{W}"><w:body><w:p>{content}</w:p></w:body></w:document>"#).into_bytes()),
    ]).unwrap()
}

fn parse(bytes: &[u8]) -> Value {
    let document = parse_docx_s9_wire(bytes, S9ParseOptions::default()).unwrap();
    serde_json::to_value(document.document.package.document.content).unwrap()
}

fn assert_content(model: &Value, kind: &str, outer_control: bool, mixed: bool) {
    let outer = &model[0]["content"][0];
    let (sdt, revision) = if outer_control {
        (outer, &outer["content"][if mixed { 1 } else { 0 }])
    } else {
        (&outer["content"][0], outer)
    };
    assert_eq!(sdt["type"], "inlineSdt");
    assert_eq!(sdt["properties"]["tag"], "tracked");
    assert_eq!(sdt["properties"]["alias"], "Tracked control");
    assert_eq!(sdt["properties"]["id"].as_f64(), Some(42.0));
    assert_eq!(revision["type"], kind);
    assert_eq!(
        revision["info"],
        json!({"id": 5.0, "author": "A", "date": "2024-01-01T00:00:00Z"})
    );
    let run = if outer_control {
        &revision["content"][0]
    } else {
        &sdt["content"][0]
    };
    assert_eq!(run["content"][0]["text"], "Inserted");
    if mixed {
        assert_eq!(sdt["content"][0]["content"][0]["text"], "A");
        assert_eq!(sdt["content"][2]["content"][0]["text"], "C");
    }
}

fn round_trip(tag: &str, kind: &str, outer_control: bool, mixed: bool) {
    let text = run("Inserted", tag == "del");
    let content = if outer_control {
        control(&format!(
            "{}{}{}",
            if mixed {
                run("A", false)
            } else {
                String::new()
            },
            tracked(tag, &text),
            if mixed {
                run("C", false)
            } else {
                String::new()
            }
        ))
    } else {
        tracked(tag, &control(&text))
    };
    let original = package(&content);
    let model = parse(&original);
    assert_content(&model, kind, outer_control, mixed);
    let saved = repack(&original, model);
    assert_content(&parse(&saved), kind, outer_control, mixed);
    let xml = document_xml(&saved);
    assert!(xml.contains(&text), "{xml}");
}

fn document_xml(package: &[u8]) -> String {
    let parts = ooxml_opc::unzip_parts(package).unwrap();
    let document = parts
        .into_iter()
        .find(|(path, _)| path == "word/document.xml");
    String::from_utf8(document.unwrap().1).unwrap()
}

fn repack(original: &[u8], model: Value) -> Vec<u8> {
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": {"content": model},
        "options": {"updateModifiedDate": false}
    }))
    .unwrap();
    write_docx_s13(request, original).unwrap()
}

#[test]
fn revisions_inside_inline_controls_parse_and_repack() {
    for (tag, kind) in REVISIONS {
        round_trip(tag, kind, true, false);
    }
}

#[test]
fn inline_controls_inside_revisions_parse_and_repack() {
    for (tag, kind) in REVISIONS {
        round_trip(tag, kind, false, false);
    }
}

#[test]
fn mixed_control_content_preserves_order_and_revision() {
    round_trip("ins", "insertion", true, true);
}

#[test]
fn tracked_control_children_preserve_fields_and_math() {
    let content = format!(
        "{}{}{}",
        run("Control", false),
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>Field</w:t></w:r></w:fldSimple>"#,
        r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>Equation</m:t></m:r></m:oMath>"#
    );
    let original = package(&tracked("ins", &control(&content)));
    let model = parse(&original);
    let reopened = parse(&repack(&original, model.clone()));
    for parsed in [&model, &reopened] {
        let children = &parsed[0]["content"][0]["content"];
        assert_eq!(children[0]["type"], "inlineSdt");
        let content = &children[0]["content"];
        assert_eq!(content[0]["content"][0]["text"], "Control");
        assert_eq!(content[1]["type"], "simpleField");
        assert_eq!(content[1]["content"][0]["content"][0]["text"], "Field");
        assert_eq!(content[2]["type"], "mathEquation");
        assert_eq!(content[2]["plainText"], "Equation");
    }
}

#[test]
fn deleted_links_and_simple_fields_write_deleted_text() {
    docx_parse::xml::read_fields_in_changes(true);
    let content = format!(
        "{}{}{}",
        run("Deleted", true),
        r#"<w:hyperlink w:anchor="target"><w:r><w:t>Linked</w:t></w:r></w:hyperlink>"#,
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>Field</w:t></w:r></w:fldSimple>"#,
    );
    let original = package(&tracked("del", &content));
    let model = parse(&original);
    let children = model[0]["content"][0]["content"].as_array().unwrap();
    assert_eq!(children.len(), 3);
    assert_eq!(children[0]["type"], "run");
    assert_eq!(children[1]["type"], "hyperlink");
    assert_eq!(children[2]["type"], "simpleField");
    let saved = repack(&original, model);
    let xml = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap()
        .1;
    let xml = String::from_utf8(xml).unwrap();
    assert!(xml.contains("<w:delText>Deleted</w:delText>"));
    assert!(xml.contains(
        r#"<w:hyperlink w:anchor="target"><w:r><w:delText>Linked</w:delText></w:r></w:hyperlink>"#
    ));
    assert!(xml.contains(
        r#"<w:fldSimple w:instr="PAGE"><w:r><w:delText>Field</w:delText></w:r></w:fldSimple>"#
    ));
}

fn repacked_document(original: &[u8]) -> (serde_json::Value, String) {
    let model = parse(original);
    let saved = repack(original, model.clone());
    let xml = ooxml_opc::unzip_parts(&saved)
        .unwrap()
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap()
        .1;
    (model, String::from_utf8(xml).unwrap())
}

#[test]
fn a_deletion_nested_in_a_deleted_link_keeps_its_source_tags() {
    let nested = r#"<w:del w:id="8" w:author="B" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>Nested</w:delText></w:r></w:del>"#;
    let link = format!(
        r#"<w:hyperlink w:anchor="target">{}{nested}</w:hyperlink>"#,
        run("Linked", true)
    );
    let (model, xml) = repacked_document(&package(&tracked("del", &link)));
    let children = &model[0]["content"][0]["content"][0]["children"];
    assert_eq!(children[0]["content"][0]["text"], "Linked");
    assert!(xml.contains("<w:t>Linked</w:t>"), "{xml}");
    assert!(xml.contains("<w:delText>Nested</w:delText>"), "{xml}");
}

#[test]
fn a_link_nested_in_a_deleted_link_keeps_its_source_tags() {
    let link = format!(
        r#"<w:hyperlink w:anchor="outer"><w:hyperlink w:anchor="inner">{}</w:hyperlink></w:hyperlink>"#,
        run("Inner", true)
    );
    let (_, xml) = repacked_document(&package(&tracked("del", &link)));
    assert!(xml.contains("<w:delText>Inner</w:delText>"), "{xml}");
}

#[test]
fn linked_text_beside_a_raw_field_survives_a_save() {
    let nested = r#"<w:ins w:id="8" w:author="B" w:date="2026-01-01T00:00:00Z"><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:ins>"#;
    let link = format!(
        r#"<w:hyperlink w:anchor="target">{}{nested}</w:hyperlink>"#,
        run("Linked", false)
    );
    let original = package(&tracked("del", &link));
    let reopened = parse(&repack(&original, parse(&original))).to_string();
    assert!(reopened.contains("Linked"), "{reopened}");
}

#[test]
fn a_moved_away_link_keeps_plain_text_tags() {
    for deleted in [false, true] {
        let link = format!(
            r#"<w:hyperlink w:anchor="target">{}</w:hyperlink>"#,
            run("Linked", deleted)
        );
        let (_, xml) = repacked_document(&package(&tracked("moveFrom", &link)));
        assert!(xml.contains("<w:t>Linked</w:t>"), "{xml}");
    }
}

#[test]
fn moved_away_text_keeps_plain_tags_beside_a_deletion() {
    for deleted in [false, true] {
        let content = [
            tracked("moveFrom", &run("Moved", deleted)),
            tracked("del", &run("Gone", true)),
        ];
        let (_, xml) = repacked_document(&package(&content.concat()));
        assert!(xml.contains("<w:t>Moved</w:t>"), "{xml}");
        assert!(xml.contains("<w:delText>Gone</w:delText>"), "{xml}");
        assert_eq!(xml.matches("<w:delText").count(), 1, "{xml}");
    }
}

#[test]
fn a_moved_away_field_in_a_control_keeps_its_instruction_tag() {
    for (tag, instruction, text) in [
        ("moveFrom", "instrText", "t"),
        ("del", "delInstrText", "delText"),
    ] {
        let field = format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:{instruction}>PAGE</w:{instruction}></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:{text}>1</w:{text}></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
        );
        let (_, xml) = repacked_document(&package(&control(&tracked(tag, &field))));
        assert!(
            xml.contains(&format!("PAGE</w:{instruction}>")),
            "{tag}: {xml}"
        );
        assert!(xml.contains(&format!("1</w:{text}>")), "{tag}: {xml}");
    }
}

#[test]
fn a_deleted_link_holding_a_field_keeps_its_text_and_its_deleted_tags() {
    docx_parse::xml::read_fields_in_changes(true);
    let complex = format!(
        r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> SEQ Figure </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{}<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
        run("41", true)
    );
    let control = format!(
        "<w:sdt><w:sdtContent>{}</w:sdtContent></w:sdt>",
        run("41", true)
    );
    let marked = format!(
        r#"<w:bookmarkStart w:id="3" w:name="Mark"/>{complex}<w:bookmarkEnd w:id="3"/><w:r><w:commentReference w:id="5"/></w:r>"#
    );
    for held in [complex, control, marked] {
        let link = format!(
            r#"<w:hyperlink w:anchor="target">{}{held}</w:hyperlink>"#,
            run("Linked", true)
        );
        let (_, xml) = repacked_document(&package(&tracked("del", &link)));
        assert!(xml.contains("Linked</w:delText>"), "{xml}");
        assert!(xml.contains("41</w:delText>"), "{xml}");
        assert!(!xml.contains("</w:t>"), "{xml}");
        assert!(!xml.contains("</w:instrText>"), "{xml}");
        assert_eq!(xml.contains("SEQ"), held.contains("SEQ"), "{xml}");
    }
}

/// Whoever opens the file with others, or with an earlier version, reads no deleted text in it.
#[test]
fn a_deleted_link_holding_a_simple_field_writes_its_text_as_before() {
    let field = format!(
        r#"<w:fldSimple w:instr=" REF a ">{}</w:fldSimple>"#,
        run("Chapter", true)
    );
    let control = |content: &str| format!("<w:sdt><w:sdtContent>{content}</w:sdtContent></w:sdt>");
    for held in [field.clone(), control(&field), control(&control(&field))] {
        let link = format!(
            r#"<w:hyperlink w:anchor="target">{}{held}</w:hyperlink>"#,
            run("Linked", true)
        );
        docx_parse::xml::read_fields_in_changes(true);
        let (_, xml) = repacked_document(&package(&tracked("del", &link)));
        docx_parse::xml::read_fields_in_changes(false);
        assert!(xml.contains("Linked</w:t>"), "{xml}");
        assert!(xml.contains("Chapter</w:t>"), "{xml}");
        let saved = xml.split_once("<w:p>").unwrap().1;
        let shared = parse(&package(saved.split_once("</w:p>").unwrap().0)).to_string();
        assert!(shared.contains("Linked"), "{shared}");
        assert!(shared.contains("Chapter"), "{shared}");
    }
}

fn without_source_drawings(value: &mut Value) {
    match value {
        Value::Object(fields) => {
            fields.remove("drawingXml");
            fields.values_mut().for_each(without_source_drawings);
        }
        Value::Array(items) => items.iter_mut().for_each(without_source_drawings),
        _ => {}
    }
}

#[test]
fn a_text_box_in_a_deleted_link_keeps_its_live_text() {
    let shape = r#"<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="381000" cy="190500"/><wp:docPr id="7" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="381000" cy="190500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Boxed</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>"#;
    let link = format!(r#"<w:hyperlink w:anchor="target">{shape}</w:hyperlink>"#);
    let original = package(&tracked("del", &link));
    let mut model = parse(&original);
    assert!(model.to_string().contains("Boxed"), "{model}");
    without_source_drawings(&mut model);
    let saved = repack(&original, model);
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, xml) = parts
        .into_iter()
        .find(|(path, _)| path == "word/document.xml")
        .unwrap();
    let xml = String::from_utf8(xml).unwrap();
    assert!(!xml.contains("<w:delText>Boxed"), "{xml}");
    assert!(xml.contains("Boxed"), "{xml}");
}

#[test]
fn a_field_in_a_revision_round_trips() {
    docx_parse::xml::read_fields_in_changes(true);
    for (tag, kind) in REVISIONS {
        let deleted = tag == "del";
        let code = if deleted { "delInstrText" } else { "instrText" };
        let char = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
        let result = run("7", deleted);
        let simple = format!(r#"<w:fldSimple w:instr="PAGE">{result}</w:fldSimple>"#);
        let complex = format!(
            "{}<w:r><w:{code}>PAGE</w:{code}></w:r>{}{result}{}",
            char("begin"),
            char("separate"),
            char("end")
        );
        for (field, name) in [(simple, "simpleField"), (complex, "complexField")] {
            let original = package(&tracked(tag, &field));
            let model = parse(&original);
            assert_eq!(model[0]["content"][0]["type"], kind);
            assert_eq!(model[0]["content"][0]["content"][0]["type"], name);
            assert_eq!(model[0]["content"][0]["content"][0]["instruction"], "PAGE");
            let saved = ooxml_opc::unzip_parts(&repack(&original, model)).unwrap();
            let (_, xml) = saved
                .iter()
                .find(|(path, _)| path == "word/document.xml")
                .unwrap();
            let xml = std::str::from_utf8(xml).unwrap();
            assert!(xml.contains(&format!("{field}</w:{tag}>")), "{xml}");
        }
    }
}

#[test]
fn a_field_that_ends_outside_its_revision_keeps_only_its_text() {
    docx_parse::xml::read_fields_in_changes(true);
    let open = r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>"#;
    let close = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let model = parse(&package(&format!(
        "{}{}",
        tracked("ins", open),
        tracked("ins", &format!("{}{close}", run("7", false)))
    )));
    assert_eq!(model[0]["content"][0]["content"], json!([]));
    assert_eq!(model[0]["content"][1]["content"][0]["type"], "run");
}

#[test]
fn a_field_in_a_revision_is_kept_when_it_ends_there_and_else_only_its_text() {
    docx_parse::xml::read_fields_in_changes(true);
    let end = r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#;
    let open = |code: &str, result: &str| {
        format!(
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>{code}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{}"#,
            run(result, false)
        )
    };
    let written = |content: &[String]| {
        let content: String = content.iter().map(|part| tracked("ins", part)).collect();
        let model = parse(&package(&content));
        let revisions = model[0]["content"].as_array().unwrap();
        revisions
            .iter()
            .map(|revision| {
                let children = revision["content"].as_array().unwrap().iter();
                children
                    .filter_map(|child| match child["type"].as_str() {
                        Some("complexField") => child["instruction"].as_str(),
                        _ => child["content"][0]["text"].as_str(),
                    })
                    .map(str::to_owned)
                    .collect::<Vec<_>>()
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(
        written(&[
            open("PAGE", "1"),
            format!("{end}{}", open("DATE", "2")),
            end.to_owned(),
        ]),
        [vec!["1"], vec!["2"], vec![]]
    );
    assert_eq!(
        written(&[
            format!("{}{end}{}", open("PAGE", "1"), open("DATE", "2")),
            end.to_owned(),
        ]),
        [vec!["PAGE", "2"], vec![]]
    );
    assert_eq!(
        written(&[
            open("PAGE", "1"),
            format!("{end}{}{end}", open("DATE", "2"))
        ]),
        [vec!["1"], vec!["DATE"]]
    );
}

#[test]
fn a_deleted_link_holding_a_field_is_read_as_before() {
    let link = format!(
        r#"<w:hyperlink w:anchor="target">{}<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:delInstrText> SEQ Figure </w:delInstrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>{}<w:r><w:fldChar w:fldCharType="end"/></w:r></w:hyperlink>"#,
        run("Linked", true),
        run("1", true)
    );
    let model = parse(&package(&tracked("del", &link))).to_string();
    assert!(!model.contains("SEQ"), "{model}");
    assert!(!model.contains("Linked"), "{model}");
}

#[test]
fn a_field_in_a_revision_is_left_out_unless_the_document_is_opened_alone() {
    for (tag, _) in REVISIONS {
        let field = format!(
            r#"<w:fldSimple w:instr="PAGE">{}</w:fldSimple>"#,
            run("7", tag == "del")
        );
        let original = package(&tracked(tag, &field));
        let read = |enabled| docx_parse::xml::with_fields_in_changes(enabled, || parse(&original));
        assert!(!read(false).to_string().contains("PAGE"));
        assert!(read(true).to_string().contains("PAGE"));
        assert!(!parse(&original).to_string().contains("PAGE"));
    }
}

#[test]
fn a_change_inside_a_link_is_read_as_a_change_around_its_part_of_the_link() {
    let link = |content: &str| format!(r#"<w:hyperlink w:anchor="top">{content}</w:hyperlink>"#);
    for (tag, kind) in REVISIONS {
        let inner = tracked(tag, &run("two", tag == "del"));
        let original = package(&link(&format!(
            "{}{inner}{}",
            run("one", false),
            run("three", false)
        )));
        let read = |enabled| docx_parse::xml::with_fields_in_changes(enabled, || parse(&original));
        let model = read(true);
        let parts = model[0]["content"].as_array().unwrap();
        let types: Vec<_> = parts
            .iter()
            .map(|part| part["type"].as_str().unwrap())
            .collect();
        assert_eq!(types, ["hyperlink", kind, "hyperlink"], "{tag}");
        assert_eq!(parts[1]["content"][0]["type"], "hyperlink");
        assert_eq!(parts[1]["content"][0]["anchor"], "top");
        assert!(parts[1].to_string().contains("two"), "{tag}");
        assert_eq!(read(false)[0]["content"].as_array().unwrap().len(), 1);
    }
    let char = |kind: &str| format!(r#"<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>"#);
    let across = link(&format!(
        "{}{}",
        char("begin"),
        tracked("ins", &format!("{}{}", char("separate"), char("end")))
    ));
    docx_parse::xml::with_fields_in_changes(true, || {
        let model = parse(&package(&across));
        assert_eq!(model[0]["content"].as_array().unwrap().len(), 1);
    });
}
