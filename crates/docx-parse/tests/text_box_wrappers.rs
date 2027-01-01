use docx_parse::serializer::{S13SaveRequest, write_docx_s13};
use docx_parse::{S9ParseOptions, parse_docx_s9_wire};
use serde_json::{Value, json};

const NS: &str = concat!(
    r#"xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
    r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
    r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" "#,
    r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
    r#"xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" "#,
    r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
    r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" "#,
    r#"xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" "#,
    r#"xmlns:v="urn:schemas-microsoft-com:vml" mc:Ignorable="w14 wp14""#
);
const FALLBACK: &str = concat!(
    r#"<w:pict><v:shape id="Text Box 2" style="position:absolute;width:3in;height:36pt"><v:textbox>"#,
    "<w:txbxContent><w:p><w:r><w:t>Box title</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>"
);
const PICTURE: &str = concat!(
    r#"<w:pict><v:shape style="width:3in;height:36pt">"#,
    r#"<v:imagedata r:id="img" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/>"#,
    "</v:shape></w:pict>"
);

fn drawing(id: u32) -> String {
    format!(
        concat!(
            r#"<w:drawing><wp:anchor distT="45720" distB="45720" distL="114300" distR="114300" simplePos="0" "#,
            r#"relativeHeight="251659264" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" wp14:anchorId="3F2A1B4C">"#,
            r#"<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>"#,
            r#"<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>"#,
            r#"<wp:extent cx="2743200" cy="457200"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>"#,
            r#"<wp:docPr id="{id}" name="Text Box {id}"/><wp:cNvGraphicFramePr/><a:graphic>"#,
            r#"<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>"#,
            r#"<wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2743200" cy="457200"/></a:xfrm>"#,
            r#"<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:style/><wps:txbx><w:txbxContent>"#,
            r#"<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r w:rsidR="00AA11BB"><w:rPr><w:b/></w:rPr><w:t>Box title</w:t></w:r></w:p>"#,
            r#"</w:txbxContent></wps:txbx><wps:bodyPr rot="0" vert="horz" wrap="square" lIns="91440" tIns="45720" "#,
            r#"rIns="91440" bIns="45720" anchor="t" anchorCtr="0"><a:noAutofit/></wps:bodyPr></wps:wsp>"#,
            "</a:graphicData></a:graphic></wp:anchor></w:drawing>"
        ),
        id = id
    )
}

fn wrapper(id: u32, fallback: &str) -> String {
    format!(
        r#"<mc:AlternateContent><mc:Choice Requires="wps">{}</mc:Choice><mc:Fallback>{fallback}</mc:Fallback></mc:AlternateContent>"#,
        drawing(id)
    )
}

fn host(content: &str) -> String {
    format!(
        r#"<w:p><w:r><w:t>Host</w:t></w:r><w:r><w:rPr><w:noProof/></w:rPr>{content}</w:r></w:p>"#
    )
}

fn fixture(namespaces: &str, body: &str) -> Vec<u8> {
    let parts = vec![
        ("[Content_Types].xml".to_owned(), r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#.to_owned().into_bytes()),
        ("_rels/.rels".to_owned(), r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="doc" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#.to_owned().into_bytes()),
        ("word/document.xml".to_owned(), format!("<w:document {namespaces}><w:body>{body}<w:p><w:r><w:t>After</w:t></w:r></w:p><w:sectPr/></w:body></w:document>").into_bytes()),
    ];
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// The body the writer builds from the model after `change`, not patched into the source.
fn rewritten(namespaces: &str, body: &str, change: impl Fn(&mut Value)) -> String {
    let source = fixture(namespaces, body);
    let parsed = parse_docx_s9_wire(&source, S9ParseOptions::default()).unwrap();
    let mut package: Value = serde_json::to_value(parsed.document.package).unwrap();
    let document = package["document"].as_object_mut().unwrap();
    document.remove("sections");
    let content = document["content"].as_array_mut().unwrap();
    content.push(json!({"type":"paragraph","content":[{"type":"run","content":[{"type":"text","text":"Added"}]}]}));
    change(&mut package["document"]["content"]);
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": {"seed": "0".repeat(64), "now": "2000-01-01T00:00:00.000Z"},
        "document": package["document"],
        "options": {"updateModifiedDate": false}
    }))
    .unwrap();
    let xml = ooxml_opc::unzip_parts(&write_docx_s13(request, &source).unwrap())
        .unwrap()
        .into_iter()
        .find(|(name, _)| name == "word/document.xml")
        .unwrap()
        .1;
    let xml = String::from_utf8(xml).unwrap();
    assert!(xml.contains(">Added<") && xml.contains(">After<"), "{xml}");
    xml
}

fn find_mut<'a>(value: &'a mut Value, matches: &dyn Fn(&Value) -> bool) -> Option<&'a mut Value> {
    if matches(value) {
        return Some(value);
    }
    match value {
        Value::Object(map) => map.values_mut().find_map(|child| find_mut(child, matches)),
        Value::Array(items) => items.iter_mut().find_map(|child| find_mut(child, matches)),
        _ => None,
    }
}

fn assert_from_model(xml: &str, boxes: usize) {
    assert!(!xml.contains("AlternateContent"), "{xml}");
    assert!(!xml.contains("Fallback"), "{xml}");
    assert_eq!(xml.matches("<wps:wsp>").count(), boxes, "{xml}");
}

#[test]
fn an_untouched_text_box_keeps_its_wrapper_byte_for_byte() {
    let first = wrapper(2, FALLBACK);
    let second = wrapper(3, "");
    let bare = drawing(4);
    let xml = rewritten(
        NS,
        &[host(&first), host(&second), host(&bare)].concat(),
        |_| {},
    );
    assert!(xml.contains(&first), "{xml}");
    assert!(xml.contains(&second), "{xml}");
    assert_eq!(xml.matches("<mc:AlternateContent>").count(), 2, "{xml}");
    assert_eq!(xml.matches("<wps:wsp>").count(), 3, "{xml}");
}

#[test]
fn an_edited_text_box_leaves_no_old_text_behind() {
    let kept = wrapper(3, FALLBACK);
    let body = [host(&wrapper(2, FALLBACK)), host(&kept)].concat();
    let text = rewritten(NS, &body, |content| {
        *find_mut(content, &|value| value["text"] == "Box title").unwrap() =
            json!({"type":"text","text":"New title"});
    });
    assert_eq!(text.matches(">New title<").count(), 1, "{text}");
    assert_eq!(text.matches(">Box title<").count(), 2, "{text}");
    assert!(text.contains(&kept), "{text}");
    let bold = rewritten(NS, &body, |content| {
        let run = find_mut(content, &|value| {
            value["type"] == "run" && value["content"][0]["text"] == "Box title"
        })
        .unwrap();
        run["formatting"] = json!({"italic": true});
    });
    assert_eq!(bold.matches("<mc:Fallback>").count(), 1, "{bold}");
    let frame = rewritten(NS, &body, |content| {
        let shape = find_mut(content, &|value| value["shapeType"].is_string()).unwrap();
        shape["size"]["width"] = json!(3657600.0);
    });
    assert!(frame.contains(r#"cx="3657600""#), "{frame}");
    assert_eq!(frame.matches("<mc:Fallback>").count(), 1, "{frame}");
    let fill = rewritten(NS, &body, |content| {
        let shape = find_mut(content, &|value| value["shapeType"].is_string()).unwrap();
        shape["fill"] = json!({"type":"solid","color":{"rgb":"FF0000"}});
    });
    assert!(fill.contains("FF0000"), "{fill}");
    assert_eq!(fill.matches("<mc:Fallback>").count(), 1, "{fill}");
}

#[test]
fn a_change_around_a_text_box_keeps_its_wrapper() {
    let kept = wrapper(2, FALLBACK);
    let xml = rewritten(NS, &host(&kept), |content| {
        let host = &mut content[0];
        host["formatting"] = json!({"alignment": "center"});
        *find_mut(host, &|value| value["text"] == "Host").unwrap() =
            json!({"type":"text","text":"Caption"});
    });
    assert!(
        xml.contains(">Caption<") && !xml.contains(">Host<"),
        "{xml}"
    );
    assert!(xml.contains(r#"<w:jc w:val="center"/>"#), "{xml}");
    assert!(xml.contains(&kept), "{xml}");
}

#[test]
fn copies_of_a_text_box_keep_the_wrapper_while_they_say_the_same() {
    let kept = wrapper(2, FALLBACK);
    for edited in [false, true] {
        let xml = rewritten(NS, &host(&kept), |content| {
            let mut copy = content[0].clone();
            if edited {
                *find_mut(&mut copy, &|value| value["text"] == "Box title").unwrap() =
                    json!({"type":"text","text":"New title"});
            }
            content.as_array_mut().unwrap().insert(1, copy);
        });
        assert_eq!(xml.matches("<wps:wsp>").count(), 2, "{xml}");
        let copy = kept.replace(r#"<wp:docPr id="2""#, r#"<wp:docPr id="3""#);
        assert_eq!(xml.matches(&kept).count(), 1, "{xml}");
        assert_eq!(xml.matches(&copy).count(), usize::from(!edited), "{xml}");
        assert_eq!(
            xml.matches(">New title<").count(),
            usize::from(edited),
            "{xml}"
        );
    }
}

#[test]
fn a_removed_text_box_takes_its_wrapper_along() {
    let body = [host(&wrapper(2, FALLBACK)), host(&wrapper(3, FALLBACK))].concat();
    let xml = rewritten(NS, &body, |content| {
        content.as_array_mut().unwrap().remove(0);
    });
    assert!(xml.contains(&wrapper(3, FALLBACK)), "{xml}");
    assert_eq!(xml.matches("<mc:AlternateContent>").count(), 1, "{xml}");
}

#[test]
fn wrappers_the_model_holds_more_of_are_written_from_the_model() {
    let choice = |inner: &str| {
        format!(
            r#"<mc:AlternateContent>{inner}<mc:Fallback>{FALLBACK}</mc:Fallback></mc:AlternateContent>"#
        )
    };
    let pictured = rewritten(NS, &host(&wrapper(2, PICTURE)), |_| {});
    assert!(!pictured.contains("AlternateContent"), "{pictured}");
    assert_eq!(pictured.matches("<wps:wsp>").count(), 1, "{pictured}");
    let two = choice(&format!(
        r#"<mc:Choice Requires="wps">{}{}</mc:Choice>"#,
        drawing(2),
        drawing(3)
    ));
    assert_from_model(&rewritten(NS, &host(&two), |_| {}), 2);
    let alternatives = choice(&format!(
        r#"<mc:Choice Requires="wps">{}</mc:Choice><mc:Choice Requires="wp14">{}</mc:Choice>"#,
        drawing(2),
        drawing(2)
    ));
    assert_from_model(&rewritten(NS, &host(&alternatives), |_| {}), 1);
}

#[test]
fn text_boxes_sharing_an_id_are_written_from_the_model() {
    let body = [host(&wrapper(2, FALLBACK)), host(&wrapper(2, FALLBACK))].concat();
    assert_from_model(&rewritten(NS, &body, |_| {}), 2);
}

#[test]
fn a_kept_wrapper_carries_the_prefixes_of_its_ancestors() {
    let wps = r#"xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape""#;
    let extra = r#"xmlns:extra="urn:example:extra""#;
    let namespaces = NS.replace(&format!("{wps} "), "");
    let kept = wrapper(2, FALLBACK).replace(r#"Requires="wps""#, r#"Requires="wps extra""#);
    let body = host(&kept).replacen("<w:p>", &format!("<w:p {wps} {extra}>"), 1);
    let xml = rewritten(&namespaces, &body, |_| {});
    let run = format!("<w:r {extra} {wps}><w:rPr><w:noProof/></w:rPr>{kept}</w:r>");
    assert!(xml.contains(&run), "{xml}");
    // Beside text in the same run only the box is put back.
    let body = body.replacen(&kept, &format!("<w:t>By</w:t>{kept}"), 1);
    let xml = rewritten(&namespaces, &body, |_| {});
    let expected = kept.replacen(
        "<mc:AlternateContent>",
        &format!("<mc:AlternateContent {extra} {wps}>"),
        1,
    );
    assert!(xml.contains(&expected), "{xml}");

    let own = kept.replacen(
        "<mc:AlternateContent>",
        &format!("<mc:AlternateContent {wps} {extra}>"),
        1,
    );
    let body = host(&own).replacen("<w:p>", &format!("<w:p {wps} {extra}>"), 1);
    let xml = rewritten(&namespaces, &body, |_| {});
    assert!(xml.contains(&own), "{xml}");
}

#[test]
fn a_standard_prefix_with_another_meaning_keeps_the_box_from_the_model() {
    let namespaces = NS.replace("urn:schemas-microsoft-com:vml", "urn:example:other");
    let xml = rewritten(&namespaces, &host(&wrapper(2, FALLBACK)), |_| {});
    assert_from_model(&xml, 1);
}

#[test]
fn a_copied_text_box_keeps_both_copies_under_a_number_of_its_own() {
    let body = host(&wrapper(7, FALLBACK));
    let copied = |content: &mut Value| {
        let blocks = content.as_array_mut().unwrap();
        let mut copy = blocks[0].clone();
        copy["paraId"] = Value::Null;
        blocks.insert(1, copy);
    };
    let once = rewritten(NS, &body, copied);
    let numbers = |xml: &str| -> Vec<String> {
        let ids = xml.split(r#"<wp:docPr id=""#).skip(1);
        ids.map(|rest| rest.split('"').next().unwrap().to_owned())
            .collect()
    };
    assert_eq!(numbers(&once), ["7", "8"], "{once}");
    assert_eq!(once.matches("<mc:Fallback>").count(), 2, "{once}");
    // Each is put back from its source by its number, so the next save keeps them too.
    let start = once.find("<w:body>").unwrap() + "<w:body>".len();
    let again = rewritten(NS, &once[start..once.find("<w:sectPr").unwrap()], |_| {});
    assert_eq!(numbers(&again), ["7", "8"], "{again}");
    assert_eq!(again.matches("<mc:Fallback>").count(), 2, "{again}");
}

#[test]
fn the_run_of_a_text_box_keeps_what_the_model_does_not_hold() {
    let kept = wrapper(2, FALLBACK);
    let source = r#"<w:r w:rsidR="00AA11BB"><w:rPr><w:noProof/><w:sz w:val="20"/></w:rPr>"#;
    let body = host(&kept).replacen("<w:r><w:rPr><w:noProof/></w:rPr>", source, 1);
    assert!(body.contains(source));
    let xml = rewritten(NS, &body, |_| {});
    assert!(xml.contains(&format!("{source}{kept}</w:r>")), "{xml}");
    let xml = rewritten(NS, &body, |content| {
        let run = find_mut(content, &|value| {
            value["type"] == "run" && value["content"][0]["type"] == "shape"
        });
        run.unwrap()["formatting"]["bold"] = json!(true);
    });
    assert!(xml.contains("<w:noProof/>"), "{xml}");
    assert!(xml.contains("<w:sz w:val=\"20\"/>"), "{xml}");
    let run = &xml[..xml.find("<mc:AlternateContent>").unwrap()];
    assert!(
        run[run.rfind("<w:r ").unwrap()..].contains("<w:b/>"),
        "{xml}"
    );
}

#[test]
fn formatting_cleared_around_a_text_box_does_not_come_back() {
    let kept = wrapper(2, FALLBACK);
    let source = r#"<w:r><w:rPr><w:b/><w:noProof/></w:rPr>"#;
    let body = host(&kept).replacen("<w:r><w:rPr><w:noProof/></w:rPr>", source, 1);
    assert!(body.contains(source));
    for cleared in [Value::Null, json!({})] {
        let xml = rewritten(NS, &body, |content| {
            let run = find_mut(content, &|value| {
                value["type"] == "run" && value["content"][0]["type"] == "shape"
            });
            run.unwrap()["formatting"] = cleared.clone();
        });
        let run = format!("<w:r><w:rPr><w:noProof/></w:rPr>{kept}</w:r>");
        assert!(xml.contains(&run), "{xml}");
    }
}

#[test]
fn a_tracked_format_around_a_text_box_is_written_as_it_was_decided() {
    let kept = wrapper(2, FALLBACK);
    let source = r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="7" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange></w:rPr>"#;
    let body = host(&kept).replacen("<w:r><w:rPr><w:noProof/></w:rPr>", source, 1);
    assert!(body.contains(source));
    for (bold, open) in [(true, true), (true, false), (false, false)] {
        let xml = rewritten(NS, &body, |content| {
            let run = find_mut(content, &|value| {
                value["type"] == "run" && value["content"][0]["type"] == "shape"
            })
            .unwrap();
            if !open {
                run.as_object_mut().unwrap().remove("propertyChanges");
            }
            if !bold {
                run["formatting"] = Value::Null;
            }
        });
        assert!(xml.contains(&kept), "{xml}");
        let run = &xml[..xml.find("<mc:AlternateContent>").unwrap()];
        let run = &run[run.rfind("<w:r>").unwrap()..];
        assert_eq!(run.contains("<w:b/>"), bold, "{run}");
        assert_eq!(run.contains("w:rPrChange"), open, "{run}");
    }
}

fn say_changed(value: &mut Value) {
    match value {
        Value::String(text) if text == "Inner" => *text = "Changed".to_owned(),
        Value::Object(map) => map.values_mut().for_each(say_changed),
        Value::Array(items) => items.iter_mut().for_each(say_changed),
        _ => {}
    }
}

#[test]
fn an_edit_of_the_shapes_inside_a_text_box_is_written() {
    let word = "http://schemas.microsoft.com/office/word/2010";
    let shape = r#"<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400000" cy="200000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Inner</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"#;
    let group = r#"<wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400000" cy="200000"/><a:chOff x="0" y="0"/><a:chExt cx="400000" cy="200000"/></a:xfrm></wpg:grpSpPr>"#;
    for (kind, tag, frame) in [
        ("wordprocessingGroup", "wpg:wgp", group),
        ("wordprocessingCanvas", "wpc:wpc", ""),
    ] {
        let prefix = &tag[..3];
        let shapes = format!(
            r#"<w:p><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="400000" cy="200000"/><wp:docPr id="42" name="Shapes"/><a:graphic><a:graphicData uri="{word}/{kind}"><{tag} xmlns:{prefix}="{word}/{kind}">{frame}{shape}</{tag}></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:txbxContent>"#
        );
        let kept = wrapper(41, FALLBACK);
        let body = host(&kept.replacen("</w:txbxContent>", &shapes, 1));
        let same = rewritten(NS, &body, |_| {});
        assert_eq!(same.matches(">Inner<").count(), 1, "{same}");
        let xml = rewritten(NS, &body, say_changed);
        assert_eq!(xml.matches(">Changed<").count(), 1, "{xml}");
        assert!(!xml.contains(">Inner<"), "{xml}");
    }
}
