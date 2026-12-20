use super::*;
use crate::paragraph_patch::{Attrs, LegacyParagraphV1, UnitV1, result_sha256, unit_sha256};
use serde_json::Value;

fn save_patch(source_paragraph: &str, seed_text: &str) -> Result<String, ParseError> {
    save_patch_with_warnings(source_paragraph, seed_text).map(|(output, _)| output)
}

fn save_patch_with_warnings(
    source_paragraph: &str,
    seed_text: &str,
) -> Result<(String, Vec<String>), ParseError> {
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    let keep = "<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>";
    let source = format!("{root}{source_paragraph}\n{keep}</w:body></w:document>");
    let units = |value: &str| {
        vec![UnitV1::Text {
            text: value.to_owned(),
            attrs: Attrs::new(),
        }]
    };
    let seed = units(seed_text);
    let mut edited = text_paragraph("new", None);
    edited["sourceOrdinal"] = json!(0);
    let mut kept = text_paragraph("keep", None);
    kept["sourceOrdinal"] = json!(1);
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [edited, text_paragraph("inserted", None), kept]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0, 1], "changed": [0], "inserted": [{"after": 0}],
            "paragraphPatches": [{
                "ordinal": 0, "sessionKey": "source:0",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 0, "to": 3, "insert": [{"text": "new", "attrs": {}, "inherit": {}}], "donor": {"kind": "at", "at": 0}}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units("new"), &Attrs::new())
            }]
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source))?;
    let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
    Ok((output, warnings))
}

#[test]
fn paragraph_patch_s13_keeps_source_and_allows_insertions() {
    let source = "<w:p w:rsidR='87654321'><w:r><w:rPr><w:noProof/></w:rPr><w:t>old</w:t></w:r></w:p>";
    let output = save_patch(source, "old").unwrap();
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    assert_eq!(output, format!(
        "{root}{}<w:p><w:r><w:t>inserted</w:t></w:r></w:p>\n<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p></w:body></w:document>",
        source.replace("old", "new")
    ));
}

#[test]
fn paragraph_patch_s13_preserves_body_run_start_attributes() {
    let source = concat!(
        "<w:p w:rsidR='87654321'><w:r  w:rsidR='00112233'",
        " w:rsidRPr=\"00575701\" w:rsidDel = '00947A26'",
        " xmlns:x='urn:run-metadata' x:id='foreign' x:keep='A&#x26;B' w:unknown='opaque'>",
        "<w:rPr><w:noProof/></w:rPr><w:t>old</w:t></w:r></w:p>"
    );
    let (output, warnings) = save_patch_with_warnings(source, "old").unwrap();
    let expected = format!(
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\
         <w:body>{}<w:p><w:r><w:t>inserted</w:t></w:r></w:p>\n\
         <w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p></w:body></w:document>",
        source.replace("old", "new")
    );
    assert_eq!(output.as_bytes(), expected.as_bytes());
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn paragraph_patch_s13_preserves_footnote_run_start_attributes() {
    let source = concat!(
        "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n",
        "<w:footnotes xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
        "<w:footnote w:type='separator' w:id='-1'>",
        "<w:p><w:r><w:separator/></w:r></w:p></w:footnote>\n",
        "<w:footnote w:type='continuationSeparator' w:id='0'>",
        "<w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>\n",
        "<w:footnote w:id='3'><w:p>",
        "<w:r w:rsidRPr=\"00575701\"><w:rPr><w:rStyle w:val=\"FootnoteReference\"/>",
        "</w:rPr><w:footnoteRef/></w:r>",
        "<w:r w:rsidRPr=\"00947A26\"><w:t xml:space=\"preserve\"> Some note text</w:t></w:r>",
        "</w:p></w:footnote></w:footnotes>"
    );
    let body = concat!(
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
        "<w:body><w:p><w:r><w:t>Body</w:t></w:r>",
        "<w:r><w:footnoteReference w:id=\"3\"/></w:r></w:p></w:body></w:document>"
    );
    let separators: Vec<_> = [(0, -1, "separator"), (1, 0, "continuationSeparator")]
        .into_iter()
        .map(|(ordinal, id, kind)| {
            json!({
                "type": "footnote", "id": id, "noteType": kind,
                "content": [{"type": "paragraph", "sourceOrdinal": ordinal,
                    "content": [{"type": "run", "content": [{"type": kind}]}]}]
            })
        })
        .collect();
    let units = |value: &str| {
        vec![UnitV1::Text {
            text: value.to_owned(),
            attrs: Attrs::new(),
        }]
    };
    let seed = units(" Some note text");
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [{"type": "paragraph", "content": [
            {"type": "run", "content": [{"type": "text", "text": "Body"}]},
            {"type": "run", "content": [{"type": "footnoteRef", "id": 3}]}
        ]}]},
        "footnoteSeparators": separators,
        "footnotes": [{"type": "footnote", "id": 3, "noteType": "normal", "content": [{
            "type": "paragraph", "sourceOrdinal": 2, "content": [
                {"type": "run", "formatting": {"styleId": "FootnoteReference"},
                    "content": [{"type": "footnoteRefMark"}]},
                {"type": "run", "content": [{"type": "text", "text": " Some edited text",
                    "preserveSpace": true}]}
            ]
        }]}],
        "relationshipEntries": [["rIdNotes", {
            "id": "rIdNotes", "type": relationship_types::FOOTNOTES, "target": "footnotes.xml"
        }]],
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/footnotes.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0, 1, 2], "changed": [2],
            "paragraphPatches": [{
                "ordinal": 2, "sessionKey": "source:2",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 6, "to": 10, "insert": [{
                    "text": "edited", "attrs": {}, "inherit": {}
                }], "donor": {"kind": "at", "at": 6}}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units(" Some edited text"), &Attrs::new())
            }]
        }]}
    }))
    .unwrap();
    let mut original_parts = ooxml_opc::unzip_parts(&base_package(body)).unwrap();
    original_parts.push(("word/footnotes.xml".to_owned(), source.as_bytes().to_vec()));
    let original = ooxml_opc::rezip_parts(&original_parts).unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &original).unwrap();
    let parts = part_map(&saved);
    let output = &parts["word/footnotes.xml"];
    let expected = source.replace(" Some note text", " Some edited text");
    assert_eq!(output.as_slice(), expected.as_bytes());
    let output = std::str::from_utf8(output).unwrap();
    assert!(output.contains("<w:r w:rsidRPr=\"00575701\">"));
    assert!(output.contains("<w:r w:rsidRPr=\"00947A26\">"));
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn paragraph_patch_s13_seed_mismatch_uses_counted_paragraph_replacement() {
    let source = "<w:p><w:r><w:t>old</w:t></w:r></w:p>";
    let (output, warnings) = save_patch_with_warnings(source, "bad").unwrap();
    let (expected, _) = save_patch_with_warnings(source, "old").unwrap();
    assert_eq!(output.as_bytes(), expected.as_bytes());
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1}"]);
}

#[test]
fn paragraph_patch_s13_unsupported_structure_uses_legacy_replacement() {
    let source = "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/><w:t>old</w:t><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>";
    let (output, warnings) = save_patch_with_warnings(source, "old").unwrap();
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    let keep = "<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>";
    assert_eq!(
        output,
        format!(
            "{root}<w:p><w:r><w:t>new</w:t></w:r></w:p><w:p><w:r><w:t>inserted</w:t></w:r></w:p>\n{keep}</w:body></w:document>"
        )
    );
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
}

#[test]
fn paragraph_patch_s13_replaces_control_paragraph_when_insertion_forms_cdata_end() {
    let source = concat!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
        "<w:body><w:p><w:r><w:t>A>B</w:t></w:r>",
        "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>",
        "<w:r><w:t>Violet</w:t></w:r></w:sdtContent></w:sdt></w:p></w:body></w:document>"
    );
    let original = base_package(source);
    let parsed = crate::parse_docx_s9_wire(&original, Default::default()).unwrap();
    let mut edited = serde_json::to_value(&parsed.document.package.document.content[0]).unwrap();
    edited["sourceOrdinal"] = json!(0);
    edited["content"][0]["content"][0]["text"] = json!("A]]>B");
    let units = |text: &str| {
        vec![
            UnitV1::Text {
                text: text.to_owned(),
                attrs: Attrs::new(),
            },
            UnitV1::Atom {
                atom_kind: "sdt".to_owned(),
                payload: Attrs::from([("sdtType".to_owned(), json!("plainText"))]),
                attrs: Attrs::new(),
            },
        ]
    };
    let seed = units("A>B");
    let request = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [edited]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0], "changed": [0],
            "paragraphPatches": [{
                "ordinal": 0, "sessionKey": "source:0",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 1, "to": 1, "donor": {"kind": "at", "at": 0},
                    "insert": [{"text": "]]", "attrs": {}, "inherit": {}}]}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units("A]]>B"), &Attrs::new())
            }]
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &original).unwrap();
    let parts = part_map(&saved);
    let output = &parts["word/document.xml"];
    assert!(crate::xml::reads_as_written(output));
    assert!(std::str::from_utf8(output).unwrap().contains("A]]&gt;B"));
    assert_eq!(warnings, [r#"DOCX_MINIMAL_PATCH replace counts {"sdt":1}"#]);
}

fn inline_patch_replacement(
    source: &str,
    mut edited: Value,
    seed: Vec<UnitV1>,
    insert: &str,
    donor: usize,
    code: PatchErrorCode,
    detail: &str,
) -> String {
    edited["sourceOrdinal"] = json!(0);
    let mut after = seed.clone();
    let UnitV1::Text { text, .. } = &mut after[donor] else {
        unreachable!()
    };
    text.insert_str(1 - donor, insert);
    let mut request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [edited]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {
            "touchedParts": [{"part": "word/document.xml", "touched": [0]}],
            "splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": [0], "changed": [0],
                "paragraphPatches": [{
                    "ordinal": 0, "sessionKey": "source:0",
                    "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed),
                        "inherit": {"paragraph": {}, "runs": [{}, {}], "paragraphMark": {}}},
                    "textEdits": [{"from": 1, "to": 1, "donor": {"kind": "at", "at": donor},
                        "insert": [{"text": insert, "attrs": {}, "inherit": {}}]}],
                    "runEdits": [], "paraDeltas": [], "paraInherit": {},
                    "resultSha256": result_sha256(&after, &Attrs::new())
                }]
            }]
        }
    }))
    .unwrap();
    let actual = saved_document(source, request.clone());
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.paragraph_patches.clear();
    part.legacy_paragraphs.push(LegacyParagraphV1 {
        ordinal: 0,
        code,
        detail: detail.to_owned(),
    });
    assert_eq!(actual, saved_document(source, request));
    assert!(crate::xml::reads_as_written(actual.0.as_bytes()));
    actual.0
}

#[test]
fn paragraph_patch_s13_replaces_cdata_end_after_image() {
    let source = concat!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" "#,
        r#"xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" "#,
        r#"xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" "#,
        r#"xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">"#,
        "<w:body><w:p><w:r><w:drawing><wp:inline>",
        r#"<wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Image"/>"#,
        "<a:graphic><a:graphicData><pic:pic><pic:blipFill>",
        r#"<a:blip r:embed="rIdImage"/></pic:blipFill></pic:pic></a:graphicData></a:graphic>"#,
        "</wp:inline></w:drawing></w:r><w:r><w:t>>B</w:t></w:r>",
        "</w:p></w:body></w:document>"
    );
    let seed = vec![
        UnitV1::Atom {
            atom_kind: "image".to_owned(),
            payload: Attrs::from([
                ("wrapType".to_owned(), json!("inline")),
                ("rId".to_owned(), json!("rIdImage")),
            ]),
            attrs: Attrs::new(),
        },
        UnitV1::Text {
            text: ">B".to_owned(),
            attrs: Attrs::new(),
        },
    ];
    let mut edited = text_paragraph("]]>B", None);
    edited["content"]
        .as_array_mut()
        .unwrap()
        .insert(0, drawing_run("rIdImage"));
    let output = inline_patch_replacement(
        source,
        edited,
        seed,
        "]]",
        1,
        PatchErrorCode::AmbiguousDonor,
        "ambiguous: no unambiguous donor",
    );
    assert!(output.contains("<w:t>]]&gt;B</w:t>"));
}

#[test]
fn paragraph_patch_s13_replaces_stale_control_text() {
    let source = concat!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
        "<w:body><w:p><w:r><w:t>A>B</w:t></w:r>",
        "<w:sdt><w:sdtPr><w:text/></w:sdtPr><w:sdtContent>",
        "<w:r><w:t>Violet</w:t></w:r></w:sdtContent></w:sdt></w:p></w:body></w:document>"
    );
    let parsed = crate::parse_docx_s9_wire(&base_package(source), Default::default()).unwrap();
    let mut edited = serde_json::to_value(&parsed.document.package.document.content[0]).unwrap();
    edited["content"][0]["content"][0]["text"] = json!("AX>B");
    edited["content"][1]["content"][0]["content"][0]["text"] = json!("Plum");
    let seed = vec![
        UnitV1::Text {
            text: "A>B".to_owned(),
            attrs: Attrs::new(),
        },
        UnitV1::Atom {
            atom_kind: "sdt".to_owned(),
            payload: serde_json::from_value(json!({
                "sdtType": "plainText", "showingPlaceholder": false, "multiLine": false,
                "rawPropertiesXml": "<w:sdtPr><w:text/></w:sdtPr>",
                "propertiesJson": edited["content"][1]["properties"].to_string(),
                "content": [{"kind": "text", "text": "Violet", "attrs": {}}]
            }))
            .unwrap(),
            attrs: Attrs::new(),
        },
    ];
    let output = inline_patch_replacement(
        source,
        edited,
        seed,
        "X",
        0,
        PatchErrorCode::UnsupportedStructure,
        "sdt: unsupported element w:sdt",
    );
    assert!(output.contains("<w:t>Plum</w:t>"));
    assert!(!output.contains("Violet"));
}

#[test]
fn paragraph_patch_s13_text_beside_a_seeded_complex_field_keeps_the_field_bytes() {
    let field = concat!(
        "<w:r w:rsidR='00112233'><w:fldChar w:fldCharType='begin' w:dirty='true'/></w:r>",
        "<w:r><w:instrText xml:space='preserve'> PAGEREF _Toc1 \\h </w:instrText></w:r>",
        "<w:r><w:rPr><w:webHidden/></w:rPr><w:fldChar w:fldCharType='separate'/></w:r>",
        "<w:r><w:rPr><w:noProof/><w:webHidden/></w:rPr><w:t>12</w:t></w:r>",
        "<w:r><w:rPr><w:webHidden/></w:rPr><w:fldChar w:fldCharType='end'/></w:r>"
    );
    let paragraph = format!(
        "<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>old</w:t></w:r>{field}<w:r><w:t>tail</w:t></w:r></w:p>"
    );
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    let source = format!("{root}{paragraph}</w:body></w:document>");
    let atom = UnitV1::Atom {
        atom_kind: "field".to_owned(),
        payload: serde_json::from_value(json!({
            "fieldType": "PAGEREF", "instruction": "PAGEREF _Toc1 \\h", "displayText": "12",
            "fieldKind": "complex", "fldLock": false, "dirty": true,
            "displayMode": "result", "hasCachedResult": true, "modelKind": "field"
        }))
        .unwrap(),
        attrs: Attrs::new(),
    };
    let units = |text: &str| {
        vec![
            UnitV1::Text {
                text: text.to_owned(),
                attrs: Attrs::new(),
            },
            atom.clone(),
            UnitV1::Text {
                text: "tail".to_owned(),
                attrs: Attrs::new(),
            },
        ]
    };
    let seed = units("old");
    let mut edited = text_paragraph("new", None);
    edited["sourceOrdinal"] = json!(0);
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [edited]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0], "changed": [0],
            "paragraphPatches": [{
                "ordinal": 0, "sessionKey": "source:0",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 0, "to": 3, "insert": [{"text": "new", "attrs": {}, "inherit": {}}], "donor": {"kind": "at", "at": 0}}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units("new"), &Attrs::new())
            }]
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(output, source.replace(">old<", ">new<"));
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn paragraph_patch_s13_a_declined_edit_beside_a_field_result_saves_the_edited_text() {
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    let source = format!(
        "{root}<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>12</w:t><w:fldChar w:fldCharType=\"end\"/><w:t>abc</w:t></w:r></w:p></w:body></w:document>"
    );
    let paragraph_text = |package: Vec<u8>| {
        let parsed = crate::parse_docx_s9_wire(&package, Default::default()).unwrap();
        match &parsed.document.package.document.content[0] {
            crate::BlockContent::Paragraph(paragraph) => crate::get_paragraph_text(paragraph),
            _ => panic!("not a paragraph"),
        }
    };
    let parsed = crate::parse_docx_s9_wire(&base_package(&source), Default::default()).unwrap();
    let model = serde_json::to_string(&parsed.document.package.document.content[0]).unwrap();
    let mut edited: Value = serde_json::from_str(&model.replace("\"abc\"", "\"Abc\"")).unwrap();
    edited["sourceOrdinal"] = json!(0);
    let atom = UnitV1::Atom {
        atom_kind: "field".to_owned(),
        payload: serde_json::from_value(json!({
            "fieldType": "PAGE", "instruction": "PAGE", "displayText": "12",
            "fieldKind": "complex", "modelKind": "field"
        }))
        .unwrap(),
        attrs: Attrs::new(),
    };
    let units = |text: &str| {
        vec![
            atom.clone(),
            UnitV1::Text {
                text: text.to_owned(),
                attrs: Attrs::new(),
            },
        ]
    };
    let seed = units("abc");
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [edited]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0], "changed": [0],
            "paragraphPatches": [{
                "ordinal": 0, "sessionKey": "source:0",
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 1, "to": 2, "insert": [{"text": "A", "attrs": {}, "inherit": {}}], "donor": {"kind": "at", "at": 1}}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units("Abc"), &Attrs::new())
            }]
        }]}
    }))
    .unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    assert_eq!(
        paragraph_text(saved),
        paragraph_text(base_package(&source)).replacen("abc", "Abc", 1)
    );
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
}

fn mixed_request(middle: &str) -> (String, S13SaveRequest) {
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>"#;
    let patched = "<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>old</w:t></w:r></w:p>";
    let keep = "<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>";
    let source = format!("{root}{keep}{patched}{middle}{patched}{keep}</w:body></w:document>");
    let units = |value: &str| {
        vec![UnitV1::Text {
            text: value.to_owned(),
            attrs: Attrs::new(),
        }]
    };
    let seed = units("old");
    let plans: Vec<_> = [1, 3]
        .into_iter()
        .map(|ordinal| {
            json!({
                "ordinal": ordinal, "sessionKey": format!("source:{ordinal}"),
                "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
                "textEdits": [{"from": 0, "to": 3, "insert": [{"text": "new", "attrs": {}, "inherit": {}}], "donor": {"kind": "at", "at": 0}}],
                "runEdits": [], "paraDeltas": [], "paraInherit": {},
                "resultSha256": result_sha256(&units("new"), &Attrs::new())
            })
        })
        .collect();
    let content: Vec<_> = ["keep", "new", "replaced", "new", "keep"]
        .into_iter()
        .enumerate()
        .map(|(ordinal, value)| {
            let mut paragraph = text_paragraph(value, None);
            paragraph["sourceOrdinal"] = json!(ordinal);
            paragraph
        })
        .collect();
    let request = serde_json::from_value(json!({
        "determinism": determinism(), "document": {"content": content},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"splicedParts": [{
            "part": "word/document.xml",
            "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
            "paragraphs": [0, 1, 2, 3, 4], "changed": [1, 2, 3],
            "paragraphPatches": plans,
            "legacyParagraphs": [{"ordinal": 2, "code": "UNSUPPORTED_STRUCTURE", "detail": "field: legacy field"}]
        }]}
    }))
    .unwrap();
    (source, request)
}

fn assert_writer_conflict_replaces_only_paragraph(
    middle: &str,
    patch: Value,
    mut paragraph: Value,
    replacement: &str,
) {
    let (source, mut request) = mixed_request(middle);
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.legacy_paragraphs.clear();
    part.paragraph_patches.push(serde_json::from_value(patch).unwrap());
    paragraph["sourceOrdinal"] = json!(2);
    request.document.content[2] = serde_json::from_value(paragraph).unwrap();
    assert_ambiguous_paragraph_replacement(&source, request, middle, replacement);
}

fn assert_ambiguous_paragraph_replacement(
    source: &str,
    request: S13SaveRequest,
    middle: &str,
    replacement: &str,
) {
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(source)).unwrap();
    let parts = part_map(&saved);
    let expected = source.replace("old", "new").replace(middle, replacement);
    assert_eq!(parts["word/document.xml"].as_slice(), expected.as_bytes());
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1}"]);
}

#[test]
fn paragraph_patch_s13_whitespace_comment_id_replaces_only_changed_paragraph() {
    let middle = concat!(
        "<w:p w:rsidR='87654321'><w:r><w:t>abc</w:t></w:r>",
        "<w:r><w:commentReference w:id=\" 1 \"/></w:r></w:p>"
    );
    let (source, mut request) = mixed_request(middle);
    let atom = UnitV1::Atom {
        atom_kind: "field".to_owned(),
        payload: serde_json::from_value(json!({
            "fieldType": "COMMENT", "instruction": "", "displayText": "",
            "fieldKind": "simple", "fldLock": false, "dirty": false,
            "displayMode": "result", "hasCachedResult": false,
            "modelKind": "commentReference", "commentId": 1
        }))
        .unwrap(),
        attrs: Attrs::new(),
    };
    let units = |text: &str| {
        vec![
            UnitV1::Text {
                text: text.to_owned(),
                attrs: Attrs::new(),
            },
            atom.clone(),
        ]
    };
    let seed = units("abc");
    let patch = json!({
        "ordinal": 2, "sessionKey": "source:2",
        "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
        "textEdits": [{"from": 1, "to": 2, "donor": {"kind": "at", "at": 1},
            "insert": [{"text": "X", "attrs": {}, "inherit": {}}]}],
        "runEdits": [], "paraDeltas": [], "paraInherit": {},
        "resultSha256": result_sha256(&units("aXc"), &Attrs::new())
    });
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.legacy_paragraphs.clear();
    part.paragraph_patches.push(serde_json::from_value(patch).unwrap());
    let mut paragraph = text_paragraph("aXc", None);
    paragraph["sourceOrdinal"] = json!(2);
    paragraph["content"].as_array_mut().unwrap().push(json!({
        "type": "run", "content": [{"type": "commentReference", "id": 1}]
    }));
    request.document.content[2] = serde_json::from_value(paragraph).unwrap();
    request.document.comments = Some(vec![
        serde_json::from_value(json!({"id": 1, "author": "A", "content": []})).unwrap(),
    ]);
    assert_ambiguous_paragraph_replacement(
        &source,
        request,
        middle,
        concat!(
            "<w:p><w:r><w:t>aXc</w:t></w:r>",
            "<w:r><w:commentReference w:id=\"1\"/></w:r></w:p>"
        ),
    );
}

#[test]
fn paragraph_patch_s13_hyperlink_bookmarks_replace_only_changed_paragraph() {
    let middle = concat!(
        "<w:p w:rsidR='87654321'><w:bookmarkStart w:id=\"1\" w:name=\"outer\"/>",
        "<w:r><w:t>abc</w:t></w:r><w:bookmarkEnd w:id=\"1\"/>",
        "<w:hyperlink w:anchor=\"outer\"><w:bookmarkStart w:id=\"2\" w:name=\"inner\"/>",
        "<w:r><w:t>link</w:t></w:r><w:bookmarkEnd w:id=\"2\"/></w:hyperlink></w:p>"
    );
    let units = |text: &str| {
        vec![
            UnitV1::Text {
                text: text.to_owned(),
                attrs: Attrs::new(),
            },
            UnitV1::Text {
                text: "link".to_owned(),
                attrs: serde_json::from_value(json!({
                    "hyperlink": {"href": "#outer", "tooltip": null, "anchor": "outer"}
                }))
                .unwrap(),
            },
        ]
    };
    let properties: Attrs = serde_json::from_value(json!({"bookmarks": [
        {"id": 1, "name": "outer", "kind": "start", "offset": 0},
        {"id": 1, "kind": "end", "offset": 3}
    ]}))
    .unwrap();
    let seed = units("abc");
    let patch = json!({
        "ordinal": 2, "sessionKey": "source:2",
        "seed": {"units": seed, "properties": properties, "unitSha256": unit_sha256(&seed)},
        "textEdits": [{"from": 1, "to": 2, "donor": {"kind": "at", "at": 1},
            "insert": [{"text": "X", "attrs": {}, "inherit": {}}]}],
        "runEdits": [], "paraDeltas": [], "paraInherit": {},
        "resultSha256": result_sha256(&units("aXc"), &properties)
    });
    let paragraph = json!({"type": "paragraph", "content": [
        {"type": "bookmarkStart", "id": 1, "name": "outer", "position": {"offset": 0}},
        {"type": "run", "content": [{"type": "text", "text": "aXc"}]},
        {"type": "bookmarkEnd", "id": 1, "position": {"offset": 3}},
        {"type": "hyperlink", "anchor": "outer", "children": [
            {"type": "bookmarkStart", "id": 2, "name": "inner", "position": {"offset": 0}},
            {"type": "run", "content": [{"type": "text", "text": "link"}]},
            {"type": "bookmarkEnd", "id": 2, "position": {"offset": 4}}
        ]}
    ]});
    let replacement = middle
        .replace(" w:rsidR='87654321'", "")
        .replace(">abc<", ">aXc<");
    assert_writer_conflict_replaces_only_paragraph(middle, patch, paragraph, &replacement);
}

#[test]
fn paragraph_patch_s13_property_order_conflict_replaces_only_changed_paragraph() {
    let middle = concat!(
        "<w:p w:rsidR='87654321'><w:r><w:rPr><w:sz w:val=\"24\"/><w:b/></w:rPr>",
        "<w:t>abc</w:t></w:r></w:p>"
    );
    let seed = vec![UnitV1::Text {
        text: "abc".to_owned(),
        attrs: serde_json::from_value(json!({"fontSize": {"size": 24}, "bold": true})).unwrap(),
    }];
    let target = json!({"fontSize": {"size": 24}, "bold": true, "italic": true});
    let result = vec![UnitV1::Text {
        text: "abc".to_owned(),
        attrs: serde_json::from_value(target.clone()).unwrap(),
    }];
    let patch = json!({
        "ordinal": 2, "sessionKey": "source:2",
        "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
        "textEdits": [],
        "runEdits": [{
            "from": 0, "to": 3, "target": target, "inherit": {},
            "deltas": [{"path": ["italic"], "before": {"state": "missing"},
                "after": {"state": "present", "value": true}}]
        }],
        "paraDeltas": [], "paraInherit": {},
        "resultSha256": result_sha256(&result, &Attrs::new())
    });
    let mut paragraph = text_paragraph("abc", None);
    paragraph["content"][0]["formatting"] = json!({"fontSize": 24, "bold": true, "italic": true});
    assert_writer_conflict_replaces_only_paragraph(
        middle,
        patch,
        paragraph,
        "<w:p><w:r><w:rPr><w:b/><w:i/><w:sz w:val=\"24\"/></w:rPr><w:t>abc</w:t></w:r></w:p>",
    );
}

#[test]
fn paragraph_patch_s13_insert_then_format_conflict_replaces_only_changed_paragraph() {
    let middle = "<w:p w:rsidR='87654321'><w:r><w:t>abc</w:t></w:r></w:p>";
    let seed = vec![UnitV1::Text {
        text: "abc".to_owned(),
        attrs: Attrs::new(),
    }];
    let result = vec![UnitV1::Text {
        text: "aXbc".to_owned(),
        attrs: serde_json::from_value(json!({"bold": true})).unwrap(),
    }];
    let patch = json!({
        "ordinal": 2, "sessionKey": "source:2",
        "seed": {"units": seed, "properties": {}, "unitSha256": unit_sha256(&seed)},
        "textEdits": [{"from": 1, "to": 1, "donor": {"kind": "at", "at": 1},
            "insert": [{"text": "X", "attrs": {"bold": true}, "inherit": {}}]}],
        "runEdits": [{
            "from": 0, "to": 3, "target": {"bold": true}, "inherit": {},
            "deltas": [{"path": ["bold"], "before": {"state": "missing"},
                "after": {"state": "present", "value": true}}]
        }],
        "paraDeltas": [], "paraInherit": {},
        "resultSha256": result_sha256(&result, &Attrs::new())
    });
    let mut paragraph = text_paragraph("aXbc", None);
    paragraph["content"][0]["formatting"] = json!({"bold": true});
    assert_writer_conflict_replaces_only_paragraph(
        middle,
        patch,
        paragraph,
        "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>aXbc</w:t></w:r></w:p>",
    );
}

#[test]
fn paragraph_patch_s13_no_edits_keeps_overlapping_parts_unchanged() {
    let source = concat!(
        "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">",
        "<w:body>\n <w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>\n",
        "</w:body></w:document>"
    );
    let mut kept = text_paragraph("keep", None);
    kept["sourceOrdinal"] = json!(0);
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(), "document": {"content": [kept]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {
            "patchedParts": [{"part": "word/document.xml", "paraIds": []}],
            "splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": [0], "changed": []
            }]
        }
    }))
    .unwrap();
    let original = base_package(source);
    let (saved, warnings) = write_docx_s13_with_warnings(request, &original).unwrap();
    assert_eq!(part_map(&saved), part_map(&original));
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn paragraph_patch_s13_body_edit_keeps_overlapping_header_and_footer_unchanged() {
    let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    let mut original_parts = ooxml_opc::unzip_parts(&base_package(&source)).unwrap();
    for (kind, root, rel_type) in [
        ("header", "hdr", relationship_types::HEADER),
        ("footer", "ftr", relationship_types::FOOTER),
    ] {
        let story = format!(
            "<w:{root} xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">\n \
             <w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>\n</w:{root}>"
        );
        let path = format!("word/{kind}1.xml");
        let id = format!("rId_{kind}");
        let mut paragraph = text_paragraph("keep", None);
        paragraph["sourceOrdinal"] = json!(0);
        let entry = serde_json::from_value(json!({
            "type": kind, "hdrFtrType": "default", "content": [paragraph]
        }))
        .unwrap();
        if kind == "header" {
            request.header_entries.push((id.clone(), entry));
        } else {
            request.footer_entries.push((id.clone(), entry));
        }
        request.relationship_entries.push((
            id.clone(),
            serde_json::from_value(json!({
                "id": id, "type": rel_type, "target": format!("{kind}1.xml")
            }))
            .unwrap(),
        ));
        let ids = request.paragraph_ids.as_mut().unwrap();
        ids.patched_parts.push(crate::serializer::S13PatchedPart {
            part: path.clone(),
            para_ids: vec![],
        });
        ids.spliced_parts.push(
            serde_json::from_value(json!({
                "part": path,
                "sha256": format!("{:x}", Sha256::digest(story.as_bytes())),
                "paragraphs": [0], "changed": []
            }))
            .unwrap(),
        );
        original_parts.push((path, story.into_bytes()));
    }
    let original = ooxml_opc::rezip_parts(&original_parts).unwrap();
    let (saved, warnings) = write_docx_s13_with_warnings(request, &original).unwrap();
    let before = part_map(&original);
    let after = part_map(&saved);
    for path in ["word/header1.xml", "word/footer1.xml"] {
        assert_eq!(after[path], before[path], "{path}");
    }
    let body = std::str::from_utf8(&after["word/document.xml"]).unwrap();
    assert_eq!(
        body,
        source.replace("old", "new").replace(">field<", ">replaced<")
    );
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
}

#[test]
fn paragraph_patch_s13_resolves_retained_attributes_at_ancestor_namespaces() {
    for element in ["w:document", "w:body"] {
        let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
        let source = source
            .replacen(
                &format!("<{element}"),
                &format!("<{element} xmlns:x='urn:metadata'"),
                1,
            )
            .replace("<w:r><w:rPr>", "<w:r x:keep='A&#x26;B'><w:rPr>");
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0].sha256 =
            format!("{:x}", Sha256::digest(source.as_bytes()));
        let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
        let parts = part_map(&saved);
        let output = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
        assert_eq!(
            output,
            source.replace("old", "new").replace(">field<", ">replaced<"),
            "{element}"
        );
        assert_eq!(output.matches("x:keep='A&#x26;B'").count(), 2);
        assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
    }
}

fn formatting_alone(middle: &str) -> (String, S13SaveRequest) {
    let (source, mut request) = mixed_request(middle);
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0].format_only = vec![1, 2, 3];
    (source, request)
}

fn saved_document(source: &str, request: S13SaveRequest) -> (String, Vec<String>) {
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(source)).unwrap();
    let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
    (output, warnings)
}

const HYPERLINK: &str =
    "<w:p><w:hyperlink w:anchor=\"target\"><w:r><w:t>field</w:t></w:r></w:hyperlink></w:p>";

const STRUCTURES: [(&str, &str); 4] = [
    ("w:hyperlink", HYPERLINK),
    (
        "w:fldChar",
        "<w:p><w:r><w:fldChar w:fldCharType=\"begin\"/></w:r><w:r><w:instrText xml:space=\"preserve\"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType=\"separate\"/></w:r><w:r><w:t>field</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/></w:r></w:p>",
    ),
    (
        "w:smartTag",
        "<w:p><w:smartTag w:uri=\"urn:test\" w:element=\"place\"><w:r><w:t>field</w:t></w:r></w:smartTag></w:p>",
    ),
    (
        "w:txbxContent",
        "<w:p><w:r><w:pict><w:txbxContent></w:txbxContent></w:pict></w:r><w:r><w:t>field</w:t></w:r></w:p>",
    ),
];

fn kept_warnings(warnings: &[String], count: u32, tag: &str) {
    assert!(
        warnings.contains(&format!(
            "DOCX_KEPT_UNCHANGED structure {{\"word/document.xml\":{count}}}"
        )),
        "{warnings:?}"
    );
    let details = warnings
        .iter()
        .find(|warning| warning.starts_with("DOCX_KEPT_PARAGRAPHS "))
        .expect("kept paragraphs are described");
    assert!(details.contains(tag), "{details}");
}

#[test]
fn paragraph_patch_s13_formatting_the_paragraph_splice_would_lose_keeps_the_paragraph() {
    for (tag, middle) in STRUCTURES {
        let (source, request) = formatting_alone(middle);
        let (output, warnings) = saved_document(&source, request);
        assert_eq!(output, source.replace("old", "new"), "{tag}");
        kept_warnings(&warnings, 1, tag);
    }
}

#[test]
fn paragraph_patch_s13_formatting_the_model_splice_would_lose_keeps_the_paragraph() {
    for (tag, middle) in STRUCTURES {
        let (source, mut request) = formatting_alone(middle);
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0].legacy_paragraphs[0].detail =
            "marker: mutation or touch".to_owned();
        let (output, warnings) = saved_document(&source, request);
        assert!(output.contains(middle), "{tag}");
        kept_warnings(&warnings, 1, tag);
    }
}

#[test]
fn paragraph_patch_s13_formatting_replaced_after_rejection_keeps_a_dropping_paragraph() {
    for (tag, middle) in STRUCTURES {
        let (source, mut request) = formatting_alone(middle);
        let source = source.replace("<w:r><w:rPr>", "<w:r xmlns='urn:metadata'><w:rPr>");
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0].sha256 =
            format!("{:x}", Sha256::digest(source.as_bytes()));
        let (output, warnings) = saved_document(&source, request);
        assert_eq!(output, source.replace("old", "new"), "{tag}");
        kept_warnings(&warnings, 1, tag);
    }
}

#[test]
fn paragraph_patch_s13_formatting_the_model_splice_declines_is_replaced_not_written_whole() {
    let middle =
        "<w:customXml w:element=\"held\"><w:p><w:r><w:t>field</w:t></w:r></w:p></w:customXml>";
    let (source, mut request) = formatting_alone(middle);
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0].legacy_paragraphs[0].detail =
        "key:pageBreak unsupported atom".to_owned();
    let (output, warnings) = saved_document(&source, request);
    assert_eq!(
        output,
        source
            .replace("old", "new")
            .replace(">field<", ">replaced<")
    );
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
    );
}

#[test]
fn paragraph_patch_s13_formatting_with_no_safe_splice_keeps_the_part_and_says_so() {
    for (tag, middle) in STRUCTURES {
        let (source, mut request) = formatting_alone(middle);
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0]
            .paragraphs
            .push(99);
        let (output, warnings) = saved_document(&source, request);
        assert_eq!(output, source, "{tag}");
        kept_warnings(&warnings, 3, tag);
        assert!(
            warnings
                .iter()
                .any(|warning| warning.contains("\"scope\":\"part\""))
        );
        assert!(
            !warnings
                .iter()
                .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
        );
    }
}

fn whole_part(middle: &str) -> (String, S13SaveRequest) {
    let (source, mut request) = mixed_request(middle);
    let ids = request.paragraph_ids.as_mut().unwrap();
    let sha256 = ids.spliced_parts[0].sha256.clone();
    ids.spliced_parts.clear();
    ids.whole_parts = vec![crate::serializer::paragraph_ids::S13WholePart {
        part: "word/document.xml".to_owned(),
        sha256,
        changed: vec![1, 2, 3],
    }];
    (source, request)
}

#[test]
fn paragraph_patch_s13_a_whole_part_keeps_its_source_when_writing_it_drops_structure() {
    for (tag, middle) in STRUCTURES {
        let (source, request) = whole_part(middle);
        let (output, warnings) = saved_document(&source, request);
        assert_eq!(output, source, "{tag}");
        kept_warnings(&warnings, 3, tag);
    }
}

#[test]
fn paragraph_patch_s13_a_whole_part_is_not_kept_as_a_source_the_plan_was_not_made_from() {
    let (source, mut request) = whole_part(HYPERLINK);
    request.paragraph_ids.as_mut().unwrap().whole_parts[0].sha256 = "0".repeat(64);
    let (output, warnings) = saved_document(&source, request);
    assert!(output.contains(">replaced<"));
    assert!(
        warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
    );
}

#[test]
fn paragraph_patch_s13_a_whole_part_is_written_when_that_loses_nothing() {
    let (source, request) = whole_part("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    let (output, warnings) = saved_document(&source, request);
    assert!(output.contains(">replaced<"));
    assert!(!output.contains("w:rsidR"));
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_KEPT_UNCHANGED"))
    );
}

#[test]
fn paragraph_patch_s13_a_comment_naming_an_element_is_not_structure() {
    let middle = "<w:p><w:r><w:t>field</w:t></w:r></w:p><!-- example: <w:hyperlink> -->";
    let (source, mut request) = mixed_request(middle);
    request
        .paragraph_ids
        .as_mut()
        .unwrap()
        .spliced_parts
        .clear();
    let (_, warnings) = saved_document(&source, request);
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED"))
    );
}

#[test]
fn paragraph_patch_s13_a_moved_section_boundary_does_not_keep_the_source_body() {
    let (source, mut request) = formatting_alone(HYPERLINK);
    let ids = request.paragraph_ids.as_mut().unwrap();
    let sha256 = ids.spliced_parts[0].sha256.clone();
    ids.spliced_parts[0].paragraphs.push(99);
    ids.section_edits = Some(
        serde_json::from_value(json!({
            "onlySections": false, "sha256": sha256,
            "edits": [{"paragraph": 0, "donor": null, "properties": {"marginLeft": 1800}}]
        }))
        .unwrap(),
    );
    let error = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap_err();
    assert!(error.to_string().contains("unsafe section paragraph splice"));
}

#[test]
fn paragraph_patch_s13_formatting_with_no_safe_splice_writes_a_part_it_would_not_damage() {
    let (source, mut request) = formatting_alone("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0]
        .paragraphs
        .push(99);
    let (output, warnings) = saved_document(&source, request);
    assert!(output.contains(">replaced<"));
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_KEPT_UNCHANGED"))
    );
}

#[test]
fn paragraph_patch_s13_a_text_edit_beside_formatting_is_not_kept_with_its_part() {
    let (source, mut request) = mixed_request(HYPERLINK);
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.format_only = vec![1, 2, 3];
    part.paragraphs.push(99);
    part.inserted = vec![crate::serializer::S13SpliceAnchor::After(0)];
    let (output, warnings) = saved_document(&source, request);
    assert!(output.contains(">replaced<"));
    assert!(
        warnings
            .iter()
            .any(|warning| warning.contains("\"dropped\":[\"w:hyperlink\"]")),
        "{warnings:?}"
    );
}

#[test]
fn paragraph_patch_s13_a_part_with_no_splice_plan_reports_the_structure_it_drops() {
    let (source, mut request) = mixed_request(HYPERLINK);
    request
        .paragraph_ids
        .as_mut()
        .unwrap()
        .spliced_parts
        .clear();
    let (output, warnings) = saved_document(&source, request);
    assert!(!output.contains("<w:hyperlink"));
    let report = warnings
        .iter()
        .find(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
        .expect("a whole write that drops structure is reported");
    assert!(report.contains("\"part\":\"word/document.xml\",\"dropped\":[\"w:hyperlink\"]"));
}

#[test]
fn paragraph_patch_s13_a_whole_write_reports_only_what_it_drops_outside_the_edit() {
    let keep = "<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>";
    let linked = "<w:p><w:hyperlink w:anchor=\"t\"><w:r><w:t>keep</w:t></w:r></w:hyperlink></w:p>";
    let (source, mut request) = mixed_request(HYPERLINK);
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.paragraphs.push(99);
    let (_, inside) = saved_document(&source, request.clone());
    assert!(
        !inside
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
    );
    let source = source.replacen(keep, linked, 1);
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0].sha256 =
        format!("{:x}", Sha256::digest(source.as_bytes()));
    let (_, outside) = saved_document(&source, request);
    assert!(
        outside
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
    );
}

#[test]
fn paragraph_patch_s13_a_surviving_paragraph_saved_with_a_new_id_is_not_reported_lost() {
    let root = concat!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>"#,
    );
    let source = format!(
        concat!(
            r#"{}<w:p w14:paraId="00000001"><w:r><w:t>kept</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="00000002"><w:r><w:t>deleted</w:t></w:r></w:p></w:body></w:document>"#,
        ),
        root
    );
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [text_paragraph("kept", Some("00000003"))]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"touchedParts": [{"part": "word/document.xml", "touched": [1]}]}
    }))
    .unwrap();
    let (output, warnings) = saved_document(&source, request);
    assert!(output.contains(r#"w14:paraId="00000003""#), "{output}");
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED ")),
        "{warnings:?}"
    );
}

#[test]
fn paragraph_patch_s13_a_deleted_paragraph_does_not_take_the_text_of_its_surviving_twin() {
    let root = concat!(
        r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" "#,
        r#"xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>"#,
    );
    let source = format!(
        concat!(
            r#"{}<w:p w14:paraId="00000001"><w:r><w:t>same</w:t></w:r></w:p>"#,
            r#"<w:p w14:paraId="00000002"><w:r><w:t>same</w:t></w:r></w:p></w:body></w:document>"#,
        ),
        root
    );
    let request: S13SaveRequest = serde_json::from_value(json!({
        "determinism": determinism(),
        "document": {"content": [text_paragraph("same", Some("00000003"))]},
        "options": {"updateModifiedDate": false},
        "paragraphIds": {"touchedParts": [{"part": "word/document.xml", "touched": [0]}]}
    }))
    .unwrap();
    let (_, warnings) = saved_document(&source, request);
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED ")),
        "{warnings:?}"
    );
}

#[test]
fn paragraph_patch_s13_a_part_written_whole_with_all_its_structure_reports_nothing() {
    let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    request
        .paragraph_ids
        .as_mut()
        .unwrap()
        .spliced_parts
        .clear();
    let (_, warnings) = saved_document(&source, request);
    assert!(
        !warnings
            .iter()
            .any(|warning| warning.starts_with("DOCX_STRUCTURE_DROPPED "))
    );
}

fn saved_report(source: &str, request: S13SaveRequest) -> S13SaveReport {
    let parts = ooxml_opc::unzip_parts(&base_package(source)).unwrap();
    let (_, report) = write_docx_s13_parts_with_report(request.clone(), &parts, None).unwrap();
    assert_eq!(report.warnings, saved_document(source, request).1);
    report
}

fn warning_json(warnings: &[String], prefix: &str) -> Option<Value> {
    warnings
        .iter()
        .find_map(|warning| warning.strip_prefix(prefix))
        .map(|json| serde_json::from_str(json).unwrap())
}

fn unless_empty(empty: bool, value: Value) -> Option<Value> {
    (!empty).then_some(value)
}

fn assert_report_matches_warnings(report: &S13SaveReport) {
    let warnings = &report.warnings;
    assert_eq!(
        warning_json(warnings, "DOCX_KEPT_UNCHANGED structure "),
        unless_empty(
            report.kept_unchanged.is_empty(),
            json!(report.kept_unchanged)
        )
    );
    assert_eq!(
        warning_json(warnings, "DOCX_KEPT_PARAGRAPHS "),
        unless_empty(
            report.kept_paragraphs.is_empty(),
            json!(report.kept_paragraphs)
        )
    );
    assert_eq!(
        warning_json(warnings, "DOCX_STRUCTURE_DROPPED "),
        unless_empty(
            report.structure_dropped.is_empty(),
            json!(report.structure_dropped)
        )
    );
}

#[test]
fn paragraph_patch_s13_report_types_the_kept_paragraphs_its_warnings_describe() {
    for (tag, middle) in STRUCTURES {
        let (source, request) = formatting_alone(middle);
        let report = saved_report(&source, request);
        assert_report_matches_warnings(&report);
        assert_eq!(
            report.kept_unchanged,
            BTreeMap::from([("word/document.xml".to_owned(), 1)]),
            "{tag}"
        );
        assert_eq!(report.kept_paragraphs.len(), 1, "{tag}");
        assert_eq!(report.kept_paragraphs[0].part, "word/document.xml");
        assert_eq!(report.kept_paragraphs[0].scope, "paragraph");
        assert!(
            serde_json::to_string(&report.kept_paragraphs[0].dropped)
                .unwrap()
                .contains(tag),
            "{tag}"
        );
        assert!(report.structure_dropped.is_empty(), "{tag}");
    }
}

#[test]
fn paragraph_patch_s13_report_types_a_part_kept_whole() {
    for (tag, middle) in STRUCTURES {
        let (source, mut request) = formatting_alone(middle);
        request.paragraph_ids.as_mut().unwrap().spliced_parts[0]
            .paragraphs
            .push(99);
        let report = saved_report(&source, request);
        assert_report_matches_warnings(&report);
        assert_eq!(
            report.kept_unchanged,
            BTreeMap::from([("word/document.xml".to_owned(), 3)]),
            "{tag}"
        );
        assert!(
            report
                .kept_paragraphs
                .iter()
                .any(|paragraph| paragraph.scope == "part"),
            "{tag}"
        );
        assert!(report.structure_dropped.is_empty(), "{tag}");
    }
}

#[test]
fn paragraph_patch_s13_report_types_the_structure_its_warnings_say_dropped() {
    let (source, mut request) = mixed_request(HYPERLINK);
    request
        .paragraph_ids
        .as_mut()
        .unwrap()
        .spliced_parts
        .clear();
    let report = saved_report(&source, request);
    assert_report_matches_warnings(&report);
    assert!(report.kept_unchanged.is_empty());
    assert!(report.kept_paragraphs.is_empty());
    assert_eq!(report.structure_dropped.len(), 1);
    assert_eq!(report.structure_dropped[0].part, "word/document.xml");
    assert_eq!(report.structure_dropped[0].dropped, ["w:hyperlink"]);
}

#[test]
fn paragraph_patch_s13_admission_rejection_replaces_only_changed_paragraphs() {
    let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    let source = source.replace("<w:r><w:rPr>", "<w:r xmlns='urn:metadata'><w:rPr>");
    request.paragraph_ids.as_mut().unwrap().spliced_parts[0].sha256 =
        format!("{:x}", Sha256::digest(source.as_bytes()));
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    let parts = part_map(&saved);
    let output = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
    let expected = source.replace("old", "new").replace(">field<", ">replaced<");
    assert_eq!(output, expected);
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
}

#[test]
fn paragraph_patch_s13_admission_rejection_keeps_patched_neighbors_exact() {
    let rejected = concat!(
        "<w:p><w:sdt><w:sdtPr><w:id w:val='7'/></w:sdtPr><w:sdtContent>",
        "<w:r><w:t>field</w:t></w:r></w:sdtContent></w:sdt></w:p>"
    );
    for ancestor in [false, true] {
        let (source, mut request) = mixed_request(rejected);
        let source = if ancestor {
            source
                .replace("<w:body>", "<w:body xmlns:x='urn:metadata'>")
                .replace("<w:r><w:rPr>", "<w:r x:keep='A&#x26;B'><w:rPr>")
        } else {
            source.replace(
                "<w:r><w:rPr>",
                "<w:r xmlns:x='urn:metadata' x:keep='A&#x26;B'><w:rPr>",
            )
        };
        let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
        part.sha256 = format!("{:x}", Sha256::digest(source.as_bytes()));
        part.legacy_paragraphs[0].detail = "sdt: inline content control".to_owned();
        let (saved, warnings) =
            write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
        let parts = part_map(&saved);
        let expected = source.replace("old", "new").replace(
            rejected,
            "<w:p><w:r><w:t>replaced</w:t></w:r></w:p>",
        );
        assert_eq!(parts["word/document.xml"].as_slice(), expected.as_bytes());
        assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"sdt\":1}"]);
    }
}

#[test]
fn paragraph_patch_s13_admission_replacement_keeps_insertion_anchors() {
    let source = concat!(
        "<w:p><w:r xmlns='urn:metadata'><w:rPr><w:noProof/></w:rPr>",
        "<w:t>old</w:t></w:r></w:p>"
    );
    let (output, warnings) = save_patch_with_warnings(source, "old").unwrap();
    let root = r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#;
    let expected = format!(
        "{root}<w:body>{}<w:p><w:r><w:t>inserted</w:t></w:r></w:p>\n\
         <w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p></w:body></w:document>",
        source.replace("old", "new")
    );
    assert_eq!(output, expected);
    assert!(warnings.is_empty(), "{warnings:?}");
}

#[test]
fn paragraph_patch_s13_seed_content_mismatches_replace_only_changed_paragraph() {
    let (source, request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    let source = source.replacen("<w:noProof/>", "<w:b/>", 1);
    for restyle in [false, true] {
        for kind in ["text", "unitSha256", "bookmarks", "markers"] {
            let mut request = request.clone();
            let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
            part.sha256 = format!("{:x}", Sha256::digest(source.as_bytes()));
            let patch = &mut part.paragraph_patches[0];
            if restyle {
                let inherit = &mut patch.para_inherit;
                inherit.insert("alignment".to_owned(), json!("right"));
            }
            match kind {
                "text" => {
                    patch.seed.units = vec![UnitV1::Text {
                        text: "bad".to_owned(),
                        attrs: Attrs::new(),
                    }];
                    patch.seed.unit_sha256 = unit_sha256(&patch.seed.units);
                }
                "unitSha256" => {
                    patch.seed.unit_sha256 = "0".repeat(64);
                }
                "bookmarks" => {
                    patch.seed.properties.insert(
                        "bookmarks".to_owned(),
                        json!([{"id": 7, "name": "stale", "kind": "start", "offset": 0}]),
                    );
                }
                "markers" => {
                    let properties = &mut patch.seed.properties;
                    properties.insert("markers".to_owned(), json!([[0, "7", false]]));
                }
                _ => unreachable!(),
            }
            let (saved, warnings) =
                write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
            let parts = part_map(&saved);
            let expected = source
                .replacen(
                    "<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>old</w:t></w:r></w:p>",
                    "<w:p><w:r><w:t>new</w:t></w:r></w:p>",
                    1,
                )
                .replace("old", "new")
                .replace(">field<", ">replaced<");
            assert_eq!(
                parts["word/document.xml"].as_slice(),
                expected.as_bytes(),
                "{kind}, restyle={restyle}"
            );
            assert_eq!(
                warnings,
                ["DOCX_MINIMAL_PATCH replace counts {\"ambiguous\":1,\"field\":1}"],
                "{kind}, restyle={restyle}"
            );
        }
    }
}

#[test]
fn paragraph_patch_s13_seed_mismatch_does_not_mask_source_digest_mismatch() {
    let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    let patch = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0].paragraph_patches[0];
    patch.seed.unit_sha256 = "0".repeat(64);
    let drifted = source.replace(">keep<", ">newer<");
    let error = write_docx_s13(request, &base_package(&drifted))
        .unwrap_err()
        .to_string();
    assert!(
        error.contains("DOCX_MINIMAL_PATCH [SOURCE_DIGEST_MISMATCH] word/document.xml p#?:"),
        "{error}"
    );
}

#[test]
fn paragraph_patch_s13_legacy_only_and_captured_plans_reject_source_drift() {
    let (source, request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    for legacy in [false, true] {
        let mut request = request.clone();
        let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
        part.paragraph_patches.clear();
        part.changed = vec![2];
        if legacy {
            part.legacy_paragraphs[0].detail = "restyle: style changed".to_owned();
        } else {
            part.legacy_paragraphs.clear();
        }
        for ordinal in [1, 3] {
            let mut paragraph = text_paragraph("old", None);
            paragraph["sourceOrdinal"] = json!(ordinal);
            request.document.content[ordinal] = serde_json::from_value(paragraph).unwrap();
        }
        let (saved, warnings) =
            write_docx_s13_with_warnings(request.clone(), &base_package(&source)).unwrap();
        let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert_eq!(output, source.replace(">field<", ">replaced<"));
        if legacy {
            assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"restyle\":1}"]);
        } else {
            assert!(warnings.is_empty(), "{warnings:?}");
        }
        let drifted = source.replace(">keep<", ">newer<");
        let error = write_docx_s13(request, &base_package(&drifted))
            .unwrap_err()
            .to_string();
        assert!(
            error.contains("DOCX_MINIMAL_PATCH [SOURCE_DIGEST_MISMATCH] word/document.xml p#?:"),
            "legacy={legacy}: {error}"
        );
    }
}

#[test]
fn paragraph_patch_s13_legacy_only_plans_cannot_be_filtered_out() {
    let (source, request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    for mode in ["patched", "selective", "unwritten"] {
        let mut request = request.clone();
        let ids = request.paragraph_ids.as_mut().unwrap();
        let part = &mut ids.spliced_parts[0];
        part.paragraph_patches.clear();
        part.changed = vec![2];
        match mode {
            "patched" => ids.patched_parts.push(crate::serializer::S13PatchedPart {
                part: "word/document.xml".to_owned(),
                para_ids: vec![(0, "00000001".to_owned())],
            }),
            "selective" => {
                request.selective = Some(S13SelectiveSave {
                    changed_para_ids: vec![],
                    source_paragraphs: None,
                });
            }
            "unwritten" => {
                part.part = "word/header1.xml".to_owned();
            }
            _ => unreachable!(),
        }
        let mut parts = ooxml_opc::unzip_parts(&base_package(&source)).unwrap();
        if mode == "unwritten" {
            parts.push(("word/header1.xml".to_owned(), source.as_bytes().to_vec()));
        }
        let error = write_docx_s13_parts(request, &parts, None)
            .unwrap_err()
            .to_string();
        assert!(
            error.contains("DOCX_MINIMAL_PATCH [INVALID_PLAN]"),
            "{mode}: {error}"
        );
    }
}

#[test]
fn paragraph_patch_s13_replaces_only_the_balanced_field_paragraph() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:t>field</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let (source, request) = mixed_request(field);
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(
        output,
        source.replace("old", "new").replace(
            field,
            "<w:p><w:r><w:t>replaced</w:t></w:r></w:p>"
        )
    );
    assert!(warnings.contains(&"DOCX_MINIMAL_PATCH replace counts {\"field\":1}".to_owned()));
}

#[test]
fn paragraph_patch_s13_unadmitted_structure_uses_counted_paragraph_replacement() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:t>field</w:t></w:r></w:p>"#;
    let (source, request) = mixed_request(field);
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    let parts = part_map(&saved);
    let output = std::str::from_utf8(&parts["word/document.xml"]).unwrap();
    assert_eq!(
        output,
        source
            .replace("old", "new")
            .replace(field, "<w:p><w:r><w:t>replaced</w:t></w:r></w:p>")
    );
    assert_eq!(warnings, ["DOCX_MINIMAL_PATCH replace counts {\"field\":1}"]);
}

#[test]
fn paragraph_patch_s13_rejects_selective_patch_plans() {
    let (source, mut request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    request.selective = Some(S13SelectiveSave {
        changed_para_ids: vec!["AAAAAAAA".to_owned()],
        source_paragraphs: None,
    });
    let error = write_docx_s13(request, &base_package(&source))
        .unwrap_err()
        .to_string();
    assert!(error.contains("DOCX_MINIMAL_PATCH [INVALID_PLAN]"), "{error}");
}

#[test]
fn paragraph_patch_s13_aggregates_producer_and_writer_replace_counts() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:t>field</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let (source, mut request) = mixed_request(field);
    let source = source.replacen(
        "<w:t>old</w:t>",
        r#"<w:fldChar w:fldCharType="begin"/><w:t>old</w:t><w:fldChar w:fldCharType="end"/>"#,
        1,
    );
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.sha256 = format!("{:x}", Sha256::digest(source.as_bytes()));
    let (_, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    assert!(warnings.contains(&"DOCX_MINIMAL_PATCH replace counts {\"field\":2}".to_owned()));
}

#[test]
fn paragraph_patch_s13_replace_only_preserves_untouched_paragraphs() {
    let field = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/><w:t>field</w:t><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let (source, mut request) = mixed_request(field);
    let part = &mut request.paragraph_ids.as_mut().unwrap().spliced_parts[0];
    part.paragraph_patches.clear();
    part.changed = vec![2];
    for ordinal in [1, 3] {
        let mut paragraph = text_paragraph("old", None);
        paragraph["sourceOrdinal"] = json!(ordinal);
        request.document.content[ordinal] = serde_json::from_value(paragraph).unwrap();
    }
    let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
    let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
    assert_eq!(
        output,
        source.replace(field, "<w:p><w:r><w:t>replaced</w:t></w:r></w:p>")
    );
    assert!(warnings.contains(&"DOCX_MINIMAL_PATCH replace counts {\"field\":1}".to_owned()));
}

#[test]
fn paragraph_patch_s13_rejects_unwritten_story_parts() {
    let (source, request) = mixed_request("<w:p><w:r><w:t>field</w:t></w:r></w:p>");
    for (path, root) in [
        ("word/footnotes.xml", "footnotes"),
        ("word/endnotes.xml", "endnotes"),
        ("word/header1.xml", "hdr"),
        ("word/footer1.xml", "ftr"),
    ] {
        for seed_text in ["old", "bad"] {
            let story = format!(
                r#"<w:{root} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>old</w:t></w:r></w:p></w:{root}>"#
            );
            let mut request = request.clone();
            let ids = request.paragraph_ids.as_mut().unwrap();
            let part = &mut ids.spliced_parts[0];
            part.part = path.to_owned();
            part.sha256 = format!("{:x}", Sha256::digest(story.as_bytes()));
            part.paragraphs = vec![0];
            part.changed = vec![0];
            part.legacy_paragraphs.clear();
            part.paragraph_patches.truncate(1);
            let patch = &mut part.paragraph_patches[0];
            patch.ordinal = 0;
            patch.seed.units = vec![UnitV1::Text {
                text: seed_text.to_owned(),
                attrs: Attrs::new(),
            }];
            patch.seed.unit_sha256 = unit_sha256(&patch.seed.units);
            let mut parts = ooxml_opc::unzip_parts(&base_package(&source)).unwrap();
            parts.push((path.to_owned(), story.into_bytes()));
            let error = write_docx_s13_parts(request, &parts, None)
                .unwrap_err()
                .to_string();
            assert!(
                error.contains(&format!("DOCX_MINIMAL_PATCH [INVALID_PLAN] {path} p#?:")),
                "{error}"
            );
        }
    }
}

#[test]
fn paragraph_patch_s13_counts_changed_inheritance_as_restyle() {
    for (scope, before, after) in [
        ("run", json!({"boldCs": true}), json!({"boldCs": false})),
        ("run", json!({"italicCs": true}), json!({"italicCs": false})),
        (
            "mark",
            json!({"fontFamily": {"ascii": "Arial", "hAnsi": "Arial"}}),
            json!({"fontFamily": {"ascii": "Times", "hAnsi": "Times"}}),
        ),
        ("run", json!({}), json!({"highlight": {"color": "yellow"}})),
        ("paragraph", json!({}), json!({"bidi": true})),
        ("paragraph", json!({"widowControl": false}), json!({})),
        (
            "run",
            json!({"strike": {"double": true}}),
            json!({"strike": {"double": false}}),
        ),
        (
            "run",
            json!({"fontFamily": {"hAnsi": "Arial"}}),
            json!({"fontFamily": {"hAnsi": "Times"}}),
        ),
        ("run", json!({}), json!({"fontSize": {"sizeCs": 40}})),
        ("numPr", json!(null), json!({"numId": 2, "ilvl": 0})),
        ("pStyle", json!(null), json!("B")),
        ("runStyle", json!(null), json!({"styleId": "C"})),
        ("insertedRunStyle", json!(null), json!({"styleId": "C"})),
    ] {
        let root = concat!(
            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/",
            "wordprocessingml/2006/main\"><w:body>",
        );
        let previous = "<w:p w:rsidR='87654321'><w:r><w:t>before</w:t></w:r></w:p>";
        let changed = "<w:p><w:r><w:rPr><w:noProof/></w:rPr><w:t>x</w:t></w:r></w:p>";
        let keep = "<w:p w:rsidR='12345678'><w:r><w:t>keep</w:t></w:r></w:p>";
        let untouched = "<w:p w:rsidR='99999999'><w:r><w:t>untouched</w:t></w:r></w:p>";
        let source = format!("{root}{previous}{changed}{keep}{untouched}</w:body></w:document>");
        let units = vec![UnitV1::Text {
            text: "x".to_owned(),
            attrs: Attrs::new(),
        }];
        let inherit = |kind, value: &Value| {
            if scope == kind {
                value.clone()
            } else {
                json!({})
            }
        };
        let mut patch = json!({
            "ordinal": 1, "sessionKey": "source:1",
            "seed": {
                "units": units, "properties": {}, "unitSha256": unit_sha256(&units),
                "inherit": {
                    "paragraph": inherit("paragraph", &before),
                    "runs": [inherit("run", &before)],
                    "paragraphMark": inherit("mark", &before)
                }
            },
            "textEdits": [],
            "runEdits": [{
                "from": 0, "to": 1, "deltas": [], "target": {},
                "inherit": inherit("run", &after)
            }],
            "paraDeltas": [], "paraInherit": inherit("paragraph", &after),
            "markInherit": inherit("mark", &after),
            "resultSha256": result_sha256(&units, &Attrs::new())
        });
        let change = json!({
            "path": [scope], "before": {"state": "missing"},
            "after": {"state": "present", "value": after}
        });
        match scope {
            "numPr" | "pStyle" => patch["paraDeltas"] = json!([change]),
            "runStyle" => patch["runEdits"][0]["deltas"] = json!([change]),
            "insertedRunStyle" => {
                patch["runEdits"] = json!([]);
                patch["textEdits"] = json!([{
                    "from": 0, "to": 1, "donor": {"kind": "at", "at": 0},
                    "insert": [{"text": "x", "attrs": {"runStyle": after}, "inherit": {}}]
                }]);
            }
            _ => {}
        }
        let content: Vec<_> = ["before", "x", "keep", "untouched"]
            .into_iter()
            .enumerate()
            .map(|(ordinal, text)| {
                let mut paragraph = text_paragraph(text, None);
                paragraph["sourceOrdinal"] = json!(ordinal);
                paragraph
            })
            .collect();
        let request = serde_json::from_value(json!({
            "determinism": determinism(),
            "document": {"content": content},
            "options": {"updateModifiedDate": false},
            "paragraphIds": {"splicedParts": [{
                "part": "word/document.xml",
                "sha256": format!("{:x}", Sha256::digest(source.as_bytes())),
                "paragraphs": [0, 1, 2, 3], "changed": [1],
                "paragraphPatches": [patch]
            }]}
        }))
        .unwrap();
        let (saved, warnings) = write_docx_s13_with_warnings(request, &base_package(&source)).unwrap();
        let output = String::from_utf8(part_map(&saved)["word/document.xml"].clone()).unwrap();
        assert_eq!(
            output,
            format!(
                "{root}{previous}<w:p><w:r><w:t>x</w:t></w:r></w:p>\
                 {keep}{untouched}</w:body></w:document>"
            ),
            "{scope}"
        );
        assert_eq!(
            warnings,
            ["DOCX_MINIMAL_PATCH replace counts {\"restyle\":1}"],
            "{scope}"
        );
    }
}
