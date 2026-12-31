use std::time::Instant;

use docx_edit::projection::ProjectionFamily;
use docx_edit::save::session::{SessionSaveError, SessionSaveOptions, Unsupported};
use docx_edit::{EditCtx, EditingDoc, FormatPolicy, Position, StoryRange, seed_from_docx};
use docx_parse::serializer::S13SaveRequest;
use docx_parse::{write_docx_s13, write_docx_s13_json};

#[allow(dead_code)]
#[path = "support/structured_fixture.rs"]
mod fixture;

use fixture::{Package, para, run};

include!("support/bookmark_cases.rs");

#[test]
fn rejected_character_edits_keep_the_first_deferral() {
    for_each_case(|edit, text, allowed, [_, enclosing, collapsed]| {
        if !allowed {
            for source in [enclosing, collapsed] {
                let error = edit.apply(source, text).save_docx().unwrap_err();
                assert_refusal(error, 0, text);
            }
        }
    });
}

#[test]
fn unedited_bookmarks_match_across_json_and_typed_writers() {
    let options = SessionSaveOptions {
        modified_by: Some("Ada".to_owned()),
        ..Default::default()
    };
    for content in [
        format!("{START}{}{END}", run("Beta")),
        format!("{START}{END}{}", run("Beta")),
    ] {
        let mut parts = Package::new(&para("1A000001", &content)).parts();
        parts.push((
            "docProps/core.xml".to_owned(),
            br#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"></cp:coreProperties>"#.to_vec(),
        ));
        let source = ooxml_opc::rezip_parts(&parts).unwrap();
        let doc = EditingDoc::new(7);
        seed_from_docx(&doc, &source).unwrap();
        let request = doc.save_docx_request(&options).unwrap().unwrap();
        let json = serde_json::to_string(&request).unwrap();
        let typed: S13SaveRequest = serde_json::from_str(&json).unwrap();
        let expected = write_docx_s13(request, &source).unwrap();
        assert_eq!(write_docx_s13_json(&json, &source).unwrap(), expected);
        assert_eq!(write_docx_s13(typed, &source).unwrap(), expected);
        assert_ne!(expected, source);
        parts.last_mut().unwrap().1 = br#"<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"><cp:lastModifiedBy>Ada</cp:lastModifiedBy></cp:coreProperties>"#.to_vec();
        assert_eq!(ooxml_opc::unzip_parts(&expected).unwrap(), parts);
    }
}

#[test]
fn live_bookmarks_refuse_at_preparation_on_every_request_route() {
    let ctx = EditCtx::local("Editor", "2026-01-01T00:00:00Z");
    let plain = "<w:r><w:t>Beta</w:t></w:r>";
    let second = r#"<w:bookmarkStart w:id="10" w:name="other"/>"#;
    let stop = r#"<w:bookmarkEnd w:id="10"/>"#;
    let pairs = format!("{second}{plain}{stop}");
    let preserve = run("Beta");
    for (name, runs) in [
        ("plain", plain),
        ("two ids", pairs.as_str()),
        ("terminator", "<w:r><w:t>>Beta</w:t></w:r>"),
        ("escaped terminator", "<w:r><w:t>]]&gt;Beta</w:t></w:r>"),
        ("preserve", preserve.as_str()),
        ("rsidR", r#"<w:r w:rsidR="00001234"><w:t>Beta</w:t></w:r>"#),
        (
            "ptab",
            r#"<w:r><w:t>Beta</w:t><w:ptab w:alignment="right" w:relativeTo="margin" w:leader="none"/></w:r>"#,
        ),
        (
            "clear",
            r#"<w:r w:rsidR="00001234"><w:t>A</w:t><w:br w:clear="none"/><w:t>B</w:t></w:r>"#,
        ),
        (
            "two runs",
            "<w:r><w:t>Beta</w:t></w:r><w:r><w:t>Elm</w:t></w:r>",
        ),
        (
            "plain break",
            "<w:r><w:t>Be</w:t><w:br/><w:t>ta</w:t></w:r>",
        ),
    ] {
        for collapsed in [false, true] {
            let content = if collapsed {
                format!("{START}{END}{runs}")
            } else {
                format!("{START}{runs}{END}")
            };
            let source = Package::new(&para("1A000001", &content)).bytes();
            let original = EditingDoc::new(7);
            seed_from_docx(&original, &source).unwrap();
            let end = original.paragraph_mark_position("1A000001").unwrap().index;
            for (at, text) in [
                (0, "X"),
                (2, "X"),
                (1, "Oak"),
                (end, "X"),
                (0, " X"),
                (0, "]]"),
                (0, "]]>"),
                (0, ""),
            ] {
                for seeded in [false, true] {
                    let doc = EditingDoc::new(7);
                    seed_from_docx(&doc, &source).unwrap();
                    if text.is_empty() {
                        doc.delete_range(&ctx, StoryRange::new("body", 0, end))
                            .unwrap();
                    } else {
                        doc.insert_text(
                            &ctx,
                            Position::new("body", at),
                            text,
                            FormatPolicy::Inherit,
                        )
                        .unwrap();
                    }
                    let result = doc.save_docx_request(&SessionSaveOptions {
                        seed: seeded.then(|| "0".repeat(64)),
                        ..Default::default()
                    });
                    assert!(
                        matches!(
                            &result,
                            Err(SessionSaveError::Unsupported(Unsupported::Paragraph {
                                family: ProjectionFamily::Markers,
                                kind,
                                paragraph: 0,
                            })) if kind == "bookmarks"
                        ),
                        "{name} collapsed={collapsed} {at} {text:?} seeded={seeded} {result:?}"
                    );
                }
            }
        }
    }
}

#[test]
#[ignore]
fn native_plain_save_time() {
    let body: String = (0..5000)
        .map(|i| para(&format!("{:08X}", 0x1A000001 + i), &run("Beta")))
        .collect();
    let source = Package::new(&body).bytes();
    let doc = EditingDoc::new(7);
    seed_from_docx(&doc, &source).unwrap();
    let ctx = EditCtx::local("Editor", "2026-01-01T00:00:00Z");
    for i in (0..5000).step_by(100).rev() {
        doc.insert_text(
            &ctx,
            Position::new("body", 5 * i + 2),
            "X",
            FormatPolicy::Inherit,
        )
        .unwrap();
    }
    for i in 1..=5 {
        let start = Instant::now();
        let saved = doc.save_docx().unwrap();
        println!("native save {i} took {} ms", start.elapsed().as_millis());
        assert!(
            saved
                .report
                .changed_parts
                .iter()
                .any(|part| part == "word/document.xml")
        );
    }
}
