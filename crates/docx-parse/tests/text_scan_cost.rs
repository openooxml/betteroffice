use std::time::{Duration, Instant};

use docx_parse::{S9ParseOptions, parse_docx_s9_wire};

fn open_time(text: &str) -> Duration {
    let source = ooxml_opc::rezip_parts(&[
        (
            "[Content_Types].xml".to_owned(),
            r#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>"#
                .as_bytes()
                .to_vec(),
        ),
        (
            "word/document.xml".to_owned(),
            format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>"#)
                .into_bytes(),
        ),
    ])
    .unwrap();
    let run = || {
        let start = Instant::now();
        parse_docx_s9_wire(&source, S9ParseOptions::default()).unwrap();
        start.elapsed()
    };
    run().min(run())
}

fn assert_linear(count: usize, text: impl Fn(usize) -> String) {
    let small = open_time(&text(count));
    let large = open_time(&text(count * 8));
    assert!(
        large < small.max(Duration::from_millis(25)) * 24,
        "8x the text took {large:?} against {small:?}"
    );
}

#[test]
fn stray_ampersands_open_in_linear_time() {
    assert_linear(5_000, |count| "&".repeat(count));
}

#[test]
fn open_braces_open_in_linear_time() {
    assert_linear(5_000, |count| "{".repeat(count) + "}");
}

#[test]
fn distinct_template_names_open_in_linear_time() {
    assert_linear(2_000, |count| {
        (0..count).map(|index| format!("{{n{index}}}")).collect()
    });
}
