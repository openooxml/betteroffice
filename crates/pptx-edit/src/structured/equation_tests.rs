use super::*;

const MARKER: &str = "<!-- pptx-unsupported: a14:m -->";
const WORDS: &str = r#"<a:p><a:pPr algn="ctr"><a:buChar char="*"/></a:pPr>
    <a:r><a:t>First </a:t></a:r><eq:m/><a:r><a:t> last</a:t></a:r></a:p>
    <a:p><a:r><a:rPr b="1"/><a:t>Ne</a:t></a:r>
    <a:r><a:rPr b="1"/><a:t>xt</a:t></a:r><a:br/>
    <a:fld id="f" type="slidenum"><a:t>7</a:t></a:fld></a:p>"#;

pub(super) fn deck(shapes: &str) -> Vec<u8> {
    package(shapes, false)
}

fn package(shapes: &str, strict: bool) -> Vec<u8> {
    let (p, a, r) = if strict {
        (
            "http://purl.oclc.org/ooxml/presentationml/main",
            "http://purl.oclc.org/ooxml/drawingml/main",
            "http://purl.oclc.org/ooxml/officeDocument/relationships",
        )
    } else {
        (
            "http://schemas.openxmlformats.org/presentationml/2006/main",
            "http://schemas.openxmlformats.org/drawingml/2006/main",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
        )
    };
    let slide = format!(
        r#"<p:sld xmlns:p="{p}" xmlns:a="{a}"
        xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006"
        xmlns:eq="http://schemas.microsoft.com/office/drawing/2010/main">
        <p:cSld><p:spTree><p:nvGrpSpPr/><p:grpSpPr/>{shapes}</p:spTree></p:cSld></p:sld>"#
    );
    let master = format!(
        r#"<p:sldMaster xmlns:p="{p}" xmlns:a="{a}"><p:cSld><p:spTree/></p:cSld>
        <p:txStyles><p:bodyStyle>
        <a:lvl1pPr algn="r"><a:buChar char="•"/><a:defRPr b="1"/></a:lvl1pPr>
        <a:lvl2pPr><a:buAutoNum type="arabicPeriod" startAt="4"/></a:lvl2pPr>
        <a:lvl3pPr><a:buAutoNum type="circleNumDbPlain"/></a:lvl3pPr>
        </p:bodyStyle></p:txStyles></p:sldMaster>"#
    );
    let parts = [
        ("[Content_Types].xml", "<Types/>".to_owned()),
        (
            "ppt/presentation.xml",
            format!(
                r#"<p:presentation xmlns:p="{p}" xmlns:r="{r}">
                <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst></p:presentation>"#
            ),
        ),
        (
            "ppt/_rels/presentation.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="{r}/slide" Target="slides/slide1.xml"/></Relationships>"#
            ),
        ),
        ("ppt/slides/slide1.xml", slide),
        ("ppt/slideMasters/slideMaster1.xml", master),
    ];
    ooxml_opc::rezip_parts(&parts.map(|(path, xml)| (path.to_owned(), xml.into_bytes()))).unwrap()
}

pub(super) fn shape(id: u32, paragraphs: &str) -> String {
    format!(
        r#"<p:sp><p:nvSpPr><p:cNvPr id="{id}" name="Box"/></p:nvSpPr><p:spPr/>
        <p:txBody><a:bodyPr/><a:lstStyle/>{paragraphs}</p:txBody></p:sp>"#
    )
}

fn placeholder(kind: &str, paragraphs: &str) -> String {
    shape(2, paragraphs).replace(
        "</p:nvSpPr>",
        &format!(r#"<p:nvPr><p:ph type="{kind}" idx="1"/></p:nvPr></p:nvSpPr>"#),
    )
}

fn alternate(choice: &str, fallback: &str) -> String {
    format!(
        r#"<compat:AlternateContent><compat:Choice Requires="eq">{choice}</compat:Choice>
        <compat:Fallback>{fallback}</compat:Fallback></compat:AlternateContent>"#
    )
}

fn equation() -> String {
    alternate(
        &shape(2, WORDS),
        &shape(2, "<a:p><a:r><a:t>   </a:t></a:r></a:p>"),
    )
}

fn export(shapes: &str) -> PptxStructuredContent {
    export_pptx_structured(&deck(shapes), &PptxExportOptions::default()).unwrap()
}

fn read(session: &DeckSession) -> PptxStructuredContent {
    session
        .export_structured(&Default::default())
        .unwrap()
        .unwrap()
        .content
}

fn markdown(content: &PptxStructuredContent) -> String {
    render_pptx_markdown(content, &PptxMarkdownOptions::default())
        .unwrap()
        .markdown
}

#[test]
fn choice_words_and_equations_keep_their_order_and_source_paths() {
    let content = export(&equation());
    let slide = &content.slides[0];
    let source = slide.provenance.as_ref().unwrap();
    let at = |path: &[u32]| PptxAnchor::SourcePart {
        part: source.part.clone(),
        part_sha256: source.part_sha256.clone(),
        path: path.to_vec(),
    };
    assert_eq!(slide.shapes.len(), 2);
    let choice = &slide.shapes[1];
    assert_eq!(choice.id, "s0.h0.c");
    assert_eq!(choice.kind, ExportShapeKind::Unknown);
    assert_eq!(choice.anchor, at(&[0, 0, 2, 0, 0]));
    let story = &choice.stories[0];
    assert_eq!(story.anchor, at(&[0, 0, 2, 0, 0, 2]));
    let first = &story.paragraphs[0];
    assert_eq!(first.anchor, at(&[0, 0, 2, 0, 0, 2, 2]));
    assert_eq!(first.alignment.as_deref(), Some("ctr"));
    assert!(matches!(&first.list, Some(ExportList::Bullet { character, .. }) if character == "*"));
    let plain = export(&shape(2, &WORDS.replace("<eq:m/>", "")));
    let original = &plain.slides[0].shapes[0].stories[0].paragraphs[0];
    assert_eq!(first.bullet_json, original.bullet_json);
    let equation = &first.runs[1];
    assert_eq!(equation.anchor, at(&[0, 0, 2, 0, 0, 2, 2, 2]));
    assert!(
        matches!(&equation.content, ExportRunKind::Unsupported { element } if element == "a14:m")
    );
    assert!(content.diagnostics.iter().any(|d| {
        d.code == ExportDiagnosticCode::UnsupportedContent
            && d.anchor.as_ref() == Some(&equation.anchor)
    }));
    let second = &story.paragraphs[1].runs;
    assert_eq!(second[0].anchor, at(&[0, 0, 2, 0, 0, 2, 3, 0]));
    assert!(matches!(&second[0].content, ExportRunKind::Text { text, .. } if text == "Next"));
    assert_eq!(second[1].content, ExportRunKind::LineBreak);
    assert!(matches!(&second[2].content, ExportRunKind::Field { text, .. } if text == "7"));
    let md = markdown(&content);
    assert_eq!(md.matches("pptx-unsupported:").count(), 1);
    assert!(md.contains(&format!("- First {MARKER} last")));
    assert!(md.contains("**Next**\\\n7"));
}

#[test]
fn choice_symbols_join_without_changing_source_text_or_exceeding_the_json_limit() {
    let prefix = "A\"".repeat(300);
    let lines = format!(
        r#"<a:p><a:r><a:t>{prefix}</a:t></a:r>
        <a:r><a:rPr><a:sym typeface="Wingdings"/></a:rPr><a:t>&#xF0E0;</a:t></a:r>
        <a:r><a:t> end</a:t></a:r><eq:m/>
        <a:fld id="f" type="custom"><a:rPr><a:latin typeface="Symbol"/></a:rPr>
        <a:t>a</a:t></a:fld></a:p>"#
    );
    let blank = r#"<a:p><a:r><a:rPr><a:sym typeface="Wingdings"/></a:rPr>
        <a:t>&#xF020;</a:t></a:r></a:p>"#;
    let bytes = deck(&alternate(&shape(2, &lines), &shape(2, blank)));
    let content = export_pptx_structured(&bytes, &Default::default()).unwrap();
    let runs = &content.slides[0].shapes[1].stories[0].paragraphs[0].runs;
    assert_eq!(runs.len(), 3);
    assert_eq!(
        runs[0].content,
        ExportRunKind::Text {
            text: format!("{prefix}\u{f0e0} end"),
            display_text: Some(format!("{prefix}→ end")),
        }
    );
    assert!(markdown(&content).contains(&format!("→ end{MARKER}α")));
    let limit = serde_json::to_vec(&content).unwrap().len() - 1;
    let options = PptxExportOptions {
        max_bytes: Some(limit as u32),
        ..Default::default()
    };
    let cut = export_pptx_structured(&bytes, &options).unwrap();
    assert!(cut.truncated);
    assert!(serde_json::to_vec(&cut).unwrap().len() <= limit);
}

#[test]
fn private_symbols_survive_word_edits_and_slide_and_row_copies() {
    let table = walk::tests::table_shape(2, false).replace(
        "<a:t>left 0</a:t>",
        r#"<a:rPr><a:sym typeface="Wingdings"/></a:rPr><a:t>&#xF0E0; more text</a:t>"#,
    );
    let session = DeckSession::open(&deck(&table), 1).unwrap();
    let slide = &session.snapshot().unwrap().slides[0];
    let shape = &slide.shapes[0];
    let story = &shape.text_stories[0];
    let ctx = crate::EditCtx::local("test");
    session
        .replace_text(&ctx, &story.id, 2, 6, "less", &Default::default())
        .unwrap();
    session.duplicate_slide(&ctx, &slide.id, 1).unwrap();
    session
        .insert_table_row(
            &ctx,
            &slide.id,
            &shape.id,
            0,
            crate::TableInsertPosition::After,
            &["\u{f0e0} more text".into(), String::new()],
        )
        .unwrap();
    let md = markdown(&read(&session));
    assert_eq!(md.matches("→ less text").count(), 2);
    assert!(md.contains("→ more text"));
}

#[test]
fn body_inherits_lists_alignment_and_marks_like_a_plain_shape() {
    let lines = r#"<a:p><a:r><a:t>Item</a:t></a:r><eq:m/></a:p>
        <a:p><a:pPr lvl="1"/><a:r><a:t>Four</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1"/><a:r><a:t>Five</a:t></a:r></a:p>
        <a:p><a:pPr lvl="2"/><a:r><a:t>Other</a:t></a:r></a:p>"#;
    let plain = export(&placeholder("body", &lines.replace("<eq:m/>", "")));
    let content = export(&alternate(&shape(2, lines), &placeholder("body", "<a:p/>")));
    let paragraphs = &content.slides[0].shapes[1].stories[0].paragraphs;
    assert_eq!(paragraphs[0].alignment.as_deref(), Some("r"));
    assert!(paragraphs.iter().all(|p| p.bullet_json.is_none()));
    assert!(content.diagnostics.iter().any(|d| {
        d.code == ExportDiagnosticCode::UnsupportedNumbering
            && d.anchor.as_ref() == Some(&paragraphs[3].anchor)
    }));
    let md = markdown(&content);
    assert!(md.contains(&format!("- **Item**{MARKER}")));
    assert!(md.contains("4. Four") && md.contains("5. Five"));
    assert_eq!(md.replace(MARKER, ""), markdown(&plain));
}

#[test]
fn title_choice_uses_the_fallback_placeholder() {
    let title = shape(2, "<a:p><a:r><a:t>Title</a:t></a:r><eq:m/></a:p>");
    let fallback = placeholder("title", "<a:p><a:r><a:t> </a:t></a:r></a:p>");
    let content = export(&alternate(&title, &fallback));
    let shapes = &content.slides[0].shapes;
    let plain = export(&fallback);
    assert_eq!(shapes[0].stories, plain.slides[0].shapes[0].stories);
    assert_eq!(shapes[1].placeholder, shapes[0].placeholder);
    let md = markdown(&content);
    assert_eq!(md.matches("### ").count(), 1);
    assert!(md.contains(&format!("### Title{MARKER}")));
}

#[test]
fn empty_choice_runs_neither_split_text_nor_make_a_heading() {
    let fallback = placeholder("title", "<a:p><a:r><a:t> </a:t></a:r></a:p>");
    for (text, heading) in [("Title", true), (" ", false)] {
        let runs = format!(
            r#"<a:p><a:r><a:t>{text}</a:t></a:r><a:r><a:rPr b="1"/><a:t></a:t></a:r>
            <a:r><a:t> </a:t></a:r><eq:m/></a:p>"#
        );
        let content = export(&alternate(&shape(2, &runs), &fallback));
        let paragraph = &content.slides[0].shapes[1].stories[0].paragraphs[0];
        assert_eq!(paragraph.runs.len(), 2);
        assert_eq!(markdown(&content).contains("### "), heading);
    }
}

#[test]
fn numbering_counts_the_equation_but_skips_the_blank_fallback_in_markdown() {
    let lines = r#"<a:p><a:pPr lvl="1"/><a:r><a:t>Four</a:t></a:r></a:p>
        <a:p><a:pPr lvl="1"/><eq:m/></a:p>
        <a:p><a:pPr lvl="1"/><a:r><a:t>Six</a:t></a:r></a:p>"#;
    let blank = r#"<a:p><a:pPr lvl="1"/><a:r><a:t> </a:t></a:r></a:p>"#;
    let content = export(&alternate(&shape(2, lines), &placeholder("body", blank)));
    let fallback = &content.slides[0].shapes[0].stories[0].paragraphs[0];
    assert!(matches!(
        fallback.list,
        Some(ExportList::Number { value: 4, .. })
    ));
    let md = markdown(&content);
    assert_eq!(md.matches("4. ").count(), 1);
    assert!(md.contains("4. Four"));
    assert!(md.contains(&format!("5. {MARKER}")));
    assert!(md.contains("6. Six"));
}

#[test]
fn group_visibility_and_other_shape_addresses_follow_the_fallback() {
    let group = |middle: &str, hidden: bool| {
        let before = shape(3, "<a:p><a:r><a:t>Before</a:t></a:r></a:p>");
        let after = shape(4, "<a:p><a:r><a:t>After</a:t></a:r></a:p>");
        format!(
            r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group" hidden="{hidden}"/></p:nvGrpSpPr>
            <p:grpSpPr/>{before}{middle}{after}</p:grpSp>"#
        )
    };
    let wrapped = export(&group(&equation(), false));
    let plain = export(&group(&shape(2, "<a:p/>"), false));
    let children = &wrapped.slides[0].shapes[0].children;
    assert_eq!(children[2].id, "s0.h0.h1.c");
    for (index, original) in plain.slides[0].shapes[0].children.iter().enumerate() {
        let current = &children[if index == 2 { 3 } else { index }];
        assert_eq!(current.id, original.id);
        assert_eq!(current.anchor, original.anchor);
        if index != 1 {
            assert_eq!(current.stories, original.stories);
        }
    }
    let md = markdown(&wrapped);
    let at = md.find(&format!("First {MARKER} last")).unwrap();
    assert!(md.find("Before").unwrap() < at && at < md.find("After").unwrap());
    let hidden = group(&equation(), true);
    assert!(export(&hidden).slides[0].shapes.is_empty());
    let options = PptxExportOptions {
        include_hidden_shapes: Some(true),
        ..Default::default()
    };
    let shown = export_pptx_structured(&deck(&hidden), &options).unwrap();
    assert!(shown.slides[0].shapes[0].children[2].hidden);
}

const MATH: &str = "http://schemas.openxmlformats.org/officeDocument/2006/math";
const SQUARE: &str = r#"<m:sSup><m:e><m:r><a:rPr lang="en-US" i="1"/><m:t>x</m:t></m:r></m:e>
    <m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup>"#;

fn math(content: &str) -> String {
    format!(r#"<eq:m><m:oMath xmlns:m="{MATH}">{content}</m:oMath></eq:m>"#)
}

fn line(text: &str) -> String {
    format!("<a:r><a:t>{text}</a:t></a:r>")
}

/// A shape whose choice holds `paragraphs` and whose fallback is blank.
fn choice(paragraphs: &str) -> PptxStructuredContent {
    export(&alternate(
        &shape(2, paragraphs),
        &shape(2, "<a:p><a:r><a:t> </a:t></a:r></a:p>"),
    ))
}

#[test]
fn equations_are_latex_between_their_words() {
    let square = math(SQUARE);
    let display = format!(
        r#"<eq:m><m:oMathPara xmlns:m="{MATH}"><m:oMath><m:f><m:num><m:r><m:t>a</m:t></m:r></m:num>
        <m:den><m:r><m:t>b</m:t></m:r></m:den></m:f></m:oMath></m:oMathPara></eq:m>"#
    );
    let content = choice(&format!(
        "<a:p>{}{square}{}</a:p><a:p>{display}</a:p><a:p>{}</a:p>",
        line("f"),
        line("2 costs $5"),
        line("$1 and $2"),
    ));
    let paragraphs = &content.slides[0].shapes[1].stories[0].paragraphs;
    assert_eq!(
        paragraphs[0].runs[1].content,
        ExportRunKind::Equation {
            latex: Some("x^{2}".to_owned()),
            text: "x2".to_owned(),
            display: false,
        }
    );
    assert!(matches!(
        &paragraphs[1].runs[0].content,
        ExportRunKind::Equation { latex: Some(latex), display: true, .. } if latex == r"\frac{a}{b}"
    ));
    assert!(!content.diagnostics.iter().any(equation_diagnostic));
    let md = markdown(&content);
    assert!(md.contains(r"f $x^{2}$ 2 costs \$5"), "{md}");
    assert!(md.contains("\n$$\\frac{a}{b}$$\n"), "{md}");
    assert!(md.contains("$1 and $2"), "{md}");
}

#[test]
fn an_equation_without_latex_keeps_its_letters_and_its_note() {
    let sign = math("<m:r><m:t>&#x2061;</m:t></m:r>");
    let content = choice(&format!("<a:p>{}{sign}</a:p>", line("$5")));
    let run = &content.slides[0].shapes[1].stories[0].paragraphs[0].runs[1];
    assert!(matches!(
        &run.content,
        ExportRunKind::Equation { latex: None, .. }
    ));
    assert_eq!(
        content
            .diagnostics
            .iter()
            .filter(|d| equation_diagnostic(d))
            .count(),
        1
    );
    let md = markdown(&content);
    assert!(md.contains(&format!("$5{MARKER}\u{2061}")), "{md}");
}

#[test]
fn only_one_equation_of_the_math_namespace_is_read() {
    let strict = "http://purl.oclc.org/ooxml/officeDocument/math";
    let equation = |uri: &str| {
        format!(r#"<eq:m xmlns:q="{uri}"><q:oMath><q:r><q:t>x</q:t></q:r></q:oMath></eq:m>"#)
    };
    let two = math("").replace("</eq:m>", "<eq:m/></eq:m>");
    for (source, read) in [
        (equation(MATH), true),
        (equation(strict), true),
        (equation("urn:other"), false),
        (two, false),
        (math(""), false),
    ] {
        let content = choice(&format!("<a:p>{source}</a:p>"));
        let run = &content.slides[0].shapes[1].stories[0].paragraphs[0].runs[0];
        match &run.content {
            ExportRunKind::Equation { latex, .. } => {
                assert!(read && latex.as_deref() == Some("x"), "{source}");
            }
            content => assert!(
                !read
                    && matches!(content, ExportRunKind::Unsupported { element } if element == "a14:m"),
                "{source}"
            ),
        }
        assert_eq!(content.diagnostics.iter().any(equation_diagnostic), !read);
    }
}

#[test]
fn an_equation_joins_a_heading_but_makes_none() {
    let fallback = placeholder("title", "<a:p><a:r><a:t> </a:t></a:r></a:p>");
    for (words, expected) in [("Area", "### Area $x^{2}$\n"), ("", "\n$x^{2}$\n")] {
        let title = format!("<a:p>{}{}</a:p>", line(words), math(SQUARE));
        let md = markdown(&export(&alternate(&shape(2, &title), &fallback)));
        assert!(md.contains(expected), "{md}");
    }
}

fn equation_table() -> String {
    let table = |rows: [[&str; 2]; 2]| {
        let mut cells = String::new();
        for row in rows {
            cells.push_str(r#"<a:tr h="300000">"#);
            for runs in row {
                cells.push_str(&format!(
                    r#"<a:tc><a:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"/></a:lstStyle>
                    <a:p>{runs}</a:p></a:txBody></a:tc>"#
                ));
            }
            cells.push_str("</a:tr>");
        }
        format!(
            r#"<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/></p:nvGraphicFramePr>
            <p:xfrm/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
            <a:tbl><a:tblGrid><a:gridCol w="2000000"/><a:gridCol w="2000000"/></a:tblGrid>
            {cells}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>"#
        )
    };
    let neighbor = "<a:r><a:t>Neighbor</a:t></a:r>";
    let filled = "<a:r><a:t>Filled</a:t></a:r>";
    let choice = table([
        [neighbor, "<a:r><a:t>Kept</a:t></a:r><eq:m/>"],
        ["<a:r><a:t>Skip</a:t></a:r>", &format!("{filled}<eq:m/>")],
    ]);
    let fallback = table([[neighbor, ""], ["", filled]]);
    alternate(&choice, &fallback)
}

#[test]
fn each_equation_cell_uses_its_own_fallback() {
    let content = export(&equation_table());
    assert!(content.slides[0].shapes[0].table.is_some());
    let stories = &content.slides[0].shapes[1].stories;
    assert_eq!(stories.len(), 2);
    assert_eq!(stories[0].paragraphs[0].alignment.as_deref(), Some("ctr"));
    assert_eq!(stories[1].paragraphs[0].runs.len(), 1);
    let md = markdown(&content);
    assert!(md.contains(&format!("Kept{MARKER}")));
    assert_eq!(md.matches("Neighbor").count(), 1);
    assert_eq!(md.matches("Filled").count(), 1);
    assert!(!md.contains("Skip"));
    assert_eq!(md.matches(MARKER).count(), 2);
}

#[test]
fn lists_of_two_equation_cells_stay_apart() {
    let filled = "<a:p><a:r><a:t>Filled</a:t></a:r></a:p>";
    let mut shapes = equation_table().replace(filled, "<a:p/>");
    for (text, level) in [("Kept", 0), ("Filled", 2)] {
        let runs = format!("<a:r><a:t>{text}</a:t></a:r><eq:m/>");
        let item = format!(r#"<a:p><a:pPr lvl="{level}"><a:buChar char="•"/></a:pPr>{runs}"#);
        shapes = shapes.replace(&format!("<a:p>{runs}"), &item);
    }
    let options = PptxMarkdownOptions {
        block_markers: Some(false),
        ..Default::default()
    };
    let md = render_pptx_markdown(&export(&shapes), &options)
        .unwrap()
        .markdown;
    assert!(
        md.ends_with(&format!("\n- Kept{MARKER}\n* Filled{MARKER}\n")),
        "{md}"
    );
}

fn long_equation_table() -> String {
    let fallback = walk::tests::table_shape(20, false);
    let choice = fallback.replace("<a:r><a:t>right 19</a:t></a:r>", "<eq:m/>");
    alternate(&choice, &fallback)
}

fn equation_diagnostic(d: &ExportDiagnostic) -> bool {
    d.code == ExportDiagnosticCode::UnsupportedContent
        && matches!(d.anchor, Some(PptxAnchor::SourcePart { .. }))
}

#[test]
fn cutting_a_duplicate_table_keeps_the_original_equation_diagnostic() {
    let session = DeckSession::open(&deck(&long_equation_table()), 1).unwrap();
    let first = read(&session);
    let note = first
        .diagnostics
        .iter()
        .find(|d| equation_diagnostic(d))
        .unwrap();
    let slide = &session.snapshot().unwrap().slides[0];
    let ctx = crate::EditCtx::local("test");
    session.duplicate_slide(&ctx, &slide.id, 1).unwrap();
    let options = PptxMarkdownOptions {
        max_bytes: Some(markdown(&first).len() as u32 + 1_024),
        ..Default::default()
    };
    let cut = render_pptx_markdown(&read(&session), &options).unwrap();
    assert!(cut.truncated);
    assert_eq!(cut.markdown.matches("right 0").count(), 2);
    assert_eq!(cut.markdown.matches(MARKER).count(), 1);
    assert!(cut.diagnostics.contains(note));
}

#[test]
fn a_shape_shown_whole_keeps_the_diagnostic_of_an_equation_that_does_not_fit() {
    let first = shape(
        7,
        &format!("<a:p><a:r><a:t>{}</a:t></a:r></a:p>", "x".repeat(1_024)),
    );
    let live = shape(2, "<a:p><a:r><a:t>Live</a:t></a:r></a:p>");
    let text = alternate(&shape(2, "<a:p><eq:m/></a:p>"), &live);
    for (shapes, last) in [(long_equation_table(), "right 19"), (text, "Live")] {
        let content = export(&(first.clone() + &shapes));
        let options = PptxMarkdownOptions {
            max_bytes: markdown(&content).find(MARKER).map(|at| at as u32),
            ..Default::default()
        };
        let cut = render_pptx_markdown(&content, &options).unwrap();
        assert!(cut.truncated && cut.markdown.contains(last));
        assert!(!cut.markdown.contains(MARKER));
        let notes = cut.diagnostics.iter().filter(|d| equation_diagnostic(d));
        assert_eq!(notes.count(), 1);
    }
}

#[test]
fn a_table_cut_keeps_its_equation_diagnostics_but_not_those_of_later_shapes() {
    let table = long_equation_table();
    let later = alternate(&shape(4, "<a:p><eq:m/></a:p>"), &shape(4, "<a:p/>"));
    let bytes = deck(&format!(
        r#"<p:grpSp><p:nvGrpSpPr><p:cNvPr id="5" name="Group"/></p:nvGrpSpPr>
        <p:grpSpPr/>{table}
        <p:pic><p:nvPicPr><p:cNvPr id="3" name="Pic" descr="Logo"/></p:nvPicPr></p:pic>
        {later}</p:grpSp>"#
    ));
    let full = export_pptx_markdown(&bytes, &Default::default()).unwrap();
    assert!(full.markdown.contains("![Logo]()"));
    let equations = full.diagnostics.iter().filter(|d| equation_diagnostic(d));
    assert_eq!(equations.count(), 2);
    let image = ExportDiagnosticCode::ImageDataOmitted;
    assert!(full.diagnostics.iter().any(|d| d.code == image));
    let content = export_pptx_structured(&bytes, &Default::default()).unwrap();
    let options = PptxMarkdownOptions {
        max_bytes: Some(1_024),
        ..Default::default()
    };
    let cut = render_pptx_markdown(&content, &options).unwrap();
    assert!(cut.truncated && cut.markdown.contains("right 0"));
    assert!(!cut.markdown.contains("Logo") && !cut.markdown.contains(MARKER));
    assert!(!cut.diagnostics.iter().any(|d| d.code == image));
    let mut equations = cut.diagnostics.iter().filter(|d| equation_diagnostic(d));
    let table = full.diagnostics.iter().find(|d| equation_diagnostic(d));
    assert_eq!(equations.next(), table);
    assert_eq!(equations.next(), None);
}

#[test]
fn a_merged_away_cell_adds_no_equation() {
    let table = equation_table();
    let mut cells = table.split("<a:tc>");
    let mut merged = cells.next().unwrap().to_owned();
    for (index, cell) in cells.enumerate() {
        merged.push_str(match index % 4 {
            1 => r#"<a:tc rowSpan="2">"#,
            3 => r#"<a:tc vMerge="1">"#,
            _ => "<a:tc>",
        });
        merged.push_str(cell);
    }
    let content = export(&merged);
    assert_eq!(content.slides[0].shapes[1].stories.len(), 1);
    let md = markdown(&content);
    assert!(md.contains(&format!("Kept{MARKER}")) && !md.contains("Filled"));
}

#[test]
fn equations_follow_original_cells_through_row_edits() {
    let session = DeckSession::open(&deck(&equation_table()), 1).unwrap();
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let shape = &slide.shapes[0].id;
    let ctx = crate::EditCtx::local("test");
    session
        .insert_table_row(
            &ctx,
            &slide.id,
            shape,
            0,
            crate::TableInsertPosition::Before,
            &[String::new(), "New".into()],
        )
        .unwrap();
    let md = markdown(&read(&session));
    assert!(md.contains(&format!("Kept{MARKER}")));
    assert_eq!(md.matches("Filled").count(), 1);
    assert_eq!(md.matches(MARKER).count(), 2);

    session.delete_table_row(&ctx, &slide.id, shape, 0).unwrap();
    session.delete_table_row(&ctx, &slide.id, shape, 0).unwrap();
    let md = markdown(&read(&session));
    assert!(!md.contains("Kept"));
    assert_eq!(md.matches("Filled").count(), 1);
    assert_eq!(md.matches(MARKER).count(), 1);
    session
        .delete_table_column(&ctx, &slide.id, shape, 1)
        .unwrap();
    assert_eq!(read(&session).slides[0].shapes.len(), 1);
}

#[test]
fn a_filled_title_only_adds_the_equation_marker() {
    let fallback = placeholder("title", "<a:p><a:r><a:t>Live</a:t></a:r></a:p>");
    let content = export(&alternate(&shape(2, WORDS), &fallback));
    let paragraphs = &content.slides[0].shapes[1].stories[0].paragraphs;
    assert_eq!(paragraphs.len(), 1);
    assert_eq!(paragraphs[0].runs.len(), 1);
    assert!(paragraphs[0].list.is_none());
    let md = markdown(&content);
    assert_eq!(md.matches("### ").count(), 1);
    assert!(md.contains("### Live") && md.contains(MARKER));
}

#[test]
fn clearing_fallback_text_does_not_restore_choice_words() {
    let fallback = shape(2, "<a:p><a:r><a:t>First</a:t></a:r></a:p>");
    let session = DeckSession::open(&deck(&alternate(&shape(2, WORDS), &fallback)), 1).unwrap();
    let snapshot = session.snapshot().unwrap();
    let story = &snapshot.slides[0].shapes[0].text_stories[0];
    session
        .delete_text(&crate::EditCtx::local("test"), &story.id, 0, 5)
        .unwrap();
    let md = markdown(&read(&session));
    assert!(md.contains(MARKER));
    assert!(!md.contains("First") && !md.contains("Next"));
}

#[test]
fn source_anchors_must_belong_to_their_parent_and_increase_in_order() {
    let content = export(&equation());
    let fallback = &content.slides[0].shapes[0].stories[0];
    let mut broken = content.clone();
    let run = &mut broken.slides[0].shapes[1].stories[0].paragraphs[0].runs[0];
    if let PptxAnchor::SourcePart { part_sha256, .. } = &mut run.anchor {
        part_sha256.clear();
    }
    let rejected = |content: &PptxStructuredContent| {
        assert_eq!(
            render_pptx_markdown(content, &PptxMarkdownOptions::default())
                .unwrap_err()
                .code,
            ExportFailureCode::InvalidContent
        );
    };
    rejected(&broken);
    let mut broken = content.clone();
    broken.slides[0].shapes[1].stories[0].paragraphs[0].anchor = fallback.anchor.clone();
    rejected(&broken);
    let mut broken = content.clone();
    let story = broken.slides[0].shapes[1].stories.remove(0);
    broken.slides[0].shapes[0].stories[0] = story;
    rejected(&broken);
    let mut broken = content.clone();
    broken.slides[0].shapes[1].stories[0].paragraphs.swap(0, 1);
    rejected(&broken);
    let mut broken = export(&equation_table());
    let mut table = broken.slides[0].shapes[0].table.take().unwrap();
    let choice = &mut broken.slides[0].shapes[1];
    table.rows.truncate(1);
    table.rows[0].cells.truncate(1);
    let cell = &mut table.rows[0].cells[0];
    let story = choice.stories.remove(0);
    cell.anchor = story.anchor.clone();
    cell.story = Some(story);
    choice.table = Some(table);
    rejected(&broken);
    let mut broken = content;
    let runs = &mut broken.slides[0].shapes[1].stories[0].paragraphs[0].runs;
    runs.swap(0, 1);
    rejected(&broken);
    let runs = &mut broken.slides[0].shapes[1].stories[0].paragraphs[0].runs;
    runs[1].anchor = runs[0].anchor.clone();
    rejected(&broken);
}

#[test]
fn choices_accept_strict_and_reject_unrelated_namespaces() {
    let strict = export_pptx_structured(&package(&equation(), true), &Default::default()).unwrap();
    let md = markdown(&strict);
    assert!(md.contains(MARKER));
    assert_eq!(md, markdown(&export(&equation())));
    for other in [
        equation().replace("<eq:m/>", r#"<eq:m xmlns:eq="urn:other"/>"#),
        equation().replace(r#"Requires="eq""#, r#"Requires="a""#),
    ] {
        assert_eq!(export(&other).slides[0].shapes.len(), 1);
    }
}

#[test]
fn unequal_shape_counts_do_not_pair_a_prefix() {
    let choice = shape(2, WORDS);
    let fallback = shape(2, "<a:p/>");
    let extra = shape(3, "<a:p/>");
    for shapes in [
        alternate(&format!("{choice}{extra}"), &fallback),
        alternate(&choice, &format!("{fallback}{extra}")),
    ] {
        let content = export(&shapes);
        assert!(
            content.slides[0]
                .shapes
                .iter()
                .all(|s| s.kind == ExportShapeKind::Shape)
        );
        assert!(!markdown(&content).contains(MARKER));
    }
}

#[test]
fn live_and_duplicated_slides_need_a_matching_shape_and_source_bytes() {
    let session = DeckSession::open(&deck(&equation()), 1).unwrap();
    let joined = DeckSession::open_from_update(&session.encode_state_as_update_v1(), 2).unwrap();
    let joined = read(&joined);
    assert_eq!(joined.slides[0].shapes.len(), 1);
    assert!(!markdown(&joined).contains(MARKER));
    let live = read(&session);
    assert!(markdown(&live).contains(&format!("First {MARKER} last")));
    let snapshot = session.snapshot().unwrap();
    let slide = &snapshot.slides[0];
    let ctx = crate::EditCtx::local("test");
    session.duplicate_slide(&ctx, &slide.id, 1).unwrap();
    let duplicated = read(&session);
    let copy = &duplicated.slides[1].shapes[1];
    assert_eq!(copy.id, "s1.h0.c");
    assert_eq!(copy.anchor, live.slides[0].shapes[1].anchor);
    assert_eq!(markdown(&duplicated).matches(MARKER).count(), 2);
    session
        .remove_shape(&ctx, &slide.id, &slide.shapes[0].id)
        .unwrap();
    let deleted = read(&session);
    assert!(deleted.slides[0].shapes.is_empty());
    assert_eq!(markdown(&deleted).matches(MARKER).count(), 1);
}

#[test]
fn choice_paragraphs_fit_the_export_limits() {
    let bytes = deck(&equation());
    let blocks = PptxExportOptions {
        max_blocks: Some(5),
        ..Default::default()
    };
    let limit = PptxExportOptions {
        max_bytes: Some(3072),
        ..Default::default()
    };
    for options in [blocks, limit] {
        let content = export_pptx_structured(&bytes, &options).unwrap();
        assert!(content.truncated);
        if let Some(limit) = options.max_bytes {
            assert!(serde_json::to_vec(&content).unwrap().len() <= limit as usize);
        }
        markdown(&content);
    }
}
