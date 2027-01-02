//! The stored texts as literals, and what their reader refuses.

use std::collections::BTreeMap;

use crate::old_text::{OldText, ReadOldText, from_text, to_checked_text, to_text};
use crate::*;

fn both<T: OldText + ReadOldText + PartialEq + std::fmt::Debug>(value: T, text: &str) {
    assert_eq!(to_text(&value), text);
    assert_eq!(from_text::<T>(text).as_ref(), Ok(&value));
    assert_eq!(to_checked_text(&value).as_deref(), Ok(text));
}

#[test]
fn numbers_and_texts_keep_their_spelling() {
    for (number, text) in [
        (0.0, "0.0"),
        (-0.0, "-0.0"),
        (11.0, "11.0"),
        (-0.249977111117893, "-0.249977111117893"),
        (1e15, "1000000000000000.0"),
        (1e16, "1e+16"),
        (1.5e300, "1.5e+300"),
        (1e-4, "0.0001"),
        (1.25e-5, "0.0000125"),
        (1e-6, "1e-6"),
        (5e-324, "5e-324"),
        (f64::MAX, "1.7976931348623157e+308"),
        (129.0 / 2_097_152.0, "0.00006151199340820312"),
        (33.0 / 4_194_304.0, "7.867813110351562e-6"),
        (5.0 / 8_388_608.0, "5.960464477539062e-7"),
        (1.0 / 33_554_432.0, "2.9802322387695312e-8"),
    ] {
        both(number, text);
    }
    for number in [f64::NAN, f64::INFINITY] {
        assert_eq!(to_text(&number), "null");
        assert!(to_checked_text(&number).is_err());
    }
    both(
        "\"\\/\u{8}\u{c}\n\r\t\u{1f}\u{7f}é😀".to_owned(),
        "\"\\\"\\\\/\\b\\f\\n\\r\\t\\u001f\u{7f}é😀\"",
    );
    for text in [r#""\/\u00e9\uD83D\ude00""#, " \t\r\n\"/é😀\" "] {
        assert_eq!(from_text::<String>(text).as_deref(), Ok("/é😀"));
    }
    both(
        BTreeMap::from([(3, None), (70, Some(1))]),
        r#"{"3":null,"70":1}"#,
    );
    both(vec![(7_u16, "a".to_owned())], r#"[[7,"a"]]"#);
    both(Vec::<u32>::new(), "[]");
}

#[test]
fn a_list_goes_in_parts_until_nobody_wants_more() {
    let values = vec!["x".repeat(1000); 20];
    let mut parts = Vec::new();
    values.feed(&mut |part| {
        parts.push(part.to_owned());
        true
    });
    assert!(parts.len() > 2 && parts.iter().all(|part| part.len() < 6000));
    assert_eq!(parts.concat(), to_text(&values));
    let mut taken = 0;
    values.feed(&mut |_| {
        taken += 1;
        false
    });
    assert_eq!(taken, 1);
}

#[test]
fn words_keep_their_spelling() {
    use BorderStyle as B;
    use HAlign as H;
    use PatternType as P;
    both(
        vec![DateSystem::V1900, DateSystem::V1904],
        r#"["V1900","V1904"]"#,
    );
    both(
        vec![
            H::General,
            H::Left,
            H::Center,
            H::Right,
            H::Fill,
            H::Justify,
            H::CenterContinuous,
            H::Distributed,
        ],
        r#"["General","Left","Center","Right","Fill","Justify","CenterContinuous","Distributed"]"#,
    );
    both(
        vec![
            VAlign::Top,
            VAlign::Center,
            VAlign::Bottom,
            VAlign::Justify,
            VAlign::Distributed,
        ],
        r#"["Top","Center","Bottom","Justify","Distributed"]"#,
    );
    both(
        vec![
            B::Thin,
            B::Medium,
            B::Thick,
            B::Dashed,
            B::Dotted,
            B::Double,
            B::Hair,
            B::MediumDashed,
            B::DashDot,
            B::MediumDashDot,
            B::DashDotDot,
            B::MediumDashDotDot,
            B::SlantDashDot,
        ],
        r#"["Thin","Medium","Thick","Dashed","Dotted","Double","Hair","MediumDashed","DashDot","MediumDashDot","DashDotDot","MediumDashDotDot","SlantDashDot"]"#,
    );
    both(
        vec![
            P::Gray125,
            P::Gray0625,
            P::MediumGray,
            P::DarkGray,
            P::LightGray,
            P::DarkHorizontal,
            P::DarkVertical,
            P::DarkDown,
            P::DarkUp,
            P::DarkGrid,
            P::DarkTrellis,
            P::LightHorizontal,
            P::LightVertical,
            P::LightDown,
            P::LightUp,
            P::LightGrid,
            P::LightTrellis,
        ],
        r#"["gray125","gray0625","mediumGray","darkGray","lightGray","darkHorizontal","darkVertical","darkDown","darkUp","darkGrid","darkTrellis","lightHorizontal","lightVertical","lightDown","lightUp","lightGrid","lightTrellis"]"#,
    );
    both(
        vec![
            RunUnderline::None,
            RunUnderline::Single,
            RunUnderline::Double,
            RunUnderline::SingleAccounting,
            RunUnderline::DoubleAccounting,
        ],
        r#"["none","single","double","singleAccounting","doubleAccounting"]"#,
    );
    both(
        vec![
            AnchorEditAs::TwoCell,
            AnchorEditAs::OneCell,
            AnchorEditAs::Absolute,
        ],
        r#"["twoCell","oneCell","absolute"]"#,
    );
    both(
        vec![
            ChartRefKind::SeriesName,
            ChartRefKind::Categories,
            ChartRefKind::Values,
            ChartRefKind::BubbleSize,
            ChartRefKind::Title,
            ChartRefKind::DataLabels,
            ChartRefKind::Other,
        ],
        r#"["seriesName","categories","values","bubbleSize","title","dataLabels","other"]"#,
    );
}

#[test]
fn a_stylesheet_keeps_its_text() {
    let mut model = Workbook::default();
    let styles = &mut model.styles;
    styles.fonts = vec![Font {
        size_pt: Some(11.0),
        ..Font::default()
    }];
    styles.fills = vec![Fill::None, Fill::Solid(Color::Indexed(64))];
    styles.borders = vec![Border::default()];
    styles.cell_xfs = vec![
        Xf::default(),
        Xf {
            fill: Some(1),
            protection: Some(Protection {
                locked: true,
                hidden: false,
            }),
            pivot_button: true,
            ..Xf::default()
        },
    ];
    styles.num_fmts = vec![(164, "0.0".into())];
    let bare = concat!(
        r#"{"fonts":[{"name":null,"size_pt":11.0,"bold":false,"italic":false,"underline":false,"strike":false,"color":null}],"#,
        r#""fills":["None",{"Solid":{"Indexed":64}}],"#,
        r#""borders":[{"left":null,"right":null,"top":null,"bottom":null}],"#,
        r#""cell_xfs":[{"font":null,"fill":null,"border":null,"num_fmt_id":null,"alignment":null},"#,
        r#"{"font":null,"fill":1,"border":null,"num_fmt_id":null,"alignment":null,"protection":{"locked":true,"hidden":false},"pivot_button":true}],"#,
        r##""num_fmts":[[164,"0.0"]],"theme":{"colors":["#000000","#ffffff","#44546a","#e7e6e6","#4472c4","#ed7d31","#a5a5a5","#ffc000","#5b9bd5","#70ad47","#0563c1","#954f72"]}"##,
    );
    let text = to_text(styles);
    assert_eq!(text, format!("{bare}}}"));
    assert_eq!(to_text(&from_text::<Stylesheet>(&text).unwrap()), text);
    styles.indexed_colors = vec!["#010203".into()];
    styles.dxfs = vec![DifferentialFormat {
        bold: Some(false),
        ..DifferentialFormat::default()
    }];
    let text = to_text(styles);
    assert_eq!(
        text,
        format!(r##"{bare},"indexed_colors":["#010203"],"dxfs":[{{"bold":false}}]}}"##)
    );
    assert_eq!(to_text(&from_text::<Stylesheet>(&text).unwrap()), text);
}

#[test]
fn what_is_only_written_keeps_its_text() {
    assert_eq!(
        to_text(&DefinedName {
            name: "Rate".into(),
            formula: "Data!$A$1".into(),
            local_sheet: Some(SheetId(2)),
            hidden: true,
        }),
        r#"{"name":"Rate","formula":"Data!$A$1","local_sheet":2,"hidden":true}"#
    );
    assert_eq!(
        to_text(&ColStyle {
            first: 1,
            last: 3,
            xf: 9,
        }),
        r#"{"first":1,"last":3,"xf":9}"#
    );
}

#[test]
fn damaged_texts_are_refused() {
    let refused = |text: &str, words: &str| {
        let error = from_text::<BorderEdge>(text).unwrap_err();
        assert!(error.contains(words), "{text}: {error}");
    };
    for text in [
        r#"{"style":"Thin","color":null}"#,
        r#"{"style":"Thin"}"#,
        " { \"more\" : [ { \"a\" : -1.5e+3 } , true ] , \"color\" : null , \"style\" : \"Thin\" } ",
    ] {
        assert!(from_text::<BorderEdge>(text).is_ok(), "{text}");
    }
    refused(r#"{"color":null}"#, "missing field `style`");
    refused(
        r#"{"style":"Thin","style":"Thin"}"#,
        "duplicate field `style`",
    );
    refused(r#"{"style":"thin"}"#, "unknown variant `thin`");
    refused(r#"{"style":"Thin"}x"#, "trailing characters");
    refused(r#"{"style":"Thin"} {}"#, "trailing characters");
    refused(r#"{"style":"Thin""#, "expected `}`");
    refused(r#"{"style":"Thin",}"#, "expected `\"`");
    refused(r#"{"style":"Thin" "color":null}"#, "expected `}`");
    refused(r#"{style:"Thin"}"#, "expected `\"`");
    refused("", "expected `{`");
    for number in ["01", "1.", ".5", "+1", "1e", "-", "0x1", "1e999", "NaN"] {
        assert!(from_text::<f64>(number).is_err(), "{number}");
    }
    for number in ["-0", "1.0", "1e2", "-1", "4294967296"] {
        assert!(from_text::<u32>(number).is_err(), "{number}");
    }
    for text in [
        "\"a",
        "\"\n\"",
        r#""\x""#,
        r#""\ud800""#,
        r#""\ud800\u0041""#,
        r#""\u00""#,
    ] {
        assert!(from_text::<String>(text).is_err(), "{text}");
    }
    for text in [
        r#"{"id":1}"#,
        r#"{"kind":"builtin","kind":"builtin","id":1}"#,
        r#"{"kind":"other"}"#,
    ] {
        assert!(from_text::<NumberFormat>(text).is_err(), "{text}");
    }
    for text in [
        r#"{"Rgb":"a","Indexed":1}"#,
        "{}",
        r#""Rgb""#,
        r#"{"Theme":{"idx":1,"tint":null}}"#,
    ] {
        assert!(from_text::<Color>(text).is_err(), "{text}");
    }
    let nested = |depth| {
        let lists = ["[", "]"].map(|bracket| bracket.repeat(depth));
        format!(r#"{{"style":"Thin","more":{}{}}}"#, lists[0], lists[1])
    };
    // A field nobody knows is read past at any depth, as `serde_json` does.
    let deep = nested(5_000);
    assert!(from_text::<BorderEdge>(&deep).is_ok());
    refused(&deep.replacen(']', "", 1), "expected `,`");
}

#[test]
fn a_long_unknown_word_is_cut_short_in_the_refusal() {
    let word = "é".repeat(1_000_000);
    let refusal = from_text::<HAlign>(&format!("\"{word}\"")).unwrap_err();
    assert!(
        refusal.contains("unknown variant `éé") && refusal.len() < 300,
        "{refusal}"
    );
}
