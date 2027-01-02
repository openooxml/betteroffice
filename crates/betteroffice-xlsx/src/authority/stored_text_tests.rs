//! What a shared workbook stores as text, and the keys and fingerprints hashed from it, as the
//! releases wrote them.

use super::*;
use xlsx_model::{
    Alignment, AnchorCell, AutoFilter, Border, BorderEdge, BorderStyle, ChartRefKind, Color,
    ConditionalFormatRule, DifferentialFormat, Fill, Font, HAlign, PatternType, Protection,
    RunUnderline, VAlign, Xf,
};

fn at(a1: &str) -> CellRange {
    CellRange::parse_a1(a1).unwrap()
}

fn chart(part: &str, anchor: ChartAnchor, raw_xml: Option<&str>) -> SheetChart {
    SheetChart {
        part: part.into(),
        drawing: "xl/drawings/drawing1.xml".into(),
        anchor_index: 2,
        anchor,
        refs: [ChartRefKind::SeriesName, ChartRefKind::BubbleSize]
            .map(|kind| ChartRef {
                kind,
                formula: "Data!$A$1:$A$3".into(),
            })
            .into(),
        raw_xml: raw_xml.map(str::to_owned),
    }
}

fn link(range: &str, target: Option<&str>, location: Option<&str>, tip: &str) -> Hyperlink {
    Hyperlink {
        range: at(range),
        external_target: target.map(str::to_owned),
        location: location.map(str::to_owned),
        tooltip: Some(tip.into()),
        display: None,
    }
}

fn rule(id: &str, priority: u32) -> ConditionalFormatRule {
    ConditionalFormatRule {
        id: id.into(),
        rule_type: "expression".into(),
        operator: None,
        formulas: vec!["A1>\"x\"".into()],
        priority,
        dxf_id: None,
        format: DifferentialFormat::default(),
        raw_xml: None,
    }
}

fn workbook() -> WorkbookModel {
    let mut model = WorkbookModel {
        date_system: DateSystem::V1904,
        shared_strings: ["plain", "\"\\/\u{8}\u{c}\n\r\t\u{1}\u{7f}é\u{2028}😀", ""]
            .map(str::to_owned)
            .into(),
        defined_names: vec![
            DefinedName {
                name: "Rate".into(),
                formula: "Data!$A$1*2".into(),
                local_sheet: None,
                hidden: false,
            },
            DefinedName {
                name: "Own".into(),
                formula: "\"a\"".into(),
                local_sheet: Some(SheetId(0)),
                hidden: true,
            },
        ],
        ..WorkbookModel::default()
    };
    let styles = &mut model.styles;
    let theme = Color::Theme {
        idx: 4,
        tint: -0.249977111117893,
    };
    styles.fonts = vec![
        Font::default(),
        Font {
            name: Some("Aptos \"Narrow\"".into()),
            size_pt: Some(10.5),
            bold: true,
            italic: true,
            underline: RunUnderline::DoubleAccounting,
            strike: true,
            color: Some(theme),
        },
        Font {
            size_pt: Some(11.0),
            underline: RunUnderline::Single,
            color: Some(Color::Auto),
            ..Font::default()
        },
    ];
    styles.fills = vec![
        Fill::None,
        Fill::Solid(Color::Rgb("#ff0000".into())),
        Fill::Pattern {
            pattern: PatternType::LightUp,
            fg: Some(Color::Indexed(9)),
            bg: None,
        },
    ];
    styles.borders = vec![
        Border::default(),
        Border {
            left: Some(BorderEdge {
                style: BorderStyle::Thin,
                color: Some(Color::Rgb("#010203".into())),
            }),
            top: Some(BorderEdge {
                style: BorderStyle::MediumDashDot,
                color: None,
            }),
            ..Border::default()
        },
    ];
    styles.num_fmts = vec![(164, "0.0\" \\x\"".into())];
    styles.indexed_colors = vec!["#0a0b0c".into(), String::new()];
    styles.cell_xfs = vec![
        Xf::default(),
        Xf {
            font: Some(1),
            fill: Some(1),
            border: Some(1),
            num_fmt_id: Some(164),
            alignment: Some(Alignment {
                h: Some(HAlign::CenterContinuous),
                v: Some(VAlign::Top),
                wrap_text: true,
                shrink_to_fit: false,
                text_rotation: Some(255),
                indent: Some(3),
                relative_indent: Some(-2),
                justify_last_line: Some(true),
                reading_order: Some(1),
            }),
            protection: Some(Protection {
                locked: false,
                hidden: true,
            }),
            xf_id: Some(1),
            quote_prefix: true,
            pivot_button: true,
        },
        Xf {
            font: Some(2),
            fill: Some(2),
            num_fmt_id: Some(9),
            ..Xf::default()
        },
    ];
    let mut data = Sheet::new("Data");
    let cell = |value, style| Cell {
        value,
        formula: None,
        style,
    };
    data.set_cell(
        CellRef::new(0, 0),
        cell(CellValue::Number { value: 1.5 }, Some(1)),
    );
    data.set_cell(
        CellRef::new(1, 1),
        cell(
            CellValue::Text {
                value: "plain".into(),
            },
            Some(2),
        ),
    );
    data.col_widths = [(1, 12.5)].into();
    data.row_heights = [(2, 20.25)].into();
    data.col_styles = vec![
        ColStyle {
            first: 0,
            last: 2,
            xf: 1,
        },
        ColStyle {
            first: 4,
            last: 4,
            xf: 2,
        },
    ];
    data.row_styles = [(3, 1), (10, 2)].into();
    data.hyperlinks = vec![
        link("A1:B2", Some("https://example.com/?a=\"1\""), None, "go"),
        link("$C$3", None, Some("Data!A1"), "\n"),
    ];
    data.auto_filter = Some(AutoFilter {
        range: at("A1:C9"),
        raw_xml: Some("<autoFilter ref=\"A1:C9\"/>".into()),
        source_count: 1,
        filter_columns: vec![1, 2],
        has_sort_state: true,
    });
    data.conditional_formats = vec![ConditionalFormatting {
        sqref: "A1:A5 C1".into(),
        rules: vec![
            ConditionalFormatRule {
                rule_type: "cellIs".into(),
                operator: Some("greaterThan".into()),
                dxf_id: Some(0),
                format: DifferentialFormat {
                    font_color: Some("#9c0006".into()),
                    bold: Some(true),
                    italic: Some(false),
                    fill: Some("#ffc7ce".into()),
                },
                raw_xml: Some("<cfRule/>".into()),
                ..rule("0:0", 2)
            },
            rule("0:1", 1),
        ],
    }];
    let corner = |col, row_off| AnchorCell {
        col,
        col_off: -5,
        row: 7,
        row_off,
    };
    let extent = AnchorExtent { cx: 9, cy: 10 };
    data.charts = vec![
        chart(
            "xl/charts/chart1.xml",
            ChartAnchor::TwoCell {
                from: corner(0, 1),
                to: corner(3, 2),
                edit_as: AnchorEditAs::OneCell,
            },
            None,
        ),
        chart(
            "xl/charts/chart2.xml",
            ChartAnchor::OneCell {
                from: corner(1, 0),
                extent,
            },
            None,
        ),
        chart(
            "xl/charts/chart3.xml",
            ChartAnchor::Absolute {
                pos: AnchorPos { x: 7, y: -8 },
                extent,
            },
            Some("<c:chartSpace/>"),
        ),
    ];
    model.sheets = vec![data, Sheet::new("Empty")];
    model
}

#[test]
fn stored_texts_keys_and_fingerprints_stay_as_released() {
    let authority = WorkbookAuthority::from_model_with_client_id(&workbook(), 106).unwrap();
    let txn = authority.doc.transact();
    let mut stored = Vec::new();
    let formats = txn.get_map(CELL_FORMATS).unwrap();
    for (key, value) in formats.iter(&txn).collect::<BTreeMap<_, _>>() {
        stored.push(format!("{key} {}", value.cast::<String>().unwrap()));
    }
    for sheet in ["sheet:0", "sheet:1"] {
        let map = txn.get_map(SHEETS).unwrap().get(&txn, sheet).unwrap();
        let map = map.cast::<MapRef>().unwrap();
        for key in [HYPERLINKS, AUTO_FILTER, CONDITIONAL_FORMATS, CHARTS] {
            if let Some(text) = map.get(&txn, key) {
                stored.push(format!("{sheet} {key} {}", text.cast::<String>().unwrap()));
            }
        }
    }
    stored.push(format!("base {}", authority.base.fingerprint));
    let mut accepted = Vec::new();
    for (version, hashes) in authority.base.fingerprints.iter() {
        accepted.extend(hashes.iter().map(|hash| format!("{version} {hash}")));
    }
    let digest = Sha256::digest(accepted.join("\n"));
    stored.push(format!("accepted {} {digest:x}", accepted.len()));
    let stored = stored.join("\n");
    assert_eq!(stored, RELEASED.trim(), "\n{stored}\n");
}

const RELEASED: &str = r###"
16862629a17e6c65c95e7a3f0d207922748d00c7f47ba07dc339f4e4b6956f0a {"font":{"name":null,"size_pt":null,"bold":false,"italic":false,"underline":false,"strike":false,"color":null},"fill":"None","border":{"left":null,"right":null,"top":null,"bottom":null},"numberFormat":{"kind":"builtin","id":0},"alignment":{"h":null,"v":null,"wrap_text":false,"shrink_to_fit":false},"source_xf":0}
1c86d4449584c4de1167af77546bc219b747352ddb82668cda3f9b2105f50b58 {"font":{"name":"Aptos \"Narrow\"","size_pt":10.5,"bold":true,"italic":true,"underline":true,"underline_style":"doubleAccounting","strike":true,"color":{"Theme":{"idx":4,"tint":-0.249977111117893}}},"fill":{"Solid":{"Rgb":"#ff0000"}},"border":{"left":{"style":"Thin","color":{"Rgb":"#010203"}},"right":null,"top":{"style":"MediumDashDot","color":null},"bottom":null},"numberFormat":{"kind":"custom","pattern":"0.0\" \\x\""},"alignment":{"h":"CenterContinuous","v":"Top","wrap_text":true,"shrink_to_fit":false,"text_rotation":255,"indent":3,"relative_indent":-2,"justify_last_line":true,"reading_order":1},"protection":{"locked":false,"hidden":true},"xfId":1,"quotePrefix":true,"pivotButton":true,"source_xf":1}
5802d628dc7476851ae4aaacb15f3e5b8c59db99416e7578d82d8d7ce7ebefe6 {"font":{"name":null,"size_pt":null,"bold":false,"italic":false,"underline":false,"strike":false,"color":null},"fill":"None","border":{"left":null,"right":null,"top":null,"bottom":null},"numberFormat":{"kind":"builtin","id":0},"alignment":{"h":null,"v":null,"wrap_text":false,"shrink_to_fit":false}}
9cecbc63bcfa0350d5336adfb36909ef8130d83f756a716c2de82921706611f6 {"font":{"name":null,"size_pt":11.0,"bold":false,"italic":false,"underline":true,"strike":false,"color":"Auto"},"fill":{"Pattern":{"pattern":"lightUp","fg":{"Indexed":9},"bg":null}},"border":{"left":null,"right":null,"top":null,"bottom":null},"numberFormat":{"kind":"builtin","id":9},"alignment":{"h":null,"v":null,"wrap_text":false,"shrink_to_fit":false},"source_xf":2}
sheet:0 hyperlinks [{"range":{"start":{"row":0,"col":0},"end":{"row":1,"col":1}},"external_target":"https://example.com/?a=\"1\"","location":null,"tooltip":"go","display":null},{"range":{"start":{"row":2,"col":2,"abs_row":true,"abs_col":true},"end":{"row":2,"col":2,"abs_row":true,"abs_col":true}},"external_target":null,"location":"Data!A1","tooltip":"\n","display":null}]
sheet:0 autoFilter {"range":{"start":{"row":0,"col":0},"end":{"row":8,"col":2}},"raw_xml":"<autoFilter ref=\"A1:C9\"/>","source_count":1,"filter_columns":[1,2],"has_sort_state":true}
sheet:0 conditionalFormats [{"sqref":"A1:A5 C1","rules":[{"id":"0:0","type":"cellIs","operator":"greaterThan","formulas":["A1>\"x\""],"priority":2,"dxfId":0,"format":{"fontColor":"#9c0006","bold":true,"italic":false,"fill":"#ffc7ce"},"rawXml":"<cfRule/>"},{"id":"0:1","type":"expression","formulas":["A1>\"x\""],"priority":1,"format":{}}]}]
sheet:0 charts [{"part":"xl/charts/chart1.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":2,"anchor":{"kind":"twoCell","from":{"col":0,"colOff":-5,"row":7,"rowOff":1},"to":{"col":3,"colOff":-5,"row":7,"rowOff":2},"edit_as":"oneCell"},"refs":[{"kind":"seriesName","formula":"Data!$A$1:$A$3"},{"kind":"bubbleSize","formula":"Data!$A$1:$A$3"}]},{"part":"xl/charts/chart2.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":2,"anchor":{"kind":"oneCell","from":{"col":1,"colOff":-5,"row":7,"rowOff":0},"extent":{"cx":9,"cy":10}},"refs":[{"kind":"seriesName","formula":"Data!$A$1:$A$3"},{"kind":"bubbleSize","formula":"Data!$A$1:$A$3"}]},{"part":"xl/charts/chart3.xml","drawing":"xl/drawings/drawing1.xml","anchorIndex":2,"anchor":{"kind":"absolute","pos":{"x":7,"y":-8},"extent":{"cx":9,"cy":10}},"refs":[{"kind":"seriesName","formula":"Data!$A$1:$A$3"},{"kind":"bubbleSize","formula":"Data!$A$1:$A$3"}],"rawXml":"<c:chartSpace/>"}]
sheet:1 hyperlinks []
sheet:1 charts []
base xf-facets-pattern-fills-style-defaults:61f3028ffe6b79ffbe3755d9f7d0257371a7d53ab1fe86075ef74aa51831bbf1
accepted 44 c29f298f295c716570d7713ec0d4d4c1ff2f0d5f198dd19c294900afc4f05846
"###;
