//! Our writer and reader beside serde: random values of every stored type, and their texts damaged
//! at random. Goes when serde goes. `ROUNDS` sets how many values each type gets.

use crate::old_text::{OldText, ReadOldText, from_text, to_text};
use crate::styles::*;
use crate::workbook::{
    AutoFilter, ColStyle, ConditionalFormatRule, ConditionalFormatting, DefinedName, Hyperlink,
};
use crate::*;
use serde::{Serialize, de::DeserializeOwned};
use serde_json::Value;
use std::collections::BTreeMap;

struct Dice(u64);

impl Dice {
    fn next(&mut self) -> u64 {
        self.0 ^= self.0 << 13;
        self.0 ^= self.0 >> 7;
        self.0 ^= self.0 << 17;
        self.0
    }

    fn below(&mut self, n: u64) -> u64 {
        (self.next() >> 11) % n
    }
}

trait Roll {
    fn roll(d: &mut Dice) -> Self;
}

impl Roll for bool {
    fn roll(d: &mut Dice) -> Self {
        d.below(2) == 1
    }
}

macro_rules! ints { ($($t:ty),+) => {$(impl Roll for $t { fn roll(d: &mut Dice) -> Self { match d.below(6) { 0 => 0, 1 => <$t>::MAX, 2 => <$t>::MIN, 3 => d.below(100) as $t, _ => d.next() as $t } } })+}; }
ints!(u8, u16, u32, u64, usize, i32, i64);
impl Roll for f64 {
    fn roll(d: &mut Dice) -> Self {
        match d.below(10) {
            0 => 0.0,
            1 => -0.0,
            2 => f64::from_bits(d.next()),
            3 => d.below(1000) as f64,
            4 => d.below(1_000_000) as f64 / 1e9,
            5 => (d.below(200) as f64 - 100.0) / 100.0,
            6 => 10f64.powi(d.below(40) as i32 - 20),
            7 => (d.below(1 << 53)) as f64 * 10f64.powi(d.below(12) as i32 - 6),
            8 => d.below(4096) as f64 / 2f64.powi(d.below(50) as i32),
            _ => d.below(1 << 50) as f64 / 7.0,
        }
    }
}

impl Roll for String {
    fn roll(d: &mut Dice) -> Self {
        (0..d.below(7))
            .map(|_| match d.below(9) {
                0 => '"',
                1 => '\\',
                2 => char::from(d.below(32) as u8),
                3 => '\u{7f}',
                4 => char::from_u32(d.below(0x11_0000) as u32).unwrap_or('\u{2028}'),
                5 => '/',
                6 => 'é',
                _ => char::from(b'a' + d.below(26) as u8),
            })
            .collect()
    }
}

impl<T: Roll> Roll for Option<T> {
    fn roll(d: &mut Dice) -> Self {
        bool::roll(d).then(|| T::roll(d))
    }
}

impl<T: Roll> Roll for Vec<T> {
    fn roll(d: &mut Dice) -> Self {
        (0..d.below(4)).map(|_| T::roll(d)).collect()
    }
}

impl<A: Roll, B: Roll> Roll for (A, B) {
    fn roll(d: &mut Dice) -> Self {
        (A::roll(d), B::roll(d))
    }
}

impl<T: Roll, const N: usize> Roll for [T; N] {
    fn roll(d: &mut Dice) -> Self {
        std::array::from_fn(|_| T::roll(d))
    }
}

impl<V: Roll> Roll for BTreeMap<u32, V> {
    fn roll(d: &mut Dice) -> Self {
        (0..d.below(4))
            .map(|_| (u32::roll(d), V::roll(d)))
            .collect()
    }
}

macro_rules! rec { ($($t:ident { $($f:ident),+ $(,)? })+) => {$(impl Roll for $t { fn roll(d: &mut Dice) -> Self { $(let $f = Roll::roll(d);)+ Self { $($f),+ } } })+}; }

macro_rules! words { ($($t:ident [$($v:ident),+ $(,)?])+) => {$(impl Roll for $t { fn roll(d: &mut Dice) -> Self { let all = [$(Self::$v),+]; let n = all.len() as u64; all.into_iter().nth(d.below(n) as usize).unwrap() } })+}; }

rec! {
    CellRef { row, col, abs_row, abs_col } CellRange { start, end }
    Hyperlink { range, external_target, location, tooltip, display }
    AutoFilter { range, raw_xml, source_count, filter_columns, has_sort_state }
    DefinedName { name, formula, local_sheet, hidden } ColStyle { first, last, xf }
    ConditionalFormatting { sqref, rules }
    ConditionalFormatRule { id, rule_type, operator, formulas, priority, dxf_id, format, raw_xml }
    DifferentialFormat { font_color, bold, italic, fill }
    SheetChart { part, drawing, anchor_index, anchor, refs, raw_xml } ChartRef { kind, formula }
    AnchorCell { col, col_off, row, row_off } AnchorExtent { cx, cy } AnchorPos { x, y }
    BorderEdge { style, color } Border { left, right, top, bottom }
    Alignment { h, v, wrap_text, shrink_to_fit, text_rotation, indent, relative_indent, justify_last_line, reading_order }
    Protection { locked, hidden } Theme { colors }
    Xf { font, fill, border, num_fmt_id, alignment, protection, xf_id, quote_prefix, pivot_button }
    Font { name, size_pt, bold, italic, underline, strike, color }
    CellFormat { font, fill, border, number_format, alignment, protection, xf_id, quote_prefix, pivot_button }
}

words! {
    DateSystem [V1900, V1904] AnchorEditAs [TwoCell, OneCell, Absolute]
    ChartRefKind [SeriesName, Categories, Values, BubbleSize, Title, DataLabels, Other]
    RunUnderline [None, Single, Double, SingleAccounting, DoubleAccounting]
    HAlign [General, Left, Center, Right, Fill, Justify, CenterContinuous, Distributed]
    VAlign [Top, Center, Bottom, Justify, Distributed]
    BorderStyle [Thin, Medium, Thick, Dashed, Dotted, Double, Hair, MediumDashed, DashDot, MediumDashDot, DashDotDot, MediumDashDotDot, SlantDashDot]
    PatternType [Gray125, Gray0625, MediumGray, DarkGray, LightGray, DarkHorizontal, DarkVertical, DarkDown, DarkUp, DarkGrid, DarkTrellis, LightHorizontal, LightVertical, LightDown, LightUp, LightGrid, LightTrellis]
}

impl Roll for SheetId {
    fn roll(d: &mut Dice) -> Self {
        SheetId(u32::roll(d))
    }
}

impl Roll for Color {
    fn roll(d: &mut Dice) -> Self {
        match d.below(4) {
            0 => Self::Rgb(Roll::roll(d)),
            1 => Self::Theme {
                idx: Roll::roll(d),
                tint: Roll::roll(d),
            },
            2 => Self::Indexed(Roll::roll(d)),
            _ => Self::Auto,
        }
    }
}

impl Roll for Fill {
    fn roll(d: &mut Dice) -> Self {
        match d.below(3) {
            0 => Self::None,
            1 => Self::Solid(Roll::roll(d)),
            _ => Self::Pattern {
                pattern: Roll::roll(d),
                fg: Roll::roll(d),
                bg: Roll::roll(d),
            },
        }
    }
}

impl Roll for NumberFormat {
    fn roll(d: &mut Dice) -> Self {
        if bool::roll(d) {
            Self::Builtin { id: Roll::roll(d) }
        } else {
            Self::Custom {
                pattern: Roll::roll(d),
            }
        }
    }
}

impl Roll for ChartAnchor {
    fn roll(d: &mut Dice) -> Self {
        match d.below(3) {
            0 => Self::TwoCell {
                from: Roll::roll(d),
                to: Roll::roll(d),
                edit_as: Roll::roll(d),
            },
            1 => Self::OneCell {
                from: Roll::roll(d),
                extent: Roll::roll(d),
            },
            _ => Self::Absolute {
                pos: Roll::roll(d),
                extent: Roll::roll(d),
            },
        }
    }
}

impl Roll for Stylesheet {
    fn roll(d: &mut Dice) -> Self {
        let mut s = crate::Workbook::default().styles;
        s.fonts = Roll::roll(d);
        s.fills = Roll::roll(d);
        s.borders = Roll::roll(d);
        s.cell_xfs = Roll::roll(d);
        s.num_fmts = Roll::roll(d);
        s.theme = Roll::roll(d);
        s.indexed_colors = Roll::roll(d);
        s.dxfs = Roll::roll(d);
        if bool::roll(d) {
            return s;
        }
        // the fields only the module itself can set
        let mut text = serde_json::to_string(&s).unwrap();
        text.pop();
        text.push_str(r#","format_sources":{"1":null,"70":3},"exact_style_indices":true,"released_xfs":[true,false]}"#);
        // serde does not read back the number it writes as null
        serde_json::from_str(&text).unwrap_or(s)
    }
}

fn same_text<T: Roll + OldText + Serialize>(d: &mut Dice) -> (T, String) {
    let value = T::roll(d);
    let text = serde_json::to_string(&value).unwrap();
    assert_eq!(to_text(&value), text);
    let mut parts = String::new();
    value.feed(&mut |part| {
        parts.push_str(part);
        true
    });
    assert_eq!(parts, text);
    (value, text)
}

/// What each of the two reads from `text`, in serde's spelling.
fn readings<T: OldText + ReadOldText + Serialize + DeserializeOwned>(
    text: &str,
) -> (Option<String>, Option<String>) {
    let theirs = serde_json::from_str::<T>(text).ok();
    let ours = from_text::<T>(text).ok();
    (
        theirs.map(|value| serde_json::to_string(&value).unwrap()),
        ours.map(|value| to_text(&value)),
    )
}

/// `text` with single bytes lost, added, changed or exchanged.
fn scratched(text: &str, d: &mut Dice) -> Option<String> {
    let mut bytes = text.as_bytes().to_vec();
    for _ in 0..=d.below(2) {
        if bytes.is_empty() {
            break;
        }
        let at = d.below(bytes.len() as u64) as usize;
        match d.below(5) {
            0 => {
                bytes.remove(at);
            }
            1 => bytes.insert(at, b"{}[],:\"\\0-.e1 ntf\n"[d.below(18) as usize]),
            2 => {
                let other = d.below(bytes.len() as u64) as usize;
                bytes.swap(at, other);
            }
            3 => bytes.truncate(at),
            _ => bytes[at] = b"0123456789-+.eE\" "[d.below(17) as usize],
        }
    }
    String::from_utf8(bytes).ok()
}

fn fields(value: &Value) -> usize {
    match value {
        Value::Object(entries) => entries.values().map(|value| 1 + fields(value)).sum(),
        Value::Array(entries) => entries.iter().map(fields).sum(),
        _ => 0,
    }
}

/// `value` with its fields in another order and spaced out, and field `at` of them doubled, lost,
/// joined by an unknown one or given another value.
fn rewritten(value: &Value, at: &mut usize, change: u64) -> String {
    match value {
        Value::Object(entries) => {
            let mut written = Vec::new();
            for (name, value) in entries {
                let hit = *at == 0;
                *at = at.wrapping_sub(1);
                let name = serde_json::to_string(name).unwrap();
                let entry = format!("{name} : {}", rewritten(value, at, change));
                if !hit {
                    written.push(entry);
                    continue;
                }
                match change {
                    0 => written.extend([entry.clone(), entry]),
                    1 => {}
                    2 => written.extend([entry, r#""zz":[{"a":1e5},null,"\n"]"#.to_owned()]),
                    _ => {
                        let other = ["null", "7", "-1", "0.5", "\"x\"", "true", "[1]", "{}"];
                        written.push(format!("{name}:{}", other[change as usize % 8]));
                    }
                }
            }
            format!("{{ {}\n}}", written.join(" ,\t"))
        }
        Value::Array(entries) => {
            let entries = entries.iter().map(|value| rewritten(value, at, change));
            format!("[{} ]", entries.collect::<Vec<_>>().join(","))
        }
        value => value.to_string(),
    }
}

fn beside<T: Roll + OldText + ReadOldText + Serialize + DeserializeOwned>(
    rounds: usize,
    d: &mut Dice,
) -> [usize; 2] {
    let [mut taken, mut only_serde] = [0; 2];
    for round in 0..rounds {
        let (_, text) = same_text::<T>(d);
        let (theirs, ours) = readings::<T>(&text);
        assert_eq!(ours, theirs, "{text}");
        if round % 4 != 0 {
            continue;
        }
        if let Some(text) = scratched(&text, d) {
            let (theirs, ours) = readings::<T>(&text);
            // serde also takes the fields of a record as a list
            assert!(
                ours.is_none() || ours == theirs,
                "{text}: {theirs:?} {ours:?}"
            );
            taken += usize::from(ours.is_some());
            only_serde += usize::from(theirs.is_some() && ours.is_none());
        }
        let value = serde_json::from_str::<Value>(&text).unwrap();
        let count = fields(&value) as u64;
        if count > 0 {
            let text = rewritten(&value, &mut (d.below(count) as usize), d.below(12));
            let (theirs, ours) = readings::<T>(&text);
            assert_eq!(ours, theirs, "{text}");
        }
    }
    [taken, only_serde]
}

#[test]
fn old_text_is_what_serde_writes_and_reads() {
    let rounds = std::env::var("ROUNDS").map_or(2_000, |rounds| rounds.parse().unwrap());
    let mut d = Dice(0x9e37_79b9_7f4a_7c15);
    macro_rules! both {
        ($($t:ty),+ $(,)?) => {$(
            let [taken, only_serde] = beside::<$t>(rounds, &mut d);
            println!("{}: damaged and read by both {taken}, by serde alone {only_serde}", stringify!($t));
        )+};
    }
    macro_rules! written {
        ($($t:ty),+ $(,)?) => {$(
            for _ in 0..rounds {
                same_text::<$t>(&mut d);
            }
        )+};
    }
    both!(
        f64, String, bool, u8, u16, u32, u64, i32, i64, usize, Option<f64>, Vec<String>,
        (u16, String), [String; 12], BTreeMap<u32, Option<u32>>, CellRef, CellRange, AutoFilter,
        Option<AutoFilter>, ConditionalFormatting, ConditionalFormatRule, DifferentialFormat,
        ChartRefKind, ChartAnchor, AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, BorderEdge,
        Border, BorderStyle, PatternType, Color, Fill, HAlign, VAlign, Alignment, Protection, Xf,
        Theme, NumberFormat, CellFormat, Font, RunUnderline, DateSystem, Stylesheet,
    );
    written!(
        BTreeMap<u32, u32>, Hyperlink, DefinedName, SheetChart, ChartRef, SheetId, ColStyle,
    );
}

#[test]
fn numbers_between_two_equally_near_ones_are_as_serde_writes_them() {
    let (mut checked, mut small) = (0, 0);
    for power in 1..60 {
        for part in (1..8192).step_by(2) {
            let number = f64::from(part) / 2f64.powi(power);
            for number in [number, -number] {
                let mut text = String::new();
                number.write_text(&mut text);
                assert_eq!(text, serde_json::to_string(&number).unwrap());
                checked += 1;
                let shortest = if (1e-5..1e-4).contains(&number.abs()) {
                    format!("{number}")
                } else {
                    format!("{number:?}")
                };
                small += usize::from(number.abs() < 1e-4 && text != shortest);
            }
        }
    }
    assert!(checked > 400_000 && small > 50, "{checked} {small}");
}
