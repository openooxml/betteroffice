//! List counters and marker templates shared by the render bridge and the structured export, so
//! both read the same marker for every list paragraph.

use std::collections::{BTreeMap, BTreeSet};
use std::sync::Arc;

use docx_parse::NumberingMap;
use yrs::Any;

use crate::bridge::{any_bool, any_str, value_number, value_string};
use crate::list_definitions::{
    CreatedListDefinition, ListIdentity, ListKind, numbered_level, resolve_list_identity,
};
use crate::paragraph_facts::shown_bullet;

/// The numbering levels OOXML defines, `0..=8`.
pub(crate) const LEVELS: usize = 9;

/// The largest level start honoured; larger starts are clamped.
const MAX_START: i64 = i32::MAX as i64;

/// The largest number Roman numerals write without overlines.
const MAX_ROMAN: i64 = 3_999;

/// A list number its level's format cannot write, such as a Roman numeral past 3,999.
#[derive(Clone, Debug, Eq, PartialEq)]
pub(crate) struct Unrenderable {
    pub value: i64,
    pub format: String,
    fallback: Option<String>,
}

/// List numbering carried across the whole story.
#[derive(Clone, Debug, Default, PartialEq)]
pub(crate) struct ListState {
    /// The current number of every level of each list, keyed by [`List::key`].
    pub(crate) counters: BTreeMap<String, Vec<i64>>,
    /// The `{numId}:{level}` pairs already numbered, so a `listStartOverride` read without
    /// definitions applies once rather than on every paragraph at that level.
    seen_num_ids: BTreeSet<String>,
    /// The document's numbering definitions, when the session retains them.
    numbering: Option<Arc<NumberingMap>>,
    /// The list definitions the editor created, by key.
    created: Arc<BTreeMap<String, CreatedListDefinition>>,
}

impl ListState {
    pub(crate) fn new(numbering: Option<Arc<NumberingMap>>) -> Self {
        Self {
            numbering,
            ..Self::default()
        }
    }

    /// This state over the list definitions the editor created as well.
    pub(crate) fn with_created(self, created: BTreeMap<String, CreatedListDefinition>) -> Self {
        Self {
            created: Arc::new(created),
            ..self
        }
    }

    /// The marker fonts of level `level` of the list the paragraph with `values` is on, which
    /// names it by `num_id`; a list the editor created defines none.
    pub(crate) fn marker_fonts(
        &self,
        values: &BTreeMap<String, Any>,
        num_id: f64,
        level: f64,
    ) -> Option<docx_parse::FontFamily> {
        if self.created_list(values).is_some() {
            return None;
        }
        self.numbering
            .as_ref()?
            .get_level(num_id, level)?
            .r_pr?
            .font_family
    }

    /// The definition of the list the editor created that the paragraph with `values` is on, and
    /// the paragraph's level, while that definition is present.
    pub(crate) fn created_list(
        &self,
        values: &BTreeMap<String, Any>,
    ) -> Option<(&CreatedListDefinition, f64)> {
        let Some(ListIdentity::Created { key, level }) = resolve_list_identity(values) else {
            return None;
        };
        Some((self.created.get(&key)?, level))
    }

    /// The left indent and the first-line indent, in twips, that the definition of the list the
    /// paragraph with `values` is on gives the paragraph's level, the first-line one with whether
    /// it hangs; `None` for what the definition leaves out. A list the editor created is indented
    /// as its saved definition is.
    pub(crate) fn level_indent(
        &self,
        values: &BTreeMap<String, Any>,
    ) -> (Option<f64>, Option<(f64, bool)>) {
        if let Some((definition, level)) = self.created_list(values) {
            let format = definition
                .kind
                .level_format(numbering_level(level).unwrap_or(0));
            let hanging = if format == "lowerRoman" { 180.0 } else { 360.0 };
            return (Some((level + 1.0) * 720.0), Some((-hanging, true)));
        }
        let properties = numbered_level(values)
            .and_then(|(num_id, level)| self.numbering.as_ref()?.get_level(num_id, level))
            .and_then(|level| level.p_pr);
        match properties {
            Some(properties) => (
                properties.indent_left,
                properties
                    .indent_first_line
                    .map(|first| (first, properties.hanging_indent.unwrap_or(false))),
            ),
            None => (None, None),
        }
    }

    pub(crate) fn first_picture_bullet(&self) -> Option<&docx_parse::numbering::PictureBulletSize> {
        self.numbering
            .as_ref()?
            .definitions
            .first_picture_bullet
            .as_ref()
    }

    /// Resolve the definition's bullet glyph, including symbol-font conversion.
    pub(crate) fn defined_bullet(&self, num_id: f64, level: f64) -> Option<String> {
        let rendering = docx_parse::compute_list_rendering(
            Some(num_id),
            Some(level),
            self.numbering.as_ref()?,
        )?;
        if !rendering.is_bullet {
            return None;
        }
        Some(shown_bullet(
            &rendering.marker,
            rendering.marker_font_family.as_deref(),
        ))
        .filter(|marker| !marker.is_empty())
    }
}

pub(crate) const DEFAULT_BULLET: &str = "\u{2022}";

/// The level a numbering property names, when it is one of the nine OOXML defines.
pub(crate) fn numbering_level(value: f64) -> Option<usize> {
    (value.fract() == 0.0 && (0.0..LEVELS as f64).contains(&value)).then_some(value as usize)
}

/// One list's counters as the definitions describe them.
///
/// Numbering instances (`w:num`) that reference the same abstract definition and override no
/// start share one list, so a second instance continues the first one's numbers: Word's "Restart
/// numbering" writes a new instance with a `w:startOverride` precisely because a plain second
/// instance would continue. An instance overriding a start begins a list of its own, at that
/// start. Levels begin at `w:start` (0 when absent) and restart as `w:lvlRestart` says.
struct List {
    key: String,
    /// Per level: its start and the `w:lvlRestart` value.
    levels: [(i64, Option<f64>); LEVELS],
    /// Per level: whether the definitions hold it.
    defined: [bool; LEVELS],
}

impl List {
    fn resolve(numbering: &NumberingMap, num_id: f64) -> Option<Self> {
        let instance = numbering.get_instance(num_id)?;
        let overrides = instance.level_overrides.as_deref().unwrap_or_default();
        let own = overrides.iter().any(|value| value.start_override.is_some());
        let key = if own {
            format!("{}#{num_id}", instance.abstract_num_id)
        } else {
            instance.abstract_num_id.to_string()
        };
        let mut levels = [(1, None); LEVELS];
        let mut defined = [false; LEVELS];
        for (level, entry) in levels.iter_mut().enumerate() {
            let Some(definition) = numbering.get_level(num_id, level as f64) else {
                continue;
            };
            defined[level] = true;
            let start = overrides
                .iter()
                .find(|value| value.ilvl == level as f64)
                .and_then(|value| value.start_override)
                .or(definition.start)
                .or_else(|| {
                    numbering
                        .get_abstract_level(instance.abstract_num_id, level as f64)?
                        .start
                })
                .filter(|start| start.is_finite())
                .map_or(0, |start| start.clamp(0.0, MAX_START as f64) as i64);
            *entry = (start, definition.lvl_restart);
        }
        Some(Self {
            key,
            levels,
            defined,
        })
    }

    fn initial(&self) -> Vec<i64> {
        self.levels.iter().map(|(start, _)| start - 1).collect()
    }

    /// Restarts the levels below `level` that numbering it restarts.
    fn restart_below(&self, counters: &mut [i64], level: usize) {
        for (deeper, (counter, (start, restart))) in counters
            .iter_mut()
            .zip(self.levels)
            .enumerate()
            .skip(level + 1)
        {
            let restarts = match restart {
                Some(0.0) => false,
                Some(value) if value >= 1.0 && value - 1.0 < deeper as f64 => {
                    level as f64 <= value - 1.0
                }
                _ => true,
            };
            if restarts {
                *counter = start - 1;
            }
        }
    }
}

fn format_roman(value: i64, uppercase: bool) -> String {
    if !(1..=MAX_ROMAN).contains(&value) {
        return String::new();
    }
    const ONES: [&str; 10] = ["", "I", "II", "III", "IV", "V", "VI", "VII", "VIII", "IX"];
    const TENS: [&str; 10] = ["", "X", "XX", "XXX", "XL", "L", "LX", "LXX", "LXXX", "XC"];
    const HUNDREDS: [&str; 10] = ["", "C", "CC", "CCC", "CD", "D", "DC", "DCC", "DCCC", "CM"];
    let mut result = "M".repeat((value / 1000) as usize);
    result.push_str(HUNDREDS[((value / 100) % 10) as usize]);
    result.push_str(TENS[((value / 10) % 10) as usize]);
    result.push_str(ONES[(value % 10) as usize]);
    if uppercase {
        result
    } else {
        result.to_ascii_lowercase()
    }
}

fn format_alpha(mut value: i64, uppercase: bool) -> String {
    if value <= 0 {
        return String::new();
    }
    let mut chars = Vec::new();
    while value > 0 {
        chars.push((b'A' + ((value - 1) % 26) as u8) as char);
        value = (value - 1) / 26;
    }
    let result: String = chars.into_iter().rev().collect();
    if uppercase {
        result
    } else {
        result.to_ascii_lowercase()
    }
}

fn is_chinese_format(format: &str) -> bool {
    matches!(
        format,
        "chineseCounting"
            | "chineseCountingThousand"
            | "taiwaneseCounting"
            | "taiwaneseCountingThousand"
            | "chineseLegalSimplified"
            | "ideographTraditional"
    )
}

/// Whether [`format_list_counter`] renders `format` itself rather than falling back to decimal.
pub(crate) fn renders_format(format: &str) -> bool {
    matches!(
        format,
        "decimal"
            | "upperRoman"
            | "lowerRoman"
            | "upperLetter"
            | "lowerLetter"
            | "decimalZero"
            | "decimalZero3"
            | "decimalZero4"
            | "decimalZero5"
            | "none"
            | "bullet"
    ) || is_chinese_format(format)
}

/// `value` written in `format`, in space bounded by the value's digits.
fn format_list_counter(value: i64, format: Option<&str>) -> Result<String, Unrenderable> {
    let zero_capable = matches!(
        format,
        None | Some("decimal" | "decimalZero" | "decimalZero3" | "decimalZero4" | "decimalZero5")
    ) || format.is_some_and(is_chinese_format);
    if value < 0 || (value == 0 && !zero_capable) {
        return Ok(String::new());
    }
    Ok(match format {
        Some(roman @ ("upperRoman" | "lowerRoman")) if value > MAX_ROMAN => {
            return Err(Unrenderable {
                value,
                format: roman.to_owned(),
                fallback: None,
            });
        }
        Some(
            grouped @ ("chineseCountingThousand"
            | "taiwaneseCountingThousand"
            | "chineseLegalSimplified"),
        ) if value >= 1_000_000 => {
            return Err(Unrenderable {
                value,
                format: grouped.to_owned(),
                fallback: Some(value.to_string()),
            });
        }
        Some("upperRoman") => format_roman(value, true),
        Some("lowerRoman") => format_roman(value, false),
        Some("upperLetter") => format_alpha(value, true),
        Some("lowerLetter") => format_alpha(value, false),
        Some("decimalZero") => format!("{value:02}"),
        Some("decimalZero3") => format!("{value:03}"),
        Some("decimalZero4") => format!("{value:04}"),
        Some("decimalZero5") => format!("{value:05}"),
        Some("none") => String::new(),
        Some("chineseCounting" | "taiwaneseCounting") if value == 0 || value >= 100 => value
            .to_string()
            .bytes()
            .map(|digit| CHINESE_COUNTING_DIGITS[(digit - b'0') as usize])
            .collect(),
        Some("chineseCountingThousand") => {
            format_chinese_counting(value, &CHINESE_THOUSAND_DIGITS, &CHINESE_UNITS, "万")
        }
        Some("chineseCounting" | "taiwaneseCounting" | "taiwaneseCountingThousand") => {
            format_chinese_counting(value, &CHINESE_DIGITS, &CHINESE_UNITS, "萬")
        }
        Some("chineseLegalSimplified") => {
            format_chinese_counting(value, &CHINESE_LEGAL_DIGITS, &CHINESE_LEGAL_UNITS, "萬")
        }
        Some("ideographTraditional") if (1..=10).contains(&value) => {
            ["甲", "乙", "丙", "丁", "戊", "己", "庚", "辛", "壬", "癸"][value as usize - 1]
                .to_owned()
        }
        _ => value.to_string(),
    })
}

const CHINESE_DIGITS: [&str; 10] = ["零", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
const CHINESE_COUNTING_DIGITS: [&str; 10] = {
    let mut digits = CHINESE_DIGITS;
    digits[0] = "\u{25cb}";
    digits
};
const CHINESE_THOUSAND_DIGITS: [&str; 10] = {
    let mut digits = CHINESE_DIGITS;
    digits[0] = "\u{3007}";
    digits
};
const CHINESE_UNITS: [&str; 4] = ["", "十", "百", "千"];
const CHINESE_LEGAL_DIGITS: [&str; 10] =
    ["零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"];
const CHINESE_LEGAL_UNITS: [&str; 4] = ["", "拾", "佰", "仟"];

fn format_chinese_counting(
    value: i64,
    digits: &[&str; 10],
    units: &[&str; 4],
    ten_thousand_unit: &str,
) -> String {
    if value == 0 {
        return digits[0].to_owned();
    }
    if !(1..1_000_000).contains(&value) {
        return value.to_string();
    }
    let mut output = String::new();
    let ten_thousands = value / 10_000;
    if ten_thousands > 0 {
        let tens = ten_thousands / 10;
        let ones = ten_thousands % 10;
        if tens > 0 {
            output.push_str(digits[tens as usize]);
            output.push_str(units[1]);
        }
        if ones > 0 {
            output.push_str(digits[ones as usize]);
        }
        output.push_str(ten_thousand_unit);
    }
    let places = [
        value / 1000 % 10,
        value / 100 % 10,
        value / 10 % 10,
        value % 10,
    ];
    let mut pending_zero = false;
    for (index, &digit) in places.iter().enumerate() {
        let unit = 3 - index;
        if digit == 0 {
            pending_zero = !output.is_empty();
            continue;
        }
        if pending_zero {
            output.push_str(digits[0]);
            pending_zero = false;
        }
        if !(digit == 1 && unit == 1 && output.is_empty() && digits[1] == "一") {
            output.push_str(digits[digit as usize]);
        }
        output.push_str(units[unit]);
    }
    output
}

pub(crate) fn list_level_formats(values: &BTreeMap<String, Any>) -> Vec<String> {
    let Some(Any::Array(formats)) = values.get("listLevelNumFmts") else {
        return Vec::new();
    };
    formats
        .iter()
        .filter_map(any_str)
        .map(str::to_owned)
        .collect()
}

fn resolve_list_template(
    template: &str,
    counters: &[i64],
    formats: &[String],
) -> Result<String, Unrenderable> {
    let chars: Vec<char> = template.chars().collect();
    let mut result = String::new();
    let mut index = 0;
    while index < chars.len() {
        if chars[index] == '%' && index + 1 < chars.len() {
            if let Some(digit) = chars[index + 1].to_digit(10) {
                if digit == 0 {
                    index += 2;
                    if chars
                        .get(index)
                        .is_some_and(|ch| matches!(ch, '.' | ')' | ':' | ']'))
                    {
                        index += 1;
                    }
                    continue;
                } else {
                    let counter_index = digit as usize - 1;
                    let value = counters.get(counter_index).copied().unwrap_or(0);
                    let formatted = match format_list_counter(
                        value,
                        formats.get(counter_index).map(String::as_str),
                    ) {
                        Ok(formatted) => formatted,
                        Err(mut error) => {
                            let Some(digits) = error.fallback.take() else {
                                return Err(error);
                            };
                            digits
                        }
                    };
                    index += 2;
                    let punctuation = chars
                        .get(index)
                        .copied()
                        .filter(|ch| matches!(ch, '.' | ')' | ':' | ']'));
                    if !formatted.is_empty() {
                        result.push_str(&formatted);
                        if let Some(punctuation) = punctuation {
                            result.push(punctuation);
                        }
                    }
                    if punctuation.is_some() {
                        index += 1;
                    }
                    continue;
                }
            }
        }
        result.push(chars[index]);
        index += 1;
    }
    Ok(result)
}

/// The marker for layout, including any decimal fallback.
pub(crate) fn compute_list_marker(
    values: &BTreeMap<String, Any>,
    state: &mut ListState,
) -> Option<String> {
    list_marker(values, state).and_then(Result::ok)
}

/// The rendered list marker for one paragraph, advancing `state`. Bullets and authored literal
/// markers pass through; a marker containing `%` is a template resolved against the counter stack,
/// and a paragraph with no marker at all gets the dotted counter path (`"1.2."`). With retained
/// definitions, lists are counted as [`List`] describes; without them numbering a level resets
/// every deeper level. A list the editor created is marked and counted as its own definition
/// describes the paragraph's level. A level outside `0..=8`, or one its retained definition does
/// not hold, has no marker, and a number the level's format cannot write is reported instead of
/// written.
pub(crate) fn list_marker(
    values: &BTreeMap<String, Any>,
    state: &mut ListState,
) -> Option<Result<String, Unrenderable>> {
    if let Some((definition, level)) = state.created_list(values) {
        let definition = definition.clone();
        return created_marker(&definition, numbering_level(level)?, state);
    }
    let marker = value_string(values.get("listMarker"));
    let Some((num_id, level)) = numbered_level(values) else {
        return marker.map(Ok);
    };
    if values.get("listIsBullet").and_then(any_bool) == Some(true) {
        if numbering_level(level).is_none() {
            return Some(Ok(marker.unwrap_or_default()));
        }
        let marker = marker
            .or_else(|| state.defined_bullet(num_id, level))
            .unwrap_or_else(|| DEFAULT_BULLET.to_owned());
        return Some(Ok(marker));
    }

    let level = numbering_level(level)?;
    let mut formats = list_level_formats(values);
    formats.truncate(LEVELS);
    let level_format = formats
        .get(level)
        .cloned()
        .or_else(|| value_string(values.get("listNumFmt")));
    let list = state
        .numbering
        .as_deref()
        .and_then(|numbering| List::resolve(numbering, num_id));
    if list.as_ref().is_some_and(|list| !list.defined[level]) {
        return None;
    }
    let counter_key = match &list {
        Some(list) => list.key.clone(),
        None => value_number(values.get("listAbstractNumId"))
            .unwrap_or(num_id)
            .to_string(),
    };
    if level_format.as_deref() == Some("none") {
        if formats.len() <= level {
            formats.resize(level + 1, "decimal".to_owned());
            formats[level] = "none".to_owned();
        }
        let counters = state
            .counters
            .get(&counter_key)
            .map(Vec::as_slice)
            .unwrap_or_default();
        return marker
            .map(|template| resolve_list_template(&template, counters, &formats))
            .filter(|value| !matches!(value, Ok(text) if text.is_empty()));
    }

    let counters = state
        .counters
        .entry(counter_key)
        .or_insert_with(|| list.as_ref().map_or_else(|| vec![0; LEVELS], List::initial));
    if counters.len() < LEVELS {
        counters.resize(LEVELS, 0);
    }
    match &list {
        Some(list) => {
            counters[level] = counters[level].saturating_add(1);
            list.restart_below(counters, level);
        }
        None => {
            if state.seen_num_ids.insert(format!("{num_id}:{level}"))
                && let Some(start) =
                    value_number(values.get("listStartOverride")).filter(|start| start.is_finite())
            {
                counters[level] = start.clamp(0.0, MAX_START as f64) as i64 - 1;
            }
            counters[level] = counters[level].saturating_add(1);
            for value in counters.iter_mut().skip(level + 1) {
                *value = 0;
            }
        }
    }

    if let Some(marker) = marker {
        if marker.contains('%') {
            return Some(resolve_list_template(&marker, counters, &formats));
        }
        return Some(Ok(marker));
    }
    let mut parts = Vec::new();
    for value in counters.iter().take(level + 1) {
        if *value <= 0 {
            break;
        }
        parts.push(value.to_string());
    }
    Some(Ok(if parts.is_empty() {
        "1.".to_owned()
    } else {
        format!("{}.", parts.join("."))
    }))
}

/// The marker of `level` of a list the editor created, as its definition describes the level,
/// advancing the list's own counters: every level starts at 1 and restarts below a level that is
/// numbered.
fn created_marker(
    definition: &CreatedListDefinition,
    level: usize,
    state: &mut ListState,
) -> Option<Result<String, Unrenderable>> {
    let text = definition.level_texts.get(level)?;
    if definition.kind == ListKind::Bullet {
        return Some(Ok(docx_parse::convert_bullet_to_unicode(text)));
    }
    let counters = state
        .counters
        .entry(format!("created:{}", definition.key))
        .or_insert_with(|| vec![0; LEVELS]);
    counters[level] = counters[level].saturating_add(1);
    for value in counters.iter_mut().skip(level + 1) {
        *value = 0;
    }
    Some(resolve_list_template(
        text,
        counters,
        &definition.level_formats(),
    ))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn definitions(levels: &str, instances: &str) -> Arc<NumberingMap> {
        let xml = format!(
            r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="4">{levels}</w:abstractNum>{instances}</w:numbering>"#
        );
        let limits = docx_parse::ParseLimits::default();
        Arc::new(
            docx_parse::numbering::parse_numbering(
                Some(xml.as_bytes()),
                "word/numbering.xml",
                &mut docx_parse::ParseBudget::new(&limits),
            )
            .unwrap(),
        )
    }

    fn paragraph(num_id: f64, level: f64, template: &str) -> BTreeMap<String, Any> {
        BTreeMap::from([
            (
                "numPr".to_owned(),
                Any::from(std::collections::HashMap::from([
                    ("numId".to_owned(), Any::Number(num_id)),
                    ("ilvl".to_owned(), Any::Number(level)),
                ])),
            ),
            ("listMarker".to_owned(), Any::from(template)),
            ("listAbstractNumId".to_owned(), Any::Number(4.0)),
            (
                "listLevelNumFmts".to_owned(),
                Any::from_json(r#"["decimal","decimal","decimal"]"#).unwrap(),
            ),
        ])
    }

    #[test]
    fn a_restart_level_names_the_level_that_restarts_it() {
        let level = |ilvl: u32, extra: &str| {
            format!(
                r#"<w:lvl w:ilvl="{ilvl}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%{}."/>{extra}</w:lvl>"#,
                ilvl + 1
            )
        };
        let numbering = definitions(
            &[
                level(0, ""),
                level(1, ""),
                level(2, r#"<w:lvlRestart w:val="1"/>"#),
            ]
            .concat(),
            r#"<w:num w:numId="9"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        let markers: Vec<Option<String>> = [
            (2.0, "%3."),
            (1.0, "%2."),
            (2.0, "%3."),
            (0.0, "%1."),
            (2.0, "%3."),
        ]
        .into_iter()
        .map(|(level, template)| compute_list_marker(&paragraph(9.0, level, template), &mut state))
        .collect();
        assert_eq!(
            markers,
            ["1.", "1.", "2.", "1.", "1."].map(|marker| Some(marker.to_owned())),
            "level 2 keeps counting past level 1 and restarts after level 0"
        );
    }

    #[test]
    fn a_level_its_definition_lacks_has_no_marker() {
        let numbering = definitions(
            &[
                r#"<w:multiLevelType w:val="singleLevel"/>"#,
                decimal_level(1).as_str(),
            ]
            .concat(),
            r#"<w:num w:numId="5"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        let mut indented = paragraph(5.0, 1.0, "");
        indented.remove("listMarker");
        assert_eq!(
            [
                compute_list_marker(&paragraph(5.0, 0.0, "%1."), &mut state),
                compute_list_marker(&indented, &mut state),
                compute_list_marker(&paragraph(5.0, 0.0, "%1."), &mut state),
            ],
            [Some("1.".to_owned()), None, Some("2.".to_owned())]
        );
    }

    fn decimal_level(start: u32) -> String {
        format!(
            r#"<w:lvl w:ilvl="0"><w:start w:val="{start}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#
        )
    }

    fn markers(state: &mut ListState, paragraphs: &[BTreeMap<String, Any>]) -> Vec<String> {
        paragraphs
            .iter()
            .map(|values| compute_list_marker(values, state).unwrap_or_default())
            .collect()
    }

    #[test]
    fn instances_of_one_definition_continue_each_other() {
        let numbering = definitions(
            &decimal_level(1),
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(2.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                ]
            ),
            ["1.", "2.", "3.", "4."]
        );
    }

    #[test]
    fn a_start_override_restarts_as_a_list_of_its_own() {
        let numbering = definitions(
            &decimal_level(1),
            concat!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
                r#"<w:num w:numId="2"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#,
                r#"<w:num w:numId="3"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="20"/><w:lvl w:ilvl="0"><w:start w:val="5"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:lvlOverride></w:num>"#
            ),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(2.0, 0.0, "%1."),
                    paragraph(2.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(3.0, 0.0, "%1."),
                ]
            ),
            ["1.", "2.", "1.", "2.", "3.", "20."],
            "a start override also wins over a whole level override"
        );
    }

    #[test]
    fn a_start_override_does_not_reset_the_plain_instance() {
        let numbering = definitions(
            &decimal_level(1),
            concat!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
                r#"<w:num w:numId="2"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#
            ),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(2.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                ]
            ),
            ["1.", "2.", "1.", "3."]
        );
    }

    #[test]
    fn a_deeper_level_restarts_at_its_start_override() {
        let level_one = r#"<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>"#;
        let numbering = definitions(
            &[
                r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>"#,
                level_one,
            ]
            .concat(),
            &format!(
                r#"<w:num w:numId="2"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="1"><w:startOverride w:val="7"/>{level_one}</w:lvlOverride></w:num>"#
            ),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(2.0, 0.0, "%1"),
                    paragraph(2.0, 1.0, "%1.%2"),
                    paragraph(2.0, 0.0, "%1"),
                    paragraph(2.0, 1.0, "%1.%2"),
                ]
            ),
            ["1", "1.7", "2", "2.7"]
        );
    }

    #[test]
    fn interleaved_start_overrides_keep_separate_counters() {
        let numbering = definitions(
            r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl>"#,
            concat!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#,
                r#"<w:num w:numId="2"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride></w:num>"#
            ),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 0.0, "%1"),
                    paragraph(2.0, 0.0, "%1"),
                    paragraph(1.0, 0.0, "%1"),
                    paragraph(2.0, 0.0, "%1"),
                ]
            ),
            ["1", "1", "2", "2"]
        );
    }

    #[test]
    fn chinese_counting_writes_word_numerals() {
        for (value, text) in [
            (1, "一"),
            (9, "九"),
            (10, "十"),
            (11, "十一"),
            (20, "二十"),
            (23, "二十三"),
            (100, "一百"),
            (101, "一百\u{3007}一"),
            (110, "一百一十"),
            (1001, "一千\u{3007}一"),
            (2020, "二千\u{3007}二十"),
        ] {
            assert_eq!(
                format_list_counter(value, Some("chineseCountingThousand")).unwrap(),
                text
            );
        }
        assert_eq!(
            format_list_counter(12, Some("chineseLegalSimplified")).unwrap(),
            "壹拾贰"
        );
        assert_eq!(
            format_list_counter(3, Some("ideographTraditional")).unwrap(),
            "丙"
        );
        assert_eq!(
            format_list_counter(10000, Some("chineseCounting")).unwrap(),
            "一\u{25cb}\u{25cb}\u{25cb}\u{25cb}"
        );
    }

    #[test]
    fn grouped_chinese_formats_stop_below_a_million() {
        for format in [
            "chineseCountingThousand",
            "taiwaneseCountingThousand",
            "chineseLegalSimplified",
        ] {
            assert!(format_list_counter(999_999, Some(format)).is_ok());
            assert_eq!(
                format_list_counter(1_000_000, Some(format))
                    .unwrap_err()
                    .format,
                format
            );
        }
    }

    #[test]
    fn grouped_chinese_numbers_from_a_million_draw_decimal_digits() {
        use crate::paragraph_facts::list_info;

        for format in [
            "chineseCountingThousand",
            "taiwaneseCountingThousand",
            "chineseLegalSimplified",
        ] {
            let numbering = definitions(
                &format!(
                    r#"<w:lvl w:ilvl="0"><w:start w:val="1000000"/><w:numFmt w:val="{format}"/><w:lvlText w:val="%1、"/></w:lvl><w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/></w:lvl>"#
                ),
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
            );
            let formats = Any::from_json(&format!(r#"["{format}","decimal"]"#)).unwrap();
            let mut first = paragraph(1.0, 0.0, "%1、");
            first.insert("listLevelNumFmts".to_owned(), formats.clone());
            let mut second = paragraph(1.0, 1.0, "%1.%2");
            second.insert("listLevelNumFmts".to_owned(), formats);
            let mut layout = ListState::new(Some(numbering));
            let mut export = layout.clone();
            for (values, expected) in [
                (&first, "1000000、"),
                (&second, "1000000.3"),
                (&first, "1000001、"),
            ] {
                let marker = compute_list_marker(values, &mut layout);
                assert_eq!(marker.as_deref(), Some(expected), "{format}");
                let info = list_info(values, &mut export, |note| panic!("{note}")).unwrap();
                assert_eq!(info.marker, marker, "{format}");
            }
        }
    }

    #[test]
    fn chinese_formats_match_word_labels() {
        const VALUES: [i64; 48] = [
            0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23,
            24, 25, 26, 27, 28, 29, 30, 100, 101, 110, 1000, 10000, 1001, 1010, 1100, 2019, 9999,
            10001, 10010, 12345, 20000, 99999, 100000, 123456,
        ];
        const COUNTING: [&str; VALUES.len()] = [
            "\u{25cb}",
            "一",
            "二",
            "三",
            "四",
            "五",
            "六",
            "七",
            "八",
            "九",
            "十",
            "十一",
            "十二",
            "十三",
            "十四",
            "十五",
            "十六",
            "十七",
            "十八",
            "十九",
            "二十",
            "二十一",
            "二十二",
            "二十三",
            "二十四",
            "二十五",
            "二十六",
            "二十七",
            "二十八",
            "二十九",
            "三十",
            "一\u{25cb}\u{25cb}",
            "一\u{25cb}一",
            "一一\u{25cb}",
            "一\u{25cb}\u{25cb}\u{25cb}",
            "一\u{25cb}\u{25cb}\u{25cb}\u{25cb}",
            "一\u{25cb}\u{25cb}一",
            "一\u{25cb}一\u{25cb}",
            "一一\u{25cb}\u{25cb}",
            "二\u{25cb}一九",
            "九九九九",
            "一\u{25cb}\u{25cb}\u{25cb}一",
            "一\u{25cb}\u{25cb}一\u{25cb}",
            "一二三四五",
            "二\u{25cb}\u{25cb}\u{25cb}\u{25cb}",
            "九九九九九",
            "一\u{25cb}\u{25cb}\u{25cb}\u{25cb}\u{25cb}",
            "一二三四五六",
        ];
        for (format, expected) in [
            ("chineseCounting", COUNTING),
            ("taiwaneseCounting", COUNTING),
            (
                "chineseCountingThousand",
                [
                    "\u{3007}",
                    "一",
                    "二",
                    "三",
                    "四",
                    "五",
                    "六",
                    "七",
                    "八",
                    "九",
                    "十",
                    "十一",
                    "十二",
                    "十三",
                    "十四",
                    "十五",
                    "十六",
                    "十七",
                    "十八",
                    "十九",
                    "二十",
                    "二十一",
                    "二十二",
                    "二十三",
                    "二十四",
                    "二十五",
                    "二十六",
                    "二十七",
                    "二十八",
                    "二十九",
                    "三十",
                    "一百",
                    "一百\u{3007}一",
                    "一百一十",
                    "一千",
                    "一万",
                    "一千\u{3007}一",
                    "一千\u{3007}一十",
                    "一千一百",
                    "二千\u{3007}一十九",
                    "九千九百九十九",
                    "一万\u{3007}一",
                    "一万\u{3007}一十",
                    "一万二千三百四十五",
                    "二万",
                    "九万九千九百九十九",
                    "一十万",
                    "一十二万三千四百五十六",
                ],
            ),
            (
                "taiwaneseCountingThousand",
                [
                    "零",
                    "一",
                    "二",
                    "三",
                    "四",
                    "五",
                    "六",
                    "七",
                    "八",
                    "九",
                    "十",
                    "十一",
                    "十二",
                    "十三",
                    "十四",
                    "十五",
                    "十六",
                    "十七",
                    "十八",
                    "十九",
                    "二十",
                    "二十一",
                    "二十二",
                    "二十三",
                    "二十四",
                    "二十五",
                    "二十六",
                    "二十七",
                    "二十八",
                    "二十九",
                    "三十",
                    "一百",
                    "一百零一",
                    "一百一十",
                    "一千",
                    "一萬",
                    "一千零一",
                    "一千零一十",
                    "一千一百",
                    "二千零一十九",
                    "九千九百九十九",
                    "一萬零一",
                    "一萬零一十",
                    "一萬二千三百四十五",
                    "二萬",
                    "九萬九千九百九十九",
                    "一十萬",
                    "一十二萬三千四百五十六",
                ],
            ),
            (
                "chineseLegalSimplified",
                [
                    "零",
                    "壹",
                    "贰",
                    "叁",
                    "肆",
                    "伍",
                    "陆",
                    "柒",
                    "捌",
                    "玖",
                    "壹拾",
                    "壹拾壹",
                    "壹拾贰",
                    "壹拾叁",
                    "壹拾肆",
                    "壹拾伍",
                    "壹拾陆",
                    "壹拾柒",
                    "壹拾捌",
                    "壹拾玖",
                    "贰拾",
                    "贰拾壹",
                    "贰拾贰",
                    "贰拾叁",
                    "贰拾肆",
                    "贰拾伍",
                    "贰拾陆",
                    "贰拾柒",
                    "贰拾捌",
                    "贰拾玖",
                    "叁拾",
                    "壹佰",
                    "壹佰零壹",
                    "壹佰壹拾",
                    "壹仟",
                    "壹萬",
                    "壹仟零壹",
                    "壹仟零壹拾",
                    "壹仟壹佰",
                    "贰仟零壹拾玖",
                    "玖仟玖佰玖拾玖",
                    "壹萬零壹",
                    "壹萬零壹拾",
                    "壹萬贰仟叁佰肆拾伍",
                    "贰萬",
                    "玖萬玖仟玖佰玖拾玖",
                    "壹拾萬",
                    "壹拾贰萬叁仟肆佰伍拾陆",
                ],
            ),
            (
                "ideographTraditional",
                [
                    "0", "甲", "乙", "丙", "丁", "戊", "己", "庚", "辛", "壬", "癸", "11", "12",
                    "13", "14", "15", "16", "17", "18", "19", "20", "21", "22", "23", "24", "25",
                    "26", "27", "28", "29", "30", "100", "101", "110", "1000", "10000", "1001",
                    "1010", "1100", "2019", "9999", "10001", "10010", "12345", "20000", "99999",
                    "100000", "123456",
                ],
            ),
        ] {
            for (value, label) in VALUES.into_iter().zip(expected) {
                assert_eq!(
                    format_list_counter(value, Some(format)).unwrap(),
                    label,
                    "{format} at {value}"
                );
            }
        }
    }

    #[test]
    fn a_level_without_a_start_counts_from_zero() {
        let numbering = definitions(
            r#"<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#,
            concat!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
                r#"<w:num w:numId="2"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="3"/></w:lvlOverride></w:num>"#
            ),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(2.0, 0.0, "%1."),
                ]
            ),
            ["0.", "1.", "3."]
        );
    }

    #[test]
    fn a_level_override_without_a_start_override_still_counts_from_zero() {
        let numbering = definitions(
            r#"<w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[paragraph(1.0, 0.0, "%1."), paragraph(1.0, 0.0, "%1.")]
            ),
            ["0.", "1."]
        );
    }

    #[test]
    fn a_style_linked_level_without_a_start_counts_from_zero() {
        let xml = concat!(
            r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">"#,
            r#"<w:abstractNum w:abstractNumId="4"><w:styleLink w:val="Linked"/><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>"#,
            r#"<w:abstractNum w:abstractNumId="5"><w:numStyleLink w:val="Linked"/></w:abstractNum>"#,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="5"/></w:num></w:numbering>"#
        );
        let limits = docx_parse::ParseLimits::default();
        let numbering = Arc::new(
            docx_parse::numbering::parse_numbering(
                Some(xml.as_bytes()),
                "word/numbering.xml",
                &mut docx_parse::ParseBudget::new(&limits),
            )
            .unwrap(),
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[paragraph(1.0, 0.0, "%1."), paragraph(1.0, 0.0, "%1.")]
            ),
            ["0.", "1."]
        );
    }

    /// The first label of a list whose instance overrides level 0 with a whole `w:lvl`.
    fn first_override_marker(
        format: &str,
        abstract_start: Option<u32>,
        level_start: Option<u32>,
        start_override: Option<u32>,
    ) -> String {
        let start = |value: Option<u32>| {
            value.map_or_else(String::new, |value| {
                format!(r#"<w:start w:val="{value}"/>"#)
            })
        };
        let level = |value: Option<u32>, abstract_format: &str| {
            format!(
                r#"<w:lvl w:ilvl="0">{}<w:numFmt w:val="{abstract_format}"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/></w:lvl>"#,
                start(value)
            )
        };
        let start_override = start_override.map_or_else(String::new, |value| {
            format!(r#"<w:startOverride w:val="{value}"/>"#)
        });
        let numbering = definitions(
            &level(abstract_start, "decimal"),
            &format!(
                r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/><w:lvlOverride w:ilvl="0">{start_override}{}</w:lvlOverride></w:num>"#,
                level(level_start, format)
            ),
        );
        let mut state = ListState::new(Some(numbering));
        let mut values = paragraph(1.0, 0.0, "%1.");
        values.insert(
            "listLevelNumFmts".to_owned(),
            Any::from_json(&format!(r#"["{format}"]"#)).unwrap(),
        );
        compute_list_marker(&values, &mut state).unwrap_or_default()
    }

    #[test]
    fn a_start_override_wins_over_both_level_starts_in_decimal() {
        assert_eq!(
            first_override_marker("decimal", Some(3), Some(5), Some(7)),
            "7."
        );
    }

    #[test]
    fn a_start_override_wins_over_both_level_starts_in_letters() {
        assert_eq!(
            first_override_marker("upperLetter", Some(3), Some(5), Some(7)),
            "G."
        );
    }

    #[test]
    fn a_level_override_start_wins_over_the_abstract_start_in_decimal() {
        assert_eq!(
            first_override_marker("decimal", Some(3), Some(5), None),
            "5."
        );
    }

    #[test]
    fn a_level_override_start_wins_over_the_abstract_start_in_letters() {
        assert_eq!(
            first_override_marker("upperLetter", Some(3), Some(5), None),
            "E."
        );
    }

    #[test]
    fn a_decimal_level_override_without_a_start_keeps_an_abstract_start_of_two() {
        assert_eq!(first_override_marker("decimal", Some(2), None, None), "2.");
    }

    #[test]
    fn a_decimal_level_override_without_a_start_keeps_an_abstract_start_of_three() {
        assert_eq!(first_override_marker("decimal", Some(3), None, None), "3.");
    }

    #[test]
    fn a_decimal_level_override_without_a_start_keeps_an_abstract_start_of_four() {
        assert_eq!(first_override_marker("decimal", Some(4), None, None), "4.");
    }

    #[test]
    fn a_letter_level_override_without_a_start_keeps_an_abstract_start_of_one() {
        assert_eq!(
            first_override_marker("upperLetter", Some(1), None, None),
            "A."
        );
    }

    #[test]
    fn a_letter_level_override_without_a_start_keeps_an_abstract_start_of_three() {
        assert_eq!(
            first_override_marker("upperLetter", Some(3), None, None),
            "C."
        );
    }

    #[test]
    fn a_decimal_level_with_no_start_anywhere_counts_from_zero() {
        assert_eq!(first_override_marker("decimal", None, None, None), "0.");
    }

    #[test]
    fn letter_level_with_no_start_anywhere_has_an_empty_label_unverified() {
        assert_eq!(first_override_marker("upperLetter", None, None, None), "");
    }

    fn style_linked_numbering(linked_levels: &str, override_levels: &str) -> Arc<NumberingMap> {
        let xml = format!(
            r#"<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="4"><w:styleLink w:val="Linked"/>{linked_levels}</w:abstractNum><w:abstractNum w:abstractNumId="5"><w:numStyleLink w:val="Linked"/></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="5"/>{override_levels}</w:num></w:numbering>"#
        );
        let limits = docx_parse::ParseLimits::default();
        Arc::new(
            docx_parse::numbering::parse_numbering(
                Some(xml.as_bytes()),
                "word/numbering.xml",
                &mut docx_parse::ParseBudget::new(&limits),
            )
            .unwrap(),
        )
    }

    #[test]
    fn style_linked_letter_override_keeps_the_linked_start_by_extension_unverified() {
        let numbering = style_linked_numbering(
            r#"<w:lvl w:ilvl="0"><w:start w:val="2"/><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/></w:lvl>"#,
            r#"<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="upperLetter"/><w:lvlText w:val="%1."/></w:lvl></w:lvlOverride>"#,
        );
        let mut state = ListState::new(Some(numbering));
        let mut values = paragraph(1.0, 0.0, "%1.");
        values.insert(
            "listLevelNumFmts".to_owned(),
            Any::from_json(r#"["upperLetter"]"#).unwrap(),
        );
        assert_eq!(markers(&mut state, &[values]), ["B."]);
    }

    #[test]
    fn style_linked_decimal_override_keeps_the_linked_start_by_extension_unverified() {
        let numbering = style_linked_numbering(
            &decimal_level(3),
            r#"<w:lvlOverride w:ilvl="0"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:lvlOverride>"#,
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[paragraph(1.0, 0.0, "%1."), paragraph(1.0, 0.0, "%1.")]
            ),
            ["3.", "4."]
        );
    }

    #[test]
    fn style_linked_deeper_override_restarts_at_the_linked_start_by_extension_unverified() {
        let numbering = style_linked_numbering(
            concat!(
                r#"<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>"#,
                r#"<w:lvl w:ilvl="1"><w:start w:val="3"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl>"#
            ),
            r#"<w:lvlOverride w:ilvl="1"><w:lvl w:ilvl="1"><w:numFmt w:val="decimal"/><w:lvlText w:val="%2."/></w:lvl></w:lvlOverride>"#,
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            markers(
                &mut state,
                &[
                    paragraph(1.0, 1.0, "%2."),
                    paragraph(1.0, 1.0, "%2."),
                    paragraph(1.0, 0.0, "%1."),
                    paragraph(1.0, 1.0, "%2."),
                ]
            ),
            ["3.", "4.", "1.", "3."]
        );
    }

    #[test]
    fn numbers_a_format_cannot_write_are_reported() {
        let level = r#"<w:lvl w:ilvl="0"><w:start w:val="2000000000"/><w:numFmt w:val="upperRoman"/><w:lvlText w:val="%1."/></w:lvl>"#;
        let numbering = definitions(
            level,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        let mut values = paragraph(1.0, 0.0, "%1.");
        values.insert(
            "listLevelNumFmts".to_owned(),
            Any::from_json(r#"["upperRoman"]"#).unwrap(),
        );
        assert_eq!(
            list_marker(&values, &mut state),
            Some(Err(Unrenderable {
                value: 2_000_000_000,
                format: "upperRoman".to_owned(),
                fallback: None,
            }))
        );
        assert_eq!(compute_list_marker(&values, &mut state), None);
    }

    #[test]
    fn a_decimal_fallback_does_not_mask_an_unrenderable_roman_counter() {
        let formats = [
            "chineseCountingThousand".to_owned(),
            "upperRoman".to_owned(),
        ];
        let error = resolve_list_template("%1.%2", &[1_000_000, 4_000], &formats).unwrap_err();
        assert_eq!(error.value, 4_000);
        assert_eq!(error.format, "upperRoman");
    }

    #[test]
    fn levels_outside_the_schema_allocate_no_counters() {
        let mut state = ListState::default();
        assert_eq!(
            compute_list_marker(&paragraph(9.0, 4_294_967_295.0, "%1."), &mut state),
            None
        );
        assert!(state.counters.is_empty());
    }

    fn command_bullet(num_id: f64, level: f64) -> BTreeMap<String, Any> {
        BTreeMap::from([
            (
                "numPr".to_owned(),
                Any::from(std::collections::HashMap::from([
                    ("numId".to_owned(), Any::Number(num_id)),
                    ("ilvl".to_owned(), Any::Number(level)),
                ])),
            ),
            ("listIsBullet".to_owned(), Any::Bool(true)),
        ])
    }

    #[test]
    fn a_command_bullet_without_definitions_draws_the_default_bullet() {
        let mut state = ListState::default();
        assert_eq!(
            compute_list_marker(&command_bullet(1.0, 0.0), &mut state).as_deref(),
            Some(DEFAULT_BULLET)
        );
    }

    #[test]
    fn a_command_bullet_at_an_invalid_level_has_an_empty_marker() {
        let numbering = definitions(
            r#"<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/></w:lvl>"#,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        for numbering in [None, Some(numbering)] {
            let mut state = ListState::new(numbering);
            for level in [9.0, 1.5] {
                assert_eq!(
                    compute_list_marker(&command_bullet(1.0, level), &mut state).as_deref(),
                    Some("")
                );
            }
        }
    }

    #[test]
    fn a_command_bullet_draws_the_defined_symbol_bullet() {
        let numbering = definitions(
            r#"<w:lvl w:ilvl="0"><w:numFmt w:val="bullet"/><w:lvlText w:val="&#xF06F;"/><w:rPr><w:rFonts w:ascii="Wingdings" w:hAnsi="Wingdings"/></w:rPr></w:lvl><w:lvl w:ilvl="1"><w:numFmt w:val="bullet"/><w:lvlText w:val="o"/><w:rPr><w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/></w:rPr></w:lvl>"#,
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        let first = compute_list_marker(&command_bullet(1.0, 0.0), &mut state);
        assert_eq!(first.as_deref(), Some("□"));
        assert_ne!(first.as_deref(), Some(DEFAULT_BULLET));
        assert_eq!(
            compute_list_marker(&command_bullet(1.0, 1.0), &mut state),
            Some(shown_bullet("o", Some("Courier New")))
        );
    }

    #[test]
    fn a_command_bullet_on_a_numbered_definition_falls_back_to_the_default_bullet() {
        let numbering = definitions(
            &decimal_level(1),
            r#"<w:num w:numId="1"><w:abstractNumId w:val="4"/></w:num>"#,
        );
        let mut state = ListState::new(Some(numbering));
        assert_eq!(
            compute_list_marker(&command_bullet(1.0, 0.0), &mut state).as_deref(),
            Some(DEFAULT_BULLET)
        );
    }

    #[test]
    fn an_authored_bullet_marker_is_kept() {
        let mut state = ListState::default();
        let mut values = command_bullet(1.0, 0.0);
        values.insert("listMarker".to_owned(), Any::from("\u{25AA}"));
        assert_eq!(
            compute_list_marker(&values, &mut state).as_deref(),
            Some("\u{25AA}")
        );
        values.insert("listMarker".to_owned(), Any::from(""));
        assert_eq!(
            compute_list_marker(&values, &mut state).as_deref(),
            Some("")
        );
    }
}
