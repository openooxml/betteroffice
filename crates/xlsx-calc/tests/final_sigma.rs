//! a text is found in capitals and in small letters, also where a word ends in sigma:
//! `Σ` in capitals, `ς` in small letters, `σ` inside a word.

use xlsx_calc::{EvalContext, evaluate_entered_formula, parse_formula};
use xlsx_model::{CellValue, Sheet, SheetId, Workbook};

fn calculated(formula: &str) -> CellValue {
    let mut workbook = Workbook::default();
    workbook.sheets.push(Sheet::new("Data"));
    let context = EvalContext::new(&workbook, SheetId(0));
    evaluate_entered_formula(&parse_formula(formula).unwrap(), &context, formula)
}

fn n(value: f64) -> CellValue {
    CellValue::Number { value }
}

fn t(value: &str) -> CellValue {
    CellValue::Text {
        value: value.into(),
    }
}

#[test]
fn a_sigma_at_the_end_of_a_word_is_found() {
    for word in ["ΟΔΟΣ", "οδος", "Οδος"] {
        for (part, place) in [
            ("Σ", 4.0),
            ("ς", 4.0),
            ("σ", 4.0),
            ("ΟΣ", 3.0),
            ("ος", 3.0),
            ("Δ", 2.0),
            (word, 1.0),
        ] {
            let formula = format!("SEARCH(\"{part}\",\"{word}\")");
            assert_eq!(calculated(&formula), n(place), "{formula}");
        }
        let formula = format!("SEARCH(\"Σ 5\",\"{word} 5\")");
        assert_eq!(calculated(&formula), n(4.0), "{formula}");
    }
}

#[test]
fn a_sigma_at_the_end_of_a_word_separates_texts() {
    for (formula, expected) in [
        ("TEXTBEFORE(\"ΟΔΟΣ 5\",\"ος\",1,1)", t("ΟΔ")),
        ("TEXTAFTER(\"ΟΔΟΣ 5\",\"ος\",1,1)", t(" 5")),
        ("TEXTBEFORE(\"οδος 5\",\"Σ\",1,1)", t("οδο")),
        ("COUNTA(TEXTSPLIT(\"ΟΔΟΣ 5\",\"ς\",,,1))", n(2.0)),
        ("COUNTA(TEXTSPLIT(\"a É b\",\"é\",,,1))", n(2.0)),
        ("COUNTA(TEXTSPLIT(\"aXbxc\",\"x\",,,1))", n(3.0)),
        // case counts here
        ("TEXTBEFORE(\"ΟΔΟΣ 5\",\"ος\",1,0,0,\"none\")", t("none")),
        ("IFERROR(FIND(\"ς\",\"ΟΔΟΣ\"),0)", n(0.0)),
        ("FIND(\"ς\",\"οδος\")", n(4.0)),
    ] {
        assert_eq!(calculated(formula), expected, "{formula}");
    }
}

/// a letter with two small ones keeps its place.
#[test]
fn other_letters_are_found_as_before() {
    for (formula, expected) in [
        ("SEARCH(\"b\",\"İaB\")", 3.0),
        ("SEARCH(\"é\",\"CAFÉ\")", 4.0),
        ("SEARCH(\"B\",\"abc\")", 2.0),
        ("SEARCH(\"c\",\"abcABC\",4)", 6.0),
        ("SEARCH(\"?Σ\",\"οδος\")", 3.0),
    ] {
        assert_eq!(calculated(formula), n(expected), "{formula}");
    }
}

/// what Excel gives: both texts are written in small letters, `ς` where a word ends, and
/// then compared. one digit for each delimiter, the length of the text before it.
#[test]
fn a_delimiter_is_compared_in_small_letters() {
    let delimiters = ["σ", "ς", "Σ", "ος", "οσ", "ΟΣ", "δοσ", "ΔΟΣ", "ο"];
    for (source, lengths) in [
        ("ΟΔΟΣ-1", "-332-2-10"),
        ("οδος-1", "-332-2-10"),
        ("οδοσ-1", "3---2-1-0"),
        ("ΟΣΟ", "1---0---0"),
        ("οσο", "1---0---0"),
        ("οςο", "-110-0--0"),
        ("ΣΟΦΙΑ", "0-------1"),
        ("Σ", "-00------"),
        ("ς", "-00------"),
        ("σ", "0--------"),
        ("ΟΔΟΣ ΟΔΟΣ", "-332-2-10"),
        ("ΑΣ.Β", "-11------"),
        ("ΑΣ1", "1--------"),
        ("1Σ", "-11------"),
        ("ΟΔΟΣ", "-332-2-10"),
    ] {
        for (delimiter, length) in delimiters.iter().zip(lengths.chars()) {
            let before =
                format!("IFERROR(LEN(TEXTBEFORE(\"{source}\",\"{delimiter}\",1,1)),\"-\")");
            let expected = length
                .to_digit(10)
                .map_or(t("-"), |length| n(f64::from(length)));
            assert_eq!(calculated(&before), expected, "{before}");
            let first = format!("INDEX(TEXTSPLIT(\"{source}\",\"{delimiter}\",,FALSE,1),1)");
            let whole = length.to_digit(10).map_or(source.to_owned(), |length| {
                source.chars().take(length as usize).collect()
            });
            assert_eq!(calculated(&first), t(&whole), "{first}");
        }
    }
}

#[test]
fn a_word_in_small_letters_ends_in_a_final_sigma() {
    for (formula, expected) in [
        ("LOWER(\"ΟΔΟΣ ΟΔΟΣ\")", "οδος οδος"),
        ("LOWER(\"Σ\")", "ς"),
        ("LOWER(\"ΑΣ.Β ΑΣ1 1Σ\")", "ας.β ασ1 1ς"),
        ("LOWER(\"ΑΣ’Β\")", "ασ’β"),
        ("LOWER(\"ΑΣ(Β\")", "ασ(β"),
        ("PROPER(\"ΟΔΟΣ ΣΑΣ\")", "Οδος Σας"),
        ("PROPER(\"οδοσ σας\")", "Οδοσ Σας"),
        ("PROPER(\"ΑΣ1Β ΑΣ.Β Σ\")", "Ασ1Β Ας.Β Σ"),
    ] {
        assert_eq!(calculated(formula), t(expected), "{formula}");
    }
}

/// what Excel gives: the whole text is written in small letters once, before it is cut.
#[test]
fn a_text_is_written_in_small_letters_before_it_is_cut() {
    for (split, parts) in [
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"ς\",\"1\",FALSE,1),\"*\")",
            "ΑΣ|Β",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"σ\",\"1\",FALSE,1),\"*\")",
            "Α||Β|*",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"Σ\",\"1\",FALSE,1),\"*\")",
            "ΑΣ|Β",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ.Β\",\"ς\",\".\",FALSE,1),\"*\")",
            "Α||Β|*",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ.Β\",\"σ\",\".\",FALSE,1),\"*\")",
            "ΑΣ|Β",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣ.Β\",\"Σ\",\".\",FALSE,1),\"*\")",
            "Α||Β|*",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"ς\",\"a\",FALSE,1),\"*\")",
            "ΑΣ|Β",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"σ\",\"a\",FALSE,1),\"*\")",
            "Α||Β|*",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"Σ\",\"a\",FALSE,1),\"*\")",
            "ΑΣ|Β",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΣaΣ.ΣΑ\",\"ς\",\"a\",FALSE,1),\"*\")",
            "Σ|*||.ΣΑ",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΣaΣ.ΣΑ\",\"σ\",\"a\",FALSE,1),\"*\")",
            "||Σ.|Α",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΣaΣ.ΣΑ\",\"Σ\",\"a\",FALSE,1),\"*\")",
            "Σ|*||.ΣΑ",
        ),
        ("IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"Σa\",,FALSE,1),\"*\")", "Α|Β"),
        ("IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"σa\",,FALSE,1),\"*\")", "Α|Β"),
        ("IFERROR(TEXTSPLIT(\"ΑΣaΒ\",\"ςa\",,FALSE,1),\"*\")", "ΑΣaΒ"),
        ("IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"Σ1\",,FALSE,1),\"*\")", "Α|Β"),
        ("IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"σ1\",,FALSE,1),\"*\")", "Α|Β"),
        ("IFERROR(TEXTSPLIT(\"ΑΣ1Β\",\"ς1\",,FALSE,1),\"*\")", "ΑΣ1Β"),
        (
            "IFERROR(TEXTSPLIT(\"ΟΔΟΣΟΔΟΣ\",\"ΟΔΟΣ\",,FALSE,1),\"*\")",
            "ΟΔΟΣ|",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΟΔΟΣΟΔΟΣ\",\"οδοσ\",,FALSE,1),\"*\")",
            "|ΟΔΟΣ",
        ),
        (
            "IFERROR(TEXTSPLIT(\"ΟΔΟΣΟΔΟΣ\",\"οδος\",,FALSE,1),\"*\")",
            "ΟΔΟΣ|",
        ),
        ("TEXTSPLIT(\"ΑaΣaΒΣ\",{\"Σ\",\"a\"},,FALSE,1)", "Α|Σ|Β|"),
        ("TEXTSPLIT(\"ΑaΣaΒΣ\",{\"σ\",\"a\"},,FALSE,1)", "Α|||ΒΣ"),
        ("TEXTSPLIT(\"ΑaΣaΒΣ\",{\"a\",\"aΣ\"},,FALSE,1)", "Α|Σ|ΒΣ"),
    ] {
        let formula = format!("TEXTJOIN(\"|\",FALSE,{split})");
        assert_eq!(calculated(&formula), t(parts), "{formula}");
    }
    let long = "REPT(\"a\",32767),REPT(\"a\",32766)&\"b\"";
    for (formula, length) in [
        (format!("LEN(TEXTSPLIT({long},,,1))"), 32767.0),
        (format!("LEN(TEXTBEFORE({long},1,1,0,\"none\"))"), 4.0),
        (
            "LEN(TEXTSPLIT(REPT(\"a\",32767),REPT(\"a\",12288)&REPT(\"中\",8192),,,1))".into(),
            32767.0,
        ),
    ] {
        assert_eq!(calculated(&formula), n(length), "{formula}");
    }
}

/// what Excel gives where a delimiter begins again inside itself or inside another one.
#[test]
fn delimiters_that_overlap_are_found_from_the_left() {
    for (formula, expected) in [
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"aaab\",\"aab\",,FALSE,0))",
            "a|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"aaab\",\"aab\",,FALSE,1))",
            "a|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"ababac\",\"abac\",,FALSE,0))",
            "ab|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"ababac\",\"abac\",,FALSE,1))",
            "ab|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"xaaay\",{\"xa\",\"aa\"},,FALSE,0))",
            "||y",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"xaaay\",{\"xa\",\"aa\"},,FALSE,1))",
            "||y",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"xaaay\",{\"aa\",\"xa\"},,FALSE,0))",
            "||y",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"xaaay\",{\"aa\",\"xa\"},,FALSE,1))",
            "||y",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"aabaabaaa\",\"aabaaa\",,FALSE,0))",
            "aab|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"aabaabaaa\",\"aabaaa\",,FALSE,1))",
            "aab|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"abcabcabd\",{\"abcabd\",\"ab\"},,FALSE,0))",
            "|c|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"abcabcabd\",{\"abcabd\",\"ab\"},,FALSE,1))",
            "|c|",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"abcabcabd\",{\"ab\",\"abcab\"},,FALSE,0))",
            "|c|d",
        ),
        (
            "TEXTJOIN(\"|\",FALSE,TEXTSPLIT(\"abcabcabd\",{\"ab\",\"abcab\"},,FALSE,1))",
            "|c|d",
        ),
        (
            "IFERROR(TEXTBEFORE(\"aaaa\",\"aa\",-1,1),\"none\")&\"|\"&IFERROR(TEXTAFTER(\"aaaa\",\"aa\",-1,1),\"none\")",
            "aa|",
        ),
        (
            "IFERROR(TEXTBEFORE(\"aXAxaXa\",\"xa\",-1,1),\"none\")&\"|\"&IFERROR(TEXTAFTER(\"aXAxaXa\",\"xa\",-1,1),\"none\")",
            "aXAxa|",
        ),
    ] {
        assert_eq!(calculated(formula), t(expected), "{formula}");
    }
}

/// what Excel gives for letters whose small form has another length, and for letters of
/// two, three and four bytes side by side.
#[test]
fn a_text_is_cut_between_its_letters() {
    for (split, parts) in [
        ("TEXTSPLIT(\"aİb\",\"İ\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"aİb\",\"i\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"aib\",\"İ\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"aİİb\",\"ii\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"GROẞ 5\",\"ß\",,FALSE,1)", "GROẞ 5"),
        ("TEXTSPLIT(\"GROß 5\",\"ẞ\",,FALSE,1)", "GROß 5"),
        ("TEXTSPLIT(\"GROẞ 5\",\"ẞ\",,FALSE,1)", "GRO| 5"),
        ("TEXTSPLIT(\"a\u{212a}b\",\"k\",,FALSE,1)", "a\u{212a}b"),
        ("TEXTSPLIT(\"akb\",\"\u{212a}\",,FALSE,1)", "akb"),
        ("TEXTSPLIT(\"a\u{212a}b\",\"\u{212a}\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"a\u{212b}b\",\"å\",,FALSE,1)", "a\u{212b}b"),
        ("TEXTSPLIT(\"aåb\",\"\u{212b}\",,FALSE,1)", "aåb"),
        ("TEXTSPLIT(\"aȺb\",\"ⱥ\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"aⱥb\",\"Ⱥ\",,FALSE,1)", "a|b"),
        ("TEXTSPLIT(\"İẞİ\",\"ß\",,FALSE,1)", "İẞİ"),
        ("TEXTSPLIT(\"İẞİ\",\"İ\",,FALSE,1)", "|ẞ|"),
        ("TEXTSPLIT(\"İ\u{212a}ẞx\",\"kß\",,FALSE,1)", "İ\u{212a}ẞx"),
        ("TEXTSPLIT(\"ΑİΣ.Β\",\"σ\",,FALSE,1)", "ΑİΣ.Β"),
        ("TEXTSPLIT(\"ΑİΣ.Β\",\"ς\",,FALSE,1)", "Αİ|.Β"),
        ("TEXTSPLIT(\"éÉé\",\"é\",,FALSE,1)", "|||"),
        ("TEXTSPLIT(\"中a中\",\"A\",,FALSE,1)", "中|中"),
        ("TEXTSPLIT(\"😀a😀\",\"A\",,FALSE,1)", "😀|😀"),
        ("TEXTSPLIT(\"éè\",\"é\")", "|è"),
        ("TEXTSPLIT(\"中文中\",\"文\")", "中|中"),
        ("TEXTSPLIT(\"😀😁😀\",\"😁\")", "😀|😀"),
    ] {
        let formula = format!("TEXTJOIN(\"|\",FALSE,{split})");
        assert_eq!(calculated(&formula), t(parts), "{formula}");
    }
}
