//! One stored form of a data validation edit, shared by the collaborative
//! document, snapshots and the recovery journal.

use crate::snapshot::wire::{Reader, Writer};
use crate::snapshot::{SnapshotError, SnapshotResult};
use xlsx_model::{
    CellRange, CellRef, DataValidationEdit, DataValidationErrorStyle, DataValidationOperator,
    DataValidationRule, DataValidationType, SheetId, Workbook,
};
use xlsx_ops::Op;
use xlsx_parse::SheetDataValidation;

/// The longest stored edit: a rule with formulas a sheet rename grew.
pub(crate) const MAX_STORED_EDIT_BYTES: usize = 128 * 1024;

/// The number in front of a stored edit. Another layout takes another number, and a layout that a
/// release wrote stays readable.
const FORM: u8 = 1;

/// The numbers that stand for words in a stored edit. They never change and are never used again.
macro_rules! numbered {
    ($number:ident, $named:ident, $name:ident { $($variant:ident = $value:literal),+ $(,)? }) => {
        fn $number(name: $name) -> u8 {
            match name {
                $($name::$variant => $value),+
            }
        }

        fn $named(number: u8) -> Option<$name> {
            match number {
                $($value => Some($name::$variant),)+
                _ => None,
            }
        }
    };
}

numbered!(kind_number, kind_named, DataValidationType {
    Any = 1,
    Whole = 2,
    Decimal = 3,
    List = 4,
    Date = 5,
    Time = 6,
    TextLength = 7,
    Custom = 8,
});

numbered!(operator_number, operator_named, DataValidationOperator {
    Between = 1,
    NotBetween = 2,
    Equal = 3,
    NotEqual = 4,
    GreaterThan = 5,
    LessThan = 6,
    GreaterThanOrEqual = 7,
    LessThanOrEqual = 8,
});

numbered!(style_number, style_named, DataValidationErrorStyle {
    Stop = 1,
    Warning = 2,
    Information = 3,
});

/// The rules the file still holds on the sheet of the last data validation edit of a batch, read
/// once for a run of them.
#[derive(Default)]
pub(crate) struct FileRules(Option<(SheetId, Vec<(u32, SheetDataValidation)>)>);

impl FileRules {
    /// `op` as the op that sets the edits it leaves in `model`. The rules of the file on some of its
    /// cells become the session's, as `read` gives them now, so later row and column edits move
    /// what is left of them like any new rule. `None` for any other op.
    pub(crate) fn taken_over<E: From<xlsx_ops::OpError>>(
        &mut self,
        model: &Workbook,
        op: &Op,
        read: impl FnOnce(SheetId) -> Result<Vec<(u32, SheetDataValidation)>, E>,
    ) -> Result<Option<Op>, E> {
        let (sheet, range, rule) = match op {
            Op::AddDataValidation { sheet, range, rule } => (*sheet, *range, Some(rule)),
            Op::RemoveDataValidation { sheet, range } => (*sheet, *range, None),
            _ => {
                self.0 = None;
                return Ok(None);
            }
        };
        let held = match self.0.take().filter(|(held, _)| *held == sheet) {
            Some((_, held)) => held,
            None => read(sheet)?,
        };
        let name = model.sheet(sheet).map_or("", |sheet| sheet.name.as_str());
        let (on_it, held): (Vec<_>, Vec<_>) = held
            .into_iter()
            .partition(|(_, held)| held.ranges.iter().any(|held| held.overlaps(&range)));
        let mut taken = Vec::new();
        for (number, SheetDataValidation { ranges, rule, .. }) in &on_it {
            taken.extend(xlsx_ops::taken_over(name, *number, ranges, rule)?);
        }
        self.0 = Some((sheet, held));
        Ok(Some(xlsx_ops::data_validation_op(
            model, sheet, range, rule, taken,
        )?))
    }
}

pub(crate) fn encode_edit(edit: &DataValidationEdit) -> Vec<u8> {
    let mut w = Writer::new();
    w.u8(FORM);
    for cell in [edit.range.start, edit.range.end] {
        w.var_u32(cell.row);
        w.var_u32(cell.col);
    }
    w.option(edit.source, Writer::var_u32);
    w.option(edit.rule.as_ref(), write_rule);
    w.into_bytes()
}

/// Takes the rule apart, so that a new field does not compile until it has a place here.
pub(crate) fn write_rule(w: &mut Writer, rule: &DataValidationRule) {
    let DataValidationRule {
        kind,
        operator,
        formula1,
        formula2,
        values,
        allow_blank,
        in_cell_dropdown,
        show_input_message,
        show_error_message,
        error_style,
        error_title,
        error,
        prompt_title,
        prompt,
    } = rule;
    w.u8(kind_number(*kind));
    w.u8(operator.map_or(0, operator_number));
    for flag in [
        allow_blank,
        in_cell_dropdown,
        show_input_message,
        show_error_message,
    ] {
        w.bool(*flag);
    }
    w.u8(style_number(*error_style));
    w.var_usize(values.len());
    for value in values {
        w.str(value);
    }
    for text in [formula1, formula2, error_title, error, prompt_title, prompt] {
        w.option(text.as_deref(), Writer::str);
    }
}

/// Reads an edit in the exact form [`encode_edit`] writes.
pub(crate) fn decode_edit(stored: &[u8]) -> Result<DataValidationEdit, String> {
    if stored.len() > MAX_STORED_EDIT_BYTES {
        return Err("data validation exceeds its size limit".to_owned());
    }
    let mut edit = read_edit(&mut Reader::new(stored))
        .map_err(|error| format!("invalid data validation: {error}"))?;
    edit.range = xlsx_ops::data_validation_range(edit.range).map_err(|error| error.to_string())?;
    // the range of an edit that only holds a rule of the file says nothing, so it has one spelling
    if edit.only_holds() && edit.range != CellRange::new(CellRef::new(0, 0), CellRef::new(0, 0)) {
        return Err("a data validation of the file is held under a range of its own".to_owned());
    }
    // a rule of the file is what the file says, also where a new one could not say it
    if let Some(rule) = edit.rule.as_ref().filter(|_| edit.source.is_none()) {
        xlsx_ops::check_data_validation(rule).map_err(|error| error.to_string())?;
    }
    if encode_edit(&edit) != stored {
        return Err("data validation is not in stored form".to_owned());
    }
    Ok(edit)
}

fn read_edit(r: &mut Reader<'_>) -> SnapshotResult<DataValidationEdit> {
    known(r.u8()?, "form", |form| (form == FORM).then_some(()))?;
    let start = CellRef::new(r.var_u32()?, r.var_u32()?);
    let end = CellRef::new(r.var_u32()?, r.var_u32()?);
    Ok(DataValidationEdit {
        range: CellRange { start, end },
        source: r.option(Reader::var_u32)?,
        rule: r.option(read_rule)?,
    })
}

pub(crate) fn read_rule(r: &mut Reader<'_>) -> SnapshotResult<DataValidationRule> {
    let kind = known(r.u8()?, "type", kind_named)?;
    let operator = match r.u8()? {
        0 => None,
        number => Some(known(number, "operator", operator_named)?),
    };
    let [
        allow_blank,
        in_cell_dropdown,
        show_input_message,
        show_error_message,
    ] = [r.bool()?, r.bool()?, r.bool()?, r.bool()?];
    let error_style = known(r.u8()?, "error style", style_named)?;
    let values = (0..r.var_usize()?)
        .map(|_| r.str().map(str::to_owned))
        .collect::<SnapshotResult<_>>()?;
    let mut text = || -> SnapshotResult<_> { Ok(r.option(Reader::str)?.map(str::to_owned)) };
    Ok(DataValidationRule {
        kind,
        operator,
        formula1: text()?,
        formula2: text()?,
        values,
        allow_blank,
        in_cell_dropdown,
        show_input_message,
        show_error_message,
        error_style,
        error_title: text()?,
        error: text()?,
        prompt_title: text()?,
        prompt: text()?,
    })
}

fn known<T>(number: u8, what: &str, named: impl Fn(u8) -> Option<T>) -> SnapshotResult<T> {
    named(number).ok_or_else(|| SnapshotError::new(format!("unknown {what} {number}")))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn edit(rule: Option<DataValidationRule>, source: Option<u32>) -> DataValidationEdit {
        DataValidationEdit {
            range: CellRange::parse_a1("B2:C300").unwrap(),
            rule,
            source,
        }
    }

    /// The session holds rule `source` of the file.
    fn holds(source: u32) -> DataValidationEdit {
        DataValidationEdit {
            range: CellRange::parse_a1("A1").unwrap(),
            ..edit(None, Some(source))
        }
    }

    fn list(values: &[&str]) -> DataValidationRule {
        DataValidationRule {
            values: values.iter().map(|value| (*value).to_owned()).collect(),
            ..DataValidationRule::new(DataValidationType::List)
        }
    }

    /// Every field with a value of its own.
    fn full() -> DataValidationRule {
        DataValidationRule {
            values: vec!["A".into(), String::new()],
            operator: Some(DataValidationOperator::NotBetween),
            formula1: Some("1".into()),
            formula2: Some("B1".into()),
            allow_blank: false,
            in_cell_dropdown: true,
            show_input_message: false,
            show_error_message: true,
            error_style: DataValidationErrorStyle::Information,
            error_title: Some("T".into()),
            error: Some("\u{5d0}".into()),
            prompt_title: Some(String::new()),
            prompt: Some("P".into()),
            ..DataValidationRule::new(DataValidationType::Whole)
        }
    }

    /// What shared workbooks hold for good: a change of these bytes needs a form of its own.
    #[test]
    fn the_stored_bytes_stay_as_they_are() {
        let head = [1, 1, 1, 0xab, 2, 2];
        for (edit, tail) in [
            (edit(None, None), &b"\0\0"[..]),
            (
                edit(Some(list(&["Yes", "No"])), None),
                b"\0\x01\x04\0\x01\x01\x01\x01\x01\x02\x03Yes\x02No\0\0\0\0\0\0",
            ),
            (
                edit(Some(full()), Some(300)),
                b"\x01\xac\x02\x01\x02\x02\0\x01\0\x01\x03\x02\x01A\0\x01\x011\x01\x02B1\x01\x01T\x01\x02\xd7\x90\x01\0\x01\x01P",
            ),
            (
                edit(
                    Some(DataValidationRule {
                        formula1: Some("A1>0".into()),
                        error_style: DataValidationErrorStyle::Warning,
                        ..DataValidationRule::new(DataValidationType::Custom)
                    }),
                    None,
                ),
                b"\0\x01\x08\0\x01\x01\x01\x01\x02\0\x01\x04A1>0\0\0\0\0\0",
            ),
        ] {
            let stored = encode_edit(&edit);
            assert_eq!(stored, [&head[..], tail].concat(), "{edit:?}");
            assert_eq!(decode_edit(&stored).unwrap(), edit);
        }
        assert_eq!(encode_edit(&holds(5)), [1, 0, 0, 0, 0, 1, 5, 0]);
    }

    #[test]
    fn every_word_keeps_its_number() {
        use DataValidationErrorStyle as Style;
        use DataValidationOperator as Operator;
        use DataValidationType as Type;
        macro_rules! numbers {
            ($number:ident, $named:ident, [$($word:expr),+ $(,)?]) => {
                let words = [$($word),+];
                for (number, word) in (1..).zip(words) {
                    assert_eq!($number(word), number);
                    assert_eq!($named(number), Some(word));
                }
                let known = (0..=u8::MAX).filter(|number| $named(*number).is_some());
                assert_eq!(known.count(), words.len());
            };
        }
        numbers!(
            kind_number,
            kind_named,
            [
                Type::Any,
                Type::Whole,
                Type::Decimal,
                Type::List,
                Type::Date,
                Type::Time,
                Type::TextLength,
                Type::Custom,
            ]
        );
        numbers!(
            operator_number,
            operator_named,
            [
                Operator::Between,
                Operator::NotBetween,
                Operator::Equal,
                Operator::NotEqual,
                Operator::GreaterThan,
                Operator::LessThan,
                Operator::GreaterThanOrEqual,
                Operator::LessThanOrEqual,
            ]
        );
        numbers!(
            style_number,
            style_named,
            [Style::Stop, Style::Warning, Style::Information]
        );
    }

    #[test]
    fn only_the_stored_form_reads_back() {
        for edit in [
            holds(7),
            edit(Some(list(&["Yes", "No"])), None),
            edit(Some(full()), Some(3)),
        ] {
            let stored = encode_edit(&edit);
            for at in 0..stored.len() {
                assert!(decode_edit(&stored[..at]).is_err(), "{at} of {stored:?}");
                for byte in 0..=u8::MAX {
                    let mut other = stored.clone();
                    other[at] = byte;
                    if let Ok(read) = decode_edit(&other) {
                        assert_eq!(encode_edit(&read), other);
                        assert_eq!(read == edit, other == stored);
                    }
                }
            }
            assert!(decode_edit(&[&stored[..], &[0]].concat()).is_err());
        }
        let start = |range: &[u8]| decode_edit(&[&[1], range, &[0, 0]].concat());
        assert!(start(&[0, 0, 1, 1]).is_ok());
        assert!(start(&[1, 1, 0, 0]).is_err());
        assert!(start(&[0x80, 0, 0, 1, 1]).is_err());
        assert!(start(&[0, 0, 0, 0x80, 0x80, 1]).is_err());
        assert!(decode_edit(br#"{"range":"A1:B2","rule":null}"#).is_err());
        assert!(decode_edit(&vec![1; MAX_STORED_EDIT_BYTES + 1]).is_err());
        assert!(decode_edit(&encode_edit(&edit(None, Some(7)))).is_err());
        // a new rule has to make sense, one of the file only has to be readable
        let senseless = Some(DataValidationRule::new(DataValidationType::List));
        assert!(decode_edit(&encode_edit(&edit(senseless.clone(), None))).is_err());
        assert!(decode_edit(&encode_edit(&edit(senseless, Some(3)))).is_ok());
    }
}
