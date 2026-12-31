//! One stored form of a data validation edit, shared by the collaborative
//! document, snapshots and the recovery journal.

use serde::{Deserialize, Serialize};
use xlsx_model::{CellRange, DataValidationEdit, DataValidationRule, SheetId, Workbook};
use xlsx_ops::Op;
use xlsx_parse::SheetDataValidation;

/// The longest stored edit: a rule with formulas a sheet rename grew.
pub(crate) const MAX_STORED_EDIT_BYTES: usize = 128 * 1024;

#[derive(Serialize)]
struct Stored<'a> {
    range: String,
    rule: &'a Option<DataValidationRule>,
    #[serde(skip_serializing_if = "Option::is_none")]
    source: Option<u32>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Parsed {
    range: String,
    rule: Option<DataValidationRule>,
    source: Option<u32>,
}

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

pub(crate) fn encode_edit(edit: &DataValidationEdit) -> String {
    serde_json::to_string(&Stored {
        range: edit.range.to_a1(),
        rule: &edit.rule,
        source: edit.source,
    })
    .expect("a data validation always encodes")
}

/// Reads an edit in the exact form [`encode_edit`] writes.
pub(crate) fn decode_edit(json: &str) -> Result<DataValidationEdit, String> {
    if json.len() > MAX_STORED_EDIT_BYTES {
        return Err("data validation exceeds its size limit".to_owned());
    }
    let Parsed {
        range,
        rule,
        source,
    } = serde_json::from_str(json).map_err(|error| format!("invalid data validation: {error}"))?;
    let range = CellRange::parse_a1(&range)
        .map_err(|_| format!("invalid data validation range {range}"))
        .and_then(|range| {
            xlsx_ops::data_validation_range(range).map_err(|error| error.to_string())
        })?;
    // a rule of the file is what the file says, also where a new one could not say it
    if let Some(rule) = rule.as_ref().filter(|_| source.is_none()) {
        xlsx_ops::check_data_validation(rule).map_err(|error| error.to_string())?;
    }
    let edit = DataValidationEdit {
        range,
        rule,
        source,
    };
    if encode_edit(&edit) != json {
        return Err("data validation is not in stored form".to_owned());
    }
    Ok(edit)
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_the_stored_form_reads_back() {
        let edit = DataValidationEdit {
            range: CellRange::parse_a1("A1:B2").unwrap(),
            rule: Some(DataValidationRule {
                values: vec!["Yes".into(), "No".into()],
                ..DataValidationRule::new(xlsx_model::DataValidationType::List)
            }),
            source: None,
        };
        let json = encode_edit(&edit);
        assert!(!json.contains("source"), "{json}");
        assert_eq!(decode_edit(&json).unwrap(), edit);
        for (rule, source) in [
            (
                Some(DataValidationRule::new(
                    xlsx_model::DataValidationType::List,
                )),
                Some(3),
            ),
            (None, Some(0)),
        ] {
            let edit = DataValidationEdit {
                rule,
                source,
                ..edit.clone()
            };
            assert_eq!(decode_edit(&encode_edit(&edit)).unwrap(), edit);
        }
        assert_eq!(
            decode_edit(r#"{"range":"C3","rule":null}"#).unwrap().rule,
            None
        );
        for other in [
            json.replace("A1:B2", "$A$1:B2"),
            json.replace("A1:B2", "B2:A1"),
            json.replace("A1:B2", "XFE1"),
            json.replace("\"list\"", "\"whole\""),
            json.replace("Yes", "Yes,No"),
            json.replace("{\"range\"", "{\"extra\":1,\"range\""),
            format!(" {json}"),
        ] {
            assert!(decode_edit(&other).is_err(), "{other}");
        }
    }
}
