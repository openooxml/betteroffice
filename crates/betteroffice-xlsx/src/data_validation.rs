//! One stored form of a data validation edit, shared by the collaborative
//! document, snapshots and the recovery journal.

use serde::{Deserialize, Serialize};
use xlsx_model::{CellRange, DataValidationEdit, DataValidationRule};

/// The longest stored edit: a rule with formulas a sheet rename grew.
pub(crate) const MAX_STORED_EDIT_BYTES: usize = 128 * 1024;

#[derive(Serialize)]
struct Stored<'a> {
    range: String,
    rule: &'a Option<DataValidationRule>,
}

#[derive(Deserialize)]
#[serde(deny_unknown_fields)]
struct Parsed {
    range: String,
    rule: Option<DataValidationRule>,
}

pub(crate) fn encode_edit(edit: &DataValidationEdit) -> String {
    serde_json::to_string(&Stored {
        range: edit.range.to_a1(),
        rule: &edit.rule,
    })
    .expect("a data validation always encodes")
}

/// Reads an edit in the exact form [`encode_edit`] writes.
pub(crate) fn decode_edit(json: &str) -> Result<DataValidationEdit, String> {
    if json.len() > MAX_STORED_EDIT_BYTES {
        return Err("data validation exceeds its size limit".to_owned());
    }
    let Parsed { range, rule } =
        serde_json::from_str(json).map_err(|error| format!("invalid data validation: {error}"))?;
    let range = CellRange::parse_a1(&range)
        .map_err(|_| format!("invalid data validation range {range}"))
        .and_then(|range| {
            xlsx_ops::data_validation_range(range).map_err(|error| error.to_string())
        })?;
    if let Some(rule) = &rule {
        xlsx_ops::check_data_validation(rule).map_err(|error| error.to_string())?;
    }
    let edit = DataValidationEdit { range, rule };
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
        };
        let json = encode_edit(&edit);
        assert_eq!(decode_edit(&json).unwrap(), edit);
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
