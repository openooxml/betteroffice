use serde::{Deserialize, Deserializer, Serialize};

#[derive(Clone, Copy, Debug, Default, PartialEq, Serialize)]
#[serde(rename_all = "camelCase")]
pub enum TrackedChangeAppearance {
    #[default]
    Default,
    Word,
}

impl<'de> Deserialize<'de> for TrackedChangeAppearance {
    fn deserialize<D: Deserializer<'de>>(deserializer: D) -> Result<Self, D::Error> {
        let value = serde_json::Value::deserialize(deserializer)?;
        Ok(if value.as_str() == Some("word") {
            Self::Word
        } else {
            Self::Default
        })
    }
}

impl TrackedChangeAppearance {
    pub(super) fn is_default(&self) -> bool {
        matches!(self, Self::Default)
    }

    pub(crate) fn is_word(&self) -> bool {
        matches!(self, Self::Word)
    }
}

const AUTHOR_PALETTE: [&str; 20] = [
    "#D13438", "#0078D4", "#5C2E91", "#498205", "#CC3595", "#7160E8", "#038387", "#6D5700",
    "#CF0F1F", "#4E6AED", "#B146C2", "#394146", "#0B6A0B", "#CA5010", "#750B1C", "#5D5A58",
    "#881798", "#69797E", "#005B70", "#8E562E",
];

pub(super) const MOVE_COLOR: &str = "#2C6234";

pub(super) fn author_color(author: Option<&str>) -> &'static str {
    let slot = author
        .map(str::trim)
        .filter(|name| !name.is_empty() && *name != "Unknown")
        .map_or(0, |name| fnv1a(name) as usize % AUTHOR_PALETTE.len());
    AUTHOR_PALETTE[slot]
}

fn fnv1a(text: &str) -> u32 {
    text.bytes().fold(0x811c_9dc5, |hash, byte| {
        (hash ^ u32::from(byte)).wrapping_mul(0x0100_0193)
    })
}

#[cfg(test)]
mod tests {
    use super::{AUTHOR_PALETTE, author_color};

    #[test]
    fn author_colors_trim_names_and_use_slot_zero_for_missing_authors() {
        assert_eq!(author_color(Some("A ")), author_color(Some("A")));
        for author in [
            None,
            Some(""),
            Some("  "),
            Some("Unknown"),
            Some(" Unknown "),
        ] {
            assert_eq!(author_color(author), AUTHOR_PALETTE[0], "{author:?}");
        }
    }
}
