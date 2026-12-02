//! The families an export draws with the raster crate's embedded face.

use std::collections::BTreeMap;

use betteroffice_fonts::{FontPolicy, FontSubstitution, SubstitutionReason};
use xlsx_render::{DisplayList, DrawCmd};

use crate::{Error, Result};

/// The family the raster crate embeds and draws with when no face covers a run.
pub(crate) const EMBEDDED_FAMILY: &str = "Carlito";

/// The family a CSS-style list such as a chart's `"Calibri", sans-serif` asks for first, as the canvas reads it.
pub(crate) fn primary_family(family: &str) -> &str {
    let head = family.split(',').next().unwrap_or(family).trim();
    let head = head
        .strip_prefix('"')
        .and_then(|inner| inner.strip_suffix('"'))
        .or_else(|| {
            head.strip_prefix('\'')
                .and_then(|inner| inner.strip_suffix('\''))
        })
        .unwrap_or(head);
    if head.is_empty() { family } else { head }
}

/// The stand-ins for runs `supplied` does not cover, which the embedded face draws; strict refuses them.
pub(crate) fn embedded_report(
    display: &DisplayList,
    policy: FontPolicy,
    supplied: impl Fn(&str, bool, bool, bool) -> bool,
) -> Result<Vec<FontSubstitution>> {
    let mut merged: BTreeMap<String, FontSubstitution> = BTreeMap::new();
    for command in &display.commands {
        let DrawCmd::Text {
            font_family,
            bold,
            italic,
            chart,
            ..
        } = command
        else {
            continue;
        };
        let pieces = xlsx_render::run_pieces(command).unwrap_or_default();
        let own = (font_family, *bold, *italic);
        let runs = pieces
            .iter()
            .map(|piece| (&piece.font_family, piece.bold, piece.italic));
        for (index, (font_family, bold, italic)) in std::iter::once(own).chain(runs).enumerate() {
            let family = font_family.as_deref().unwrap_or("Calibri");
            let requested = primary_family(family).trim();
            if requested.eq_ignore_ascii_case(EMBEDDED_FAMILY)
                || supplied(family, bold, italic, *chart)
            {
                continue;
            }
            if policy == FontPolicy::Strict {
                return Err(Error::FontUnavailable {
                    family: requested.to_owned(),
                });
            }
            let entry =
                merged
                    .entry(requested.to_lowercase())
                    .or_insert_with(|| FontSubstitution {
                        requested: requested.to_owned(),
                        used: EMBEDDED_FAMILY.to_owned(),
                        reason: SubstitutionReason::Fallback,
                        runs: 0,
                    });
            if index > 0 || pieces.is_empty() {
                entry.runs = entry.runs.saturating_add(1);
            }
        }
    }
    Ok(merged.into_values().collect())
}
