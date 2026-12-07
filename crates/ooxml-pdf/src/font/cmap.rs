use std::{collections::BTreeMap, fmt::Write};

use pdf_writer::{
    Name, Str,
    types::{SystemInfo, UnicodeCmap},
};

use crate::{GlyphRun, PdfError};

use super::cff::Cff;

/// Assigns the source text to the first widest glyph in each cluster (adapted from openooxml/betteroffice#2523)
fn cluster_text(run: &GlyphRun) -> Result<Vec<&str>, PdfError> {
    let invalid = || PdfError::InvalidDocument("invalid glyph run cluster range".into());
    let mut texts = Vec::with_capacity(run.glyphs.len());
    let mut ranges = Vec::new();
    for cluster in &run.clusters {
        let text = run
            .text
            .get(cluster.text.start as usize..cluster.text.end as usize)
            .ok_or_else(invalid)?;
        if !text.is_empty() {
            ranges.push((cluster.text.start, cluster.text.end));
        }
        let start = cluster.glyphs.start as usize;
        if start != texts.len() {
            return Err(invalid());
        }
        let glyphs = run
            .glyphs
            .get(start..cluster.glyphs.end as usize)
            .ok_or_else(invalid)?;
        let Some(first) = glyphs.first() else {
            continue;
        };
        let mut widest = (0, first.advance);
        for (index, glyph) in glyphs.iter().enumerate().skip(1) {
            if glyph.advance > widest.1 {
                widest = (index, glyph.advance);
            }
        }
        texts.resize(texts.len() + glyphs.len(), "\u{200b}");
        texts[start + widest.0] = if text.is_empty() && glyphs[widest.0].id == 0 {
            "\u{fffd}"
        } else {
            text
        };
    }
    ranges.sort_unstable();
    if texts.len() != run.glyphs.len() || ranges.windows(2).any(|pair| pair[0].1 > pair[1].0) {
        return Err(invalid());
    }
    Ok(texts)
}

/// Per-font glyph use and character codes, allocated in drawing order.
pub(super) struct Cids {
    glyphs: BTreeMap<u16, BTreeMap<String, u16>>,
    glyph_count: u16,
    aliases: bool,
    next_alias: u32,
}

impl Cids {
    pub(super) fn new(glyph_count: u16, aliases: bool) -> Self {
        Self {
            glyphs: BTreeMap::new(),
            glyph_count,
            aliases,
            next_alias: u32::from(glyph_count),
        }
    }

    /// Allocates a distinct code per glyph and source text (adapted from openooxml/betteroffice#2523)
    pub(super) fn use_run(&mut self, run: &GlyphRun) -> Result<Vec<u16>, PdfError> {
        let texts = cluster_text(run)?;
        if run.glyphs.iter().any(|glyph| glyph.id >= self.glyph_count) {
            return Err(PdfError::InvalidDocument("glyph ID is out of range".into()));
        }
        let mut allocated: BTreeMap<u16, BTreeMap<&str, u16>> = BTreeMap::new();
        let mut next = self.next_alias;
        let mut cids = Vec::with_capacity(texts.len());
        for (glyph, text) in run.glyphs.iter().zip(texts) {
            let existing = self.glyphs.get(&glyph.id);
            if let Some(cid) = existing.and_then(|mappings| mappings.get(text)) {
                cids.push(*cid);
                continue;
            }
            let new = allocated.entry(glyph.id).or_default();
            if let Some(cid) = new.get(text) {
                cids.push(*cid);
                continue;
            }
            let cid = if existing.is_none() && new.is_empty() {
                glyph.id
            } else {
                if !self.aliases {
                    cids.push(glyph.id);
                    continue;
                }
                let cid = u16::try_from(next).map_err(|_| {
                    PdfError::InvalidDocument("font has too many PDF character codes".into())
                })?;
                next += 1;
                cid
            };
            new.insert(text, cid);
            cids.push(cid);
        }
        for (gid, mappings) in allocated {
            self.glyphs.entry(gid).or_default().extend(
                mappings
                    .into_iter()
                    .map(|(text, cid)| (text.to_owned(), cid)),
            );
        }
        self.next_alias = next;
        Ok(cids)
    }

    /// Lists the glyphs required by the font program.
    pub(super) fn gids(&self) -> impl Iterator<Item = u16> + '_ {
        self.glyphs.keys().copied()
    }

    /// Lists each PDF code with its glyph ID and source text.
    pub(super) fn mappings(&self) -> BTreeMap<u16, (u16, &str)> {
        self.glyphs
            .iter()
            .flat_map(|(&gid, entries)| {
                entries
                    .iter()
                    .map(move |(text, &cid)| (cid, (gid, text.as_str())))
            })
            .collect()
    }
}

/// Builds the UTF-16BE extraction CMap (adapted from openooxml/betteroffice#2523)
pub(super) fn to_unicode(mappings: &BTreeMap<u16, (u16, &str)>) -> Vec<u8> {
    let mut cmap = UnicodeCmap::<u16>::new(
        Name(b"BOToUnicode"),
        SystemInfo {
            registry: Str(b"Adobe"),
            ordering: Str(b"UCS"),
            supplement: 0,
        },
    );
    for (&cid, &(_, text)) in mappings {
        if !text.is_empty() {
            cmap.pair_with_multiple(cid, text.chars());
        }
    }
    cmap.finish().into_vec()
}

/// Builds a character-code CMap when CFF native CIDs differ from PDF codes.
pub(super) fn cff_encoding(cff: &Cff<'_>, name: &str, targets: &[(u16, u16)]) -> Option<String> {
    if cff.registry == b"Adobe"
        && cff.ordering == b"Identity"
        && cff.supplement == 0
        && targets.iter().all(|(code, cid)| code == cid)
    {
        return None;
    }
    let mut cmap = String::from("/CIDInit /ProcSet findresource begin\n12 dict begin\nbegincmap\n");
    cmap.push_str("/CIDSystemInfo << /Registry <");
    for byte in cff.registry {
        write!(&mut cmap, "{byte:02X}").ok()?;
    }
    cmap.push_str("> /Ordering <");
    for byte in cff.ordering {
        write!(&mut cmap, "{byte:02X}").ok()?;
    }
    writeln!(&mut cmap, "> /Supplement {} >> def", cff.supplement).ok()?;
    writeln!(&mut cmap, "/CMapName /{name} def").ok()?;
    cmap.push_str(
        "/CMapType 1 def\n/WMode 0 def\n\
         1 begincodespacerange\n<0000> <FFFF>\nendcodespacerange\n",
    );
    for block in targets.chunks(100) {
        writeln!(&mut cmap, "{} begincidchar", block.len()).ok()?;
        for (code, cid) in block {
            writeln!(&mut cmap, "<{code:04X}> {cid}").ok()?;
        }
        cmap.push_str("endcidchar\n");
    }
    cmap.push_str("endcmap\nCMapName currentdict /CMap defineresource pop\nend\nend\n");
    Some(cmap)
}
