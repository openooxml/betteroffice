use std::{
    borrow::Cow,
    collections::{BTreeMap, HashMap, btree_map::Entry},
    io::Write,
};

use flate2::{Compression, write::ZlibEncoder};
use pdf_writer::{
    Filter, Name, Pdf, Rect, Ref, Str,
    types::{CidFontType, FontFlags, SystemInfo},
};

use crate::{Embedding, Font, FontId, GlyphRun, PdfError, Warning, WarningKind, hash::DocumentId};

use self::{cff::Cff, cmap::Cids, sfnt::Face};

mod cff;
mod cmap;
mod policy;
mod sfnt;
mod subset;
#[cfg(test)]
mod tests;

/// Reports whether the selected face can be embedded.
pub(crate) fn embedding(font: &Font) -> Result<Embedding, PdfError> {
    let face = Face::parse(font, FontId(0))?;
    Ok(policy::embedding(&face))
}

/// Collects text codes and embeds each used font once.
pub(crate) struct FontSet<'a> {
    fonts: &'a [Font],
    used: BTreeMap<u32, (Face<'a>, Embedding, Cids)>,
}

impl<'a> FontSet<'a> {
    /// Starts a font set over the document's registered faces.
    #[allow(
        dead_code,
        reason = "The content writer will construct the font set in S2"
    )]
    pub(crate) fn new(fonts: &'a [Font]) -> Self {
        Self {
            fonts,
            used: BTreeMap::new(),
        }
    }

    /// Registers a run and returns its PDF character codes in drawing order.
    #[allow(
        dead_code,
        reason = "The content writer will register glyph runs in S2"
    )]
    pub(crate) fn use_run(&mut self, run: &GlyphRun) -> Result<Vec<u16>, PdfError> {
        match self.used.entry(run.font.0) {
            Entry::Occupied(mut entry) => {
                let (_, _, cids) = entry.get_mut();
                cids.use_run(run)
            }
            Entry::Vacant(entry) => {
                let font = self.fonts.get(run.font.0 as usize).ok_or_else(|| {
                    PdfError::InvalidDocument(format!("font index {} is out of range", run.font.0))
                })?;
                let face = Face::parse(font, run.font)?;
                let embedding = policy::embedding(&face);
                if embedding == Embedding::Forbidden {
                    return Err(PdfError::FontNotEmbeddable { font: run.font });
                }
                let aliases = face.cff.as_ref().is_none_or(Cff::is_cid_keyed);
                let mut cids = Cids::new(face.glyph_count(), aliases);
                let codes = cids.use_run(run)?;
                if !codes.is_empty() {
                    entry.insert((face, embedding, cids));
                }
                Ok(codes)
            }
        }
    }

    /// Writes the fonts in font ID order and returns their Type 0 references.
    #[allow(
        dead_code,
        reason = "The content writer will write font resources in S2"
    )]
    pub(crate) fn write(
        self,
        pdf: &mut Pdf,
        next_ref: &mut i32,
    ) -> Result<(HashMap<FontId, Ref>, Vec<Warning>), PdfError> {
        let mut refs = HashMap::new();
        let mut warnings = Vec::new();
        for (_, (face, embedding, cids)) in self.used {
            let id = face.id;
            let font = &self.fonts[id.0 as usize];
            if font.index != 0 {
                warnings.push(Warning {
                    page: None,
                    kind: WarningKind::FontCollectionIndexIgnored { font: id },
                });
            }
            if !font.coords.is_empty() {
                warnings.push(Warning {
                    page: None,
                    kind: WarningKind::FontVariationIgnored { font: id },
                });
            }
            let full = embedding == Embedding::Full;
            let bytes = if full {
                warnings.push(Warning {
                    page: None,
                    kind: WarningKind::FontEmbeddedWhole { font: id },
                });
                subset::whole(&face)
            } else {
                subset::truetype(&face, cids.gids()).map(Cow::Owned)
            }
            .ok_or(PdfError::MalformedFont { font: id })?;
            refs.insert(id, write_font(pdf, next_ref, &face, &cids, &bytes, full)?);
        }
        Ok((refs, warnings))
    }
}

/// Writes a Type 0 font, its descendant, and the supporting objects (adapted from openooxml/betteroffice#2523)
fn write_font(
    pdf: &mut Pdf,
    next_ref: &mut i32,
    face: &Face<'_>,
    cids: &Cids,
    bytes: &[u8],
    full: bool,
) -> Result<Ref, PdfError> {
    let malformed = || PdfError::MalformedFont { font: face.id };
    let cff = face.cff.as_ref();
    let cid_keyed = cff.filter(|cff| cff.is_cid_keyed());
    let base = face
        .name()
        .unwrap_or_else(|| format!("BOFont{}", face.id.0));
    let base = if full {
        base
    } else {
        format!("{}+{base}", subset_tag(bytes))
    };
    let mappings = cids.mappings();
    let mut widths = BTreeMap::new();
    let mut targets = Vec::new();
    for (&code, &(gid, _)) in &mappings {
        let cid = cid_keyed.map_or(code, |cff| cff.cid(gid));
        if cid_keyed.is_some() {
            targets.push((code, cid));
        }
        widths.insert(cid, face.width(gid).ok_or_else(malformed)?);
    }
    let encoding_name = format!("BOEncoding-{}", face.id.0);
    let encoding = cid_keyed.and_then(|cff| cmap::cff_encoding(cff, &encoding_name, &targets));
    let remap = cff.is_none() && mappings.iter().any(|(&cid, &(gid, _))| cid != gid);
    let map = if remap {
        let length = usize::from(*mappings.last_key_value().ok_or_else(malformed)?.0) + 1;
        let mut map: Vec<u8> = (0..face.glyph_count()).flat_map(u16::to_be_bytes).collect();
        map.resize(length * 2, 0);
        for (&cid, &(gid, _)) in &mappings {
            let offset = usize::from(cid) * 2;
            map[offset..offset + 2].copy_from_slice(&gid.to_be_bytes());
        }
        Some(deflate(&map)?)
    } else {
        None
    };
    let metrics = Metrics::read(face).ok_or_else(malformed)?;
    let length = i32::try_from(bytes.len()).map_err(|_| malformed())?;
    let compressed = deflate(bytes)?;
    let to_unicode = cmap::to_unicode(&mappings);
    let extra_object = encoding.is_some() || map.is_some();
    let first = *next_ref;
    *next_ref = first
        .checked_add(5 + i32::from(extra_object))
        .filter(|_| first > 0)
        .ok_or_else(|| PdfError::InvalidDocument("too many PDF objects".into()))?;
    let type0 = Ref::new(first);
    let descendant = Ref::new(first + 1);
    let descriptor_id = Ref::new(first + 2);
    let file = Ref::new(first + 3);
    let unicode = Ref::new(first + 4);
    let extra = extra_object.then(|| Ref::new(first + 5));

    {
        let type0_name = if cff.is_some() {
            let name = if encoding.is_some() {
                encoding_name.as_str()
            } else {
                "Identity-H"
            };
            format!("{base}-{name}")
        } else {
            base.clone()
        };
        let mut font = pdf.type0_font(type0);
        font.base_font(Name(type0_name.as_bytes()))
            .descendant_font(descendant)
            .to_unicode(unicode);
        if let (Some(_), Some(extra)) = (&encoding, extra) {
            font.pair(Name(b"Encoding"), extra);
        } else {
            font.encoding_predefined(Name(b"Identity-H"));
        }
    }

    let base = Name(base.as_bytes());
    {
        let mut font = pdf.cid_font(descendant);
        font.subtype(if cff.is_some() {
            CidFontType::Type0
        } else {
            CidFontType::Type2
        })
        .base_font(base)
        .system_info(system_info(cff))
        .font_descriptor(descriptor_id)
        .default_width(1000.0);
        if cff.is_none() {
            if let Some(extra) = extra {
                font.cid_to_gid_map_stream(extra);
            } else {
                font.cid_to_gid_map_predefined(Name(b"Identity"));
            }
        }
        let widths: Vec<_> = widths.into_iter().collect();
        let mut remaining = widths.as_slice();
        let mut writer = font.widths();
        while let Some(&(start, _)) = remaining.first() {
            let count = remaining
                .windows(2)
                .position(|pair| u32::from(pair[0].0) + 1 != u32::from(pair[1].0))
                .map_or(remaining.len(), |position| position + 1);
            let (group, tail) = remaining.split_at(count);
            writer.consecutive(start, group.iter().map(|&(_, width)| width));
            remaining = tail;
        }
    }

    {
        let mut descriptor = pdf.font_descriptor(descriptor_id);
        descriptor
            .name(base)
            .flags(metrics.flags)
            .bbox(metrics.bbox)
            .italic_angle(metrics.italic_angle)
            .ascent(metrics.ascent)
            .descent(metrics.descent)
            .cap_height(metrics.cap_height)
            .stem_v(metrics.stem_v);
        if cff.is_some() {
            descriptor.font_file3(file);
        } else {
            descriptor.font_file2(file);
        }
    }

    {
        let mut stream = pdf.stream(file, &compressed);
        stream.filter(Filter::FlateDecode);
        if cff.is_some() {
            stream.pair(Name(b"Subtype"), Name(b"OpenType"));
        } else {
            stream.pair(Name(b"Length1"), length);
        }
    }
    if let Some(extra) = extra {
        if let Some(map) = map {
            pdf.stream(extra, &map).filter(Filter::FlateDecode);
        } else if let Some(encoding) = encoding {
            let mut stream = pdf.stream(extra, encoding.as_bytes());
            stream.pair(Name(b"Type"), Name(b"CMap"));
            stream.pair(Name(b"CMapName"), Name(encoding_name.as_bytes()));
            let info = system_info(cff);
            let mut dict = stream.insert(Name(b"CIDSystemInfo")).dict();
            dict.pair(Name(b"Registry"), info.registry);
            dict.pair(Name(b"Ordering"), info.ordering);
            dict.pair(Name(b"Supplement"), info.supplement);
        }
    }
    pdf.cmap(unicode, &to_unicode);
    Ok(type0)
}

fn system_info<'a>(cff: Option<&Cff<'a>>) -> SystemInfo<'a> {
    cff.map_or(
        SystemInfo {
            registry: Str(b"Adobe"),
            ordering: Str(b"Identity"),
            supplement: 0,
        },
        |cff| SystemInfo {
            registry: Str(cff.registry),
            ordering: Str(cff.ordering),
            supplement: cff.supplement,
        },
    )
}

/// Compresses a font stream (adapted from openooxml/betteroffice#2523)
fn deflate(bytes: &[u8]) -> Result<Vec<u8>, PdfError> {
    let error = |err| PdfError::InvalidDocument(format!("font stream compression failed ({err})"));
    let mut encoder = ZlibEncoder::new(Vec::new(), Compression::default());
    encoder.write_all(bytes).map_err(error)?;
    let bytes = encoder.finish().map_err(error)?;
    i32::try_from(bytes.len())
        .map_err(|_| PdfError::InvalidDocument("compressed font stream is too large".into()))?;
    Ok(bytes)
}

fn subset_tag(bytes: &[u8]) -> String {
    let mut digest = DocumentId::new();
    digest.update(bytes);
    let mut value = u128::from_be_bytes(digest.finish());
    let tag = [(); 6].map(|()| {
        let letter = char::from(b'A' + (value % 26) as u8);
        value /= 26;
        letter
    });
    tag.into_iter().collect()
}

struct Metrics {
    bbox: Rect,
    italic_angle: f32,
    ascent: f32,
    descent: f32,
    cap_height: f32,
    stem_v: f32,
    flags: FontFlags,
}

impl Metrics {
    fn read(face: &Face<'_>) -> Option<Self> {
        use sfnt::{i16_at, read, u16_at, u32_at};

        let head = face.table(b"head")?;
        let hhea = face.table(b"hhea")?;
        let os2 = face.table(b"OS/2").unwrap_or_default();
        let post = face.table(b"post").unwrap_or_default();
        let scaled = |value| face.scale(f32::from(value));
        let bbox = Rect::new(
            scaled(i16_at(head, 36)?),
            scaled(i16_at(head, 38)?),
            scaled(i16_at(head, 40)?),
            scaled(i16_at(head, 42)?),
        );
        let style = u16_at(head, 44)?;
        let selection = u16_at(os2, 62).unwrap_or_default();
        let (height, ascent_at, descent_at) = if selection & 0x0080 != 0 {
            (os2, 68, 70)
        } else {
            (hhea, 4, 6)
        };
        let ascent = scaled(i16_at(height, ascent_at)?);
        let descent = scaled(i16_at(height, descent_at)?);
        let cap_height = if u16_at(os2, 0).is_some_and(|version| version >= 2) {
            i16_at(os2, 88)
                .filter(|height| *height > 0)
                .map_or(ascent, scaled)
        } else {
            ascent
        };
        let italic_angle =
            read(post, 4).map_or(0.0, |angle| i32::from_be_bytes(angle) as f32 / 65536.0);
        let weight = f32::from(u16_at(os2, 4).unwrap_or(400).clamp(100, 900));
        let stem_v = 50.0 + 0.00015 * weight * weight;
        let mut flags = FontFlags::SYMBOLIC;
        if u32_at(post, 12).unwrap_or_default() != 0 {
            flags |= FontFlags::FIXED_PITCH;
        }
        if style & 2 != 0 || selection & 1 != 0 || italic_angle != 0.0 {
            flags |= FontFlags::ITALIC;
        }
        if style & 1 != 0 || selection & 0x0020 != 0 || weight >= 700.0 {
            flags |= FontFlags::FORCE_BOLD;
        }
        if os2.get(30).is_some_and(|class| (1..=7).contains(class)) {
            flags |= FontFlags::from_bits_retain(1 << 1);
        }
        Some(Self {
            bbox,
            italic_angle,
            ascent,
            descent,
            cap_height,
            stem_v,
            flags,
        })
    }
}
