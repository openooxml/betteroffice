use std::io::Write;

use flate2::{Compression, write::ZlibEncoder};
use pdf_writer::{Dict, Filter, Finish, Name, Pdf, Rect, Ref, TextStr};

use crate::hash::DocumentId;
use crate::page::{Document, Metadata};

use super::content::{self, Resource, Stream};
use super::{PdfError, PdfOutput, Warning, WarningKind, WriteOptions};

/// Writes the validated pages, metadata, and trailer.
pub(super) fn serialize(doc: &Document, opts: &WriteOptions) -> Result<PdfOutput, PdfError> {
    let mut pdf = Pdf::new();
    let catalog = Ref::new(1);
    let tree = Ref::new(2);
    let mut next = 3i32;
    let mut kids = Vec::new();
    let mut digest = DocumentId::new();
    let mut warnings = Vec::new();
    if ignores_document_features(doc) {
        warnings.push(unsupported(None));
    }
    pdf.catalog(catalog).pages(tree);

    for (index, page) in doc.pages.iter().enumerate() {
        let content = content::render(page, opts.max_memory)?;
        let id = Ref::new(next);
        let stream_id = Ref::new(next.checked_add(1).ok_or_else(too_many_objects)?);
        let first_resource = next.checked_add(2).ok_or_else(too_many_objects)?;
        let resource_count =
            i32::try_from(content.resources.len()).map_err(|_| too_many_objects())?;
        next = first_resource
            .checked_add(resource_count)
            .ok_or_else(too_many_objects)?;
        kids.push(id);
        if content.unsupported {
            warnings.push(unsupported(Some(index as u32)));
        }

        let bounds = Rect::new(0.0, 0.0, page.width, page.height);
        let mut writer = pdf.page(id);
        writer.parent(tree).media_box(bounds).contents(stream_id);
        if !content.resources.is_empty() {
            transparency_group(&mut writer, false);
        }
        write_resources(
            &mut writer,
            &content.stream,
            &content.resources,
            first_resource,
        );
        writer.finish();

        digest.update(&page.width.to_le_bytes());
        digest.update(&page.height.to_le_bytes());
        digest.update(content.stream.text.as_bytes());
        let compressed = deflate(content.stream.text.as_bytes());
        pdf.stream(stream_id, &compressed)
            .filter(Filter::FlateDecode);

        for (index, resource) in content.resources.iter().enumerate() {
            let id = resource_id(first_resource, index);
            match resource {
                Resource::Alpha { stroke, value } => {
                    let start = pdf.as_bytes().len();
                    let mut state = pdf.ext_graphics(id);
                    if *stroke {
                        state.stroking_alpha(*value);
                    } else {
                        state.non_stroking_alpha(*value);
                    }
                    state.finish();
                    digest.update(&pdf.as_bytes()[start..]);
                }
                Resource::Form(stream) => {
                    digest.update(stream.text.as_bytes());
                    let compressed = deflate(stream.text.as_bytes());
                    let mut form = pdf.stream(id, &compressed);
                    form.filter(Filter::FlateDecode);
                    form.pair(Name(b"Type"), Name(b"XObject"));
                    form.pair(Name(b"Subtype"), Name(b"Form"));
                    form.pair(Name(b"BBox"), bounds);
                    transparency_group(&mut form, true);
                    write_resources(&mut form, stream, &content.resources, first_resource);
                }
            }
        }
        check_size(pdf.as_bytes().len(), opts.max_bytes)?;
    }

    pdf.pages(tree).count(kids.len() as i32).kids(kids);
    if let Some(metadata) = &doc.metadata {
        write_info(&mut pdf, Ref::new(next), metadata);
    }
    let id = digest.finish();
    pdf.set_file_id((id.to_vec(), id.to_vec()));
    let bytes = pdf.finish();
    check_size(bytes.len(), opts.max_bytes)?;
    Ok(PdfOutput { bytes, warnings })
}

fn too_many_objects() -> PdfError {
    PdfError::InvalidDocument("too many PDF objects".into())
}

fn ignores_document_features(doc: &Document) -> bool {
    !doc.outline.is_empty()
        || doc.lang.as_ref().is_some_and(|lang| !lang.is_empty())
        || doc.pages.iter().any(|page| {
            page.label.as_ref().is_some_and(|label| !label.is_empty()) || !page.artifacts.is_empty()
        })
}

fn unsupported(page: Option<u32>) -> Warning {
    Warning {
        page,
        kind: WarningKind::OpUnsupported,
    }
}

fn resource_id(first: i32, index: usize) -> Ref {
    Ref::new(first + index as i32)
}

fn transparency_group(dict: &mut Dict<'_>, isolated: bool) {
    let mut group = dict.insert(Name(b"Group")).dict();
    group.pair(Name(b"S"), Name(b"Transparency"));
    if isolated {
        group.pair(Name(b"I"), true);
    }
    group.pair(Name(b"CS"), Name(b"DeviceRGB"));
}

fn write_resources(dict: &mut Dict<'_>, stream: &Stream, resources: &[Resource], first: i32) {
    let mut dictionary = dict.insert(Name(b"Resources")).dict();
    for (key, forms) in [(Name(b"ExtGState"), false), (Name(b"XObject"), true)] {
        let mut entries = stream
            .resources
            .iter()
            .copied()
            .filter(|&index| matches!(resources[index], Resource::Form(_)) == forms)
            .peekable();
        if entries.peek().is_some() {
            let mut category = dictionary.insert(key).dict();
            for index in entries {
                let name = resources[index].name(index);
                category.pair(Name(name.as_bytes()), resource_id(first, index));
            }
        }
    }
}

fn deflate(bytes: &[u8]) -> Vec<u8> {
    let mut encoder = ZlibEncoder::new(Vec::new(), Compression::new(6));
    encoder.write_all(bytes).expect("in-memory deflate");
    encoder.finish().expect("in-memory deflate")
}

fn check_size(size: usize, limit: Option<u64>) -> Result<(), PdfError> {
    if let Some(limit) = limit
        && size as u64 > limit
    {
        return Err(PdfError::MaxBytesExceeded { limit });
    }
    Ok(())
}

fn write_info(pdf: &mut Pdf, id: Ref, metadata: &Metadata) {
    let mut info = pdf.document_info(id);
    for (key, value) in [
        (Name(b"Title"), &metadata.title),
        (Name(b"Author"), &metadata.author),
        (Name(b"Subject"), &metadata.subject),
        (Name(b"Keywords"), &metadata.keywords),
        (Name(b"Creator"), &metadata.creator),
    ] {
        if let Some(value) = value {
            info.pair(key, TextStr(value));
        }
    }
    if let Some(value) = &metadata.creation_date {
        info.pair(Name(b"CreationDate"), TextStr(&pdf_date(value)));
    }
}

/// Converts an ISO 8601 calendar date and optional time to PDF date syntax.
fn pdf_date(iso: &str) -> String {
    if iso.starts_with("D:") {
        return iso.to_owned();
    }
    let (date, time) = iso.split_once('T').unwrap_or((iso, ""));
    let (time, zone) = time.split_at(time.find(['Z', '+', '-']).unwrap_or(time.len()));
    let time = time.split(['.', ',']).next().unwrap_or_default();
    let mut result = String::from("D:");
    result.extend(date.chars().filter(|&ch| ch != '-'));
    result.extend(time.chars().filter(|&ch| ch != ':'));
    let offset: Vec<_> = zone.bytes().filter(|&byte| byte != b':').collect();
    match offset.as_slice() {
        [sign @ (b'+' | b'-'), h1, h2, m1, m2] => {
            result.extend([*sign, *h1, *h2, b'\'', *m1, *m2, b'\''].map(char::from))
        }
        [sign @ (b'+' | b'-'), h1, h2] => {
            result.extend([*sign, *h1, *h2, b'\'', b'0', b'0', b'\''].map(char::from))
        }
        _ => result.push_str(zone),
    }
    result
}
