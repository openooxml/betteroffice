use std::collections::BTreeSet;
use std::io::{self, Write};

use flate2::{Compression, write::ZlibEncoder};
use pdf_writer::{Date, Dict, Filter, Finish, Name, Pdf, Rect, Ref, TextStr};

use crate::font::FontSet;
use crate::hash::DocumentId;
use crate::page::{Document, FontId, ImageId, Metadata, Point, Rect as ModelRect};

use super::content::{self, Resource, Stream};
use super::gradient::{GradientRef, GradientSet, Pattern};
use super::image::{self, ImageRef, ImageSet};
use super::navigation::{LinkGoal, Navigation, NavigationWriter};
use super::structure::{Tags, Trailer};
use super::{
    MemoryBudget, PdfError, PdfOutput, Warning, WarningKind, WriteOptions, canonical_number,
};

const XREF_ENTRY_BYTES: u64 = 20;

/// Writes the validated pages, metadata, and trailer.
pub(super) fn serialize(
    doc: &Document,
    opts: &WriteOptions,
    creation_date: Option<Date>,
) -> Result<PdfOutput, PdfError> {
    let budget = MemoryBudget::new(opts.max_memory);
    if let Some(metadata) = &doc.metadata {
        for value in info_strings(metadata)
            .into_iter()
            .map(|(_, value)| value)
            .chain([metadata.creation_date.as_deref()])
            .flatten()
        {
            budget.charge(value.len() as u64)?;
        }
    }

    let mut pdf = Pdf::new();
    let mut accounted_output = 0;
    // the end of a tagged file packs its objects, so only the whole tells its size
    let limit = opts.max_bytes.filter(|_| doc.structure.is_none());
    let mut check_output = |size: usize| -> Result<(), PdfError> {
        check_size(size, limit)?;
        budget.charge(size.saturating_sub(accounted_output) as u64)?;
        accounted_output = size;
        Ok(())
    };
    let catalog = Ref::new(1);
    let tree = Ref::new(2);
    let mut next = 3i32;
    let mut kids = Vec::new();
    let mut fonts = FontSet::new(&doc.fonts);
    let mut images = ImageSet::new(&doc.images);
    let mut gradients = GradientSet::default();
    let mut font_resources = Vec::new();
    let mut digest = DocumentId::new();
    let mut warnings = Vec::new();
    let mut navigation = Navigation::default();
    let mut tags = Tags::new(doc, &budget)?;
    check_output(pdf.as_bytes().len())?;

    for (index, page) in doc.pages.iter().enumerate() {
        let page_id = reserve_ids(&mut next, 2)?;
        let id = Ref::new(page_id);
        let stream_id = Ref::new(page_id + 1);
        let first_link = navigation.link_count();
        let mut resources = ResourceWriter {
            pdf: &mut pdf,
            next: &mut next,
            budget: &budget,
            check_output: &mut check_output,
            digest: &mut digest,
            images: &mut images,
            gradients: &mut gradients,
            navigation: &mut navigation,
            page: id,
            page_index: index as u32,
        };
        let marks = tags.as_ref().map(|tags| tags.page(index));
        let mut content = content::render(page, &mut fonts, &budget, &mut resources, marks)?;
        if let Some(tags) = &mut tags {
            tags.add_numbers(std::mem::take(&mut content.numbers));
        }
        let uncompressed_size = content.stream.text.len() as u64
            + content
                .resources
                .iter()
                .map(|resource| match resource {
                    Resource::Form { stream, .. } => stream.text.len() as u64,
                    Resource::Alpha { .. } => 0,
                })
                .sum::<u64>();
        let first_resource = reserve_ids(&mut next, content.resources.len())?;
        kids.push(id);
        if content.unsupported {
            warnings.push(unsupported(Some(index as u32)));
        }
        warnings.extend(content.bad_images.iter().map(|&image| Warning {
            page: Some(index as u32),
            kind: WarningKind::ImageUndecodable {
                image: ImageId(image),
            },
        }));

        let [width, height] = [page.width, page.height].map(canonical_number);
        let bounds = Rect::new(0.0, 0.0, width, height);
        if first_link != navigation.link_count() {
            budget.check((navigation.link_count() - first_link) as u64 * 24 + 32)?;
        }
        let mut writer = pdf.page(id);
        writer
            .parent(tree)
            .media_box(bounds)
            .crop_box(bounds)
            .contents(stream_id);
        if tags.is_some() {
            writer.pair(Name(b"StructParents"), index as i32);
            writer.pair(Name(b"Tabs"), Name(b"S"));
        }
        if first_link != navigation.link_count() {
            writer
                .insert(Name(b"Annots"))
                .array()
                .items(navigation.annotations(first_link));
        }
        if !content.resources.is_empty()
            || !content.stream.images.is_empty()
            || !content.stream.resources.masks.is_empty()
        {
            transparency_group(&mut writer, false);
        }
        write_resources(
            &mut writer,
            &content.stream,
            &content.resources,
            first_resource,
            &mut font_resources,
            &mut next,
        )?;
        writer.finish();
        check_output(pdf.as_bytes().len())?;

        digest.update(&width.to_le_bytes());
        digest.update(&height.to_le_bytes());
        digest.update(content.stream.text.as_bytes());
        let compressed = deflate(content.stream.text.as_bytes(), &budget)?;
        budget.check(compressed.bytes.len() as u64)?;
        pdf.stream(stream_id, &compressed.bytes)
            .filter(Filter::FlateDecode);
        check_output(pdf.as_bytes().len())?;
        drop(compressed);

        for (index, resource) in content.resources.iter().enumerate() {
            let id = resource_id(first_resource, index);
            match resource {
                Resource::Alpha { fill, stroke } => {
                    let start = pdf.as_bytes().len();
                    let mut state = pdf.ext_graphics(id);
                    if let Some(value) = fill {
                        state.non_stroking_alpha(canonical_number(*value));
                    }
                    if let Some(value) = stroke {
                        state.stroking_alpha(canonical_number(*value));
                    }
                    state.finish();
                    check_output(pdf.as_bytes().len())?;
                    digest.update(&pdf.as_bytes()[start..]);
                }
                Resource::Form { stream, bbox } => {
                    digest.update(stream.text.as_bytes());
                    let compressed = deflate(stream.text.as_bytes(), &budget)?;
                    budget.check(compressed.bytes.len() as u64)?;
                    let mut form = pdf.stream(id, &compressed.bytes);
                    form.filter(Filter::FlateDecode);
                    form.pair(Name(b"Type"), Name(b"XObject"));
                    form.pair(Name(b"Subtype"), Name(b"Form"));
                    let [left, bottom, right, top] = bbox.map(canonical_number);
                    form.pair(Name(b"BBox"), Rect::new(left, bottom, right, top));
                    transparency_group(&mut form, true);
                    write_resources(
                        &mut form,
                        stream,
                        &content.resources,
                        first_resource,
                        &mut font_resources,
                        &mut next,
                    )?;
                    drop(form);
                    check_output(pdf.as_bytes().len())?;
                }
            }
        }
        drop(content);
        budget.release(uncompressed_size);
    }
    budget.release(gradients.retained());
    drop(gradients);

    pdf.pages(tree)
        .count(kids.len() as i32)
        .kids(kids.iter().copied());
    check_output(pdf.as_bytes().len())?;
    let font_start = pdf.as_bytes().len();
    let (font_refs, font_warnings) = fonts.write(&mut pdf, &mut next, |length| {
        budget.check(length).map(|_| ())
    })?;
    warnings.extend(font_warnings);
    check_output(pdf.as_bytes().len())?;
    if !font_refs.is_empty() {
        digest.update(&pdf.as_bytes()[font_start..]);
    }
    for (id, used) in font_resources {
        let mut dictionary = pdf.indirect(id).dict();
        for font in used {
            let name = format!("F{font}");
            dictionary.pair(Name(name.as_bytes()), font_refs[&FontId(font)]);
        }
        dictionary.finish();
        check_output(pdf.as_bytes().len())?;
    }
    let mut info = None;
    if let Some(metadata) = &doc.metadata {
        let info_id = next;
        next = next.checked_add(1).ok_or_else(too_many_objects)?;
        let encoded: u64 = info_strings(metadata)
            .into_iter()
            .filter_map(|(_, value)| value)
            .map(|value| value.len() as u64 * 4 + 32)
            .sum();
        budget.check(encoded + 128)?;
        let start = pdf.as_bytes().len();
        write_info(&mut pdf, Ref::new(info_id), metadata, creation_date);
        info = Some(Ref::new(info_id));
        check_output(pdf.as_bytes().len())?;
        digest.update(&pdf.as_bytes()[start..]);
    }
    let mut writer = NavigationWriter {
        pdf: &mut pdf,
        next: &mut next,
        budget: &budget,
        check_output: &mut check_output,
        digest: &mut digest,
    };
    let tags = tags
        .map(|tags| tags.write(&mut writer, doc, &kids, navigation.places()))
        .transpose()?;
    warnings.extend(navigation.write(&mut writer, doc, catalog, tree, tags.as_ref())?);
    let id = digest.finish();
    pdf.set_file_id((id.to_vec(), id.to_vec()));
    budget.check(next as u64 * XREF_ENTRY_BYTES)?;
    let bytes = match tags {
        Some(tags) => {
            let trailer = Trailer {
                catalog,
                info,
                id: &id,
            };
            tags.end(pdf, &trailer, &mut next, &budget)?
        }
        None => pdf.finish(),
    };
    check_output(bytes.len())?;
    check_size(bytes.len(), opts.max_bytes)?;
    Ok(PdfOutput { bytes, warnings })
}

pub(super) struct ResourceWriter<'a, 'doc> {
    pdf: &'a mut Pdf,
    next: &'a mut i32,
    budget: &'a MemoryBudget,
    check_output: &'a mut dyn FnMut(usize) -> Result<(), PdfError>,
    digest: &'a mut DocumentId,
    images: &'a mut ImageSet<'doc>,
    gradients: &'a mut GradientSet,
    navigation: &'a mut Navigation<'doc>,
    page: Ref,
    page_index: u32,
}

impl<'doc> ResourceWriter<'_, 'doc> {
    pub(super) fn image(&mut self, id: ImageId) -> Result<Option<ImageRef>, PdfError> {
        let start = self.pdf.as_bytes().len();
        let image = self.images.get(id, |source| {
            image::embed(source, self.pdf, self.next, self.budget)
        })?;
        self.finish(start)?;
        Ok(image)
    }

    pub(super) fn gradient(
        &mut self,
        pattern: Pattern<'_, impl FnOnce() -> Result<[f32; 4], PdfError>>,
    ) -> Result<GradientRef, PdfError> {
        let start = self.pdf.as_bytes().len();
        let gradient = self
            .gradients
            .get(pattern, self.pdf, self.next, self.budget)?;
        self.finish(start)?;
        Ok(gradient)
    }

    pub(super) fn links(
        &mut self,
        rects: impl Iterator<Item = &'doc [ModelRect]>,
        goal: LinkGoal<'doc>,
        matrix: [f64; 6],
    ) -> Result<(), PdfError> {
        self.navigation
            .links(rects, goal, matrix, self.next, self.page_index, self.budget)
    }

    pub(super) fn destination(
        &mut self,
        name: &'doc str,
        point: Point,
        matrix: [f64; 6],
    ) -> Result<(), PdfError> {
        self.navigation
            .destination(name, point, matrix, self.page, self.page_index, self.budget)
    }

    fn finish(&mut self, start: usize) -> Result<(), PdfError> {
        let bytes = self.pdf.as_bytes();
        if let Some(added) = bytes.get(start..).filter(|bytes| !bytes.is_empty()) {
            (self.check_output)(bytes.len())?;
            self.digest.update(added);
        }
        Ok(())
    }
}

pub(super) fn too_many_objects() -> PdfError {
    PdfError::InvalidDocument("too many PDF objects".into())
}

pub(super) fn reserve_ids(next: &mut i32, count: usize) -> Result<i32, PdfError> {
    let count = i32::try_from(count).map_err(|_| too_many_objects())?;
    let first = *next;
    *next = first.checked_add(count).ok_or_else(too_many_objects)?;
    Ok(first)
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

fn write_resources(
    dict: &mut Dict<'_>,
    stream: &Stream,
    resources: &[Resource],
    first: i32,
    font_resources: &mut Vec<(Ref, BTreeSet<u32>)>,
    next: &mut i32,
) -> Result<(), PdfError> {
    let mut dictionary = dict.insert(Name(b"Resources")).dict();
    if !stream.fonts.is_empty() {
        let id = Ref::new(*next);
        *next = next.checked_add(1).ok_or_else(too_many_objects)?;
        dictionary.pair(Name(b"Font"), id);
        font_resources.push((id, stream.fonts.clone()));
    }
    for (key, forms) in [(Name(b"ExtGState"), false), (Name(b"XObject"), true)] {
        let mut entries = stream
            .resources
            .entries
            .iter()
            .copied()
            .filter(|&index| matches!(resources[index], Resource::Form { .. }) == forms)
            .peekable();
        if entries.peek().is_some()
            || forms && !stream.images.is_empty()
            || !forms && !stream.resources.masks.is_empty()
        {
            let mut category = dictionary.insert(key).dict();
            for index in entries {
                let name = resources[index].name(index);
                category.pair(Name(name.as_bytes()), resource_id(first, index));
            }
            if forms {
                for &image in &stream.images {
                    let name = format!("Im{image}");
                    category.pair(Name(name.as_bytes()), Ref::new(image));
                }
            } else {
                for &mask in &stream.resources.masks {
                    let name = format!("SM{mask}");
                    category.pair(Name(name.as_bytes()), Ref::new(mask));
                }
            }
        }
    }
    if !stream.resources.patterns.is_empty() {
        let mut patterns = dictionary.insert(Name(b"Pattern")).dict();
        for &pattern in &stream.resources.patterns {
            let name = format!("P{pattern}");
            patterns.pair(Name(name.as_bytes()), Ref::new(pattern));
        }
    }
    Ok(())
}

pub(super) struct Compressed<'a> {
    pub(super) bytes: Vec<u8>,
    budget: &'a MemoryBudget,
}

impl Write for Compressed<'_> {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        self.budget
            .charge(bytes.len() as u64)
            .map_err(|_| io::ErrorKind::OutOfMemory)?;
        self.bytes.extend_from_slice(bytes);
        Ok(bytes.len())
    }

    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

impl Drop for Compressed<'_> {
    fn drop(&mut self) {
        self.budget.release(self.bytes.len() as u64);
    }
}

fn deflate<'a>(bytes: &[u8], budget: &'a MemoryBudget) -> Result<Compressed<'a>, PdfError> {
    compress(budget, |encoder| encoder.write_all(bytes))
}

pub(super) fn compress<'a>(
    budget: &'a MemoryBudget,
    encode: impl FnOnce(&mut ZlibEncoder<Compressed<'a>>) -> io::Result<()>,
) -> Result<Compressed<'a>, PdfError> {
    let sink = Compressed {
        bytes: Vec::new(),
        budget,
    };
    let mut encoder = ZlibEncoder::new(sink, Compression::new(6));
    encode(&mut encoder)
        .and_then(|()| encoder.finish())
        .map_err(|_| budget.exceeded())
}

fn check_size(size: usize, limit: Option<u64>) -> Result<(), PdfError> {
    if let Some(limit) = limit
        && size as u64 > limit
    {
        return Err(PdfError::MaxBytesExceeded { limit });
    }
    Ok(())
}

fn info_strings(metadata: &Metadata) -> [(Name<'static>, Option<&str>); 5] {
    [
        (Name(b"Title"), metadata.title.as_deref()),
        (Name(b"Author"), metadata.author.as_deref()),
        (Name(b"Subject"), metadata.subject.as_deref()),
        (Name(b"Keywords"), metadata.keywords.as_deref()),
        (Name(b"Creator"), metadata.creator.as_deref()),
    ]
}

fn write_info(pdf: &mut Pdf, id: Ref, metadata: &Metadata, creation_date: Option<Date>) {
    let mut info = pdf.document_info(id);
    for (key, value) in info_strings(metadata) {
        if let Some(value) = value {
            info.pair(key, TextStr(value));
        }
    }
    if let Some(date) = creation_date {
        info.creation_date(date);
    }
}
