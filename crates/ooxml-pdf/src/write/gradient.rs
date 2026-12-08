use std::{collections::HashMap, mem::size_of};

use pdf_writer::{Dict, Name, Pdf, Rect, Ref};

use crate::page::{Color, GradientStop};

use super::document::too_many_objects;
use super::{MemoryBudget, PdfError, canonical_number};

const CACHE_ENTRY_BYTES: u64 = 128;
const FUNCTION_SEGMENT_BYTES: u64 = 384;
const SHADING_AND_STITCHING_BYTES: u64 = 512;
const PATTERN_BYTES: u64 = 512;
const MASK_AND_STATE_BYTES: u64 = 768;

#[derive(Clone, Copy)]
pub(super) enum Geometry {
    Axial([f32; 4]),
    Radial([f32; 6]),
}

impl Geometry {
    pub(super) fn is_degenerate(self) -> bool {
        match self {
            Self::Axial([x0, y0, x1, y1]) => x0 == x1 && y0 == y1,
            Self::Radial([x0, y0, r0, x1, y1, r1]) => {
                (r0 == 0.0 && r1 == 0.0) || (x0 == x1 && y0 == y1 && r0 == r1)
            }
        }
    }
}

pub(super) struct Pattern<'a, MaskBounds> {
    pub(super) geometry: Geometry,
    pub(super) stops: &'a [GradientStop],
    pub(super) matrix: [f32; 6],
    pub(super) mask_bounds: MaskBounds,
}

pub(super) struct GradientRef {
    pub(super) pattern: i32,
    pub(super) mask: Option<i32>,
}

#[derive(PartialEq, Eq, Hash)]
enum Coordinates {
    Axial([u32; 4]),
    Radial([u32; 6]),
}

#[derive(Clone, Copy, PartialEq, Eq, Hash)]
struct Stop {
    offset: u32,
    color: Color,
}

#[derive(PartialEq, Eq, Hash)]
struct Gradient {
    coords: Coordinates,
    stops: Vec<Stop>,
}

#[derive(Clone, Copy)]
struct Shadings {
    rgb: i32,
    gray: Option<i32>,
}

#[derive(Default)]
pub(super) struct GradientSet {
    shadings: HashMap<Gradient, Shadings>,
    patterns: HashMap<(i32, [u32; 6]), i32>,
    masks: HashMap<(i32, [u32; 4]), i32>,
    retained: u64,
}

impl GradientSet {
    pub(super) fn retained(&self) -> u64 {
        self.retained
    }

    pub(super) fn get(
        &mut self,
        request: Pattern<'_, impl FnOnce() -> Result<[f32; 4], PdfError>>,
        pdf: &mut Pdf,
        next: &mut i32,
        budget: &MemoryBudget,
    ) -> Result<GradientRef, PdfError> {
        let capacity = request
            .stops
            .len()
            .checked_add(2)
            .ok_or_else(too_many_objects)?;
        let stop_bytes = capacity
            .checked_mul(size_of::<Stop>())
            .filter(|&bytes| bytes <= isize::MAX as usize)
            .ok_or_else(too_many_objects)?;
        let stop_bytes = u64::try_from(stop_bytes).map_err(|_| too_many_objects())?;
        let _scratch = budget.reserve(stop_bytes.checked_mul(2).ok_or_else(too_many_objects)?)?;
        let gradient = Gradient::new(request.geometry, request.stops, capacity);
        let mask_bounds = gradient
            .segments()
            .any(|(left, right)| left.color.a < 255 || right.color.a < 255)
            .then(request.mask_bounds)
            .transpose()?;
        let shadings = self.shadings.get(&gradient).copied();
        let matrix_key = bits(request.matrix);
        let pattern = shadings.and_then(|s| self.patterns.get(&(s.rgb, matrix_key)).copied());
        let bounds_key = mask_bounds.map(bits);
        let mask = shadings
            .and_then(|s| s.gray)
            .zip(bounds_key)
            .and_then(|key| self.masks.get(&key).copied());
        let needs_mask = mask_bounds.is_some() && mask.is_none();
        let shading_bytes = if shadings.is_none() {
            let segments =
                u64::try_from(gradient.segments().count()).map_err(|_| too_many_objects())?;
            segments
                .checked_mul(FUNCTION_SEGMENT_BYTES)
                .and_then(|bytes| bytes.checked_add(SHADING_AND_STITCHING_BYTES))
                .and_then(|bytes| bytes.checked_mul(if needs_mask { 2 } else { 1 }))
                .ok_or_else(too_many_objects)?
        } else {
            0
        };
        let encoded_bytes = shading_bytes
            .checked_add(if pattern.is_none() { PATTERN_BYTES } else { 0 })
            .and_then(|bytes| bytes.checked_add(if needs_mask { MASK_AND_STATE_BYTES } else { 0 }))
            .ok_or_else(too_many_objects)?;
        let _encoded = budget.reserve(encoded_bytes)?;
        let shadings = match shadings {
            Some(shadings) => shadings,
            None => {
                self.charge_cache(
                    budget,
                    stop_bytes
                        .checked_add(CACHE_ENTRY_BYTES)
                        .ok_or_else(too_many_objects)?,
                )?;
                let rgb = gradient.write_shading(pdf, next, false)?;
                let gray = needs_mask
                    .then(|| gradient.write_shading(pdf, next, true))
                    .transpose()?;
                let shadings = Shadings { rgb, gray };
                self.shadings.insert(gradient, shadings);
                shadings
            }
        };
        let pattern = match pattern {
            Some(pattern) => pattern,
            None => {
                self.charge_cache(budget, CACHE_ENTRY_BYTES)?;
                let id = allocate(next, 1)?;
                let mut pattern = pdf.indirect(Ref::new(id)).dict();
                pattern.pair(Name(b"Type"), Name(b"Pattern"));
                pattern.pair(Name(b"PatternType"), 2);
                pattern.pair(Name(b"Shading"), Ref::new(shadings.rgb));
                array(&mut pattern, b"Matrix", request.matrix);
                self.patterns.insert((shadings.rgb, matrix_key), id);
                id
            }
        };
        let mask = match (mask, shadings.gray, mask_bounds.zip(bounds_key)) {
            (None, Some(gray), Some((bounds, key))) => {
                self.charge_cache(budget, CACHE_ENTRY_BYTES)?;
                let id = write_mask(pdf, next, gray, bounds)?;
                self.masks.insert((gray, key), id);
                Some(id)
            }
            _ => mask,
        };
        Ok(GradientRef { pattern, mask })
    }

    fn charge_cache(&mut self, budget: &MemoryBudget, bytes: u64) -> Result<(), PdfError> {
        let retained = self
            .retained
            .checked_add(bytes)
            .ok_or_else(too_many_objects)?;
        budget.charge(bytes)?;
        self.retained = retained;
        Ok(())
    }
}

impl Gradient {
    fn new(geometry: Geometry, input: &[GradientStop], capacity: usize) -> Self {
        let coords = match geometry {
            Geometry::Axial(coords) => Coordinates::Axial(bits(coords)),
            Geometry::Radial(coords) => Coordinates::Radial(bits(coords)),
        };
        let mut stops = Vec::with_capacity(capacity);
        stops.extend(input.iter().map(|stop| Stop {
            offset: canonical_number(stop.offset).to_bits(),
            color: stop.color,
        }));
        stops.sort_by(|a, b| f32::from_bits(a.offset).total_cmp(&f32::from_bits(b.offset)));
        for stop in &mut stops {
            stop.offset = f32::from_bits(stop.offset).clamp(0.0, 1.0).to_bits();
        }
        if let Some(first) = stops.first().copied()
            && first.offset != 0.0f32.to_bits()
        {
            stops.insert(0, Stop { offset: 0, ..first });
        }
        if let Some(last) = stops.last().copied()
            && last.offset != 1.0f32.to_bits()
        {
            stops.push(Stop {
                offset: 1.0f32.to_bits(),
                ..last
            });
        }
        Self { coords, stops }
    }

    fn segments(&self) -> impl Iterator<Item = (Stop, Stop)> + '_ {
        self.stops
            .iter()
            .copied()
            .zip(self.stops.iter().copied().skip(1))
            .filter(|(left, right)| left.offset != right.offset)
    }

    fn write_shading(&self, pdf: &mut Pdf, next: &mut i32, gray: bool) -> Result<i32, PdfError> {
        let function = self.write_function(pdf, next, gray)?;
        let id = allocate(next, 1)?;
        let mut shading = pdf.indirect(Ref::new(id)).dict();
        match &self.coords {
            Coordinates::Axial(coords) => {
                shading.pair(Name(b"ShadingType"), 2);
                array(&mut shading, b"Coords", coords.map(f32::from_bits));
            }
            Coordinates::Radial(coords) => {
                shading.pair(Name(b"ShadingType"), 3);
                array(&mut shading, b"Coords", coords.map(f32::from_bits));
            }
        }
        shading.pair(
            Name(b"ColorSpace"),
            if gray {
                Name(b"DeviceGray")
            } else {
                Name(b"DeviceRGB")
            },
        );
        shading.pair(Name(b"Function"), Ref::new(function));
        shading
            .insert(Name(b"Extend"))
            .array()
            .item(true)
            .item(true);
        Ok(id)
    }

    fn write_function(&self, pdf: &mut Pdf, next: &mut i32, gray: bool) -> Result<i32, PdfError> {
        let count = i32::try_from(self.segments().count()).map_err(|_| too_many_objects())?;
        let first = allocate(next, count)?;
        let ids = first..*next;
        for (id, (left, right)) in ids.clone().zip(self.segments()) {
            let mut segment = pdf.indirect(Ref::new(id)).dict();
            segment.pair(Name(b"FunctionType"), 2);
            array(&mut segment, b"Domain", [0.0, 1.0]);
            for (key, color) in [(b"C0", left.color), (b"C1", right.color)] {
                let channel = |value| f32::from(value) / 255.0;
                if gray {
                    array(&mut segment, key, [channel(color.a)]);
                } else {
                    array(&mut segment, key, [color.r, color.g, color.b].map(channel));
                }
            }
            segment.pair(Name(b"N"), 1);
        }
        if count == 1 {
            return Ok(first);
        }

        let id = allocate(next, 1)?;
        let mut function = pdf.indirect(Ref::new(id)).dict();
        function.pair(Name(b"FunctionType"), 3);
        array(&mut function, b"Domain", [0.0, 1.0]);
        {
            let mut functions = function.insert(Name(b"Functions")).array();
            for id in ids.clone() {
                functions.item(Ref::new(id));
            }
        }
        array(
            &mut function,
            b"Bounds",
            self.segments()
                .map(|(_, stop)| f32::from_bits(stop.offset))
                .take_while(|&offset| offset < 1.0),
        );
        array(&mut function, b"Encode", ids.flat_map(|_| [0.0, 1.0]));
        Ok(id)
    }
}

pub(super) fn solid_color(stops: &[GradientStop]) -> Option<Color> {
    let offset = stops.first()?.offset.clamp(0.0, 1.0);
    if stops
        .iter()
        .any(|stop| stop.offset.clamp(0.0, 1.0) != offset)
    {
        return None;
    }
    let first = stops.first()?.color;
    if offset > 0.0 && offset < 1.0 && stops.last()?.color != first {
        return None;
    }
    let order = |a: &&GradientStop, b: &&GradientStop| {
        canonical_number(a.offset).total_cmp(&canonical_number(b.offset))
    };
    let stop = if offset == 0.0 {
        stops.iter().max_by(order)
    } else {
        stops.iter().min_by(order)
    };
    stop.map(|stop| stop.color)
}

fn write_mask(
    pdf: &mut Pdf,
    next: &mut i32,
    shading: i32,
    bounds: [f32; 4],
) -> Result<i32, PdfError> {
    let form = Ref::new(allocate(next, 1)?);
    let state = allocate(next, 1)?;
    let [left, bottom, right, top] = bounds.map(canonical_number);
    {
        let mut form = pdf.stream(form, b"/A sh\n");
        form.pair(Name(b"Type"), Name(b"XObject"));
        form.pair(Name(b"Subtype"), Name(b"Form"));
        form.pair(Name(b"BBox"), Rect::new(left, bottom, right, top));
        form.insert(Name(b"Group"))
            .dict()
            .pair(Name(b"S"), Name(b"Transparency"))
            .pair(Name(b"CS"), Name(b"DeviceGray"))
            .pair(Name(b"I"), true);
        form.insert(Name(b"Resources"))
            .dict()
            .insert(Name(b"Shading"))
            .dict()
            .pair(Name(b"A"), Ref::new(shading));
    }
    let mut graphics = pdf.indirect(Ref::new(state)).dict();
    graphics.pair(Name(b"Type"), Name(b"ExtGState"));
    graphics
        .insert(Name(b"SMask"))
        .dict()
        .pair(Name(b"S"), Name(b"Luminosity"))
        .pair(Name(b"G"), form);
    Ok(state)
}

fn allocate(next: &mut i32, count: i32) -> Result<i32, PdfError> {
    let first = *next;
    *next = first.checked_add(count).ok_or_else(too_many_objects)?;
    Ok(first)
}

fn array(dict: &mut Dict<'_>, key: &[u8], values: impl IntoIterator<Item = f32>) {
    let mut array = dict.insert(Name(key)).array();
    for value in values {
        array.item(value);
    }
}

fn bits<const N: usize>(values: [f32; N]) -> [u32; N] {
    values.map(|value| canonical_number(value).to_bits())
}
