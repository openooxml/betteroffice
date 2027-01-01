use ooxml_drawingml::camera::{self, QuarterTurn};
use xlsx_model::{AnchorCell, AnchorEditAs, AnchorExtent, AnchorPos, PictureHandle, PictureTurn};

use super::*;

#[cfg(test)]
mod tests;

const EMU: f64 = 9_525.0;
pub(super) const STALE: &str = "The picture is missing or has changed.";
const PINNED: &str = "The picture is pinned or its anchor type has changed.";
pub(super) const BOUNDS: &str = "The picture must have a positive size and fit on the worksheet.";
const SEPARATE: &str = "Edit rows or columns first, then this picture in a separate step.";
/// Room for what a save writes besides the images.
const XML_RESERVE: usize = 64 * 1024 * 1024;
const DESCRIPTION: &str =
    "Use a picture description of at most 32,767 characters without control characters.";
const IMAGE: &str = "Use an intact PNG or JPEG with a matching content type.";

fn invalid(message: &str) -> Error {
    Error::InvalidOperation(message.into())
}

fn png_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let mut rest = bytes.strip_prefix(b"\x89PNG\r\n\x1a\n")?;
    let mut dimensions = None;
    let mut data = false;
    loop {
        let length = u32::from_be_bytes(rest.get(..4)?.try_into().ok()?) as usize;
        let kind = rest.get(4..8)?;
        let chunk = rest.get(8..)?.get(..length)?;
        rest = rest.get(length.checked_add(12)?..)?;
        match kind {
            b"IHDR" if dimensions.is_none() && length == 13 => {
                dimensions = Some((
                    u32::from_be_bytes(chunk[..4].try_into().ok()?),
                    u32::from_be_bytes(chunk[4..8].try_into().ok()?),
                ));
            }
            b"IHDR" => return None,
            _ if dimensions.is_none() => return None,
            b"IDAT" => data |= !chunk.is_empty(),
            b"IEND" => return dimensions.filter(|_| data && length == 0),
            _ => {}
        }
    }
}

fn jpeg_size(bytes: &[u8]) -> Option<(u32, u32)> {
    let mut rest = bytes.strip_prefix(b"\xff\xd8")?;
    let mut dimensions = None;
    let mut scan = false;
    let mut saw_scan = false;
    loop {
        if scan {
            rest = &rest[rest.iter().position(|&b| b == 0xff)?..];
        }
        rest = rest.strip_prefix(&[0xff])?;
        while rest.first() == Some(&0xff) {
            rest = &rest[1..];
        }
        let (&marker, tail) = rest.split_first()?;
        rest = tail;
        match marker {
            0xd9 => return dimensions.filter(|_| saw_scan),
            0x00 | 0xd0..=0xd7 if scan => continue,
            0x01 => continue,
            0x00 | 0xd0..=0xd8 => return None,
            _ => {}
        }
        let length = u16::from_be_bytes(rest.get(..2)?.try_into().ok()?) as usize;
        let segment = rest.get(2..length)?;
        rest = &rest[length..];
        scan = false;
        match marker {
            0xc0..=0xc3 | 0xc5..=0xc7 | 0xc9..=0xcb | 0xcd..=0xcf => {
                let components = usize::from(*segment.get(5)?);
                if components == 0 || segment.len() != 6 + 3 * components || dimensions.is_some() {
                    return None;
                }
                dimensions = Some((
                    u32::from(u16::from_be_bytes([segment[3], segment[4]])),
                    u32::from(u16::from_be_bytes([segment[1], segment[2]])),
                ));
            }
            0xda => {
                let components = usize::from(*segment.first()?);
                if dimensions.is_none() || components == 0 || segment.len() != 4 + 2 * components {
                    return None;
                }
                scan = true;
                saw_scan = true;
            }
            _ => {}
        }
    }
}

pub(super) fn image_size(content_type: &str, data: &[u8]) -> Result<(u32, u32)> {
    if data.len() > 8 * 1024 * 1024 {
        return Err(invalid("The picture exceeds 8 MiB."));
    }
    let (width, height) = match content_type {
        "image/png" => png_size(data),
        "image/jpeg" => jpeg_size(data),
        _ => None,
    }
    .ok_or_else(|| invalid(IMAGE))?;
    if width == 0 || height == 0 || u64::from(width) * u64::from(height) > 16_777_216 {
        return Err(invalid(
            "The picture must contain between 1 and 16,777,216 pixels.",
        ));
    }
    Ok((width, height))
}

pub(super) fn is_description(text: &str) -> bool {
    text.chars().count() <= xlsx_calc::eval::MAX_CELL_TEXT_CHARS
        && !text.chars().any(|c| {
            matches!(c, '\0'..='\u{8}' | '\u{b}' | '\u{c}' | '\u{e}'..='\u{1f}' | '\u{fffe}' | '\u{ffff}')
        })
}

pub(super) fn validate(model: &WorkbookModel, op: &Op) -> Result<()> {
    let (sheet, target) = match op {
        Op::AddPicture {
            sheet,
            picture,
            anchor,
            content_type,
            data,
            alt_text,
            index,
        } => {
            let target = require_sheet(model, *sheet)?;
            if picture.trim().is_empty()
                || picture.contains('#')
                || model
                    .sheets
                    .iter()
                    .any(|s| s.pictures.added.iter().any(|p| p.id == *picture))
            {
                return Err(invalid("Use a unique, nonempty picture ID without '#'."));
            }
            if index.is_some_and(|index| index > target.pictures.added.len()) {
                return Err(invalid(
                    "The picture position is outside the stacking order.",
                ));
            }
            if !alt_text.as_deref().is_none_or(is_description) {
                return Err(invalid(DESCRIPTION));
            }
            image_size(content_type, data)?;
            if !matches!(anchor, ChartAnchor::OneCell { .. }) {
                return Err(invalid("A new picture needs a one-cell anchor."));
            }
            (target, *anchor)
        }
        Op::SetPictureAnchor {
            sheet,
            picture,
            from,
            ..
        }
        | Op::RemovePicture {
            sheet,
            picture,
            from,
            ..
        } => {
            let target = require_sheet(model, *sheet)?;
            if target
                .pictures
                .changed
                .get(picture)
                .is_some_and(|p| p.removed)
            {
                return Err(invalid(STALE));
            }
            let Op::SetPictureAnchor { to, .. } = op else {
                return Ok(());
            };
            if is_pinned(from)
                || from.edit_as() != to.edit_as()
                || std::mem::discriminant(from) != std::mem::discriminant(to)
            {
                return Err(invalid(PINNED));
            }
            (target, *to)
        }
        _ => unreachable!(),
    };
    validate_intrinsic_anchor(target).map_err(|_| invalid(BOUNDS))?;
    resolve_chart_anchor(target, &GridGeometry::new(sheet, &model.styles), 0, 0)
        .map_err(|_| invalid(BOUNDS))?;
    Ok(())
}

/// The ID of an image on `sheet`; `None` for whatever else a [`SheetPicture`] draws.
fn picture_id(sheet: &Sheet, picture: &SheetPicture) -> Option<String> {
    match &picture.content {
        PictureContent::Image { .. } if picture.drawing.is_empty() => {
            Some(sheet.pictures.added[picture.anchor_index].id.clone())
        }
        _ => source_id(picture),
    }
}

/// The ID of an image of the file's drawings. One inside alternate content has none: it shares the
/// anchor number of the next direct object.
pub(super) fn source_id(picture: &SheetPicture) -> Option<String> {
    let PictureContent::Image { wrapped: false, .. } = picture.content else {
        return None;
    };
    Some(format!("{}#{}", picture.drawing, picture.anchor_index))
}

fn changed(sheet: &Sheet, picture: &SheetPicture) -> bool {
    !sheet.pictures.changed.is_empty()
        && picture_id(sheet, picture).is_some_and(|id| sheet.pictures.changed.contains_key(&id))
}

fn emu(value: f64) -> i64 {
    (value * EMU).round() as i64
}

fn corners(anchor: ChartAnchor, grid: &GridGeometry) -> (ChartAnchor, AnchorPos) {
    let ChartAnchor::OneCell { from, extent } = anchor else {
        return (anchor, AnchorPos::default());
    };
    let pos = AnchorPos {
        x: emu(f64::from(grid.col_x(from.col))).saturating_add(from.col_off),
        y: emu(f64::from(grid.row_y(from.row))).saturating_add(from.row_off),
    };
    let right = pos.x.saturating_add(extent.cx);
    let bottom = pos.y.saturating_add(extent.cy);
    let floor_pixel = |end: i64| {
        let point = end as f64 / EMU;
        let rounded = point as f32;
        if f64::from(rounded) > point {
            rounded.next_down()
        } else {
            rounded
        }
    };
    let col = if right >= emu(f64::from(grid.col_x(MAX_COLS))) {
        MAX_COLS - 1
    } else {
        grid.col_at_x(floor_pixel(right)).min(MAX_COLS - 1)
    };
    let row = if bottom >= emu(f64::from(grid.row_y(MAX_ROWS))) {
        MAX_ROWS - 1
    } else {
        grid.row_at_y(floor_pixel(bottom)).min(MAX_ROWS - 1)
    };
    let to = AnchorCell {
        col,
        row,
        col_off: (right - emu(f64::from(grid.col_x(col)))).max(0),
        row_off: (bottom - emu(f64::from(grid.row_y(row)))).max(0),
    };
    (
        ChartAnchor::TwoCell {
            from,
            to,
            edit_as: AnchorEditAs::OneCell,
        },
        pos,
    )
}

pub(super) fn grow_viewport(
    viewport: &mut Viewport,
    sheet: &Sheet,
    geometry: &GridGeometry,
    pictures: &[SheetPicture],
    scale: f32,
) {
    if sheet.pictures.is_empty() {
        return;
    }
    for picture in pictures.iter().filter(|picture| {
        let added = picture.drawing.is_empty() && picture_id(sheet, picture).is_some();
        added || changed(sheet, picture)
    }) {
        let Ok(rect) = xlsx_render::picture_reach(picture, geometry) else {
            continue;
        };
        let x = viewport.x.min(rect.x.max(0.0) as f32);
        let y = viewport.y.min(rect.y.max(0.0) as f32);
        let grown = Viewport {
            x,
            y,
            width: (viewport.x + viewport.width).max((rect.x + rect.w) as f32) - x,
            height: (viewport.y + viewport.height).max((rect.y + rect.h) as f32) - y,
        };
        if renderable(sheet, geometry, &grown, scale) {
            *viewport = grown;
        }
    }
}

/// Gives every image of `pictures` that has an ID its handle.
pub(super) fn name(sheet: &Sheet, pictures: &mut [SheetPicture], editable: bool) {
    for picture in pictures {
        let movable = editable && !is_pinned(&picture.anchor);
        picture.handle = picture_id(sheet, picture).map(|id| PictureHandle {
            id,
            movable,
            resizable: movable && !is_askew(picture),
        });
    }
}

/// Whether an anchor names no cell. One between two cells that rows and columns leave alone
/// (`editAs="absolute"`) can be moved by hand.
fn is_pinned(anchor: &ChartAnchor) -> bool {
    matches!(anchor, ChartAnchor::Absolute { .. })
}

/// Whether the sides of a picture are not those of the box its anchor gives: mirrored and turned
/// by quarters they are.
fn is_askew(picture: &SheetPicture) -> bool {
    const QUARTER: u32 = 90 * 60_000;
    matches!(picture.content, PictureContent::Image { turn, .. } if turn.rotation % QUARTER != 0)
}

type PictureInfo = (String, Option<String>, Option<String>, bool);
type PicturePlan = BTreeMap<usize, Vec<(SheetPicture, AnchorPos)>>;

/// Where `picture` of the file lies on `sheet` now; `None` once it is removed or its cells are gone.
pub(super) fn source_anchor(
    sheet: &Sheet,
    picture: &SheetPicture,
    axes: Option<&xlsx_parse::SheetAxes>,
) -> Option<ChartAnchor> {
    let changes = &sheet.pictures.changed;
    if !changes.is_empty()
        && let Some(change) = source_id(picture).and_then(|id| changes.get(&id))
    {
        let same = picture.media() == Some(change.media.as_str());
        return (!change.removed && same).then_some(change.anchor);
    }
    followed_source(picture, axes)
}

/// The turn that shows a photo upright by the note of its camera.
fn noted_turn(data: &[u8]) -> PictureTurn {
    let (quarters, flip_h, flip_v) = match camera::orientation(data) {
        Some(2) => (0, true, false),
        Some(3) => (2, false, false),
        Some(4) => (0, false, true),
        Some(5) => (3, true, false),
        Some(6) => (1, false, false),
        Some(7) => (1, true, false),
        Some(8) => (3, false, false),
        _ => (0, false, false),
    };
    PictureTurn {
        rotation: quarters * 90 * 60_000,
        flip_h,
        flip_v,
    }
}

/// Exchanges the sides of the box in `op` where it lies and the photo stands once it is turned
/// upright, or the other way round.
pub(super) fn stand_photo(op: &mut Op) {
    let Op::AddPicture {
        anchor: ChartAnchor::OneCell { extent, .. },
        data,
        ..
    } = op
    else {
        return;
    };
    let AnchorExtent { cx, cy } = *extent;
    let before_its_turn = [0.0, 0.0, cy as f32, cx as f32];
    let stored = QuarterTurn::read(data)
        .and_then(|photo| photo.upright(before_its_turn, [0.0; 4]))
        .is_some();
    if stored {
        *extent = AnchorExtent { cx: cy, cy: cx };
    }
}

pub(super) fn added_pictures<'a>(
    model: &'a WorkbookModel,
    sheet: &'a Sheet,
) -> impl Iterator<Item = SheetPicture> + 'a {
    let added = sheet.pictures.added.iter().enumerate();
    added.map(|(anchor_index, added)| SheetPicture {
        content: PictureContent::Image {
            media: added.media.clone(),
            crop: Default::default(),
            alt_text: added.alt_text.clone(),
            turn: model
                .picture_media
                .get(&added.media)
                .map(|data| noted_turn(data))
                .unwrap_or_default(),
            wrapped: false,
        },
        drawing: String::new(),
        anchor_index,
        anchor: added.anchor,
        handle: None,
    })
}

/// Where the file and the rows and columns edited since put a picture.
fn followed_source(
    picture: &SheetPicture,
    axes: Option<&xlsx_parse::SheetAxes>,
) -> Option<ChartAnchor> {
    match axes {
        Some(axes) => xlsx_parse::followed_anchor(&picture.anchor, axes),
        None => Some(picture.anchor),
    }
}

impl Workbook {
    /// The edits that leave a picture where it would be without them, by sheet and ID.
    fn settled_pictures(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
    ) -> Vec<(usize, String)> {
        let mut settled = Vec::new();
        for (index, sheet) in model.sheets.iter().enumerate() {
            let changes = &sheet.pictures.changed;
            let origin = origins.get(index).copied().flatten();
            let (Some(origin), Some(package), false) =
                (origin, &self.source_package, changes.is_empty())
            else {
                continue;
            };
            let axes = axes.get(index).and_then(Option::as_ref);
            for picture in self.source_pictures(package, origin).iter() {
                if let Some(id) = source_id(picture)
                    && let Some(change) = changes.get(&id)
                    && !change.removed
                    && followed_source(picture, axes) == Some(change.anchor)
                {
                    settled.push((index, id));
                }
            }
        }
        settled
    }

    pub(super) fn settle_pictures(
        &self,
        model: &mut WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
    ) {
        for (index, id) in self.settled_pictures(model, origins, axes) {
            model.sheets[index].pictures.changed.remove(&id);
        }
    }

    pub(super) fn settle_restored_pictures(&mut self) {
        let state = &self.preserved;
        for (index, id) in self.settled_pictures(&self.model, &state.origins, &state.axes) {
            self.model.sheets[index].pictures.changed.remove(&id);
        }
    }

    /// The images on `sheet` of `model` that have an ID, where a save would place them.
    pub(super) fn effective_pictures(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
        sheet: SheetId,
    ) -> Vec<SheetPicture> {
        let Some(sheet_ref) = model.sheet(sheet) else {
            return Vec::new();
        };
        let index = sheet.0 as usize;
        let mut result = Vec::new();
        if let (Some(Some(origin)), Some(package)) = (origins.get(index), &self.source_package) {
            let axes = axes.get(index).and_then(Option::as_ref);
            let source = self.source_pictures(package, *origin);
            result.extend(source.iter().filter_map(|picture| {
                source_id(picture)?;
                let anchor = source_anchor(sheet_ref, picture, axes)?;
                Some(SheetPicture {
                    anchor,
                    ..picture.clone()
                })
            }));
        }
        result.extend(added_pictures(model, sheet_ref));
        result
    }

    pub(super) fn picture_plan(&self, model: &WorkbookModel) -> PicturePlan {
        let mut plan = BTreeMap::new();
        for (index, sheet) in model.sheets.iter().enumerate() {
            if sheet.pictures.is_empty() {
                continue;
            }
            let id = SheetId(index as u32);
            let pictures =
                self.effective_pictures(model, &self.preserved.origins, &self.preserved.axes, id);
            let geometry = GridGeometry::new(sheet, &model.styles);
            let mut placed = Vec::new();
            for mut picture in pictures {
                if picture.drawing.is_empty() {
                    let (anchor, pos) = corners(picture.anchor, &geometry);
                    picture.anchor = anchor;
                    placed.push((picture, pos));
                } else if changed(sheet, &picture) {
                    placed.push((picture, AnchorPos::default()));
                }
            }
            plan.insert(index, placed);
        }
        plan
    }

    pub(super) fn validate_picture_target(
        &self,
        model: &WorkbookModel,
        origins: &[Option<usize>],
        axes: &[Option<xlsx_parse::SheetAxes>],
        op: &Op,
    ) -> Result<()> {
        let sheet = match op {
            Op::AddPicture { sheet, .. }
            | Op::SetPictureAnchor { sheet, .. }
            | Op::RemovePicture { sheet, .. } => *sheet,
            _ => return Ok(()),
        };
        let sheet_ref = require_sheet(model, sheet)?;
        let origin = origins.get(sheet.0 as usize).copied().flatten();
        let package = self
            .source_package
            .as_ref()
            .map(PackageSlot::materialize)
            .transpose()?;
        let drawing = xlsx_parse::PreservedPackage::picture_drawing(
            package,
            origin,
            &sheet_ref.pictures,
            matches!(op, Op::AddPicture { .. }),
        )?;
        if drawing.is_some() && origins.iter().filter(|&&other| other == origin).count() > 1 {
            return Err(invalid("Two sheets share this drawing."));
        }
        if let Op::AddPicture { data, .. } = op {
            let held = &model.picture_media;
            let (mut parts, mut size) =
                package.map_or((0, 0), xlsx_parse::PreservedPackage::part_totals);
            parts += held.len() + 3 * model.sheets.len() + 16;
            size += held.values().map(|image| image.len()).sum::<usize>() + XML_RESERVE;
            if !held.values().any(|image| image == data) {
                parts += 1;
                size += data.len();
            }
            if parts > ooxml_opc::MAX_ENTRY_COUNT
                || size as u64 > ooxml_opc::MAX_TOTAL_UNCOMPRESSED_BYTES
            {
                return Err(invalid("The workbook has no room for this picture."));
            }
        }
        let (picture, part, from) = match op {
            Op::SetPictureAnchor {
                picture,
                part,
                from,
                ..
            }
            | Op::RemovePicture {
                picture,
                part,
                from,
                ..
            } => (picture, part, from),
            _ => return Ok(()),
        };
        let held = self
            .effective_pictures(model, origins, axes, sheet)
            .into_iter()
            .find(|p| picture_id(sheet_ref, p).as_ref() == Some(picture))
            .ok_or_else(|| invalid(STALE))?;
        if held.media() != Some(part.as_str()) || held.anchor != *from {
            return Err(invalid(STALE));
        }
        let was = self.preserved.origins.iter().position(|o| *o == origin);
        if !held.drawing.is_empty()
            && !sheet_ref.pictures.changed.contains_key(picture)
            && was.and_then(|index| self.preserved.axes.get(index)) != axes.get(sheet.0 as usize)
        {
            return Err(invalid(SEPARATE));
        }
        if let Op::SetPictureAnchor { to, .. } = op
            && is_askew(&held)
        {
            let geometry = GridGeometry::new(sheet_ref, &model.styles);
            let rect = |anchor| {
                resolve_chart_anchor(anchor, &geometry, 0, 0)
                    .map(|resolved| resolved.rect)
                    .map_err(|_| invalid(BOUNDS))
            };
            let (before, after) = (rect(*from)?, rect(*to)?);
            if (before.w - after.w).abs() >= 0.5 || (before.h - after.h).abs() >= 0.5 {
                return Err(invalid("A picture turned by this angle cannot be resized."));
            }
        }
        Ok(())
    }

    /// Whether the images on `sheet`, whose file holds `authored`, can be edited. Judged without
    /// unpacking the whole file.
    pub(super) fn edits_pictures(&self, sheet: SheetId, authored: &[SheetPicture]) -> bool {
        let index = sheet.0 as usize;
        let added = self
            .model
            .sheets
            .get(index)
            .map(|sheet| &sheet.pictures.added);
        if added.is_none_or(Vec::is_empty) && !authored.iter().any(|p| source_id(p).is_some()) {
            return false;
        }
        let origins = &self.preserved.origins;
        let origin = origins.get(index).copied().flatten();
        let copies = origins.iter().filter(|&&other| other == origin).count();
        let locked = self
            .ensure_objects_movable(sheet, ProtectedSheets::Refuse)
            .is_err();
        if self.is_collaborative() || locked {
            return false;
        }
        let (Some(origin), Some(package)) = (origin, &self.source_package) else {
            return true;
        };
        let parsed = package.is_parsed();
        let lock = || self.chart_cache.lock().unwrap_or_else(|e| e.into_inner());
        let cached = lock().edits_drawing.get(&origin).copied();
        let editable = match cached {
            Some((known, editable)) if known == parsed => editable,
            _ => {
                let editable = package.edits_drawing(origin);
                lock().edits_drawing.insert(origin, (parsed, editable));
                editable
            }
        };
        copies == 1 && editable
    }

    #[doc(hidden)]
    pub fn pictures(&self, sheet: SheetId) -> Result<Vec<PictureInfo>> {
        let geometry = self.sheet_geometry(sheet)?;
        let mut pictures = self.images(sheet);
        let editable = self.edits_pictures(sheet, &pictures);
        name(self.sheet(sheet)?, &mut pictures, editable);
        let info = |picture: SheetPicture| {
            let PictureContent::Image { alt_text, .. } = picture.content else {
                return None;
            };
            let handle = picture.handle?;
            let range = match picture.anchor {
                ChartAnchor::TwoCell { from, to, .. } => Some(
                    CellRange::new(
                        CellRef::new(from.row, from.col),
                        CellRef::new(to.row, to.col),
                    )
                    .to_a1(),
                ),
                ChartAnchor::OneCell { from, .. } => Some(CellRef::new(from.row, from.col).to_a1()),
                ChartAnchor::Absolute { .. } => None,
            };
            let placed = resolve_chart_anchor(picture.anchor, &geometry, 0, 0).is_ok();
            Some((handle.id, alt_text, range, handle.movable && placed))
        };
        Ok(pictures.into_iter().filter_map(info).collect())
    }

    fn images(&self, sheet: SheetId) -> Vec<SheetPicture> {
        let state = &self.preserved;
        self.effective_pictures(&self.model, &state.origins, &state.axes, sheet)
    }

    fn apply_picture(
        &mut self,
        op: Op,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.admit_protected_sheets(protection)?;
        self.apply_ops_marked(
            vec![op],
            options,
            FormulaEntry::Carried,
            &[],
            protection == ProtectedSheets::Allow,
            &mut |_| {},
        )
    }

    #[doc(hidden)]
    #[allow(clippy::too_many_arguments)]
    pub fn add_picture(
        &mut self,
        sheet: SheetId,
        picture: &str,
        at: CellRef,
        content_type: &str,
        data: Arc<[u8]>,
        width: Option<f32>,
        height: Option<f32>,
        alt_text: Option<String>,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        self.ensure_objects_movable(sheet, protection)?;
        let (w, h) = image_size(content_type, &data)?;
        let (w, h) = if noted_turn(&data).swaps_sides() {
            (h, w)
        } else {
            (w, h)
        };
        let ratio = f64::from(w) / f64::from(h);
        let width = width
            .map(f64::from)
            .unwrap_or_else(|| height.map_or(f64::from(w), |h| f64::from(h) * ratio));
        let height = height.map(f64::from).unwrap_or(width / ratio);
        let op = Op::AddPicture {
            sheet,
            picture: picture.into(),
            anchor: ChartAnchor::OneCell {
                from: AnchorCell {
                    row: at.row,
                    col: at.col,
                    ..Default::default()
                },
                extent: AnchorExtent {
                    cx: emu(width),
                    cy: emu(height),
                },
            },
            content_type: content_type.into(),
            data,
            alt_text,
            index: None,
        };
        self.apply_picture(op, options, protection)
    }

    fn picture(
        &self,
        sheet: SheetId,
        id: &str,
        protection: ProtectedSheets,
    ) -> Result<SheetPicture> {
        let target = self.sheet(sheet)?;
        self.ensure_objects_movable(sheet, protection)?;
        self.images(sheet)
            .into_iter()
            .find(|p| picture_id(target, p).as_deref() == Some(id))
            .ok_or_else(|| invalid(STALE))
    }

    #[doc(hidden)]
    pub fn move_picture(
        &mut self,
        sheet: SheetId,
        picture: &str,
        dx: f32,
        dy: f32,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        let held = self.picture(sheet, picture, protection)?;
        if is_pinned(&held.anchor) {
            return Err(invalid(PINNED));
        }
        let geometry = self.sheet_geometry(sheet)?;
        let to = moved_chart_anchor(held.anchor, &geometry, dx.into(), dy.into())
            .ok_or_else(|| invalid(BOUNDS))?;
        self.apply_picture(
            Op::SetPictureAnchor {
                sheet,
                picture: picture.into(),
                part: held.media().unwrap_or_default().to_owned(),
                from: held.anchor,
                to,
            },
            options,
            protection,
        )
    }

    #[doc(hidden)]
    pub fn resize_picture(
        &mut self,
        sheet: SheetId,
        picture: &str,
        edges: ChartResize,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        let held = self.picture(sheet, picture, protection)?;
        if is_pinned(&held.anchor) {
            return Err(invalid(PINNED));
        }
        let geometry = self.sheet_geometry(sheet)?;
        let (frame, _) = corners(held.anchor, &geometry);
        let mut to =
            resized_chart_anchor(frame, &geometry, edges).ok_or_else(|| invalid(BOUNDS))?;
        if matches!(held.anchor, ChartAnchor::OneCell { .. }) {
            let rect = resolve_chart_anchor(to, &geometry, 0, 0)
                .map_err(|_| invalid(BOUNDS))?
                .rect;
            to = ChartAnchor::OneCell {
                from: to.from_cell().ok_or_else(|| invalid(BOUNDS))?,
                extent: AnchorExtent {
                    cx: emu(rect.w),
                    cy: emu(rect.h),
                },
            };
        }
        self.apply_picture(
            Op::SetPictureAnchor {
                sheet,
                picture: picture.into(),
                part: held.media().unwrap_or_default().to_owned(),
                from: held.anchor,
                to,
            },
            options,
            protection,
        )
    }

    #[doc(hidden)]
    pub fn remove_picture(
        &mut self,
        sheet: SheetId,
        picture: &str,
        options: CalculationOptions,
        protection: ProtectedSheets,
    ) -> Result<MutationResult> {
        let held = self.picture(sheet, picture, protection)?;
        self.apply_picture(
            Op::RemovePicture {
                sheet,
                picture: picture.into(),
                part: held.media().unwrap_or_default().to_owned(),
                from: held.anchor,
            },
            options,
            protection,
        )
    }
}
