//! What a sheet's drawings anchor besides charts, and the pictures in its
//! cells: placed like charts, and stacked among the charts of their drawing in
//! anchor order.

use hashbrown::HashSet;
use ooxml_drawingml::GeometryPathCommand;
use ooxml_drawingml::chart::{
    ChartFill, ChartLine, ChartUserShape, ChartUserShapeAnchor, PlotRect, plot_shapes_into,
};
use xlsx_model::{
    CellRef, ChartAnchor, PictureContent, PictureCrop, PictureTurn, SheetChart, SheetControl,
    SheetPicture,
};

use crate::Viewport;
use crate::box_plot::plot_box_plot;
use crate::chart::{
    AnchorError, MAX_CHART_OPS_PER_FRAME, ResolvedChartAnchor, intersect_f64, plot_clipped,
    plot_rect_to_rect, resolve_chart_anchor, resolve_object_anchor, viewport_geometry,
    viewport_pane,
};
use crate::display_list::{ChartRegion, DrawCmd, ImageCrop, ImageTurn, PictureRegion, Rect};
use crate::geometry::GridGeometry;

/// The side of the box a check box draws.
const CONTROL_BOX: f64 = 13.0;
const EMU_PER_PX: f64 = 9_525.0;

/// The cells that show a picture in place of their value.
pub(crate) fn picture_cells(pictures: &[SheetPicture]) -> HashSet<CellRef> {
    pictures.iter().filter_map(cell_of).collect()
}

/// The cell whose value `picture` is.
pub fn cell_of(picture: &SheetPicture) -> Option<CellRef> {
    match (&picture.content, picture.anchor) {
        (PictureContent::CellImage { .. }, ChartAnchor::TwoCell { from, .. }) => {
            Some(CellRef::new(from.row, from.col))
        }
        _ => None,
    }
}

/// The anchor of an object and the turn of the picture in it.
pub(crate) type TurnedAnchor = (ChartAnchor, PictureTurn);

pub(crate) fn turned_anchor(picture: &SheetPicture) -> TurnedAnchor {
    let turn = match &picture.content {
        PictureContent::Image { turn, .. } => *turn,
        _ => PictureTurn::default(),
    };
    (picture.anchor, turn)
}

/// Where `picture` lies with all its corners: a turn by other than quarters reaches out of the
/// anchor's box.
pub fn picture_reach(
    picture: &SheetPicture,
    geometry: &GridGeometry,
) -> Result<PlotRect, AnchorError> {
    resolve_reach(turned_anchor(picture), geometry, (0, 0)).map(|resolved| resolved.rect)
}

pub(crate) fn resolve_reach(
    (anchor, turn): TurnedAnchor,
    geometry: &GridGeometry,
    (rows, cols): (u32, u32),
) -> Result<ResolvedChartAnchor, AnchorError> {
    let mut resolved = resolve_chart_anchor(anchor, geometry, rows, cols)?;
    let rect = resolved.rect;
    if let Some(corners) = corners(turn, rect) {
        let [x, y] = [0, 1].map(|axis| corners.map(|corner| corner[axis]));
        let least = |of: [f64; 4]| of.into_iter().fold(f64::INFINITY, f64::min);
        let most = |of: [f64; 4]| of.into_iter().fold(f64::NEG_INFINITY, f64::max);
        resolved.rect = PlotRect {
            x: least(x),
            y: least(y),
            w: most(x) - least(x),
            h: most(y) - least(y),
        };
    }
    Ok(resolved)
}

/// The corners of a picture turned in the box `frame` of its anchor, around it in order; `None`
/// where they are those of the box.
fn corners(turn: PictureTurn, frame: PlotRect) -> Option<[[f64; 2]; 4]> {
    if turn.rotation.is_multiple_of(90 * 60_000) {
        return None;
    }
    let (w, h) = upright_sides(turn, frame);
    let (x, y) = (frame.x + frame.w / 2.0, frame.y + frame.h / 2.0);
    let (sin, cos) = (f64::from(turn.rotation) / 60_000.0).to_radians().sin_cos();
    Some(
        [(-1.0, -1.0), (1.0, -1.0), (1.0, 1.0), (-1.0, 1.0)].map(|(right, down)| {
            let (right, down) = (right * w / 2.0, down * h / 2.0);
            [x + cos * right - sin * down, y + sin * right + cos * down]
        }),
    )
}

/// The width and height of a picture before it is turned in the box `frame` of its anchor.
fn upright_sides(turn: PictureTurn, frame: PlotRect) -> (f64, f64) {
    if turn.swaps_sides() {
        (frame.h, frame.w)
    } else {
        (frame.w, frame.h)
    }
}

type Pending<'a> = (&'a SheetPicture, Vec<DrawCmd>, Option<PictureRegion>);

/// The pictures one frame shows, each painted once, in anchor order.
pub(crate) struct PictureLayer<'a> {
    pending: Vec<Option<Pending<'a>>>,
    regions: Vec<PictureRegion>,
    charts: Vec<u32>,
    painted: u32,
}

impl<'a> PictureLayer<'a> {
    pub(crate) fn new(
        pictures: &'a [SheetPicture],
        geometry: &GridGeometry,
        viewport: &Viewport,
        frozen_rows: u32,
        frozen_cols: u32,
    ) -> Self {
        let mut ops = MAX_CHART_OPS_PER_FRAME;
        let pending = pictures
            .iter()
            .filter_map(|picture| {
                picture_commands(
                    picture,
                    geometry,
                    viewport,
                    frozen_rows,
                    frozen_cols,
                    &mut ops,
                )
                .map(|commands| {
                    let panes = (frozen_rows, frozen_cols);
                    Some((
                        picture,
                        commands,
                        region(picture, geometry, viewport, panes),
                    ))
                })
            })
            .collect();
        Self {
            pending,
            regions: Vec::new(),
            charts: Vec::new(),
            painted: 0,
        }
    }

    fn painted(&mut self, region: Option<PictureRegion>) {
        self.regions.extend(region.map(|region| PictureRegion {
            order: Some(self.painted),
            ..region
        }));
        self.painted += 1;
    }

    /// Paints the pictures that are cell values, which every drawing covers. A cell in `replaced`
    /// shows what a proposal puts there.
    pub(crate) fn paint_cells(
        &mut self,
        replaced: &std::collections::HashSet<(u32, u32)>,
        commands: &mut Vec<DrawCmd>,
    ) {
        for slot in &mut self.pending {
            if let Some((picture, own, _)) =
                slot.take_if(|slot| matches!(slot.0.content, PictureContent::CellImage { .. }))
                && !cell_of(picture).is_some_and(|at| replaced.contains(&(at.row, at.col)))
            {
                commands.extend(own);
            }
        }
    }

    /// Paints the pictures `chart`'s drawing stacks beneath it.
    pub(crate) fn paint_below(&mut self, chart: &SheetChart, commands: &mut Vec<DrawCmd>) {
        for at in 0..self.pending.len() {
            if let Some((_, own, region)) = self.pending[at].take_if(|(picture, ..)| {
                picture.drawing == chart.drawing && picture.anchor_index <= chart.anchor_index
            }) {
                commands.extend(own);
                self.painted(region);
            }
        }
        self.charts.push(self.painted);
        self.painted += 1;
    }

    /// Paints every picture no chart covered. Returns where those with a handle lie; `charts`, all
    /// painted by now, get their place among them.
    pub(crate) fn paint_rest(
        mut self,
        charts: &mut [ChartRegion],
        commands: &mut Vec<DrawCmd>,
    ) -> Vec<PictureRegion> {
        for (_, own, region) in std::mem::take(&mut self.pending).into_iter().flatten() {
            commands.extend(own);
            self.painted(region);
        }
        if !self.regions.is_empty() {
            for (chart, order) in charts.iter_mut().zip(self.charts) {
                chart.order = Some(order);
            }
        }
        self.regions
    }
}

fn region(
    picture: &SheetPicture,
    geometry: &GridGeometry,
    viewport: &Viewport,
    (rows, cols): (u32, u32),
) -> Option<PictureRegion> {
    let handle = picture.handle.as_ref()?;
    let PictureContent::Image { alt_text, turn, .. } = &picture.content else {
        return None;
    };
    let reach = resolve_reach((picture.anchor, *turn), geometry, (rows, cols)).ok()?;
    let (rect, clip) = viewport_geometry(reach, geometry, viewport, rows, cols)?;
    let anchor = resolve_chart_anchor(picture.anchor, geometry, rows, cols).ok()?;
    let (frame, _) = viewport_pane(anchor, geometry, viewport, rows, cols);
    Some(PictureRegion {
        id: handle.id.clone(),
        label: alt_text.clone().unwrap_or_default(),
        rect: plot_rect_to_rect(rect)?,
        clip,
        movable: handle.movable,
        resizable: handle.resizable,
        corners: corners(*turn, frame)
            .map(|corners| corners.map(|corner| corner.map(|at| at as f32))),
        order: None,
    })
}

/// `None` when the anchor does not resolve, the picture is outside the
/// viewport, or its crop leaves nothing.
fn picture_commands(
    picture: &SheetPicture,
    geometry: &GridGeometry,
    viewport: &Viewport,
    frozen_rows: u32,
    frozen_cols: u32,
    ops: &mut usize,
) -> Option<Vec<DrawCmd>> {
    if let PictureContent::Shapes(shapes) = &picture.content {
        let resolved =
            resolve_object_anchor(picture.anchor, geometry, frozen_rows, frozen_cols).ok()?;
        let (frame, pane) = viewport_pane(resolved, geometry, viewport, frozen_rows, frozen_cols);
        // A turned shape, an arrow head or overflowing text reaches out of the box.
        let reach = frame.w.max(frame.h) / 2.0 + CONTROL_BOX;
        let reached = PlotRect {
            x: frame.x - reach,
            y: frame.y - reach,
            w: frame.w + 2.0 * reach,
            h: frame.h + 2.0 * reach,
        };
        intersect_f64(reached, pane)?;
        return Some(plot_clipped(plot_rect_to_rect(pane)?, ops, |sink| {
            plot_shapes_into(shapes, frame, sink);
        }));
    }
    let resolved = resolve_chart_anchor(picture.anchor, geometry, frozen_rows, frozen_cols).ok()?;
    if let PictureContent::Image {
        media, crop, turn, ..
    } = &picture.content
        && !turn.is_none()
    {
        let (frame, pane) = viewport_pane(resolved, geometry, viewport, frozen_rows, frozen_cols);
        return Some(vec![turned_image(media, *crop, *turn, frame, pane)?]);
    }
    let (frame, clip) = viewport_geometry(resolved, geometry, viewport, frozen_rows, frozen_cols)?;
    let image = |media: &str, crop: ImageCrop, rect: Rect| {
        vec![DrawCmd::Image {
            x: rect.x,
            y: rect.y,
            w: rect.w,
            h: rect.h,
            asset_id: media.into(),
            crop,
            turn: ImageTurn::default(),
            clip: Some(clip),
        }]
    };
    Some(match &picture.content {
        PictureContent::Image { media, crop, .. } => {
            let (crop, rect) = placement(*crop, plot_rect_to_rect(frame)?)?;
            image(media, crop, rect)
        }
        PictureContent::CellImage { media, size } => image(
            media,
            ImageCrop::default(),
            plot_rect_to_rect(fit(*size, frame))?,
        ),
        PictureContent::Control(control) => {
            let shapes = control_shapes(control, frame);
            plot_clipped(clip, ops, |sink| plot_shapes_into(&shapes, frame, sink))
        }
        PictureContent::BoxPlot(plot) => {
            plot_clipped(clip, ops, |sink| plot_box_plot(plot, frame, sink))
        }
        _ => return None,
    })
}

/// An image in the box `frame` of its anchor, turned about the middle of it.
fn turned_image(
    media: &str,
    crop: PictureCrop,
    turn: PictureTurn,
    frame: PlotRect,
    pane: PlotRect,
) -> Option<DrawCmd> {
    let (w, h) = upright_sides(turn, frame);
    let upright = PlotRect {
        x: -w / 2.0,
        y: -h / 2.0,
        w,
        h,
    };
    let (crop, rect) = placement(crop, plot_rect_to_rect(upright)?)?;
    let turn = ImageTurn {
        rotation_deg: (f64::from(turn.rotation) / 60_000.0) as f32,
        flip_h: turn.flip_h,
        flip_v: turn.flip_v,
    };
    // A crop leaves a rect whose middle is not the frame's: the turn carries it along.
    let [a, b, c, d] = turn.matrix().map(f64::from);
    let (w, h) = (f64::from(rect.w), f64::from(rect.h));
    let (x, y) = (f64::from(rect.x) + w / 2.0, f64::from(rect.y) + h / 2.0);
    let rect = plot_rect_to_rect(PlotRect {
        x: frame.x + frame.w / 2.0 + a * x + c * y - w / 2.0,
        y: frame.y + frame.h / 2.0 + b * x + d * y - h / 2.0,
        w,
        h,
    })?;
    let bounds = turn.bounds(rect);
    let bounds = PlotRect {
        x: f64::from(bounds.x),
        y: f64::from(bounds.y),
        w: f64::from(bounds.w),
        h: f64::from(bounds.h),
    };
    Some(DrawCmd::Image {
        x: rect.x,
        y: rect.y,
        w: rect.w,
        h: rect.h,
        asset_id: media.into(),
        crop,
        turn,
        clip: Some(plot_rect_to_rect(intersect_f64(bounds, pane)?)?),
    })
}

/// The largest rect of `size`'s proportions centred in a cell, inside its borders.
fn fit((width, height): (u32, u32), cell: PlotRect) -> PlotRect {
    let (width, height) = (f64::from(width), f64::from(height));
    let (room_w, room_h) = ((cell.w - 2.0).max(1.0), (cell.h - 2.0).max(1.0));
    let scale = (room_w / width).min(room_h / height);
    let (w, h) = (width * scale, height * scale);
    PlotRect {
        x: cell.x + (cell.w - w) / 2.0,
        y: cell.y + (cell.h - h) / 2.0,
        w,
        h,
    }
}

fn control_shapes(control: &SheetControl, frame: PlotRect) -> Vec<ChartUserShape> {
    // `inset` pixels inside the control's box.
    let mark = |geometry: &str, inset: f64, fill: &str, line: Option<&str>| {
        let side = CONTROL_BOX - 2.0 * inset;
        ChartUserShape {
            geometry: Some(geometry.to_owned()),
            fill: Some(ChartFill::Solid {
                color: fill.to_owned(),
            }),
            line: line.map(|color| ChartLine {
                none: false,
                color: Some(color.to_owned()),
                width_emu: Some(EMU_PER_PX),
            }),
            ..ChartUserShape::at(ChartUserShapeAnchor::Absolute {
                x: (2.0 + inset) / frame.w,
                y: ((frame.h - CONTROL_BOX) / 2.0 + inset) / frame.h,
                cx_emu: side * EMU_PER_PX,
                cy_emu: side * EMU_PER_PX,
            })
        }
    };
    let radio = control.option.is_some();
    let outline = if radio { "ellipse" } else { "rect" };
    let mut shapes = vec![mark(outline, 0.0, "#FFFFFF", Some("#404040"))];
    match control.checked {
        Some(true) if radio => shapes.push(mark("ellipse", 3.5, "#000000", None)),
        Some(true) => {
            let tick = mark("rect", 2.5, "#000000", None);
            shapes.push(ChartUserShape {
                path: [(0.0, 0.5), (0.4, 0.9), (1.0, 0.1)]
                    .into_iter()
                    .enumerate()
                    .map(|(index, (x, y))| match index {
                        0 => GeometryPathCommand::Move { x, y },
                        _ => GeometryPathCommand::Line { x, y },
                    })
                    .collect(),
                fill: None,
                line: Some(ChartLine {
                    none: false,
                    color: Some("#000000".to_owned()),
                    width_emu: Some(2.0 * EMU_PER_PX),
                }),
                ..tick
            });
        }
        Some(false) => {}
        None => shapes.push(mark("rect", 2.5, "#808080", None)),
    }
    let label_x = (2.0 + CONTROL_BOX) / frame.w;
    if control.label.is_some() && label_x < 1.0 {
        shapes.push(ChartUserShape {
            text: control.label.clone(),
            ..ChartUserShape::at(ChartUserShapeAnchor::Relative {
                x: label_x,
                y: 0.0,
                to_x: 1.0,
                to_y: 1.0,
            })
        });
    }
    shapes
}

/// The source fractions to discard and the rect the rest fills: a negative
/// inset shrinks the image inside its frame rather than cropping it.
fn placement(crop: PictureCrop, frame: Rect) -> Option<(ImageCrop, Rect)> {
    let fraction = |inset: i64| inset as f32 / 100_000.0;
    let (left, top) = (fraction(crop.left), fraction(crop.top));
    let (right, bottom) = (fraction(crop.right), fraction(crop.bottom));
    let (kept_x, kept_y) = (1.0 - left - right, 1.0 - top - bottom);
    let discarded = ImageCrop {
        left: left.max(0.0),
        top: top.max(0.0),
        right: right.max(0.0),
        bottom: bottom.max(0.0),
    };
    let (shown_x, shown_y) = (
        1.0 - discarded.left - discarded.right,
        1.0 - discarded.top - discarded.bottom,
    );
    if !(kept_x > 0.0 && kept_y > 0.0 && shown_x > 0.0 && shown_y > 0.0) {
        return None;
    }
    let rect = Rect {
        x: frame.x + (-left).max(0.0) * frame.w / kept_x,
        y: frame.y + (-top).max(0.0) * frame.h / kept_y,
        w: frame.w * shown_x / kept_x,
        h: frame.h * shown_y / kept_y,
    };
    [rect.x, rect.y, rect.w, rect.h]
        .iter()
        .all(|value| value.is_finite())
        .then_some((discarded, rect))
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::geometry::col_chars_to_px;
    use crate::{RenderError, build_display_list_with_geometry};
    use ooxml_drawingml::chart::ChartSpace;
    use xlsx_model::{
        AnchorCell, AnchorEditAs, AnchorExtent, ChartAnchor, Sheet, SheetId, Workbook,
    };

    const DRAWING: &str = "xl/drawings/drawing1.xml";

    fn cell(col: u32, col_off: i64, row: u32, row_off: i64) -> AnchorCell {
        AnchorCell {
            col,
            col_off,
            row,
            row_off,
        }
    }

    fn picture(media: &str, anchor_index: usize, anchor: ChartAnchor) -> SheetPicture {
        object(
            PictureContent::Image {
                media: media.into(),
                crop: PictureCrop::default(),
                alt_text: None,
                turn: PictureTurn::default(),
                wrapped: false,
            },
            anchor_index,
            anchor,
        )
    }

    fn object(content: PictureContent, anchor_index: usize, anchor: ChartAnchor) -> SheetPicture {
        SheetPicture {
            content,
            drawing: DRAWING.into(),
            anchor_index,
            anchor,
            handle: None,
        }
    }

    /// The one image of a frame with a picture of 120 by 60 pixels on the cell one column and two
    /// rows in, with that cell's corner.
    fn turned(turn: PictureTurn, crop: PictureCrop) -> (Rect, ImageTurn, Rect) {
        let extent = AnchorExtent {
            cx: 120 * 9_525,
            cy: 60 * 9_525,
        };
        let from = cell(1, 0, 2, 0);
        let mut picture = picture("one", 0, ChartAnchor::OneCell { from, extent });
        let PictureContent::Image {
            turn: own,
            crop: cut,
            ..
        } = &mut picture.content
        else {
            unreachable!()
        };
        (*own, *cut) = (turn, crop);
        let commands = frame(sized_sheet(), &[picture], view(0.0, 0.0));
        let mut images = commands.iter().filter_map(|command| match command {
            DrawCmd::Image {
                x,
                y,
                w,
                h,
                turn,
                clip,
                ..
            } => Some((
                Rect {
                    x: *x,
                    y: *y,
                    w: *w,
                    h: *h,
                },
                *turn,
                clip.unwrap(),
            )),
            _ => None,
        });
        images.next_back().unwrap()
    }

    fn degrees(degrees: f64) -> PictureTurn {
        PictureTurn {
            rotation: (degrees * 60_000.0).round() as u32,
            ..PictureTurn::default()
        }
    }

    /// The angles at which Excel 16.118 takes the sides of the anchor for those of the turned
    /// picture.
    #[test]
    fn a_turned_picture_has_the_sides_excel_gives_it() {
        let (flat, ..) = turned(PictureTurn::default(), PictureCrop::default());
        assert_eq!((flat.w, flat.h), (120.0, 60.0));
        for (angle, swapped) in [
            (30.0, false),
            (44.99, false),
            (45.0, true),
            (90.0, true),
            (134.99, true),
            (135.0, false),
            (180.0, false),
            (224.99, false),
            (225.0, true),
            (314.99, true),
            (315.0, false),
            (330.0, false),
        ] {
            let (rect, turn, clip) = turned(degrees(angle), PictureCrop::default());
            let sides = if swapped {
                (60.0, 120.0)
            } else {
                (120.0, 60.0)
            };
            assert_eq!((rect.w, rect.h), sides, "{angle}");
            assert_eq!(turn.rotation_deg, angle as f32);
            let middle = |rect: Rect| (rect.x + rect.w / 2.0, rect.y + rect.h / 2.0);
            assert_eq!(middle(rect), middle(flat), "{angle}");
            if angle % 90.0 == 0.0 {
                assert_eq!(clip, flat, "{angle}");
            } else {
                assert!(clip.w < 140.0 && clip.h > 60.0, "{angle} {clip:?}");
            }
        }
    }

    /// Excel 16.118 prints nine rows of a sheet with a picture on the fifth to seventh turned by 30
    /// degrees, and as many as without a turn for one turned by 90.
    #[test]
    fn a_turned_picture_reaches_as_far_as_its_corners() {
        let geometry = GridGeometry::new(&Sheet::new("Data"), &Default::default());
        let anchor = ChartAnchor::TwoCell {
            from: cell(2, 0, 4, 0),
            to: cell(4, 0, 7, 0),
            edit_as: AnchorEditAs::TwoCell,
        };
        let last_row = |turn| {
            let rect = resolve_reach((anchor, turn), &geometry, (0, 0))
                .unwrap()
                .rect;
            geometry.row_at_y(((rect.y + rect.h) as f32).next_down())
        };
        let angles = [0.0, 30.0, 90.0, 180.0, 330.0];
        assert_eq!(
            angles.map(|angle| last_row(degrees(angle))),
            [6, 8, 6, 6, 8]
        );
    }

    #[test]
    fn a_turned_picture_is_found_by_a_corner_outside_its_anchor() {
        let handled = |turn| {
            let from = cell(1, 0, 4, 0);
            let to = cell(3, 0, 7, 0);
            let edit_as = AnchorEditAs::TwoCell;
            let mut picture = picture("one", 0, ChartAnchor::TwoCell { from, to, edit_as });
            if let PictureContent::Image { turn: own, .. } = &mut picture.content {
                *own = turn;
            }
            picture.handle = Some(xlsx_model::PictureHandle {
                id: "one".into(),
                movable: true,
                resizable: false,
            });
            picture
        };
        let sheet = Sheet::new("Data");
        let geometry = GridGeometry::new(&sheet, &Default::default());
        let at = |turn, y| {
            let viewport = Viewport {
                y,
                ..view(0.0, 0.0)
            };
            region(&handled(turn), &geometry, &viewport, (0, 0))
        };
        let below = geometry.row_y(7) + 5.0;
        assert!(at(degrees(90.0), below).is_none());
        let found = at(degrees(45.0), below).unwrap();
        assert!(found.clip.h < found.rect.h);
        let corners = found.corners.unwrap();
        for [x, y] in corners {
            let inside =
                |at: f32, from: f32, size: f32| at > from - 0.01 && at < from + size + 0.01;
            assert!(inside(x, found.rect.x, found.rect.w) && inside(y, found.rect.y, found.rect.h));
        }
        assert!(at(degrees(90.0), 0.0).unwrap().corners.is_none());
    }

    #[test]
    fn a_picture_padded_on_its_left_lies_right_after_half_a_turn() {
        let padded = PictureCrop {
            left: -100_000,
            ..PictureCrop::default()
        };
        let (flat, ..) = turned(PictureTurn::default(), padded);
        let (around, ..) = turned(degrees(180.0), padded);
        assert_eq!((flat.w, around.w), (60.0, 60.0));
        assert_eq!(flat.x - around.x, 60.0);
        let mirrored = PictureTurn {
            flip_h: true,
            ..PictureTurn::default()
        };
        assert_eq!(turned(mirrored, padded).0, around);
    }

    #[test]
    fn a_flat_line_is_drawn_across_its_anchor() {
        let line = ChartUserShape {
            geometry: Some("line".into()),
            line: Some(ChartLine {
                none: false,
                color: Some("#FF0000".into()),
                width_emu: Some(EMU_PER_PX),
            }),
            arrows: [false, true],
            ..ChartUserShape::at(ChartUserShapeAnchor::Relative {
                x: 0.0,
                y: 0.0,
                to_x: 1.0,
                to_y: 1.0,
            })
        };
        let anchor = ChartAnchor::TwoCell {
            from: cell(0, 0, 1, 0),
            to: cell(2, 0, 1, 0),
            edit_as: AnchorEditAs::TwoCell,
        };
        let commands = frame(
            sized_sheet(),
            &[object(PictureContent::Shapes(vec![line]), 0, anchor)],
            view(0.0, 0.0),
        );
        let paths: Vec<_> = commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Path { commands, .. } => Some(commands.as_slice()),
                _ => None,
            })
            .collect();
        let right = f64::from(col_chars_to_px(10.0) + col_chars_to_px(20.0));
        let [line, head] = paths.as_slice() else {
            panic!("{paths:?}");
        };
        assert_eq!(
            *line,
            [
                GeometryPathCommand::Move { x: 0.0, y: 40.0 },
                GeometryPathCommand::Line { x: right, y: 40.0 },
            ]
        );
        assert_eq!(head[0], GeometryPathCommand::Move { x: right, y: 40.0 });
    }

    #[test]
    fn a_picture_in_a_cell_keeps_its_proportions_and_hides_the_value() {
        let mut sheet = sized_sheet();
        let error = xlsx_model::CellValue::Error {
            value: xlsx_model::ErrorValue::Value,
        };
        for col in [0, 1] {
            sheet.set_cell(
                CellRef::new(1, col),
                xlsx_model::Cell {
                    value: error.clone(),
                    ..Default::default()
                },
            );
        }
        let anchor = ChartAnchor::TwoCell {
            from: cell(1, 0, 1, 0),
            to: cell(2, 0, 2, 0),
            edit_as: AnchorEditAs::TwoCell,
        };
        let content = PictureContent::CellImage {
            media: "xl/media/image1.png".into(),
            size: (29, 58),
        };
        let commands = frame(sheet, &[object(content, 0, anchor)], view(0.0, 0.0));
        let images = image_rects(&commands);
        assert_eq!((images[0].1.w, images[0].1.h), (29.0, 58.0));
        assert_eq!(images[0].1.y, 41.0);
        let errors = commands
            .iter()
            .filter(|command| matches!(command, DrawCmd::Text { text, .. } if &**text == "#VALUE!"))
            .count();
        assert_eq!(errors, 1);
    }

    #[test]
    fn a_control_shows_its_state() {
        let paths = |radio: bool, checked: Option<bool>| {
            let control = SheetControl {
                option: radio.then_some(1),
                checked,
                link: None,
                label: None,
            };
            frame(
                sized_sheet(),
                &[object(PictureContent::Control(control), 0, one_cell(0, 0))],
                view(0.0, 0.0),
            )
            .iter()
            .filter(|command| matches!(command, DrawCmd::Path { .. }))
            .count()
        };
        assert_eq!(paths(false, Some(false)), 1);
        for radio in [false, true] {
            assert_eq!(paths(radio, Some(true)), 2);
        }
        assert_eq!(paths(false, None), 2);
    }

    #[test]
    fn text_is_painted_turned_with_its_shape() {
        let note = |rotation_deg: f64| ChartUserShape {
            rotation_deg,
            text: Some(ooxml_drawingml::chart::ChartShapeText {
                paragraphs: vec![ooxml_drawingml::chart::ChartShapeParagraph {
                    runs: vec![ooxml_drawingml::chart::ChartShapeRun {
                        text: "Note".into(),
                        ..Default::default()
                    }],
                    ..Default::default()
                }],
                ..Default::default()
            }),
            ..ChartUserShape::at(ChartUserShapeAnchor::Relative {
                x: 0.0,
                y: 0.0,
                to_x: 1.0,
                to_y: 1.0,
            })
        };
        let turn = |degrees: f64| {
            let shapes = PictureContent::Shapes(vec![note(degrees)]);
            frame(
                sized_sheet(),
                &[object(shapes, 0, one_cell(1, 1))],
                view(0.0, 0.0),
            )
            .into_iter()
            .find_map(|command| match command {
                DrawCmd::Text {
                    text,
                    x,
                    y,
                    rotation_deg,
                    rotation_box,
                    ..
                } if &*text == "Note" => Some((x, y, rotation_deg, rotation_box)),
                _ => None,
            })
            .unwrap()
        };
        assert_eq!((turn(0.0).2, turn(0.0).3), (None, None));
        // The painter turns the other way.
        let (x, y, degrees, Some(bounds)) = turn(90.0) else {
            panic!("no rotation box");
        };
        assert_eq!(degrees, Some(-90.0));
        assert!((bounds.x + bounds.w / 2.0 - x).abs() < 0.01);
        assert!((bounds.y + bounds.h / 2.0 - y).abs() < 0.01);
    }

    fn one_cell(col: u32, row: u32) -> ChartAnchor {
        ChartAnchor::OneCell {
            from: cell(col, 0, row, 0),
            extent: AnchorExtent {
                cx: 952_500,
                cy: 476_250,
            },
        }
    }

    fn frame(sheet: Sheet, pictures: &[SheetPicture], viewport: Viewport) -> Vec<DrawCmd> {
        display(sheet, pictures, viewport).commands
    }

    fn display(sheet: Sheet, pictures: &[SheetPicture], viewport: Viewport) -> crate::DisplayList {
        let mut wb = Workbook::default();
        let geometry = GridGeometry::new(&sheet, &wb.styles);
        wb.sheets.push(sheet);
        build_display_list_with_geometry(
            &wb,
            SheetId(0),
            &viewport,
            &[],
            &geometry,
            None,
            pictures,
            |chart| {
                Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                    part: chart.part.clone(),
                })
            },
        )
        .unwrap()
    }

    fn view(x: f32, y: f32) -> Viewport {
        Viewport {
            x,
            y,
            width: 800.0,
            height: 600.0,
        }
    }

    fn image_rects(commands: &[DrawCmd]) -> Vec<(&str, Rect)> {
        commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Image {
                    x,
                    y,
                    w,
                    h,
                    asset_id,
                    ..
                } => Some((
                    &**asset_id,
                    Rect {
                        x: *x,
                        y: *y,
                        w: *w,
                        h: *h,
                    },
                )),
                _ => None,
            })
            .collect()
    }

    fn sized_sheet() -> Sheet {
        let mut sheet = Sheet::new("Sheet1");
        sheet.col_widths = [(0, 10.0), (1, 20.0), (2, 5.0)].into();
        sheet.row_heights = [(0, 30.0), (1, 45.0), (2, 15.0)].into();
        sheet
    }

    #[test]
    fn a_two_cell_anchor_spans_the_column_widths_and_row_heights_it_covers() {
        let anchor = ChartAnchor::TwoCell {
            from: cell(1, 9_525, 1, 0),
            to: cell(3, 0, 3, 19_050),
            edit_as: AnchorEditAs::TwoCell,
        };
        let commands = frame(
            sized_sheet(),
            &[picture("xl/media/image1.png", 0, anchor)],
            view(0.0, 0.0),
        );
        let x = col_chars_to_px(10.0) + 1.0;
        let right = col_chars_to_px(10.0) + col_chars_to_px(20.0) + col_chars_to_px(5.0);
        assert_eq!(
            image_rects(&commands),
            [(
                "xl/media/image1.png",
                Rect {
                    x,
                    y: 40.0,
                    w: right - x,
                    h: 82.0,
                }
            )]
        );
    }

    #[test]
    fn a_two_cell_picture_anchor_follows_stored_heights_under_a_declared_default() {
        let mut sheet = sized_sheet();
        sheet.format.default_row_height_pt = Some(15.0);
        let anchor = ChartAnchor::TwoCell {
            from: cell(1, 0, 1, 9_525),
            to: cell(3, 0, 3, 19_050),
            edit_as: AnchorEditAs::TwoCell,
        };
        let commands = frame(
            sheet,
            &[picture("xl/media/image1.png", 0, anchor)],
            view(0.0, 0.0),
        );
        let images = image_rects(&commands);
        assert_eq!(images.len(), 1);
        let rect = images[0].1;
        assert_eq!(rect.y, 40.0 + 1.0);
        assert_eq!(rect.y + rect.h, 40.0 + 60.0 + 20.0 + 2.0);
    }

    #[test]
    fn a_one_cell_anchor_takes_its_size_from_ext() {
        let commands = frame(
            sized_sheet(),
            &[picture("xl/media/image1.png", 0, one_cell(1, 1))],
            view(0.0, 0.0),
        );
        assert_eq!(
            image_rects(&commands),
            [(
                "xl/media/image1.png",
                Rect {
                    x: col_chars_to_px(10.0),
                    y: 40.0,
                    w: 100.0,
                    h: 50.0,
                }
            )]
        );
    }

    #[test]
    fn a_picture_scrolled_out_of_the_viewport_draws_nothing() {
        let pictures = [picture("xl/media/image1.png", 0, one_cell(1, 1))];
        assert!(image_rects(&frame(sized_sheet(), &pictures, view(0.0, 2_000.0))).is_empty());
        assert!(image_rects(&frame(sized_sheet(), &pictures, view(2_000.0, 0.0))).is_empty());
    }

    #[test]
    fn monochrome_keeps_the_drawing_layer_and_draft_skips_it() {
        let mut sheet = Sheet::new("Data");
        sheet.charts.push(SheetChart {
            raw_xml: None,
            part: "xl/charts/chart1.xml".into(),
            drawing: DRAWING.into(),
            anchor_index: 1,
            anchor: one_cell(0, 0),
            refs: Vec::new(),
        });
        let mut wb = Workbook::default();
        wb.sheets.push(sheet);
        let metrics = crate::geometry::print_metrics_for_sheet(
            &wb.sheets[0],
            &wb.styles,
            72.0,
            |_, _, _, _| Ok::<_, ()>((6.0, 10.0, 3.0)),
        )
        .unwrap();
        let geometry = GridGeometry::for_print(&wb.sheets[0], &wb.styles, &metrics);
        let pictures = [picture("xl/media/image1.png", 0, one_cell(0, 0))];
        let render = |black_and_white, draft| {
            let setup = xlsx_parse::SheetPageSetup {
                black_and_white,
                draft,
                ..Default::default()
            };
            crate::build_print_range_with_setup(
                &wb,
                SheetId(0),
                &view(0.0, 0.0),
                &geometry,
                &metrics,
                false,
                false,
                Some(&setup),
                &pictures,
                None,
                |chart| {
                    assert!(!draft);
                    Err::<ChartSpace, _>(RenderError::ChartSourceUnavailable {
                        part: chart.part.clone(),
                    })
                },
                |_, _| crate::CellFormats::new(),
            )
            .unwrap()
        };
        let plain = render(false, false);
        let mono = render(true, false);
        assert_eq!(image_rects(&mono.commands).len(), 1);
        assert_eq!(mono.charts.len(), 1);
        assert_eq!(mono.commands, plain.commands[1..]);
        let draft = render(false, true);
        assert!(draft.charts.is_empty());
        assert_eq!(draft.commands, plain.commands[..1]);
    }

    #[test]
    fn pictures_stack_with_the_charts_of_their_drawing_in_anchor_order() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.charts.push(SheetChart {
            raw_xml: None,
            part: "xl/charts/chart1.xml".into(),
            drawing: DRAWING.into(),
            anchor_index: 1,
            anchor: one_cell(0, 0),
            refs: Vec::new(),
        });
        let commands = frame(
            sheet,
            &[
                picture("xl/media/above.png", 2, one_cell(0, 0)),
                // Two direct anchors, the chart the second one, then an anchor of a form control.
                picture("xl/media/wrapped-below.png", 1, one_cell(0, 0)),
                picture("xl/media/below.png", 0, one_cell(0, 0)),
            ],
            view(0.0, 0.0),
        );
        let position = |media: &str| {
            commands.iter().position(
                |command| matches!(command, DrawCmd::Image { asset_id, .. } if &**asset_id == media),
            )
        };
        let chart = commands
            .iter()
            .position(|command| matches!(command, DrawCmd::FillRect { clip: Some(_), .. }))
            .unwrap();
        assert!(position("xl/media/below.png").unwrap() < chart);
        assert!(position("xl/media/wrapped-below.png").unwrap() < chart);
        assert!(chart < position("xl/media/above.png").unwrap());
    }

    #[test]
    fn regions_tell_which_picture_or_chart_lies_on_top() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.charts.push(SheetChart {
            raw_xml: None,
            part: "xl/charts/chart1.xml".into(),
            drawing: DRAWING.into(),
            anchor_index: 1,
            anchor: one_cell(0, 0),
            refs: Vec::new(),
        });
        let named = |id: &str, at: usize| {
            let mut picture = picture("xl/media/a.png", at, one_cell(0, 0));
            picture.handle = Some(xlsx_model::PictureHandle {
                id: id.into(),
                movable: true,
                resizable: false,
            });
            picture
        };
        let list = |pictures: &[SheetPicture]| display(sheet.clone(), pictures, view(0.0, 0.0));
        let shown = list(&[named("above", 2), named("below", 0)]);
        let order = |id: &str| {
            let region = shown.pictures.iter().find(|region| region.id == id);
            region.unwrap().order.unwrap()
        };
        let chart = shown.charts[0].order.unwrap();
        assert!(order("below") < chart && chart < order("above"));
        assert!(shown.pictures[0].movable && !shown.pictures[0].resizable);

        let unnamed = list(&[picture("xl/media/a.png", 0, one_cell(0, 0))]);
        assert_eq!(unnamed.charts[0].order, None);
        assert!(unnamed.pictures.is_empty());
    }

    #[test]
    fn a_picture_in_a_cell_is_under_every_drawing() {
        let mut sheet = Sheet::new("Sheet1");
        sheet.charts.push(SheetChart {
            raw_xml: None,
            part: "xl/charts/chart1.xml".into(),
            drawing: DRAWING.into(),
            anchor_index: 1,
            anchor: one_cell(0, 0),
            refs: Vec::new(),
        });
        let in_cell = SheetPicture {
            drawing: String::new(),
            ..object(
                PictureContent::CellImage {
                    media: "xl/media/cell.png".into(),
                    size: (10, 10),
                },
                0,
                ChartAnchor::TwoCell {
                    from: cell(0, 0, 0, 0),
                    to: cell(1, 0, 1, 0),
                    edit_as: AnchorEditAs::TwoCell,
                },
            )
        };
        let below = picture("xl/media/below.png", 0, one_cell(0, 0));
        let commands = frame(sheet, &[below, in_cell], view(0.0, 0.0));
        let images: Vec<_> = image_rects(&commands)
            .into_iter()
            .map(|(media, _)| media)
            .collect();
        assert_eq!(images, ["xl/media/cell.png", "xl/media/below.png"]);
    }

    #[test]
    fn a_box_plot_with_more_points_than_a_frame_draws_keeps_its_boxes() {
        let mut values = vec![1.0; 40_000];
        values.extend((0..9_500).map(|value| 100.0 + f64::from(value)));
        let plot = xlsx_model::BoxPlot {
            title: None,
            series: vec![xlsx_model::BoxPlotSeries {
                values,
                color: "#112233".into(),
                outliers: true,
                ..Default::default()
            }],
        };
        let content = PictureContent::BoxPlot(plot);
        let commands = frame(
            sized_sheet(),
            &[object(content, 0, one_cell(0, 0))],
            view(0.0, 0.0),
        );
        let paths = commands
            .iter()
            .filter(|command| matches!(command, DrawCmd::Path { .. }))
            .count();
        assert!(paths > 1_000, "{paths}");
    }

    const FRAME: Rect = Rect {
        x: 10.0,
        y: 20.0,
        w: 100.0,
        h: 50.0,
    };

    #[test]
    fn a_positive_inset_crops_and_a_negative_one_pads() {
        let (crop, rect) = placement(
            PictureCrop {
                left: 25_000,
                right: -25_000,
                ..PictureCrop::default()
            },
            FRAME,
        )
        .unwrap();
        assert_eq!(
            crop,
            ImageCrop {
                left: 0.25,
                ..ImageCrop::default()
            }
        );
        assert_eq!(rect, Rect { w: 75.0, ..FRAME });
        let (crop, rect) = placement(PictureCrop::default(), FRAME).unwrap();
        assert!(crop.is_whole());
        assert_eq!(rect, FRAME);
    }

    #[test]
    fn a_crop_that_leaves_nothing_draws_nothing() {
        for crop in [
            PictureCrop {
                left: 60_000,
                right: 40_000,
                ..PictureCrop::default()
            },
            PictureCrop {
                top: 150_000,
                bottom: -60_000,
                ..PictureCrop::default()
            },
        ] {
            assert_eq!(placement(crop, FRAME), None);
        }
    }
}
