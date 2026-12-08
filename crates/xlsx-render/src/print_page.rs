use crate::{
    DisplayList, DrawCmd, GeometryPathCommand, GridMeta, Margins, PaperSize, PrintPage, Rect,
    scaled,
};

/// Range-local lists and the unscaled width and height of the repeated tracks in points.
#[derive(Debug, Default)]
pub struct PrintPageBands {
    pub corner: Option<DisplayList>,
    pub title_rows: Option<DisplayList>,
    pub title_cols: Option<DisplayList>,
    pub body: Option<DisplayList>,
    pub repeated_size_pt: (f64, f64),
}

/// Rounds physical paper dimensions up to whole output pixels.
pub fn paper_size_pixels(paper: PaperSize, dpi: u32) -> (u32, u32) {
    let pixels = |points: f64| (points * f64::from(dpi) / 72.0).ceil() as u32;
    (pixels(paper.width_pt), pixels(paper.height_pt))
}

/// Converts consecutive 96-DPI grid edges into track sizes in points.
pub fn track_sizes_pt(offsets: impl IntoIterator<Item = f32>) -> Vec<f64> {
    let mut offsets = offsets.into_iter();
    let Some(first) = offsets.next() else {
        return Vec::new();
    };
    offsets
        .scan(first, |previous, next| {
            let size = next - *previous;
            *previous = next;
            Some(f64::from(size) * 72.0 / 96.0)
        })
        .collect()
}

/// Composes the four range-local bands on a white sheet of paper.
pub fn compose_print_page(
    page: &PrintPage,
    paper_px: (u32, u32),
    dpi: u32,
    margins: Margins,
    bands: PrintPageBands,
) -> DisplayList {
    let (width, height) = (paper_px.0 as f32, paper_px.1 as f32);
    let mut frame = DisplayList {
        width,
        height,
        commands: vec![DrawCmd::FillRect {
            x: 0.0,
            y: 0.0,
            w: width,
            h: height,
            color: "#ffffff".into(),
            clip: None,
        }],
        grid: GridMeta::default(),
        hyperlinks: Vec::new(),
        charts: Vec::new(),
        truncated: false,
    };

    let pixels = |points: f64| (points * f64::from(dpi) / 72.0) as f32;
    let (x, y) = page.content_origin_pt;
    let (content_width, content_height) = page.content_size_pt;
    let (title_width, title_height) = bands.repeated_size_pt;
    let xs = [
        pixels(x),
        pixels(x + title_width * page.scale),
        pixels(x + content_width),
    ];
    let ys = [
        pixels(y),
        pixels(y + title_height * page.scale),
        pixels(y + content_height),
    ];
    let printable_right = pixels(page.paper.width_pt - margins.right).min(width);
    let printable_bottom = pixels(page.paper.height_pt - margins.bottom).min(height);
    let scale = (page.scale * f64::from(dpi) / 96.0) as f32;
    for (band, col, row) in [
        (bands.corner, 0, 0),
        (bands.title_rows, 1, 0),
        (bands.title_cols, 0, 1),
        (bands.body, 1, 1),
    ] {
        let Some(band) = band else {
            continue;
        };
        let clip = Rect {
            x: xs[col],
            y: ys[row],
            w: xs[col + 1].min(printable_right) - xs[col],
            h: ys[row + 1].min(printable_bottom) - ys[row],
        };
        if clip.w > 0.0 && clip.h > 0.0 {
            frame.truncated |= band.truncated;
            frame.commands.extend(
                scaled(band, scale)
                    .commands
                    .into_iter()
                    .filter_map(|command| place_command(command, clip)),
            );
        }
    }
    frame
}

fn place_command(mut command: DrawCmd, band: Rect) -> Option<DrawCmd> {
    let translate = |rect: Rect| Rect {
        x: rect.x + band.x,
        y: rect.y + band.y,
        ..rect
    };
    let restrict = |clip: Rect| {
        let clip = translate(clip);
        let x = clip.x.max(band.x);
        let y = clip.y.max(band.y);
        let w = (clip.x + clip.w).min(band.x + band.w) - x;
        let h = (clip.y + clip.h).min(band.y + band.h) - y;
        (w > 0.0 && h > 0.0).then_some(Rect { x, y, w, h })
    };
    let clip = match &mut command {
        DrawCmd::FillRect { x, y, clip, .. } | DrawCmd::Image { x, y, clip, .. } => {
            *x += band.x;
            *y += band.y;
            clip
        }
        DrawCmd::PatternFill {
            x,
            y,
            origin_x,
            origin_y,
            clip,
            ..
        } => {
            *x += band.x;
            *y += band.y;
            *origin_x += band.x;
            *origin_y += band.y;
            clip
        }
        DrawCmd::Line {
            x1,
            y1,
            x2,
            y2,
            clip,
            ..
        } => {
            *x1 += band.x;
            *y1 += band.y;
            *x2 += band.x;
            *y2 += band.y;
            clip
        }
        DrawCmd::Path { commands, clip, .. } => {
            for command in commands {
                translate_path(command, f64::from(band.x), f64::from(band.y));
            }
            clip
        }
        DrawCmd::Text {
            x,
            y,
            clip,
            rotation_box,
            number_format,
            ..
        } => {
            *x += band.x;
            *y += band.y;
            *rotation_box = rotation_box.map(translate);
            if let Some(layout) = number_format {
                layout.left += band.x;
            }
            *clip = restrict(*clip)?;
            return Some(command);
        }
    };
    *clip = Some(match *clip {
        Some(clip) => restrict(clip)?,
        None => band,
    });
    Some(command)
}

fn translate_path(command: &mut GeometryPathCommand, dx: f64, dy: f64) {
    let shift = |x: &mut f64, y: &mut f64| {
        *x += dx;
        *y += dy;
    };
    match command {
        GeometryPathCommand::Move { x, y } | GeometryPathCommand::Line { x, y } => shift(x, y),
        GeometryPathCommand::Quad { cpx, cpy, x, y } => {
            shift(cpx, cpy);
            shift(x, y);
        }
        GeometryPathCommand::Cubic {
            cp1x,
            cp1y,
            cp2x,
            cp2y,
            x,
            y,
        } => {
            shift(cp1x, cp1y);
            shift(cp2x, cp2y);
            shift(x, y);
        }
        GeometryPathCommand::Close => {}
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn page() -> PrintPage {
        PrintPage {
            area_index: 0,
            paper: PaperSize {
                width_pt: 72.25,
                height_pt: 144.5,
            },
            scale: 0.5,
            content_origin_pt: (9.0, 12.0),
            content_size_pt: (36.0, 24.0),
            rows: (3, 5),
            cols: (2, 4),
            repeated_rows: Some((0, 0)),
            repeated_cols: Some((0, 0)),
        }
    }

    fn fill((x, y, w, h): (f32, f32, f32, f32), color: &str, clip: Option<Rect>) -> DrawCmd {
        DrawCmd::FillRect {
            x,
            y,
            w,
            h,
            color: color.into(),
            clip,
        }
    }

    fn band(color: &str) -> DisplayList {
        DisplayList {
            width: 100.0,
            height: 100.0,
            commands: vec![fill((2.0, 4.0, 100.0, 100.0), color, None)],
            grid: GridMeta::default(),
            hyperlinks: Vec::new(),
            charts: Vec::new(),
            truncated: false,
        }
    }

    fn bands() -> PrintPageBands {
        PrintPageBands {
            corner: Some(band("#111111")),
            title_rows: Some(band("#222222")),
            title_cols: Some(band("#333333")),
            body: Some(band("#444444")),
            repeated_size_pt: (24.0, 12.0),
        }
    }

    #[test]
    fn places_and_clips_each_band_on_the_paper() {
        let frame = compose_print_page(&page(), (97, 193), 96, zero_margins(), bands());
        assert_eq!((frame.width, frame.height), (97.0, 193.0));
        assert_eq!(
            frame.commands[0],
            fill((0.0, 0.0, 97.0, 193.0), "#ffffff", None)
        );
        let expected = [
            (12.0, 16.0, 16.0, 8.0, "#111111"),
            (28.0, 16.0, 32.0, 8.0, "#222222"),
            (12.0, 24.0, 16.0, 24.0, "#333333"),
            (28.0, 24.0, 32.0, 24.0, "#444444"),
        ];
        assert_eq!(frame.commands.len(), expected.len() + 1);
        for (command, (x, y, w, h, color)) in frame.commands[1..].iter().zip(expected) {
            assert_eq!(
                *command,
                fill((x + 1.0, y + 2.0, 50.0, 50.0), color, Some(Rect { x, y, w, h }))
            );
        }
    }

    #[test]
    fn repeats_title_commands_on_each_page() {
        let first = page();
        let second = PrintPage {
            rows: (6, 8),
            cols: (5, 7),
            ..first.clone()
        };
        let render = |page, body| {
            compose_print_page(
                page,
                (97, 193),
                96,
                zero_margins(),
                PrintPageBands {
                    body: Some(band(body)),
                    ..bands()
                },
            )
        };
        let first = render(&first, "#555555");
        let second = render(&second, "#666666");
        assert_eq!(&first.commands[1..4], &second.commands[1..4]);
        assert_ne!(first.commands[4], second.commands[4]);
    }

    #[test]
    fn a_page_without_titles_places_the_body_at_the_content_origin() {
        let page = PrintPage {
            scale: 1.0,
            repeated_rows: None,
            repeated_cols: None,
            ..page()
        };
        let body = DisplayList {
            commands: vec![fill(
                (2.0, 4.0, 100.0, 100.0),
                "#444444",
                Some(Rect {
                    x: 3.0,
                    y: 1.0,
                    w: 60.0,
                    h: 2.0,
                }),
            )],
            ..band("#444444")
        };
        let frame = compose_print_page(
            &page,
            (97, 193),
            96,
            zero_margins(),
            PrintPageBands {
                body: Some(body),
                ..Default::default()
            },
        );
        assert_eq!(
            frame.commands[1..],
            [fill(
                (14.0, 20.0, 100.0, 100.0),
                "#444444",
                Some(Rect {
                    x: 15.0,
                    y: 17.0,
                    w: 45.0,
                    h: 2.0,
                }),
            )]
        );
    }

    #[test]
    fn rounds_paper_outward_and_keeps_fractional_band_coordinates() {
        let page = page();
        assert_eq!(paper_size_pixels(page.paper, 96), (97, 193));
        assert_eq!(paper_size_pixels(page.paper, 150), (151, 302));
        let frame = compose_print_page(&page, (151, 302), 150, zero_margins(), bands());
        assert_eq!((frame.width, frame.height), (151.0, 302.0));
        assert_eq!(
            frame.commands[4],
            fill(
                (45.3125, 40.625, 78.125, 78.125),
                "#444444",
                Some(Rect {
                    x: 43.75,
                    y: 37.5,
                    w: 50.0,
                    h: 37.5,
                }),
            )
        );
    }

    #[test]
    fn clips_oversized_content_at_the_printable_edge() {
        let frame = compose_print_page(
            &page(),
            (97, 193),
            96,
            Margins {
                right: 36.25,
                bottom: 114.5,
                ..zero_margins()
            },
            bands(),
        );
        assert_eq!(
            frame.commands[4],
            fill(
                (29.0, 26.0, 50.0, 50.0),
                "#444444",
                Some(Rect {
                    x: 28.0,
                    y: 24.0,
                    w: 20.0,
                    h: 16.0,
                }),
            )
        );
    }

    #[test]
    fn differences_between_offsets_are_track_sizes_in_points() {
        assert_eq!(track_sizes_pt([10.0, 14.0, 14.0, 26.0]), [3.0, 0.0, 9.0]);
        assert!(track_sizes_pt([]).is_empty());
    }

    fn zero_margins() -> Margins {
        Margins {
            left: 0.0,
            right: 0.0,
            top: 0.0,
            bottom: 0.0,
            header: 0.0,
            footer: 0.0,
        }
    }
}
