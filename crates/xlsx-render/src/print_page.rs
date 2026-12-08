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
    pub header_footer: Vec<DrawCmd>,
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
        frame.truncated |= band.truncated;
        let clip = Rect {
            x: xs[col],
            y: ys[row],
            w: xs[col + 1].min(printable_right) - xs[col],
            h: ys[row + 1].min(printable_bottom) - ys[row],
        };
        if clip.w > 0.0 && clip.h > 0.0 {
            let band = scaled(band, scale);
            frame
                .commands
                .extend(band.commands.into_iter().filter_map(|command| {
                    let clip = match &command {
                        DrawCmd::Line {
                            x1,
                            y1,
                            x2,
                            y2,
                            width,
                            clip: None,
                            ..
                        } => {
                            let reach = width / 2.0 + 0.5;
                            Rect {
                                w: clip
                                    .w
                                    .max(x1.max(*x2) + reach)
                                    .min(printable_right - clip.x),
                                h: clip
                                    .h
                                    .max(y1.max(*y2) + reach)
                                    .min(printable_bottom - clip.y),
                                ..clip
                            }
                        }
                        _ => clip,
                    };
                    place_command(command, clip)
                }));
            frame.hyperlinks.extend(band.hyperlinks);
            frame
                .charts
                .extend(band.charts.into_iter().filter_map(|mut chart| {
                    chart.rect = translate_rect(chart.rect, clip);
                    chart.clip = clip_to_band(chart.clip, clip)?;
                    Some(chart)
                }));
        }
    }
    frame.commands.extend(bands.header_footer);
    frame
}

fn translate_rect(rect: Rect, band: Rect) -> Rect {
    Rect {
        x: rect.x + band.x,
        y: rect.y + band.y,
        ..rect
    }
}

fn clip_to_band(clip: Rect, band: Rect) -> Option<Rect> {
    let clip = translate_rect(clip, band);
    let x = clip.x.max(band.x);
    let y = clip.y.max(band.y);
    let w = (clip.x + clip.w).min(band.x + band.w) - x;
    let h = (clip.y + clip.h).min(band.y + band.h) - y;
    (w > 0.0 && h > 0.0).then_some(Rect { x, y, w, h })
}

fn place_command(mut command: DrawCmd, band: Rect) -> Option<DrawCmd> {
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
            rotation_deg,
            rotation_box,
            number_format,
            ..
        } => {
            *x += band.x;
            *y += band.y;
            *rotation_box = rotation_box.map(|rect| translate_rect(rect, band));
            if rotation_deg.is_none()
                && let Some(layout) = number_format
            {
                layout.left += band.x;
            }
            *clip = clip_to_band(*clip, band)?;
            return Some(command);
        }
    };
    *clip = Some(match *clip {
        Some(clip) => clip_to_band(clip, band)?,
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
    use crate::{
        Align, ChartRegion, FieldContext, HyperlinkRegion, PrintPageHeaderFooter, RunUnderline,
        render_print_header_footer,
    };
    use xlsx_model::styles::Theme;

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
            ..Default::default()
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
                fill(
                    (x + 1.0, y + 2.0, 50.0, 50.0),
                    color,
                    Some(Rect { x, y, w, h })
                )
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
    fn keeps_outer_print_gridlines_and_the_outer_double_border_rail() {
        let line = |(x1, y1, x2, y2), width, rail: Option<f32>| DrawCmd::Line {
            x1,
            y1,
            x2,
            y2,
            width,
            color: "#000000".into(),
            style: rail.map(|_| "double".into()),
            rail,
            clip: None,
        };
        let frame = compose_body(DisplayList {
            commands: vec![
                line(
                    (64.0 + 2.0 / 3.0, 0.0, 64.0 + 2.0 / 3.0, 48.0),
                    4.0 / 3.0,
                    None,
                ),
                line(
                    (0.0, 48.0 + 2.0 / 3.0, 64.0, 48.0 + 2.0 / 3.0),
                    4.0 / 3.0,
                    None,
                ),
                line((0.0, 48.0, 64.0, 48.0), 3.0, Some(1.0)),
            ],
            ..band("#444444")
        });
        for (index, command) in frame.commands[1..].iter().enumerate() {
            let DrawCmd::Line {
                x1,
                y1,
                width,
                clip: Some(clip),
                ..
            } = command
            else {
                panic!("expected a clipped line");
            };
            if index == 0 {
                assert!(clip.x + clip.w >= x1 + width / 2.0);
            } else {
                assert!(clip.y + clip.h >= y1 + width / 2.0);
            }
        }
        assert_eq!(frame.commands.len(), 4);
    }

    #[test]
    fn places_chart_regions_and_keeps_hyperlink_cell_addresses() {
        let chart = ChartRegion {
            id: "chart".into(),
            label: "Sales".into(),
            placeholder: false,
            rect: Rect {
                x: -8.0,
                y: 8.0,
                w: 80.0,
                h: 24.0,
            },
            clip: Rect {
                x: 0.0,
                y: 8.0,
                w: 72.0,
                h: 24.0,
            },
            movable: true,
            resizable: false,
        };
        let link = HyperlinkRegion {
            top: 3,
            left: 2,
            bottom: 4,
            right: 3,
            external_target: None,
            location: Some("Sheet1!A1".into()),
            tooltip: None,
        };
        let frame = compose_body(DisplayList {
            charts: vec![chart.clone()],
            hyperlinks: vec![link.clone()],
            ..band("#444444")
        });
        assert_eq!(frame.hyperlinks, [link]);
        assert_eq!(
            frame.charts,
            [ChartRegion {
                rect: Rect {
                    x: 24.0,
                    y: 28.0,
                    w: 40.0,
                    h: 12.0
                },
                clip: Rect {
                    x: 28.0,
                    y: 28.0,
                    w: 32.0,
                    h: 12.0
                },
                ..chart
            }]
        );
    }

    #[test]
    fn propagates_truncation_from_a_fully_clipped_band() {
        let frame = compose_print_page(
            &page(),
            (97, 193),
            96,
            Margins {
                right: 52.0,
                ..zero_margins()
            },
            PrintPageBands {
                body: Some(DisplayList {
                    truncated: true,
                    ..band("#444444")
                }),
                repeated_size_pt: (24.0, 12.0),
                ..Default::default()
            },
        );
        assert_eq!(frame.commands.len(), 1);
        assert!(frame.truncated);
    }

    #[test]
    fn rotated_number_format_left_stays_box_local() {
        for (rotation_deg, left, expected) in [(Some(45.0), 0.0, 0.0), (None, 4.0, 30.0)] {
            let command = serde_json::from_value(serde_json::json!({
                "op": "text", "x": 4.0, "y": 8.0, "text": "1", "fontSize": 11.0,
                "color": "#000000", "align": "right",
                "clip": {"x": 0.0, "y": 0.0, "w": 20.0, "h": 20.0},
                "rotationDeg": rotation_deg,
                "rotationBox": rotation_deg.map(|_| serde_json::json!({"x": 2.0, "y": 4.0, "w": 20.0, "h": 20.0})),
                "numberFormat": {"left": left, "width": 20.0, "parts": []}
            })).unwrap();
            let frame = compose_body(DisplayList {
                commands: vec![command],
                ..band("#444444")
            });
            let DrawCmd::Text {
                number_format: Some(layout),
                ..
            } = &frame.commands[1]
            else {
                panic!("expected formatted text");
            };
            assert_eq!(layout.left, expected);
            assert_eq!(layout.width, 10.0);
        }
    }

    fn compose_body(body: DisplayList) -> DisplayList {
        compose_print_page(
            &page(),
            (97, 193),
            96,
            zero_margins(),
            PrintPageBands {
                body: Some(body),
                repeated_size_pt: (24.0, 12.0),
                ..Default::default()
            },
        )
    }

    #[test]
    fn differences_between_offsets_are_track_sizes_in_points() {
        assert_eq!(track_sizes_pt([10.0, 14.0, 14.0, 26.0]), [3.0, 0.0, 9.0]);
        assert!(track_sizes_pt([]).is_empty());
    }

    fn page_with_header_footer(xml: &str, page_index: usize) -> (DisplayList, [[String; 3]; 2]) {
        let page = PrintPage {
            paper: PaperSize::LETTER,
            content_origin_pt: (36.0, 60.0),
            ..page()
        };
        let margins = Margins {
            left: 36.0,
            right: 48.0,
            top: 60.0,
            bottom: 60.0,
            header: 24.0,
            footer: 24.0,
        };
        let paper_px = paper_size_pixels(page.paper, 96);
        let source = xlsx_parse::parse_header_footer(xml.as_bytes()).unwrap();
        let (header_footer, sections) = render_print_header_footer(
            &page,
            paper_px,
            96,
            margins,
            PrintPageHeaderFooter {
                source: &source,
                page_index,
                fields: &FieldContext {
                    page_number: page_index as u32 + 1,
                    page_count: 3,
                    date: "2026-12-08".into(),
                    time: "09:15:00".into(),
                    file_name: "book.xlsx".into(),
                    file_path: "reports/".into(),
                    sheet_name: "Summary".into(),
                },
                theme: &Theme::default(),
            },
        );
        let frame = compose_print_page(
            &page,
            paper_px,
            96,
            margins,
            PrintPageBands {
                header_footer,
                ..Default::default()
            },
        );
        (frame, sections)
    }

    #[test]
    fn renders_first_even_and_odd_page_variants_with_resolved_fields() {
        let xml = concat!(
            r#"<headerFooter differentFirst="1" differentOddEven="1">"#,
            "<firstHeader>&amp;LFirst&amp;C&amp;P/&amp;N&amp;R&amp;A</firstHeader>",
            "<evenHeader>&amp;LEven&amp;C&amp;P/&amp;N&amp;R&amp;A</evenHeader>",
            "<oddHeader>&amp;LOdd&amp;C&amp;P/&amp;N&amp;R&amp;A</oddHeader>",
            "<firstFooter>&amp;L&amp;D&amp;C&amp;T&amp;R&amp;F</firstFooter>",
            "<evenFooter>&amp;REven footer</evenFooter>",
            "<oddFooter>&amp;ROdd footer</oddFooter></headerFooter>",
        );
        for (index, label, page_number, footer) in [
            (0, "First", "1", ["2026-12-08", "09:15:00", "book.xlsx"]),
            (1, "Even", "2", ["", "", "Even footer"]),
            (2, "Odd", "3", ["", "", "Odd footer"]),
        ] {
            let (frame, [header_text, footer_text]) = page_with_header_footer(xml, index);
            assert_eq!(
                header_text,
                [label.to_owned(), format!("{page_number}/3"), "Summary".into()]
            );
            assert_eq!(footer_text, footer);
            let texts: Vec<_> = frame
                .commands
                .iter()
                .filter_map(|command| match command {
                    DrawCmd::Text { text, .. } => Some(text.as_ref()),
                    _ => None,
                })
                .collect();
            let mut expected = vec![label, page_number, "/", "3", "Summary"];
            expected.extend(footer.into_iter().filter(|text| !text.is_empty()));
            assert_eq!(texts, expected);
        }
    }

    #[test]
    fn anchors_sections_in_the_margins_and_clips_outside_the_body() {
        let (frame, _) = page_with_header_footer(
            concat!(
                "<headerFooter><oddHeader>&amp;LLeft&amp;CCenter&amp;RRight</oddHeader>",
                "<oddFooter>&amp;LLeft&amp;CCenter&amp;RRight</oddFooter></headerFooter>",
            ),
            0,
        );
        assert_eq!(frame.commands.len(), 7);
        for (index, command) in frame.commands[1..].iter().enumerate() {
            let DrawCmd::Text {
                x, y, align, clip, ..
            } = command
            else {
                panic!("expected text, got {command:?}");
            };
            assert_eq!(
                (*x, *align),
                [
                    (48.0, Align::Left),
                    (400.0, Align::Center),
                    (752.0, Align::Right),
                ][index % 3]
            );
            assert_eq!((clip.x, clip.w, clip.h), (0.0, 816.0, 80.0));
            if index < 3 {
                assert_eq!((*y, clip.y), (32.0, 0.0));
            } else {
                assert!((976.0..1024.0).contains(y));
                assert_eq!(clip.y, 976.0);
            }
        }
    }

    #[test]
    fn preserves_section_lines_and_uses_unaligned_anchors() {
        let (frame, [header, footer]) = page_with_header_footer(
            concat!(
                r#"<headerFooter alignWithMargins="0">"#,
                "<oddHeader>&amp;LFirst\n&amp;GSecond&amp;CRound&amp;RRight</oddHeader>",
                "<oddFooter>&amp;RFirst\nSecond</oddFooter></headerFooter>",
            ),
            0,
        );
        assert_eq!(header, ["First\nSecond", "Round", "Right"]);
        assert_eq!(footer, ["", "", "First\nSecond"]);
        let positions: Vec<_> = frame
            .commands
            .iter()
            .filter_map(|command| match command {
                DrawCmd::Text { x, y, .. } => Some((*x, *y)),
                _ => None,
            })
            .collect();
        assert_eq!(positions.len(), 6);
        assert_eq!(positions[0], (48.0, 32.0));
        assert_eq!(positions[1].0, 48.0);
        assert!(positions[1].1 > positions[0].1);
        assert_eq!(positions[2], (408.0, 32.0));
        assert_eq!(positions[3], (768.0, 32.0));
        assert!(positions[4].1 < positions[5].1);
    }

    #[test]
    fn carries_run_formatting_and_scales_only_when_requested() {
        for (scale_with_doc, size) in [("1", 10.0), ("0", 20.0)] {
            let xml = format!(
                r#"<headerFooter scaleWithDoc="{scale_with_doc}"><oddHeader>&amp;L&amp;"Arial,Bold Italic"&amp;20&amp;E&amp;S&amp;Kff00a9Text</oddHeader></headerFooter>"#
            );
            let (frame, _) = page_with_header_footer(&xml, 0);
            let DrawCmd::Text {
                text,
                font_size,
                font_family,
                bold,
                italic,
                underline,
                underline_style,
                strike,
                color,
                ..
            } = &frame.commands[1]
            else {
                panic!("expected a formatted run");
            };
            assert_eq!((text.as_ref(), *font_size), ("Text", size));
            assert_eq!(font_family.as_deref(), Some("Arial"));
            assert!(*bold && *italic && *underline && *strike);
            assert_eq!(*underline_style, Some(RunUnderline::Double));
            assert_eq!(color.as_ref(), "#ff00a9");
        }
    }

    #[test]
    fn blank_variants_and_picture_fields_add_no_commands() {
        for xml in [
            r#"<headerFooter differentFirst="1"><oddHeader>Odd</oddHeader></headerFooter>"#,
            "<headerFooter><oddHeader>&amp;G</oddHeader><oddFooter>&amp;G</oddFooter></headerFooter>",
        ] {
            let (frame, sections) = page_with_header_footer(xml, 0);
            assert_eq!(frame.commands.len(), 1);
            assert_eq!(sections, [["", "", ""], ["", "", ""]]);
        }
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
