use super::*;
use crate::workbook::edit_tests::options;
use crate::workbook::format_facets_tests::package;

fn workbook_bytes() -> Vec<u8> {
    let model = WorkbookModel {
        sheets: vec![Sheet::new("Data"), Sheet::new("Notes")],
        ..WorkbookModel::default()
    };
    Workbook::from_model(model).unwrap().save().unwrap()
}

fn image() -> Arc<[u8]> {
    let mut bytes = Vec::new();
    let mut encoder = png::Encoder::new(&mut bytes, 2, 1);
    encoder.set_color(png::ColorType::Rgb);
    encoder.set_depth(png::BitDepth::Eight);
    let mut writer = encoder.write_header().unwrap();
    writer
        .write_image_data(&[50, 32, 180, 90, 40, 100])
        .unwrap();
    writer.finish().unwrap();
    bytes.into()
}

fn add(sheet: SheetId, id: &str) -> Op {
    Op::AddPicture {
        sheet,
        picture: id.into(),
        anchor: ChartAnchor::OneCell {
            from: AnchorCell {
                row: 5,
                row_off: 90,
                ..Default::default()
            },
            extent: AnchorExtent {
                cx: 300_000,
                cy: 200_000,
            },
        },
        content_type: "image/png".into(),
        data: image(),
        alt_text: Some(id.into()),
        index: None,
    }
}

fn picture_file() -> Vec<u8> {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    book.apply_ops(vec![add(SheetId(0), "logo")], options())
        .unwrap();
    book.save().unwrap()
}

fn new_workbook() -> Workbook {
    Workbook::from_model(WorkbookModel {
        sheets: vec![Sheet::new("Data")],
        ..WorkbookModel::default()
    })
    .unwrap()
}

fn assert_picture_round_trip(book: &Workbook, sheet: SheetId, count: usize) {
    let bytes = book.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    assert_eq!(
        parts
            .iter()
            .filter(|(p, _)| p.starts_with("xl/media/"))
            .count(),
        1
    );
    let reopened = Workbook::open(&bytes).unwrap();
    let before = book.images(sheet);
    let after = reopened.images(sheet);
    assert_eq!(before.len(), count);
    assert_eq!(after.len(), count);
    let grid = reopened.sheet_geometry(sheet).unwrap();
    for (original, saved) in before.iter().zip(&after) {
        assert_eq!(saved.anchor.from_cell(), original.anchor.from_cell());
        let rect = resolve_chart_anchor(saved.anchor, &grid, 0, 0)
            .unwrap()
            .rect;
        assert_eq!((emu(rect.w), emu(rect.h)), (300_000, 200_000));
        assert_eq!(
            reopened
                .media_bytes(saved.media().unwrap())
                .unwrap()
                .as_slice(),
            image().as_ref()
        );
    }
}

#[test]
fn empty_workbook_saved_then_opened_accepts_a_picture() {
    let mut book = Workbook::open(&new_workbook().save().unwrap()).unwrap();
    let sheet = SheetId(0);
    book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
    assert_picture_round_trip(&book, sheet, 1);
}

#[test]
fn pictures_on_a_new_model_survive_undo_save_and_recovery() {
    let mut book = new_workbook();
    let sheet = SheetId(0);
    book.apply_ops(vec![add(sheet, "first"), add(sheet, "second")], options())
        .unwrap();
    let original = book.images(sheet);
    assert!(book.pictures(sheet).unwrap()[0].3);
    book.move_picture(
        sheet,
        "first",
        30.0,
        15.0,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    assert_ne!(book.images(sheet)[0].anchor, original[0].anchor);
    assert!(book.undo(options()).unwrap().applied);
    assert_eq!(book.images(sheet), original);
    assert_picture_round_trip(&book, sheet, 2);

    let second = SheetId(1);
    book.apply_ops(
        vec![
            Op::AddSheet {
                index: 1,
                name: "Art".into(),
            },
            add(second, "third"),
        ],
        options(),
    )
    .unwrap();
    let checkpoint = book
        .recovery_checkpoint_with_history(3, None, true)
        .unwrap();
    let (restored, _, _, _) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    for workbook in [&book, &restored] {
        assert_eq!(workbook.model().picture_media.len(), 1);
        assert_eq!(workbook.images(sheet), original);
        assert_picture_round_trip(workbook, sheet, 2);
        assert_picture_round_trip(workbook, second, 1);
    }
}

#[test]
fn moved_file_picture_survives_hidden_rows_or_columns() {
    let sheet = SheetId(0);
    let bytes = picture_file();
    let anchor = ChartAnchor::TwoCell {
        from: AnchorCell {
            row: 3,
            col: 2,
            ..Default::default()
        },
        to: AnchorCell {
            row: 5,
            col: 4,
            ..Default::default()
        },
        edit_as: AnchorEditAs::OneCell,
    };
    for rows in [true, false] {
        let mut book = Workbook::open(&bytes).unwrap();
        let held = book.images(sheet).remove(0);
        let op = Op::SetPictureAnchor {
            sheet,
            picture: book.pictures(sheet).unwrap()[0].0.clone(),
            part: held.media().unwrap().to_owned(),
            from: held.anchor,
            to: anchor,
        };
        book.apply_ops(vec![op], options()).unwrap();
        let hide = if rows {
            (3..5)
                .map(|row| Op::SetRowVisibility {
                    sheet,
                    row,
                    hidden: true,
                })
                .collect()
        } else {
            (2..4)
                .map(|col| Op::SetColVisibility {
                    sheet,
                    col,
                    hidden: true,
                })
                .collect()
        };
        book.apply_ops(hide, options()).unwrap();
        book.apply_ops(
            vec![Op::SetRowHeight {
                sheet,
                row: 8,
                height: Some(24.0),
            }],
            options(),
        )
        .unwrap();
        let reopened = Workbook::open(&book.save().unwrap()).unwrap();
        assert_eq!(reopened.images(sheet)[0].anchor, anchor);
    }
}

#[test]
fn added_picture_survives_hiding_the_end_of_the_grid_and_recovery() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let at = CellRef::new(MAX_ROWS - 2, MAX_COLS - 2);
    book.add_picture(
        sheet,
        "edge",
        at,
        "image/png",
        image(),
        Some(20.0),
        Some(10.0),
        None,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    let original = book.images(sheet);
    for row in at.row..MAX_ROWS {
        book.apply_ops(
            vec![Op::SetRowVisibility {
                sheet,
                row,
                hidden: true,
            }],
            options(),
        )
        .unwrap();
    }
    for col in at.col..MAX_COLS {
        book.apply_ops(
            vec![Op::SetColVisibility {
                sheet,
                col,
                hidden: true,
            }],
            options(),
        )
        .unwrap();
    }
    let checkpoint = book.recovery_checkpoint(1, None).unwrap();
    let (restored, _, _, _) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
    assert_eq!(restored.images(sheet), original);
    for workbook in [&book, &restored] {
        let reopened = Workbook::open(&workbook.save().unwrap()).unwrap();
        let ChartAnchor::TwoCell { from, to, .. } = reopened.images(sheet)[0].anchor else {
            panic!("expected a two-cell anchor");
        };
        assert_eq!((from.row, from.col), (at.row, at.col));
        assert_eq!((to.row, to.col), (MAX_ROWS - 1, MAX_COLS - 1));
        assert_eq!((to.col_off, to.row_off), (190_500, 95_250));
    }
}

#[test]
fn authored_media_lookup_skips_source_pictures_and_refuses_unused_assets() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let sheet = SheetId(0);
    book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
    let asset = book.model().sheets[0].pictures.added[0].media.clone();
    book.chart_cache.lock().unwrap().pictures.clear();
    assert_eq!(
        book.media_bytes(&asset).unwrap().as_slice(),
        image().as_ref()
    );
    assert!(book.chart_cache.lock().unwrap().pictures.is_empty());
    book.remove_picture(sheet, "logo", options(), ProtectedSheets::Refuse)
        .unwrap();
    assert!(book.media_bytes(&asset).is_err());
    assert!(book.media_bytes("xl/workbook.xml").is_err());
}

#[test]
fn png_trailing_bytes_survive_save() {
    let mut data = image().to_vec();
    data.extend_from_slice(b"trailing bytes");
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let sheet = SheetId(0);
    book.add_picture(
        sheet,
        "logo",
        CellRef::new(0, 0),
        "image/png",
        Arc::from(data.as_slice()),
        None,
        None,
        None,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    let asset = reopened.images(sheet)[0].media().unwrap().to_owned();
    assert_eq!(reopened.media_bytes(&asset).unwrap(), data);
}

#[test]
fn invalid_picture_dimensions_do_not_change_the_workbook() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let initial = book.model().clone();
    for value in [
        f32::NAN,
        f32::INFINITY,
        f32::NEG_INFINITY,
        0.0,
        -1.0,
        f32::MAX,
    ] {
        for (width, height) in [(Some(value), None), (None, Some(value))] {
            let result = book.add_picture(
                SheetId(0),
                "logo",
                CellRef::new(0, 0),
                "image/png",
                image(),
                width,
                height,
                None,
                options(),
                ProtectedSheets::Refuse,
            );
            assert!(matches!(result, Err(Error::InvalidOperation(message)) if message == BOUNDS));
            assert_eq!(book.model(), &initial);
            assert_eq!(book.history_state().undo_depth, 0);
        }
    }
}

#[test]
fn shared_image_relationship_lasts_until_its_last_picture_is_removed() {
    let drawing = "xl/drawings/drawing1.xml";
    let relationships = "xl/drawings/_rels/drawing1.xml.rels";
    let mut parts = ooxml_opc::unzip_parts(&picture_file()).unwrap();
    for (path, bytes) in &mut parts {
        if path == drawing {
            let xml = std::str::from_utf8(bytes).unwrap();
            let start = xml.find("<xdr:twoCellAnchor").unwrap();
            let end = xml.find("</xdr:wsDr>").unwrap();
            let anchor = &xml[start..end];
            let linked = anchor.replace(
                r#"descr="logo"/>"#,
                r#"descr="logo"><a:hlinkClick r:id="link"/></xdr:cNvPr>"#,
            );
            assert_ne!(linked, anchor);
            let copy = anchor.replace(r#"id="1""#, r#"id="2""#);
            *bytes = format!("{}{linked}{copy}{}", &xml[..start], &xml[end..]).into_bytes();
        } else if path == relationships {
            *bytes = std::str::from_utf8(bytes).unwrap().replace(
                "</Relationships>",
                r#"<Relationship Id="link" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="/xl/worksheets/sheet2.xml"/></Relationships>"#,
            ).into_bytes();
        }
    }
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let sheet = SheetId(0);
    let pictures = book.pictures(sheet).unwrap();
    assert_eq!(pictures.len(), 2);
    let media = book.images(sheet)[0].media().unwrap().to_owned();
    for (index, (id, _, _, _)) in pictures.iter().enumerate() {
        book.remove_picture(sheet, id, options(), ProtectedSheets::Refuse)
            .unwrap();
        let saved = book.save().unwrap();
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let mut image_rels = 0;
        for (path, bytes) in &parts {
            if !path.ends_with(".rels") {
                continue;
            }
            let root = ooxml_fidelity::parse_part(bytes, path, &Default::default()).unwrap();
            for entry in root.element_children() {
                let target = entry.attribute("", "Target").unwrap();
                let base = path.split_once("_rels/").unwrap().0;
                let resolved = target
                    .strip_prefix('/')
                    .map_or_else(|| format!("{base}{target}"), str::to_owned);
                assert!(
                    parts.iter().any(|(name, _)| name == &resolved),
                    "{resolved}"
                );
                if path == relationships && entry.attribute("", "Type").unwrap().ends_with("/image")
                {
                    image_rels += 1;
                    assert_eq!(resolved, media);
                }
            }
        }
        assert_eq!(image_rels, 1 - index);
        assert_eq!(parts.iter().any(|(name, _)| name == &media), index == 0);
        let reopened = Workbook::open(&saved).unwrap();
        assert_eq!(reopened.images(sheet).len(), 1 - index);
    }
}

#[test]
fn picture_recovery_keeps_order_media_and_history_on_a_new_sheet() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let index = book.model().sheets.len();
    let sheet = SheetId(index as u32);
    let ops = vec![
        Op::AddSheet {
            index,
            name: "Art".into(),
        },
        add(sheet, "first"),
        add(sheet, "second"),
    ];
    book.apply_ops(ops, options()).unwrap();
    let original = book.model().sheets[index].pictures.clone();
    book.remove_picture(sheet, "first", options(), ProtectedSheets::Refuse)
        .unwrap();
    let bytes = book
        .recovery_checkpoint_with_history(2, None, true)
        .unwrap();
    let (mut restored, _, _, _) = Workbook::restore_recovery_checkpoint(&bytes).unwrap();
    assert_eq!(
        restored.pictures(sheet).unwrap(),
        book.pictures(sheet).unwrap()
    );
    assert!(restored.undo(options()).unwrap().applied);
    assert_eq!(restored.model().sheets[index].pictures, original);
    assert_eq!(restored.model().picture_media.len(), 1);
    let saved = restored.save().unwrap();
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(
        reopened.pictures(sheet).unwrap()[0].1.as_deref(),
        Some("first")
    );
    restored
        .apply_ops(vec![Op::RemoveSheet { index }], options())
        .unwrap();
    assert!(restored.undo(options()).unwrap().applied);
    assert_eq!(restored.model().sheets[index].pictures, original);
}

#[test]
fn deleting_a_corner_and_undoing_restores_its_offset() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let sheet = SheetId(0);
    book.apply_ops(vec![add(sheet, "photo")], options())
        .unwrap();
    let original = book.model().sheets[0].pictures.clone();
    book.apply_ops(
        vec![Op::DeleteRows {
            sheet,
            at: 4,
            count: 3,
        }],
        options(),
    )
    .unwrap();
    let shifted = book.model().sheets[0].pictures.clone();
    let corner = shifted.added[0].anchor.from_cell().unwrap();
    assert_eq!((corner.row, corner.row_off), (4, 0));
    book.undo(options()).unwrap();
    assert_eq!(book.model().sheets[0].pictures, original);
    book.redo(options()).unwrap();
    assert_eq!(book.model().sheets[0].pictures, shifted);
}

#[test]
fn removed_source_picture_follows_history_but_does_not_block_deletion() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
    let mut book = Workbook::open(&book.save().unwrap()).unwrap();
    let before = book.images(sheet);
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    book.remove_picture(sheet, &id, options(), ProtectedSheets::Refuse)
        .unwrap();
    let from = before[0].anchor;
    let lift = Op::SetPictureAnchor {
        sheet,
        picture: id,
        part: before[0].media().unwrap().to_owned(),
        from,
        to: from,
    };
    assert!(book.apply_ops(vec![lift], options()).is_err());
    book.apply_ops(
        vec![Op::DeleteRows {
            sheet,
            at: 5,
            count: 4,
        }],
        options(),
    )
    .unwrap();
    let saved = book.save().unwrap();
    assert!(
        Workbook::open(&saved)
            .unwrap()
            .pictures(sheet)
            .unwrap()
            .is_empty()
    );
    let bytes = book
        .recovery_checkpoint_with_history(2, None, true)
        .unwrap();
    let (mut restored, _, _, _) = Workbook::restore_recovery_checkpoint(&bytes).unwrap();
    restored.undo(options()).unwrap();
    restored.undo(options()).unwrap();
    assert_eq!(restored.images(sheet), before);
    assert!(restored.model().sheets[0].pictures.is_empty());
}

#[test]
fn adding_a_second_copy_reuses_source_media() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
    let mut book = Workbook::open(&book.save().unwrap()).unwrap();
    book.apply_ops(vec![add(sheet, "copy")], options()).unwrap();
    book.move_picture(
        sheet,
        "copy",
        10.0,
        30.0,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    book.resize_picture(
        sheet,
        "copy",
        ChartResize {
            right: 20.0,
            ..Default::default()
        },
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    let saved = book.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    assert_eq!(
        parts
            .iter()
            .filter(|(p, _)| p.starts_with("xl/media/"))
            .count(),
        1
    );
    let reopened = Workbook::open(&saved).unwrap();
    let pictures = reopened.images(sheet);
    assert_eq!(pictures.len(), 2);
    assert_eq!(pictures[0].media(), pictures[1].media());
    assert_ne!(pictures[0].anchor, pictures[1].anchor);
}

#[test]
fn a_failed_batch_does_not_keep_the_first_image() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let ops = vec![add(SheetId(0), "logo"), add(SheetId(1), "logo")];
    assert!(book.apply_ops(ops, options()).is_err());
    assert!(book.model().picture_media.is_empty());
    assert_eq!(book.history_state().undo_depth, 0);
    let data = image();
    assert!(image_size("image/jpeg", &data).is_err());
    assert!(image_size("image/png", &data[..data.len() - 1]).is_err());
    assert!(image_size("image/png", &data[..33]).is_err());
}

#[test]
fn raw_picture_ops_observe_sheet_protection_and_collaboration() {
    let sheet = SheetId(0);
    let mut shared = Workbook::open_collaborative(&workbook_bytes(), 71).unwrap();
    let mut book = Workbook::open(&package("<xf/><xf/>", "", true)).unwrap();
    book.add_picture(
        sheet,
        "logo",
        CellRef::new(1, 1),
        "image/png",
        image(),
        Some(20.0),
        None,
        None,
        options(),
        ProtectedSheets::Allow,
    )
    .unwrap();
    let held = &book.model().sheets[0].pictures.added[0];
    let from = held.anchor;
    let part = held.media.clone();
    assert!(matches!(
        from,
        ChartAnchor::OneCell {
            extent: AnchorExtent {
                cx: 190_500,
                cy: 95_250
            },
            ..
        }
    ));
    for op in [
        add(sheet, "next"),
        Op::SetPictureAnchor {
            sheet,
            picture: "logo".into(),
            part: part.clone(),
            from,
            to: from,
        },
        Op::RemovePicture {
            sheet,
            picture: "logo".into(),
            part,
            from,
        },
    ] {
        assert!(matches!(
            book.apply_ops(vec![op.clone()], options()),
            Err(Error::LockedTarget(_))
        ));
        assert!(matches!(
            shared.apply_ops(vec![op], options()),
            Err(Error::CollaborativeStructureOperation)
        ));
    }
}

#[test]
fn many_large_images_can_be_added_and_saved() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    let sheet = SheetId(0);
    let ops = (0..9_u8)
        .map(|index| {
            let mut bytes = image().to_vec();
            bytes.resize(8 * 1024 * 1024, index);
            let Op::AddPicture {
                anchor,
                content_type,
                ..
            } = add(sheet, "")
            else {
                unreachable!()
            };
            Op::AddPicture {
                sheet,
                picture: format!("large{index}"),
                anchor,
                content_type,
                data: bytes.into(),
                alt_text: None,
                index: None,
            }
        })
        .collect();
    book.apply_ops(ops, options()).unwrap();
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    assert_eq!(reopened.images(sheet).len(), 9);
}

#[test]
fn an_image_that_would_make_the_file_too_large_to_open_is_refused() {
    let sheet = SheetId(0);
    let mut heavy = image().to_vec();
    heavy.resize(8 * 1024 * 1024, 1);
    let heavy: Arc<[u8]> = heavy.into();
    let filled = |count: usize, part: &Arc<[u8]>| {
        let mut book = Workbook::open(&workbook_bytes()).unwrap();
        for index in 0..count {
            let path = format!("xl/media/{index}.png");
            book.model.picture_media.insert(path, part.clone());
        }
        book
    };
    let with_data = |bytes: &Arc<[u8]>| {
        let mut op = add(sheet, "logo");
        if let Op::AddPicture { data, .. } = &mut op {
            *data = bytes.clone();
        }
        vec![op]
    };
    let block: Arc<[u8]> = vec![0; 8 * 1024 * 1024].into();
    let small: Arc<[u8]> = Arc::from([0_u8]);
    for (mut book, data, fits) in [
        (filled(55, &block), image(), true),
        (filled(55, &block), heavy, false),
        (filled(4_900, &small), image(), true),
        (filled(4_990, &small), image(), false),
    ] {
        let result = book.apply_ops(with_data(&data), options());
        assert_eq!(result.is_ok(), fits);
        assert_eq!(book.model().sheets[0].pictures.is_empty(), !fits);
        if let Err(error) = result {
            assert!(
                error.to_string().contains("no room for this picture"),
                "{error}"
            );
        }
    }
}

#[test]
fn a_rotated_picture_moves_between_uneven_rows_but_keeps_its_size() {
    let sheet = SheetId(0);
    let drawing = "xl/drawings/drawing1.xml";
    let mut parts = ooxml_opc::unzip_parts(&picture_file()).unwrap();
    let (_, bytes) = parts.iter_mut().find(|(path, _)| path == drawing).unwrap();
    let xml = std::str::from_utf8(bytes).unwrap();
    let start = xml.find("<xdr:from>").unwrap();
    let end = xml.find("</xdr:to>").unwrap();
    let marker = |row| {
        format!(
            "<xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff>"
        )
    };
    let rotated = format!(
        "{}<xdr:from>{}</xdr:from><xdr:to>{}{}",
        &xml[..start],
        marker(60),
        marker(64).replace("<xdr:col>1<", "<xdr:col>3<"),
        &xml[end..]
    )
    .replace("<a:xfrm>", r#"<a:xfrm rot="1800000">"#);
    assert!(rotated.contains("rot="));
    *bytes = rotated.into_bytes();
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let heights = (0..80)
        .map(|row| Op::SetRowHeight {
            sheet,
            row,
            height: Some(if row % 3 == 0 { 21.3 } else { 14.4 }),
        })
        .collect();
    book.apply_ops(heights, options()).unwrap();
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    for step in 1..40 {
        let dy = step as f32 * 20.909_091 / 7.0;
        let before = size(&book);
        book.move_picture(sheet, &id, 0.0, dy, options(), ProtectedSheets::Refuse)
            .unwrap();
        let after = size(&book);
        assert!((after.0 - before.0).abs() < 0.01 && (after.1 - before.1).abs() < 0.01);
        book.undo(options()).unwrap();
    }
    let edges = ChartResize {
        left: 0.0,
        top: 0.0,
        right: 0.0,
        bottom: 1.0,
    };
    let result = book.resize_picture(sheet, &id, edges, options(), ProtectedSheets::Refuse);
    assert!(
        matches!(result, Err(Error::InvalidOperation(message)) if message == "A picture turned by this angle cannot be resized.")
    );
}

#[test]
fn a_picture_mirrored_or_turned_by_quarters_is_resized_as_it_is_seen() {
    let sheet = SheetId(0);
    let edges = ChartResize {
        left: 0.0,
        top: 0.0,
        right: 40.0,
        bottom: 12.0,
    };
    let opened = |turn: &str| {
        let turned = |xml: &str| xml.replace("<a:xfrm>", &format!("<a:xfrm {turn}>"));
        let bytes = edit_part(&picture_file(), "xl/drawings/drawing1.xml", turned);
        Workbook::open(&bytes).unwrap()
    };
    for (turn, resizable) in [
        (r#"rot="5400000""#, true),
        (r#"rot="10800000""#, true),
        (r#"rot="16200000" flipH="1""#, true),
        (r#"flipH="1""#, true),
        (r#"flipV="1""#, true),
        (r#"rot="2700000""#, false),
        (r#"rot="5400001""#, false),
    ] {
        let mut book = opened(turn);
        let images = |book: &Workbook| {
            let mut images = book.images(sheet);
            name(book.sheet(sheet).unwrap(), &mut images, true);
            images
        };
        let picture = images(&book).remove(0);
        let handle = picture.handle.unwrap();
        assert_eq!(handle.resizable, resizable, "{turn}");
        let before = size(&book);
        let result =
            book.resize_picture(sheet, &handle.id, edges, options(), ProtectedSheets::Refuse);
        assert_eq!(result.is_ok(), resizable, "{turn}");
        let (wider, higher) = if resizable { (40.0, 12.0) } else { (0.0, 0.0) };
        let saved = Workbook::open(&book.save().unwrap()).unwrap();
        for book in [&book, &saved] {
            let after = size(book);
            assert!(
                (after.0 - before.0 - wider).abs() < 0.1
                    && (after.1 - before.1 - higher).abs() < 0.1,
                "{turn}: {before:?} {after:?}"
            );
            assert_eq!(images(book)[0].content, picture.content, "{turn}");
        }
    }
}

#[test]
fn only_edited_pictures_widen_the_default_image_frame() {
    let sheet = SheetId(0);
    let frame = |book: &Workbook| {
        let image = book.render_sheet(sheet, &RenderOptions::default()).unwrap();
        (image.width, image.height)
    };
    let one_cell = |bytes: &[u8]| {
        edit_part(bytes, "xl/worksheets/sheet1.xml", |xml| {
            let end = xml.find("<sheetData").unwrap();
            let rest = xml[end..].find('>').unwrap() + end + 1;
            let rest = xml[rest..].trim_start_matches("</sheetData>");
            let row = r#"<sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData>"#;
            format!("{}{row}{rest}", &xml[..end])
        })
    };
    let plain = frame(&Workbook::open(&one_cell(&workbook_bytes())).unwrap());
    let mut book = Workbook::open(&picture_file()).unwrap();
    let mut far = add(sheet, "far");
    if let Op::AddPicture { anchor, .. } = &mut far
        && let ChartAnchor::OneCell { from, .. } = anchor
    {
        from.row = 90;
        from.col = 30;
    }
    book.apply_ops(vec![far], options()).unwrap();
    let mut book = Workbook::open(&one_cell(&book.save().unwrap())).unwrap();
    assert_eq!(frame(&book), plain);
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    book.move_picture(sheet, &id, 400.0, 400.0, options(), ProtectedSheets::Refuse)
        .unwrap();
    let grown = frame(&book);
    assert!(grown.0 > plain.0 && grown.1 > plain.1);
    assert!(grown.0 < 1_000 && grown.1 < 1_000);
    book.undo(options()).unwrap();
    assert_eq!(frame(&book), plain);
}

#[test]
fn the_default_image_frame_takes_in_the_corners_of_a_turned_picture() {
    let sheet = SheetId(0);
    let frame = |rotation: &str| {
        let bytes = edit_part(&picture_file(), "xl/drawings/drawing1.xml", |xml| {
            xml.replace("<a:xfrm>", &format!("<a:xfrm rot=\"{rotation}\">"))
        });
        let mut book = Workbook::open(&bytes).unwrap();
        let id = book.pictures(sheet).unwrap()[0].0.clone();
        book.move_picture(
            sheet,
            &id,
            2_000.0,
            1_500.0,
            options(),
            ProtectedSheets::Refuse,
        )
        .unwrap();
        let image = book.render_sheet(sheet, &RenderOptions::default()).unwrap();
        (image.width, image.height)
    };
    let (flat, turned) = (frame("10800000"), frame("2400000"));
    assert!(
        turned.0 > flat.0 && turned.1 > flat.1,
        "{flat:?} {turned:?}"
    );
}

#[test]
fn recovery_refuses_a_description_no_file_can_hold() {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    book.apply_ops(vec![add(SheetId(0), "logo")], options())
        .unwrap();
    book.model.sheets[0].pictures.added[0].alt_text = Some("\u{1}".into());
    let bytes = book.recovery_checkpoint(1, None).unwrap();
    assert!(Workbook::restore_recovery_checkpoint(&bytes).is_err());
}

#[test]
fn undoing_a_move_forgets_the_edit() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&picture_file()).unwrap();
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    book.move_picture(sheet, &id, 10.0, 10.0, options(), ProtectedSheets::Refuse)
        .unwrap();
    let moved = book.model().sheets[0].pictures.clone();
    book.undo(options()).unwrap();
    assert!(book.model().sheets[0].pictures.is_empty());
    book.redo(options()).unwrap();
    assert_eq!(book.model().sheets[0].pictures, moved);
    book.move_picture(sheet, &id, -10.0, -10.0, options(), ProtectedSheets::Refuse)
        .unwrap();
    assert!(book.model().sheets[0].pictures.is_empty());
}

fn size(book: &Workbook) -> (f64, f64) {
    let sheet = SheetId(0);
    let grid = book.sheet_geometry(sheet).unwrap();
    let anchor = book.images(sheet)[0].anchor;
    let rect = resolve_chart_anchor(anchor, &grid, 0, 0).unwrap().rect;
    (rect.w, rect.h)
}

fn edit_part(bytes: &[u8], path: &str, edit: impl Fn(&str) -> String) -> Vec<u8> {
    let mut parts = ooxml_opc::unzip_parts(bytes).unwrap();
    let (_, part) = parts.iter_mut().find(|(name, _)| name == path).unwrap();
    let changed = edit(std::str::from_utf8(part).unwrap());
    assert_ne!(changed.as_bytes(), part.as_slice());
    *part = changed.into_bytes();
    ooxml_opc::rezip_parts(&parts).unwrap()
}

/// A 240 x 120 photo, stored as red and green over blue and yellow, with the given camera tag.
fn photo(orientation: u8) -> Arc<[u8]> {
    let mut bytes = include_bytes!("../../../../ooxml-raster/tests/fixtures/quarters.jpg").to_vec();
    bytes[30] = orientation;
    bytes.into()
}

fn add_photo(orientation: u8, width: Option<f32>, height: Option<f32>) -> Workbook {
    let mut book = Workbook::open(&workbook_bytes()).unwrap();
    book.add_picture(
        SheetId(0),
        "photo",
        CellRef::new(0, 0),
        "image/jpeg",
        photo(orientation),
        width,
        height,
        None,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    book
}

fn shown_turn(book: &Workbook) -> PictureTurn {
    match book.images(SheetId(0))[0].content {
        PictureContent::Image { turn, .. } => turn,
        _ => panic!("expected an image"),
    }
}

fn shown_sides(book: &Workbook) -> (i64, i64) {
    let sheet = SheetId(0);
    let grid = book.sheet_geometry(sheet).unwrap();
    let rect = resolve_chart_anchor(book.images(sheet)[0].anchor, &grid, 0, 0)
        .unwrap()
        .rect;
    (rect.w.round() as i64, rect.h.round() as i64)
}

/// The colors of the four quarters of a picture in A1, read row by row.
#[cfg(feature = "raster")]
fn quarters(book: &Workbook, (width, height): (i64, i64)) -> String {
    let target = crate::PngTarget::Range {
        sheet: SheetId(0),
        range: CellRange::new(CellRef::new(0, 0), CellRef::new(15, 5)),
    };
    let page = book.render_png(target, &RenderOptions::default()).unwrap();
    let mut reader = png::Decoder::new(std::io::Cursor::new(page.bytes))
        .read_info()
        .unwrap();
    let mut pixels = vec![0; reader.output_buffer_size().unwrap()];
    let info = reader.next_frame(&mut pixels).unwrap();
    let at = |x: i64, y: i64| {
        let start = y as usize * info.line_size + x as usize * info.color_type.samples();
        match [0, 1, 2].map(|channel| pixels[start + channel] > 128) {
            [true, true, false] => 'Y',
            [true, false, false] => 'R',
            [false, true, false] => 'G',
            [false, false, true] => 'B',
            _ => '?',
        }
    };
    let (left, top) = (width / 4, height / 4);
    [
        at(left, top),
        at(width - left, top),
        at(left, height - top),
        at(width - left, height - top),
    ]
    .iter()
    .collect()
}

#[test]
fn a_photo_is_shown_and_saved_as_its_camera_held_it() {
    for (orientation, turn, upright) in [
        (1, "", "RGBY"),
        (2, r#" flipH="1""#, "GRYB"),
        (3, r#" rot="10800000""#, "YBGR"),
        (4, r#" flipV="1""#, "BYRG"),
        (5, r#" rot="16200000" flipH="1""#, "RBGY"),
        (6, r#" rot="5400000""#, "BRYG"),
        (7, r#" rot="5400000" flipH="1""#, "YGBR"),
        (8, r#" rot="16200000""#, "GYRB"),
    ] {
        let book = add_photo(orientation, None, None);
        let sides = if orientation < 5 {
            (240, 120)
        } else {
            (120, 240)
        };
        let saved = book.save().unwrap();
        let parts = ooxml_opc::unzip_parts(&saved).unwrap();
        let part = |path: &str| &parts.iter().find(|(name, _)| name == path).unwrap().1;
        assert_eq!(
            part("xl/media/image1.jpeg").as_slice(),
            photo(orientation).as_ref()
        );
        let offset = if orientation < 5 {
            r#"x="0" y="0""#
        } else {
            r#"x="-571500" y="571500""#
        };
        let xfrm = format!(
            r#"<a:xfrm{turn}><a:off {offset}/><a:ext cx="2286000" cy="1143000"/></a:xfrm>"#
        );
        let drawing = std::str::from_utf8(part("xl/drawings/drawing1.xml")).unwrap();
        assert!(drawing.contains(&xfrm), "{orientation}: {drawing}");
        let checkpoint = book.recovery_checkpoint(1, None).unwrap();
        let (restored, _, _, _) = Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
        for shown in [&book, &restored, &Workbook::open(&saved).unwrap()] {
            assert_eq!(shown_sides(shown), sides, "{orientation}");
            assert_eq!(shown_turn(shown), shown_turn(&book), "{orientation}");
            #[cfg(feature = "raster")]
            assert_eq!(quarters(shown, sides), upright, "{orientation}");
        }
        #[cfg(not(feature = "raster"))]
        let _ = upright;
    }
}

#[test]
fn the_sides_given_for_a_photo_are_those_of_the_upright_one() {
    for (width, height, sides) in [
        (Some(60.0), None, (60, 120)),
        (None, Some(60.0), (30, 60)),
        (Some(60.0), Some(120.0), (60, 120)),
        (Some(60.0), Some(90.0), (60, 90)),
        (Some(60.0), Some(60.0), (60, 60)),
        (Some(240.0), Some(120.0), (120, 240)),
    ] {
        let mut book = add_photo(6, width, height);
        let turned = PictureTurn {
            rotation: 5_400_000,
            ..Default::default()
        };
        assert_eq!(shown_sides(&book), sides);
        assert_eq!(shown_turn(&book), turned);
        book.move_picture(
            SheetId(0),
            "photo",
            70.0,
            30.0,
            options(),
            ProtectedSheets::Refuse,
        )
        .unwrap();
        assert_eq!((shown_sides(&book), shown_turn(&book)), (sides, turned));
    }
}

#[test]
fn a_photo_added_by_an_operation_stands_in_a_box_of_its_shape() {
    for (given, expected) in [
        ((240, 120), (120, 240)),
        ((200, 190), (190, 200)),
        ((120, 240), (120, 240)),
        ((200, 200), (200, 200)),
    ] {
        let mut op = add(SheetId(0), "photo");
        if let Op::AddPicture {
            anchor: ChartAnchor::OneCell { extent, .. },
            content_type,
            data,
            ..
        } = &mut op
        {
            *extent = AnchorExtent {
                cx: given.0 * 9_525,
                cy: given.1 * 9_525,
            };
            *content_type = "image/jpeg".into();
            *data = photo(6);
        }
        let mut book = Workbook::open(&workbook_bytes()).unwrap();
        book.apply_ops(vec![op], options()).unwrap();
        let reopened = Workbook::open(&book.save().unwrap()).unwrap();
        for shown in [&book, &reopened] {
            assert_eq!(shown_sides(shown), expected, "{given:?}");
            assert_eq!(shown_turn(shown).rotation, 5_400_000, "{given:?}");
        }
    }
}

#[test]
fn a_photo_pulled_into_a_lying_box_stays_upright() {
    let sheet = SheetId(0);
    let mut book = add_photo(6, None, None);
    let from = book.images(sheet)[0].anchor;
    let ChartAnchor::OneCell { from: cell, .. } = from else {
        panic!("expected a one-cell anchor");
    };
    let wide = Op::SetPictureAnchor {
        sheet,
        picture: "photo".into(),
        part: book.images(sheet)[0].media().unwrap().into(),
        from,
        to: ChartAnchor::OneCell {
            from: cell,
            extent: AnchorExtent {
                cx: 240 * 9_525,
                cy: 120 * 9_525,
            },
        },
    };
    book.apply_ops(vec![wide], options()).unwrap();
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    for shown in [&book, &reopened] {
        assert_eq!(shown_sides(shown), (240, 120));
        assert_eq!(shown_turn(shown).rotation, 5_400_000);
        #[cfg(feature = "raster")]
        assert_eq!(quarters(shown, (240, 120)), "BRYG");
    }
    book.undo(options()).unwrap();
    assert_eq!(shown_sides(&book), (120, 240));
}

#[test]
fn an_inserted_photo_is_resized_before_and_after_it_is_saved() {
    let sheet = SheetId(0);
    let edges = ChartResize {
        left: 0.0,
        top: 0.0,
        right: -40.0,
        bottom: -20.0,
    };
    for orientation in 2..=8 {
        let mut book = add_photo(orientation, None, None);
        let (turn, (width, height)) = (shown_turn(&book), shown_sides(&book));
        for step in 1..=2 {
            let (id, .., editable) = book.pictures(sheet).unwrap().remove(0);
            assert!(editable, "{orientation}");
            book.resize_picture(sheet, &id, edges, options(), ProtectedSheets::Refuse)
                .unwrap();
            let sides = (width - 40 * step, height - 20 * step);
            book = Workbook::open(&book.save().unwrap()).unwrap();
            assert_eq!((shown_sides(&book), shown_turn(&book)), (sides, turn));
        }
    }
}

#[test]
fn an_anchor_with_swapped_corners_is_refused() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&picture_file()).unwrap();
    let held = book.images(sheet).remove(0);
    let cell = |at, off| AnchorCell {
        row: at,
        col: at,
        row_off: off,
        col_off: off,
    };
    let op = Op::SetPictureAnchor {
        sheet,
        picture: book.pictures(sheet).unwrap()[0].0.clone(),
        part: held.media().unwrap().to_owned(),
        from: held.anchor,
        to: ChartAnchor::TwoCell {
            from: cell(2, 0),
            to: cell(0, 2_000_000),
            edit_as: AnchorEditAs::OneCell,
        },
    };
    let result = book.apply_ops(vec![op], options());
    assert!(matches!(result, Err(Error::InvalidOperation(message)) if message == BOUNDS));
    assert!(book.model().sheets[0].pictures.is_empty());
}

#[test]
fn descriptions_survive_a_save_unless_no_file_can_hold_them() {
    let sheet = SheetId(0);
    let described = |text: String| {
        let mut op = add(sheet, "logo");
        let Op::AddPicture { alt_text, .. } = &mut op else {
            unreachable!()
        };
        *alt_text = Some(text);
        op
    };
    let texts = [
        "a \"b\" <c> & 'd'\nnext\tline \u{1f600}".into(),
        "\"".repeat(32_767),
    ];
    for text in texts {
        let mut book = Workbook::open(&workbook_bytes()).unwrap();
        book.apply_ops(vec![described(text.clone())], options())
            .unwrap();
        let reopened = Workbook::open(&book.save().unwrap()).unwrap();
        assert_eq!(reopened.pictures(sheet).unwrap()[0].1, Some(text));
    }
    for text in ["\u{1}".into(), "a".repeat(32_768)] {
        let mut book = Workbook::open(&workbook_bytes()).unwrap();
        let result = book.apply_ops(vec![described(text)], options());
        assert!(
            matches!(result, Err(Error::InvalidOperation(message)) if message.contains("picture description"))
        );
    }
}

#[test]
fn image_limits_include_their_last_allowed_value() {
    let png = |width: u32, height: u32| {
        let mut bytes = Vec::new();
        let mut encoder = png::Encoder::new(&mut bytes, width, height);
        encoder.set_color(png::ColorType::Grayscale);
        encoder.set_depth(png::BitDepth::One);
        let mut writer = encoder.write_header().unwrap();
        let rows = vec![0; width.div_ceil(8) as usize * height as usize];
        writer.write_image_data(&rows).unwrap();
        writer.finish().unwrap();
        bytes
    };
    let largest = png(4096, 4096);
    assert_eq!(image_size("image/png", &largest).unwrap(), (4096, 4096));
    assert!(image_size("image/png", &png(4096, 4097)).is_err());
    let mut heavy = image().to_vec();
    heavy.resize(8 * 1024 * 1024, 0);
    assert!(image_size("image/png", &heavy).is_ok());
    heavy.push(0);
    assert!(image_size("image/png", &heavy).is_err());
}

#[test]
fn a_saved_picture_keeps_its_new_size() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&picture_file()).unwrap();
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    let edges = ChartResize {
        left: 0.0,
        top: 0.0,
        right: 70.0,
        bottom: 40.0,
    };
    let before = size(&book);
    book.resize_picture(sheet, &id, edges, options(), ProtectedSheets::Refuse)
        .unwrap();
    let after = size(&book);
    assert!((after.0 - before.0 - 70.0).abs() < 0.01);
    assert!((after.1 - before.1 - 40.0).abs() < 0.01);
    let saved = size(&Workbook::open(&book.save().unwrap()).unwrap());
    assert!((saved.0 - after.0).abs() < 0.01 && (saved.1 - after.1).abs() < 0.01);
}

#[test]
fn a_drawing_shared_by_two_sheets_is_not_edited() {
    let relationship = r#"<Relationship Id="art" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="/xl/drawings/drawing1.xml"/>"#;
    let path = "xl/worksheets/_rels/sheet2.xml.rels";
    let mut parts = ooxml_opc::unzip_parts(&picture_file()).unwrap();
    assert!(parts.iter().all(|(name, _)| name != path));
    parts.push((
        path.into(),
        format!(r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{relationship}</Relationships>"#).into_bytes(),
    ));
    let bytes = edit_part(
        &ooxml_opc::rezip_parts(&parts).unwrap(),
        "xl/worksheets/sheet2.xml",
        |xml| {
            xml.replace("</worksheet>", r#"<drawing xmlns:rel="http://schemas.openxmlformats.org/officeDocument/2006/relationships" rel:id="art"/></worksheet>"#)
        },
    );
    let mut book = Workbook::open(&bytes).unwrap();
    for sheet in [SheetId(0), SheetId(1)] {
        let error = book
            .apply_ops(vec![add(sheet, "logo")], options())
            .unwrap_err();
        assert!(
            error.to_string().contains("Two sheets share this drawing."),
            "{error}"
        );
    }
}

#[test]
fn groups_and_fallbacks_beside_a_new_picture_keep_their_markup() {
    let group = r#"<xdr:oneCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>7</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>8</xdr:rowOff></xdr:from><xdr:ext cx="9525" cy="9525"/><xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="40" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/></xdr:grpSp><xdr:clientData/></xdr:oneCellAnchor>"#;
    let shape = |id| {
        format!(
            r#"<xdr:oneCellAnchor><xdr:from><xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>2</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:ext cx="9525" cy="9525"/><xdr:sp><xdr:nvSpPr><xdr:cNvPr id="{id}" name="Shape"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr/></xdr:sp><xdr:clientData/></xdr:oneCellAnchor>"#
        )
    };
    let alternate = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{}</mc:Choice><mc:Fallback>{}</mc:Fallback></mc:AlternateContent>"#,
        shape(41),
        shape(41)
    );
    let drawing = "xl/drawings/drawing1.xml";
    let bytes = edit_part(&picture_file(), drawing, |xml| {
        xml.replace("</xdr:wsDr>", &format!("{group}{alternate}</xdr:wsDr>"))
    });
    let sheet = SheetId(0);
    let mut book = Workbook::open(&bytes).unwrap();
    let id = book.pictures(sheet).unwrap()[0].0.clone();
    book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
    book.move_picture(sheet, &id, 9.0, 9.0, options(), ProtectedSheets::Refuse)
        .unwrap();
    let saved = book.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let (_, xml) = parts.iter().find(|(name, _)| name == drawing).unwrap();
    let xml = std::str::from_utf8(xml).unwrap();
    assert!(xml.contains(group) && xml.contains(&alternate));
    assert_eq!(Workbook::open(&saved).unwrap().images(sheet).len(), 2);
}

#[test]
fn a_drawing_root_may_use_any_prefix() {
    let sheet = SheetId(0);
    let file = picture_file();
    for prefix in ["a", "r", "xdr"] {
        let bytes = edit_part(&file, "xl/drawings/drawing1.xml", |_| {
            format!(
                r#"<{prefix}:wsDr xmlns:{prefix}="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"></{prefix}:wsDr>"#
            )
        });
        let mut book = Workbook::open(&bytes).unwrap();
        book.apply_ops(vec![add(sheet, "logo")], options()).unwrap();
        assert_picture_round_trip(&book, sheet, 1);
    }
}

#[test]
fn snapshots_refuse_edited_pictures() {
    let encode = |book: &Workbook| {
        let budget = crate::SnapshotBudget::new(4096, 1 << 20)?;
        let mut encoder = crate::WorkbookSnapshotEncoder::new(book, Some(options()), budget)?;
        while encoder.next(book)?.is_some() {}
        Ok::<_, crate::SnapshotError>(())
    };
    let mut book = Workbook::open(&picture_file()).unwrap();
    encode(&book).unwrap();
    book.apply_ops(vec![add(SheetId(0), "logo")], options())
        .unwrap();
    let error = encode(&book).unwrap_err().to_string();
    assert!(error.contains("Use a recovery checkpoint"), "{error}");
}

#[test]
fn a_file_picture_is_not_edited_in_a_batch_that_already_moved_its_rows() {
    let sheet = SheetId(0);
    let mut book = Workbook::open(&picture_file()).unwrap();
    let before = book.images(sheet);
    let delete = Op::DeleteRows {
        sheet,
        at: 5,
        count: 1,
    };
    let mut after = Workbook::open(&picture_file()).unwrap();
    after.apply_ops(vec![delete.clone()], options()).unwrap();
    let held = after.images(sheet).remove(0);
    let edit = Op::RemovePicture {
        sheet,
        picture: after.pictures(sheet).unwrap()[0].0.clone(),
        part: held.media().unwrap().to_owned(),
        from: held.anchor,
    };
    let result = book.apply_ops(vec![delete.clone(), edit.clone()], options());
    assert!(
        matches!(result, Err(Error::InvalidOperation(message)) if message.contains("separate step"))
    );
    assert_eq!(book.images(sheet), before);
    book.apply_ops(vec![delete], options()).unwrap();
    book.apply_ops(vec![edit], options()).unwrap();
    assert!(book.images(sheet).is_empty());
    book.undo(options()).unwrap();
    book.undo(options()).unwrap();
    assert_eq!(book.images(sheet), before);
    assert!(book.model().sheets[0].pictures.is_empty());
}

#[test]
fn a_deletion_cannot_flatten_an_edited_file_picture() {
    let sheet = SheetId(0);
    let bytes = edit_part(&picture_file(), "xl/drawings/drawing1.xml", |xml| {
        xml.replace(r#"editAs="oneCell""#, r#"editAs="twoCell""#)
    });
    let mut book = Workbook::open(&bytes).unwrap();
    let held = book.images(sheet).remove(0);
    let cell = |row, row_off, col, col_off| AnchorCell {
        row,
        row_off,
        col,
        col_off,
    };
    let to = ChartAnchor::TwoCell {
        from: cell(3, 9_000, 2, 9_000),
        to: cell(6, 90, 5, 90),
        edit_as: AnchorEditAs::TwoCell,
    };
    let edit = Op::SetPictureAnchor {
        sheet,
        picture: book.pictures(sheet).unwrap()[0].0.clone(),
        part: held.media().unwrap().to_owned(),
        from: held.anchor,
        to,
    };
    book.apply_ops(vec![edit], options()).unwrap();
    let rows = |count| Op::DeleteRows {
        sheet,
        at: 3,
        count,
    };
    let cols = |count| Op::DeleteCols {
        sheet,
        at: 2,
        count,
    };
    for op in [rows(3), cols(3)] {
        assert!(book.apply_ops(vec![op], options()).is_err());
        assert_eq!(book.images(sheet)[0].anchor, to);
    }
    for op in [rows(2), cols(2)] {
        book.apply_ops(vec![op], options()).unwrap();
        let (w, h) = size(&book);
        assert!(w > 1.0 && h > 1.0);
        book.undo(options()).unwrap();
        assert_eq!(book.images(sheet)[0].anchor, to);
    }
}

#[test]
fn a_new_table_and_a_new_picture_share_a_sheet_a_file_and_a_checkpoint() {
    let sheet = SheetId(0);
    let table = || Op::AddTable {
        sheet,
        range: CellRange::parse_a1("B2:C4").unwrap(),
        name: "Sales".into(),
        header_row: true,
        totals_row: false,
        style: None,
    };
    for mut book in [new_workbook(), Workbook::open(&workbook_bytes()).unwrap()] {
        for batches in [[table(), add(sheet, "logo")], [add(sheet, "logo"), table()]] {
            for op in batches {
                book.apply_ops(vec![op], options()).unwrap();
            }
            let checkpoint = book
                .recovery_checkpoint_with_history(2, None, true)
                .unwrap();
            let (mut restored, _, _, _) =
                Workbook::restore_recovery_checkpoint(&checkpoint).unwrap();
            assert_eq!(restored.model().tables, book.model().tables);
            assert_eq!(
                restored.pictures(sheet).unwrap(),
                book.pictures(sheet).unwrap()
            );
            let saved = restored.save().unwrap();
            let parts = ooxml_opc::unzip_parts(&saved).unwrap();
            let xml = parts
                .iter()
                .find(|(path, _)| path == "xl/worksheets/sheet1.xml");
            let xml = std::str::from_utf8(&xml.unwrap().1).unwrap();
            assert!(xml.find("<drawing ").unwrap() < xml.find("<tableParts").unwrap());
            let reopened = Workbook::open(&saved).unwrap();
            assert_eq!(reopened.model().tables.len(), 1);
            assert_eq!(reopened.model().tables[0].name, "Sales");
            assert_eq!(reopened.images(sheet).len(), 1);
            for step in [&mut restored, &mut book] {
                assert!(step.undo(options()).unwrap().applied);
                assert!(step.undo(options()).unwrap().applied);
                let reopened = Workbook::open(&step.save().unwrap()).unwrap();
                assert!(reopened.model().tables.is_empty());
                assert!(reopened.images(sheet).is_empty());
            }
        }
    }
}

#[test]
fn a_very_large_sheet_can_be_saved_with_its_first_picture() {
    let (data, notes) = (SheetId(0), SheetId(1));
    let path = "xl/worksheets/sheet1.xml";
    let text = "words".repeat(6_000);
    let rows: String = (2..=2_400)
        .map(|row| {
            format!(
                r#"<row r="{row}"><c r="A{row}" t="inlineStr"><is><t>{text}</t></is></c></row>"#
            )
        })
        .collect();
    let bytes = edit_part(&workbook_bytes(), path, |xml| {
        let start = xml.find("<sheetData").unwrap();
        let end = xml[start..].find('>').unwrap() + start + 1;
        let rest = xml[end..].trim_start_matches("</sheetData>");
        let view = r#"<sheetView tabSelected="1" workbookViewId="0"/>"#;
        format!(
            "{}<sheetViews>{view}</sheetViews><sheetData>{rows}</sheetData>{rest}",
            &xml[..start]
        )
    });
    let mut book = Workbook::open(&bytes).unwrap();
    let edit = Op::SetCell {
        sheet: data,
        at: CellRef::new(0, 0),
        cell: CellState {
            value: CellValue::Number { value: 7.0 },
            ..CellState::default()
        },
    };
    book.apply_ops(vec![edit], options()).unwrap();
    book.apply_ops(vec![add(data, "logo")], options()).unwrap();
    book.set_active_sheet(notes).unwrap();
    let saved = book.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let sheet = parts.iter().find(|(name, _)| name == path).unwrap();
    assert!(sheet.1.len() > 64 * 1024 * 1024);
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.active_sheet(), notes);
    assert_eq!(reopened.images(data).len(), 1);
    assert_eq!(reopened.model().sheets[0].iter_cells().count(), 2_400);
}

#[test]
fn a_new_picture_takes_no_name_the_file_already_mentions() {
    let (data, notes) = (SheetId(0), SheetId(1));
    let drawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
    let rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let bytes = edit_part(&workbook_bytes(), "[Content_Types].xml", |xml| {
        let left_over = format!(
            r#"<Override PartName="/xl/drawings/drawing1.xml" ContentType="{drawing}"/></Types>"#
        );
        xml.replace("</Types>", &left_over)
    });
    let bytes = edit_part(&bytes, "xl/worksheets/sheet2.xml", |xml| {
        let missing = format!(r#"<drawing xmlns:r="{rels}" r:id="rId1"/></worksheet>"#);
        xml.replace("</worksheet>", &missing)
    });
    let mut parts = ooxml_opc::unzip_parts(&bytes).unwrap();
    parts.push((
        "xl/worksheets/_rels/sheet2.xml.rels".into(),
        format!(
            r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rels}/drawing" Target="../drawings/drawing2.xml"/></Relationships>"#
        )
        .into_bytes(),
    ));
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    book.apply_ops(vec![add(data, "logo")], options()).unwrap();
    let saved = book.save().unwrap();
    let parts = ooxml_opc::unzip_parts(&saved).unwrap();
    let types = parts.iter().find(|(path, _)| path == "[Content_Types].xml");
    let types = std::str::from_utf8(&types.unwrap().1).unwrap();
    for number in [1, 3] {
        let name = format!(r#"PartName="/xl/drawings/drawing{number}.xml""#);
        assert_eq!(types.matches(&name).count(), 1);
    }
    let reopened = Workbook::open(&saved).unwrap();
    assert_eq!(reopened.images(data).len(), 1);
    assert!(reopened.images(notes).is_empty());
}

fn view() -> Viewport {
    Viewport {
        x: 0.0,
        y: 0.0,
        width: 1_000.0,
        height: 1_000.0,
    }
}

/// Excel wraps some anchors in alternate content. Such a picture is drawn, but it has the number of
/// the direct one after it, so no ID names it and an edit of that one leaves it alone.
#[test]
fn a_picture_in_alternate_content_is_not_taken_for_the_next_one() {
    let mut parts = ooxml_opc::unzip_parts(&picture_file()).unwrap();
    let drawing = parts
        .iter_mut()
        .find(|(path, _)| path.starts_with("xl/drawings/drawing"))
        .unwrap();
    let text = String::from_utf8(drawing.1.clone()).unwrap();
    let start = text.find("<xdr:twoCellAnchor").unwrap();
    let end = text.find("</xdr:twoCellAnchor>").unwrap() + "</xdr:twoCellAnchor>".len();
    let wrapped = format!(
        r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">{}</mc:Choice></mc:AlternateContent>"#,
        &text[start..end]
    );
    drawing.1 = format!("{}{wrapped}{}", &text[..start], &text[start..]).into_bytes();
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let sheet = SheetId(0);

    let pictures = book.pictures(sheet).unwrap();
    assert_eq!(pictures.len(), 1);
    let before = book.sheet_pictures(sheet);
    assert_eq!(before.len(), 2);
    assert_eq!(before[0].handle, None);
    let id = pictures[0].0.clone();
    book.move_picture(sheet, &id, 64.0, 0.0, options(), ProtectedSheets::Refuse)
        .unwrap();
    let moved = book.sheet_pictures(sheet);
    assert_eq!(moved[0], before[0]);
    assert_ne!(moved[1].anchor, before[1].anchor);
    book.remove_picture(sheet, &id, options(), ProtectedSheets::Refuse)
        .unwrap();
    assert_eq!(book.sheet_pictures(sheet), before[..1].to_vec().into());
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    assert_eq!(reopened.sheet_pictures(sheet).len(), 1);
    assert!(reopened.pictures(sheet).unwrap().is_empty());
}

#[test]
fn a_frame_names_the_pictures_an_edit_can_reach() {
    let sheet = SheetId(0);
    let mut book = new_workbook();
    assert!(book.display_list(&view()).unwrap().pictures.is_empty());
    book.apply_ops(vec![add(sheet, "one"), add(sheet, "two")], options())
        .unwrap();
    let regions = book.display_list(&view()).unwrap().pictures;
    let listed: Vec<_> = regions
        .iter()
        .map(|r| (r.id.as_str(), r.label.as_str(), r.movable, r.resizable))
        .collect();
    assert_eq!(
        listed,
        [("one", "one", true, true), ("two", "two", true, true)]
    );
    assert!(regions[0].order < regions[1].order);

    let bytes = book.save().unwrap();
    let shared = Workbook::open_collaborative(&bytes, 7).unwrap();
    let regions = shared.display_list(&view()).unwrap().pictures;
    assert_eq!(regions.len(), 2);
    assert!(regions.iter().all(|r| !r.movable && !r.resizable));
}

/// "Don't move or size with cells" speaks of the cells: the picture is moved by hand all the same,
/// as a chart with that setting is, and keeps it.
#[test]
fn a_picture_that_leaves_cells_alone_is_moved_and_resized_by_hand() {
    let mut parts = ooxml_opc::unzip_parts(&picture_file()).unwrap();
    for (path, bytes) in &mut parts {
        if path.starts_with("xl/drawings/drawing") {
            let text = String::from_utf8(std::mem::take(bytes)).unwrap();
            assert!(text.contains(r#"editAs="oneCell""#));
            *bytes = text
                .replace(r#"editAs="oneCell""#, r#"editAs="absolute""#)
                .into_bytes();
        }
    }
    let sheet = SheetId(0);
    let mut book = Workbook::open(&ooxml_opc::rezip_parts(&parts).unwrap()).unwrap();
    let region = book.display_list(&view()).unwrap().pictures.remove(0);
    assert!(region.movable && region.resizable);
    book.move_picture(
        sheet,
        &region.id,
        64.0,
        20.0,
        options(),
        ProtectedSheets::Refuse,
    )
    .unwrap();
    let edges = ChartResize {
        right: 32.0,
        ..ChartResize::default()
    };
    book.resize_picture(sheet, &region.id, edges, options(), ProtectedSheets::Refuse)
        .unwrap();
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    let saved = reopened.display_list(&view()).unwrap().pictures.remove(0);
    let near = |a: f32, b: f32| (a - b).abs() < 0.01;
    assert!(near(saved.rect.x, region.rect.x + 64.0));
    assert!(near(saved.rect.w, region.rect.w + 32.0));
    let anchor = reopened.images(sheet)[0].anchor;
    assert_eq!(anchor.edit_as(), xlsx_model::AnchorEditAs::Absolute);
    let above = Op::InsertRows {
        sheet,
        at: 0,
        count: 2,
    };
    book.apply_ops(vec![above], options()).unwrap();
    let reopened = Workbook::open(&book.save().unwrap()).unwrap();
    for book in [&book, &reopened] {
        let after = book.display_list(&view()).unwrap().pictures.remove(0);
        assert_eq!(after.rect, saved.rect);
    }
}
