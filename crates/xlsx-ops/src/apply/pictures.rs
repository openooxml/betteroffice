use sha2::{Digest, Sha256};
use xlsx_model::ChartAnchor;
use xlsx_model::workbook::{AddedPicture, ChangedPicture, PictureEdits};

use super::{InvertedOp, Op, OpError, SheetId, Workbook, sheet_mut};
use crate::remap::remap_anchor;

fn stale() -> OpError {
    OpError::InvalidStyle("The picture is missing or has changed.".into())
}

fn restore_added(
    wb: &Workbook,
    sheet: SheetId,
    index: usize,
    added: AddedPicture,
) -> Result<Op, OpError> {
    let data = wb
        .picture_media
        .get(&added.media)
        .ok_or_else(stale)?
        .clone();

    Ok(Op::AddPicture {
        sheet,
        picture: added.id,
        anchor: added.anchor,
        content_type: if added.media.ends_with(".png") {
            "image/png".into()
        } else {
            "image/jpeg".into()
        },
        data,
        alt_text: added.alt_text,
        index: Some(index),
    })
}

fn discard_unused(wb: &mut Workbook) {
    wb.picture_media.retain(|media, _| {
        wb.sheets
            .iter()
            .any(|sheet| sheet.pictures.added.iter().any(|p| &p.media == media))
    });
}

pub(super) fn apply(wb: &mut Workbook, op: &Op, history: bool) -> Result<InvertedOp, OpError> {
    match op {
        Op::AddPicture {
            sheet,
            picture,
            anchor,
            content_type,
            data,
            alt_text,
            index,
        } => {
            let extension = match content_type.as_str() {
                "image/png" => "png",
                "image/jpeg" => "jpeg",
                _ => return Err(stale()),
            };
            if picture.is_empty()
                || picture.contains('#')
                || wb
                    .sheets
                    .iter()
                    .any(|sheet| sheet.pictures.added.iter().any(|p| p.id == *picture))
            {
                return Err(stale());
            }
            let added = &mut sheet_mut(wb, *sheet)?.pictures.added;
            let index = index.unwrap_or(added.len());
            if index > added.len() {
                return Err(stale());
            }
            let part = format!("xl/media/{:x}.{extension}", Sha256::digest(data.as_ref()));
            added.insert(
                index,
                AddedPicture {
                    id: picture.clone(),
                    media: part.clone(),
                    anchor: *anchor,
                    alt_text: alt_text.clone(),
                },
            );
            wb.picture_media
                .entry(part.clone())
                .or_insert_with(|| data.clone());
            Ok(InvertedOp(vec![Op::RemovePicture {
                sheet: *sheet,
                picture: picture.clone(),
                part,
                from: *anchor,
            }]))
        }
        Op::SetPictureAnchor {
            sheet,
            picture,
            part,
            from,
            ..
        }
        | Op::RemovePicture {
            sheet,
            picture,
            part,
            from,
        } => {
            let remove = matches!(op, Op::RemovePicture { .. });
            let to = match op {
                Op::SetPictureAnchor { to, .. } => *to,
                _ => *from,
            };
            let edits = &mut *sheet_mut(wb, *sheet)?.pictures;
            let mut was_removed = false;
            if picture.contains('#') {
                let changed =
                    edits
                        .changed
                        .entry(picture.clone())
                        .or_insert_with(|| ChangedPicture {
                            anchor: *from,
                            media: part.clone(),
                            removed: false,
                        });
                if changed.media != *part
                    || changed.anchor != *from
                    || (changed.removed && (!history || remove))
                {
                    return Err(stale());
                }
                was_removed = changed.removed;
                changed.anchor = to;
                changed.removed = remove;
            } else {
                let index = edits
                    .added
                    .iter()
                    .position(|p| p.id == *picture && p.media == *part && p.anchor == *from)
                    .ok_or_else(stale)?;
                if remove {
                    let added = edits.added.remove(index);
                    let restore = restore_added(wb, *sheet, index, added)?;
                    discard_unused(wb);
                    return Ok(InvertedOp(vec![restore]));
                }
                edits.added[index].anchor = to;
            }
            let mut inverse = Vec::new();
            if !was_removed || to != *from {
                inverse.push(Op::SetPictureAnchor {
                    sheet: *sheet,
                    picture: picture.clone(),
                    part: part.clone(),
                    from: to,
                    to: *from,
                });
            }
            if was_removed {
                inverse.push(Op::RemovePicture {
                    sheet: *sheet,
                    picture: picture.clone(),
                    part: part.clone(),
                    from: *from,
                });
            }
            Ok(InvertedOp(inverse))
        }
        _ => unreachable!(),
    }
}

pub(super) fn restore_sheet(
    wb: &mut Workbook,
    sheet: SheetId,
    edits: PictureEdits,
    inverse: &mut Vec<Op>,
) -> Result<(), OpError> {
    for (id, change) in edits.changed {
        inverse.push(if change.removed {
            Op::RemovePicture {
                sheet,
                picture: id,
                part: change.media,
                from: change.anchor,
            }
        } else {
            Op::SetPictureAnchor {
                sheet,
                picture: id,
                part: change.media,
                from: change.anchor,
                to: change.anchor,
            }
        });
    }
    if !edits.added.is_empty() {
        for (index, added) in edits.added.into_iter().enumerate() {
            inverse.push(restore_added(wb, sheet, index, added)?);
        }
        discard_unused(wb);
    }
    Ok(())
}

fn shifted(
    anchor: ChartAnchor,
    op: &Op,
    added: bool,
    history: bool,
) -> Result<ChartAnchor, OpError> {
    let mut moved = match remap_anchor(anchor, op) {
        Ok(Some(next)) => next,
        Ok(None) => anchor,
        Err(()) if history => anchor,
        Err(()) => return Err(stale()),
    };
    if added && let ChartAnchor::OneCell { from, .. } = &mut moved {
        match *op {
            Op::DeleteRows { at, count, .. }
                if anchor
                    .from_cell()
                    .is_some_and(|cell| (at..at.saturating_add(count)).contains(&cell.row)) =>
            {
                from.row_off = 0
            }
            Op::DeleteCols { at, count, .. }
                if anchor
                    .from_cell()
                    .is_some_and(|cell| (at..at.saturating_add(count)).contains(&cell.col)) =>
            {
                from.col_off = 0
            }
            _ => {}
        }
    }
    Ok(moved)
}

pub(super) fn remap(
    wb: &mut Workbook,
    sheet: SheetId,
    op: &Op,
    history: bool,
    mut inverse: InvertedOp,
) -> Result<InvertedOp, OpError> {
    let edits = &mut sheet_mut(wb, sheet)?.pictures;
    if edits.is_empty() {
        return Ok(inverse);
    }
    let edits = &mut **edits;
    let mirror = match *op {
        Op::DeleteRows { at, count, .. } => Op::InsertRows { sheet, at, count },
        Op::DeleteCols { at, count, .. } => Op::InsertCols { sheet, at, count },
        Op::InsertRows { at, count, .. } => Op::DeleteRows { sheet, at, count },
        Op::InsertCols { at, count, .. } => Op::DeleteCols { sheet, at, count },
        Op::MoveRows { .. } | Op::MoveCols { .. } if inverse.0.is_empty() => return Ok(inverse),
        Op::MoveRows { .. } | Op::MoveCols { .. } => super::mirror_move(op),
        _ => unreachable!(),
    };
    for added in &mut edits.added {
        let before = added.anchor;
        added.anchor = shifted(before, op, true, history)?;
        let back = shifted(added.anchor, &mirror, true, true)?;
        if back != before {
            inverse.0.push(Op::SetPictureAnchor {
                sheet,
                picture: added.id.clone(),
                part: added.media.clone(),
                from: back,
                to: before,
            });
        }
    }
    for (id, change) in &mut edits.changed {
        let before = change.anchor;
        change.anchor = shifted(before, op, false, history || change.removed)?;
        let back = shifted(change.anchor, &mirror, false, true)?;
        if !change.removed || back != before {
            inverse.0.push(Op::SetPictureAnchor {
                sheet,
                picture: id.clone(),
                part: change.media.clone(),
                from: back,
                to: before,
            });
        }
        if change.removed && back != before {
            inverse.0.push(Op::RemovePicture {
                sheet,
                picture: id.clone(),
                part: change.media.clone(),
                from: before,
            });
        }
    }
    Ok(inverse)
}
