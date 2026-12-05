use super::tests::{anchors_by_scan, page, paragraph_fragment, row_ref, table_rows, text_ref};
use super::*;

fn page_by_scan<'a>(
    pages: &'a [Page],
    anchors: &OrderedMap<u32, Vec<i64>>,
    map_id: i64,
) -> Option<&'a Page> {
    let (number, _) = anchors.iter().find(|(_, ids)| ids.contains(&map_id))?;
    pages.iter().find(|page| page.number == *number)
}

#[test]
fn anchor_pages_match_plain_scan() {
    let pages = [page(5, 0, vec![]), page(5, 1, vec![]), page(6, 2, vec![])];
    let anchors = [(99, vec![1]), (5, vec![1, 2]), (6, vec![2, 3])]
        .into_iter()
        .collect();
    for (pages, anchors) in [
        (&pages[..], &anchors),
        (&[][..], &anchors),
        (&pages[..], &OrderedMap::new()),
    ] {
        let indexed = AnchorPages::new(pages, anchors);
        for id in 1..=4 {
            assert_eq!(
                indexed.page(id).map(std::ptr::from_ref),
                page_by_scan(pages, anchors, id).map(std::ptr::from_ref),
                "note {id}"
            );
        }
    }
}

#[test]
fn empty_pages_skip_table_groups() {
    let refs: Vec<_> = (0..256)
        .map(|id| row_ref(id, 0.0, &id.to_string(), 0))
        .collect();
    ANCHOR_VISITS.with(|visits| visits.set(0));
    assert!(map_note_anchors_to_pages(&[], &refs).is_empty());
    assert_eq!(ANCHOR_VISITS.with(std::cell::Cell::get), 0);
}

#[test]
fn table_group_work_stays_linear() {
    const NOTE_TABLES: u32 = 80;
    const FREE_TABLES: u32 = 200;
    let fragments = (0..NOTE_TABLES + FREE_TABLES)
        .map(|id| table_rows(&id.to_string(), (0.0, 1.0), (0, 1)))
        .collect();
    let pages = [page(1, 0, fragments)];
    let mut refs: Vec<_> = (0..NOTE_TABLES)
        .map(|id| row_ref(i64::from(id), 0.0, &id.to_string(), 0))
        .collect();
    refs.push(text_ref(-1, NoteKind::Footnote, 2.0));

    ANCHOR_VISITS.with(|visits| visits.set(0));
    let anchors = map_note_anchors_to_pages(&pages, &refs);
    let expected: Vec<_> = (0..i64::from(NOTE_TABLES)).collect();
    assert_eq!(anchors.get(&1), Some(&expected));
    let visits = ANCHOR_VISITS.with(std::cell::Cell::get);
    assert!((1..=u64::from(3 * NOTE_TABLES + 2 * FREE_TABLES)).contains(&visits));
}

#[test]
fn table_keys_match_block_id_equality() {
    for (fragment_id, reference_id) in [
        (BlockId::Num(-0.0), BlockId::Num(0.0)),
        (BlockId::Num(f64::NAN), BlockId::Num(f64::NAN)),
        (
            BlockId::Num(f64::NEG_INFINITY),
            BlockId::Num(f64::NEG_INFINITY),
        ),
        (BlockId::Num(-1.0), BlockId::Num(1.0)),
        (BlockId::Str("0".into()), BlockId::Num(0.0)),
    ] {
        let mut fragment = table_rows("", (0.0, 1.0), (0, 1));
        let Fragment::Table(table) = &mut fragment else {
            unreachable!();
        };
        table.block_id = fragment_id;
        let mut reference = row_ref(1, f64::INFINITY, "", 0);
        reference.table_block_id = Some(reference_id);
        let matched = fragment_matches_ref(&fragment, &reference);
        let anchors = map_note_anchors_to_pages(&[page(1, 0, vec![fragment])], &[reference]);
        assert_eq!(
            anchors.get(&1).map(Vec::as_slice),
            matched.then_some(&[1][..])
        );
    }
}

#[test]
fn footnotes_alone_skip_endnote_anchor_work() {
    let pages = [page(1, 0, vec![paragraph_fragment(0.0, 2.0)])];
    let refs = [text_ref(1, NoteKind::Footnote, 1.0)];
    ANCHOR_CHECKS.with(|checks| checks.set(0));
    let flow = crate::endnote_flow::flow_endnotes(
        &mut Vec::new(),
        &pages,
        &refs,
        &[],
        &NoteSeparatorHeights::default(),
        &DocumentRegions::default(),
    );
    assert!(flow.is_empty());
    assert_eq!(ANCHOR_CHECKS.with(std::cell::Cell::get), 0);
}

#[test]
fn anchor_page_index_stops_after_needed_pages() {
    let pages: Vec<_> = (1..=256).map(|number| page(number, 0, vec![])).collect();
    let anchors = [(1, vec![1, 2]), (255, vec![1]), (256, vec![])]
        .into_iter()
        .collect();
    ANCHOR_VISITS.with(|visits| visits.set(0));
    let indexed = AnchorPages::new(&pages, &anchors);
    assert_eq!(indexed.page(1).map(|page| page.number), Some(1));
    assert_eq!(indexed.page(2).map(|page| page.number), Some(1));
    assert_eq!(ANCHOR_VISITS.with(std::cell::Cell::get), 1);
}

#[test]
fn impossible_positions_do_not_extend_anchor_sweep() {
    let mut fragments = vec![paragraph_fragment(0.0, f64::INFINITY)];
    fragments.extend((0..256).map(|_| paragraph_fragment(1.0, 2.0)));
    let pages = [
        page(1, 0, fragments),
        page(2, 0, vec![paragraph_fragment(2.0, 3.0)]),
    ];
    let refs = [-0.0, -1.0, f64::NEG_INFINITY, f64::INFINITY, f64::NAN]
        .into_iter()
        .enumerate()
        .map(|(index, position)| text_ref(index as i64 + 1, NoteKind::Footnote, position))
        .collect::<Vec<_>>();

    ANCHOR_VISITS.with(|visits| visits.set(0));
    assert_eq!(
        map_note_anchors_to_pages(&pages, &refs),
        [(1, vec![1])].into_iter().collect()
    );
    assert_eq!(ANCHOR_VISITS.with(std::cell::Cell::get), 1);
}

#[test]
fn shuffled_positions_match_plain_scan() {
    let pages = [
        page(1, 0, vec![paragraph_fragment(-0.0, 255.0)]),
        page(2, 0, vec![paragraph_fragment(0.0, 256.0)]),
    ];
    let refs: Vec<_> = (0..256)
        .map(|id| {
            text_ref(
                i64::from(id),
                NoteKind::Footnote,
                f64::from((id * 97) % 256),
            )
        })
        .collect();
    assert_eq!(
        map_note_anchors_to_pages(&pages, &refs),
        anchors_by_scan(&pages, &refs)
    );
}
