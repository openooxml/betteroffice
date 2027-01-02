use betteroffice_xlsx::{
    CalculationOptions, CellRange, CellRef, NumberFormatMutation, SheetId, Workbook,
};
use std::sync::mpsc;
use std::sync::{Arc, Mutex};
use std::thread;
use std::time::Duration;
use yrs::updates::decoder::Decode;
use yrs::updates::encoder::Encode;
use yrs::{Doc, Map, ReadTxn, Transact, Update};

const SAMPLE: &[u8] = include_bytes!("../../../packages/xlsx/test-fixtures/sample.xlsx");
const SAMPLE_V5: &[u8] = include_bytes!("fixtures/workbook-schema-v5-sample.update.bin");

fn open(client_id: u64) -> Workbook {
    Workbook::open_collaborative(SAMPLE, client_id).unwrap()
}

fn cell(address: &str) -> CellRef {
    CellRef::parse_a1(address).unwrap()
}

fn input(workbook: &Workbook, address: &str) -> String {
    workbook.cell(SheetId(0), cell(address)).unwrap().input
}

fn captured(source: &mut Workbook, change: impl FnOnce(&mut Workbook)) -> Vec<Vec<u8>> {
    let updates = Arc::new(Mutex::new(Vec::new()));
    let observed = Arc::clone(&updates);
    let _subscription = source
        .observe_update_v1(move |event| observed.lock().unwrap().push(event.update))
        .unwrap();
    change(source);
    updates.lock().unwrap().clone()
}

fn edit(source: &mut Workbook, edits: &[(&str, &str)]) -> Vec<Vec<u8>> {
    let updates = captured(source, |source| {
        for (address, input) in edits {
            source
                .edit_cell(
                    SheetId(0),
                    cell(address),
                    input,
                    CalculationOptions::default(),
                )
                .unwrap();
        }
    });
    assert_eq!(updates.len(), edits.len());
    updates
}

fn format(source: &mut Workbook, range: &str, format: NumberFormatMutation) -> Vec<u8> {
    let (start, end) = range.split_once(':').unwrap();
    let range = CellRange::new(cell(start), cell(end));
    let updates = captured(source, |source| {
        source
            .set_range_number_format(SheetId(0), range, format, CalculationOptions::default())
            .unwrap();
    });
    assert_eq!(updates.len(), 1);
    updates.into_iter().next().unwrap()
}

fn deliver(target: Workbook, updates: &[&Vec<u8>]) -> Workbook {
    let updates = updates
        .iter()
        .map(|update| update.to_vec())
        .collect::<Vec<_>>();
    let (sender, receiver) = mpsc::channel();
    thread::spawn(move || {
        let mut target = target;
        for update in &updates {
            target
                .apply_update_v1(update, CalculationOptions::default())
                .unwrap();
        }
        sender.send(target).unwrap();
    });
    receiver
        .recv_timeout(Duration::from_secs(10))
        .expect("remote updates must apply within 10 s")
}

fn merge(updates: &[&Vec<u8>]) -> Vec<u8> {
    Update::merge_updates(
        updates
            .iter()
            .map(|update| Update::decode_v1(update).unwrap()),
    )
    .encode_v1()
}

fn released_meta() -> (i64, String) {
    let doc = Doc::new();
    doc.transact_mut()
        .apply_update(Update::decode_v1(SAMPLE_V5).unwrap())
        .unwrap();
    let meta = doc.get_or_insert_map("xlsx");
    let txn = doc.transact();
    let version = meta.get(&txn, "schemaVersion");
    let fingerprint = meta.get(&txn, "baseFingerprint");
    (
        version.and_then(|value| value.cast().ok()).unwrap(),
        fingerprint.and_then(|value| value.cast().ok()).unwrap(),
    )
}

fn assert_same_state(left: &Workbook, right: &Workbook) {
    assert_eq!(
        left.encode_state_vector_v1(),
        right.encode_state_vector_v1()
    );
    assert_eq!(left.model(), right.model());
    assert!(
        Update::decode_v1(&left.encode_state_as_update_v1()).unwrap()
            == Update::decode_v1(&right.encode_state_as_update_v1()).unwrap()
    );
}

fn assert_projects_its_state(workbook: &Workbook, mirror_id: u64) {
    let mirror = deliver(open(mirror_id), &[&workbook.encode_state_as_update_v1()]);
    assert_eq!(mirror.model(), workbook.model());
}

#[test]
fn an_overwrite_that_overtakes_a_cleared_edit_settles_and_converges() {
    let mut source = open(821);
    let mut other = open(822);
    let updates = edit(
        &mut source,
        &[("D1", "one"), ("H20", "two"), ("H20", ""), ("D1", "three")],
    );
    let unrelated = edit(&mut other, &[("B30", "other")]);
    source
        .apply_update_v1(&unrelated[0], CalculationOptions::default())
        .unwrap();

    let target = deliver(open(823), &[&updates[0], &updates[3], &unrelated[0]]);
    assert_eq!(input(&target, "B30"), "other");
    assert_projects_its_state(&target, 824);

    let target = deliver(target, &[&updates[1], &updates[2]]);
    assert_eq!(input(&target, "D1"), "three");
    assert_eq!(input(&target, "H20"), "");
    assert_eq!(target.model(), source.model());
}

#[test]
fn an_overwrite_that_overtakes_an_edit_waits_for_it_and_converges() {
    let mut source = open(831);
    let updates = edit(
        &mut source,
        &[("D1", "one"), ("H20", "two"), ("D1", "three")],
    );

    let target = deliver(open(832), &[&updates[0], &updates[2]]);
    assert_projects_its_state(&target, 833);

    let target = deliver(target, &[&updates[1]]);
    assert_eq!(input(&target, "D1"), "three");
    assert_eq!(input(&target, "H20"), "two");
    assert_eq!(target.model(), source.model());
}

#[test]
fn merged_and_separate_delivery_of_an_overtaking_edit_agree() {
    let mut source = open(841);
    let updates = edit(
        &mut source,
        &[("D1", "one"), ("H20", "two"), ("D1", "three")],
    );

    let merged = deliver(open(842), &[&merge(&[&updates[0], &updates[2]])]);
    let separate = deliver(open(843), &[&updates[0], &updates[2]]);
    assert_eq!(input(&merged, "D1"), input(&separate, "D1"));
    assert_eq!(input(&merged, "H20"), "");
    assert_same_state(&merged, &separate);

    let merged = deliver(merged, &[&updates[1]]);
    let separate = deliver(separate, &[&updates[1]]);
    assert_eq!(input(&merged, "D1"), "three");
    assert_eq!(input(&merged, "H20"), "two");
    assert_eq!(merged.model(), source.model());
    assert_same_state(&merged, &separate);
}

#[test]
fn a_held_update_carrying_an_older_schema_from_a_higher_client_settles() {
    let mut source = open(851);
    let updates = edit(&mut source, &[("D1", "one"), ("D1", "two")]);
    let doc = Doc::with_client_id(9_000);
    doc.transact_mut()
        .apply_update(Update::decode_v1(&open(852).encode_state_as_update_v1()).unwrap())
        .unwrap();
    let before = doc.transact().state_vector();
    let (version, fingerprint) = released_meta();
    assert_eq!(version, 5);
    let meta = doc.get_or_insert_map("xlsx");
    let mut txn = doc.transact_mut();
    meta.insert(&mut txn, "schemaVersion", version);
    meta.insert(&mut txn, "baseFingerprint", fingerprint);
    drop(txn);
    let stale = doc.transact().encode_diff_v1(&before);

    let target = deliver(open(853), &[&merge(&[&stale, &updates[1]])]);
    assert_eq!(input(&target, "D1"), "");
    assert_projects_its_state(&target, 854);

    let target = deliver(target, &[&updates[0]]);
    assert_eq!(input(&target, "D1"), "two");
    let source = deliver(source, &[&stale, &target.encode_state_as_update_v1()]);
    let target = deliver(target, &[&source.encode_state_as_update_v1()]);
    assert_eq!(input(&source, "D1"), "two");
    assert_same_state(&target, &source);
}

#[test]
fn updates_of_three_people_leave_the_same_workbook_in_any_order() {
    let mut seed = 7_u32;
    let mut random = move |below: usize| {
        seed = seed.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
        (seed >> 16) as usize % below
    };
    let mut people = [open(851), open(852), open(853)];
    let mut seen = [0; 3];
    let mut updates: Vec<Vec<u8>> = Vec::new();
    for step in 0..48 {
        let person = random(3);
        let known = seen[person] + random(updates.len() - seen[person] + 1);
        for update in &updates[seen[person]..known] {
            people[person]
                .apply_update_v1(update, CalculationOptions::default())
                .unwrap();
        }
        seen[person] = known;
        let address = ["D1", "D2", "H20"][random(3)];
        let number = step.to_string();
        let text = ["", "text", "=B30", number.as_str()][random(4)];
        if input(&people[person], address) != text {
            updates.extend(edit(&mut people[person], &[(address, text)]));
        }
    }
    let joined: Vec<_> = (0..updates.len() - 3)
        .step_by(5)
        .map(|index| merge(&[&updates[index], &updates[index + 3]]))
        .collect();
    assert!(updates.len() > 30);
    let in_order = deliver(open(854), &updates.iter().collect::<Vec<_>>());
    assert_projects_its_state(&in_order, 855);
    for order in 0..12 {
        let mut shuffled: Vec<_> = updates.iter().chain(&joined).collect();
        for index in (1..shuffled.len()).rev() {
            shuffled.swap(index, random(index + 1));
        }
        let target = deliver(open(860 + order), &shuffled);
        assert_same_state(&target, &in_order);
    }
}

#[test]
fn a_refused_update_takes_no_waiting_one_with_it() {
    let mut early = open(871);
    let first = edit(&mut early, &[("D1", "one")]);
    let doc = Doc::with_client_id(871);
    doc.transact_mut()
        .apply_update(Update::decode_v1(&early.encode_state_as_update_v1()).unwrap())
        .unwrap();
    let known = doc.transact().state_vector();
    let meta = doc.get_or_insert_map("xlsx");
    meta.insert(&mut doc.transact_mut(), "not of a workbook", 1);
    let refused = doc.transact().encode_diff_v1(&known);

    let mut later = open(872);
    later
        .apply_update_v1(&first[0], CalculationOptions::default())
        .unwrap();
    let follows = edit(&mut later, &[("D1", "two"), ("D2", "three")]);
    let target = deliver(open(873), &[&refused, &follows[1], &follows[0], &first[0]]);
    assert_eq!(input(&target, "D1"), "two");
    assert_same_state(&target, &later);
}

#[test]
fn an_update_whose_format_is_not_known_yet_is_taken_in_once_it_is() {
    let mut first = open(881);
    let defines = format(&mut first, "H20:H20", NumberFormatMutation::Percent);
    let mut second = open(882);
    second
        .apply_update_v1(&defines, CalculationOptions::default())
        .unwrap();
    let uses = format(&mut second, "H21:H21", NumberFormatMutation::Percent);
    let between = edit(&mut second, &[("H22", "between")]);
    let after = edit(&mut second, &[("H23", "after")]);
    let holed = merge(&[&uses, &after[0]]);

    let target = deliver(open(883), &[&holed, &between[0]]);
    assert_eq!(input(&target, "H22"), "");
    let target = deliver(target, &[&defines]);
    assert_eq!(input(&target, "H22"), "between");
    assert_eq!(input(&target, "H23"), "after");
    assert_same_state(&target, &second);
}

#[test]
fn an_update_that_needs_a_format_of_one_taken_in_by_parts_is_kept() {
    let apply = |workbook: &mut Workbook, update: &[u8]| {
        workbook
            .apply_update_v1(update, CalculationOptions::default())
            .unwrap();
    };
    let (mut writer, mut formatter, mut later) = (open(891), open(892), open(893));
    let start = edit(&mut writer, &[("D1", "start")]);
    apply(&mut formatter, &start[0]);
    let over = edit(&mut formatter, &[("D1", "over")]);
    apply(&mut later, &start[0]);
    apply(&mut later, &over[0]);
    let over_again = edit(&mut later, &[("D1", "over again")]);
    let defines = format(&mut formatter, "H20:H20", NumberFormatMutation::Scientific);
    let between = edit(&mut formatter, &[("H22", "between")]);
    let after = edit(&mut formatter, &[("H23", "after")]);
    for update in [&defines, &between[0], &after[0]] {
        apply(&mut later, update);
    }
    let uses = format(&mut later, "H21:H21", NumberFormatMutation::Scientific);
    let holed = merge(&[&defines, &after[0]]);

    let arrivals = [&over[0], &holed, &over_again[0], &uses, &start[0]];
    let target = deliver(open(895), &arrivals);
    assert_eq!(input(&target, "D1"), "over again");
    let target = deliver(target, &[&between[0]]);
    assert_same_state(&target, &later);
}
