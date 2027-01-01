//! A remote update is checked against the package in memory. The judge is a second session that
//! takes every update as sessions did before: checked against the package its document stores.

use std::sync::Arc;

use yrs::{Any, Map, MapRef, ReadTxn, Transact, WriteTxn};

use crate::{DeckSession, EditCtx, META};

const DEMO: &[u8] = include_bytes!("../../../apps/demo/public/betteroffice-demo.pptx");
const PATTERNS: &[u8] = include_bytes!("../../pptx-parse/tests/fixtures/style-matrix-deck.pptx");
const LAYOUTS: &[u8] =
    include_bytes!("../../betteroffice-pptx/tests/fixtures/table-background-fill.pptx");

struct Judged {
    session: DeckSession,
    judge: DeckSession,
}

impl Judged {
    fn new(open: impl Fn() -> DeckSession) -> Self {
        let judge = open();
        judge.stored_package.forget();
        Self {
            session: open(),
            judge,
        }
    }

    fn deck(bytes: &[u8]) -> Self {
        Self::new(|| DeckSession::open(bytes, 1).unwrap())
    }

    fn fork(&self) -> Self {
        let [session, judge] = [&self.session, &self.judge].map(|it| it.fork().unwrap());
        judge.stored_package.forget();
        Self { session, judge }
    }

    /// Whether both take `update`, asserting the same answer, error and document.
    fn take(&self, update: &[u8], case: &str) -> bool {
        let before = self.session.encode_state_as_update_v1();
        let answer = |session: &DeckSession| {
            let answer = session.apply_update_v1(update);
            answer.map_err(|error| error.to_string())
        };
        let (got, expected) = (answer(&self.session), answer(&self.judge));
        assert_eq!(got, expected, "{case}");
        let after = self.session.encode_state_as_update_v1();
        assert_eq!(after, self.judge.encode_state_as_update_v1(), "{case}");
        assert!(got.is_ok() || after == before, "{case}");
        got.is_ok()
    }

    /// What `peer` holds that is new here.
    fn news(&self, peer: &DeckSession) -> Vec<u8> {
        let known = self.session.encode_state_vector_v1();
        peer.encode_diff_v1(&known).unwrap()
    }

    fn letter(&self, peer: &DeckSession) -> Vec<u8> {
        let snapshot = peer.snapshot().unwrap();
        let mut shapes = snapshot.slides.iter().flat_map(|slide| &slide.shapes);
        let story = shapes.find_map(|shape| shape.text_stories.first()).unwrap();
        let ctx = EditCtx::local("peer");
        peer.insert_text(&ctx, &story.id, 0, "x", &Default::default())
            .unwrap();
        self.news(peer)
    }
}

/// Writes, or removes, one of the document's own entries past every check.
fn write_meta(session: &DeckSession, key: &str, value: Option<Any>) {
    let mut txn = session.doc.transact_mut();
    let meta: MapRef = txn.get_or_insert_map(META);
    match value {
        Some(value) => drop(meta.insert(&mut txn, key, value)),
        None => drop(meta.remove(&mut txn, key)),
    }
}

fn buffer(bytes: &[u8]) -> Option<Any> {
    Some(Any::Buffer(Arc::from(bytes)))
}

fn stored_package(bytes: &[u8]) -> Arc<[u8]> {
    package_of(&DeckSession::open(bytes, 9).unwrap())
}

fn package_of(session: &DeckSession) -> Arc<[u8]> {
    let txn = session.doc.transact();
    match txn.get_map(META).unwrap().get(&txn, "packageJson") {
        Some(yrs::Out::Any(Any::Buffer(bytes))) => bytes,
        other => panic!("no stored package: {other:?}"),
    }
}

/// The package a session remembers, and the one its document stores, without their media.
fn remembered(session: &DeckSession) -> serde_json::Value {
    let package = session.stored_package.get().unwrap();
    without_media(serde_json::to_value(package.as_ref()).unwrap())
}

fn stored(session: &DeckSession) -> serde_json::Value {
    without_media(serde_json::from_slice(&package_of(session)).unwrap())
}

fn without_media(mut package: serde_json::Value) -> serde_json::Value {
    package["media"] = serde_json::json!([]);
    package
}

/// The stored package of `LAYOUTS` with `change` made.
fn changed_package(change: impl FnOnce(&mut serde_json::Value)) -> Option<Any> {
    let mut package = serde_json::from_slice(&stored_package(LAYOUTS)).unwrap();
    change(&mut package);
    buffer(&serde_json::to_vec(&package).unwrap())
}

fn of_width(width: i64) -> Option<Any> {
    changed_package(|package| package["presentation"]["widthEmu"] = width.into())
}

#[test]
fn edits_of_a_peer_are_answered_as_by_the_stored_package() {
    for (name, bytes) in [("demo", DEMO), ("patterns", PATTERNS), ("layouts", LAYOUTS)] {
        let here = Judged::deck(bytes);
        let peer = DeckSession::open(bytes, 2).unwrap();
        assert!(here.take(&here.letter(&peer), name));
        assert!(here.take(&here.letter(&peer), name));
        let ctx = EditCtx::local("peer");
        let slide = peer.snapshot().unwrap().slides[0].id.clone();
        peer.duplicate_slide(&ctx, &slide, 1).unwrap();
        assert!(here.take(&here.news(&peer), name));
        peer.delete_slide(&ctx, &slide).unwrap();
        assert!(here.take(&here.news(&peer), name));
        assert!(here.session.stored_package.get().is_some(), "{name}");
        assert_eq!(here.session.snapshot().unwrap(), peer.snapshot().unwrap());
    }
}

/// Each row writes the package a peer stores; afterwards honest letters arrive from another.
#[test]
fn a_package_a_peer_writes_is_read_and_judged_as_before() {
    let own = stored_package(LAYOUTS);
    let without_layouts = changed_package(|package| package["layouts"] = serde_json::json!([]));
    let rows = [
        ("damaged", buffer(&own[..own.len() / 2]), false),
        ("empty", buffer(&[]), false),
        ("no package", buffer(b"{}"), false),
        ("text instead of bytes", Some(Any::from("package")), false),
        ("removed", None, false),
        ("without its layouts", without_layouts, false),
        ("of another deck", buffer(&stored_package(DEMO)), true),
        ("of no width", of_width(0), true),
        ("the same again", buffer(&own), true),
    ];
    for (case, package, taken) in rows {
        let here = Judged::deck(LAYOUTS);
        let [peer, other] = [2, 3].map(|id| DeckSession::open(LAYOUTS, id).unwrap());
        write_meta(&peer, "packageJson", package);
        assert_eq!(here.take(&here.news(&peer), case), taken, "{case}");
        assert!(here.take(&here.letter(&other), case), "{case}");
        assert!(here.take(&here.letter(&other), case), "{case}");
    }
}

#[test]
fn a_letter_does_not_carry_a_damaged_package_in() {
    let here = Judged::deck(DEMO);
    let peer = DeckSession::open(DEMO, 2).unwrap();
    write_meta(&peer, "packageJson", buffer(b"{"));
    assert!(!here.take(&here.letter(&peer), "both"));
}

/// The stored package may say less than the source: a width it lacks is not the source's. One with
/// its comments pending is stored anew while the source is attached.
#[test]
fn a_session_with_its_source_attached_keeps_to_the_stored_package() {
    let pending = |width: Option<i64>| {
        changed_package(|package| {
            package["commentFlavor"] = "modern".into();
            if let Some(width) = width {
                package["presentation"]["widthEmu"] = width.into();
            }
        })
    };
    for (case, package, rewritten, taken) in [
        (
            "as the source",
            buffer(&stored_package(LAYOUTS)),
            false,
            true,
        ),
        ("of no width", of_width(0), false, false),
        ("stored anew", pending(None), true, true),
        ("stored anew, of no width", pending(Some(0)), true, false),
    ] {
        let seed = DeckSession::open(LAYOUTS, 9).unwrap();
        write_meta(&seed, "packageJson", package);
        write_meta(&seed, "commentsPendingSource", Some(rewritten.into()));
        let before = package_of(&seed);
        let seed = seed.encode_state_as_update_v1();
        let open = || DeckSession::open_from_update_with_source(&seed, LAYOUTS, 1).unwrap();
        let here = Judged::new(open);
        assert_eq!(package_of(&here.session) != before, rewritten, "{case}");
        for here in [here.fork(), here] {
            assert_eq!(remembered(&here.session), stored(&here.session), "{case}");
            let peer = DeckSession::open_from_update(&seed, 2).unwrap();
            assert!(here.take(&here.letter(&peer), case));
            write_meta(&peer, "widthEmu", None);
            assert_eq!(here.take(&here.news(&peer), case), taken, "{case}");
        }
    }
}

/// The pictures are in the source's package already.
#[test]
fn a_session_with_its_source_attached_holds_its_pictures_once() {
    let seed = DeckSession::open(DEMO, 9).unwrap();
    let seed = seed.encode_state_as_update_v1();
    let session = DeckSession::open_from_update(&seed, 1).unwrap();
    assert!(Arc::ptr_eq(
        session.stored_package.get().unwrap(),
        &session.package
    ));
    let session = session.attach_source(DEMO).unwrap();
    assert!(!session.package().media.is_empty());
    assert!(session.stored_package.get().unwrap().media.is_empty());
}

#[test]
fn a_fork_keeps_to_the_stored_package_of_its_session() {
    let here = Judged::deck(LAYOUTS);
    let peer = DeckSession::open(LAYOUTS, 2).unwrap();
    write_meta(&peer, "packageJson", of_width(1));
    assert!(here.take(&here.news(&peer), "package"));
    let here = here.fork();
    write_meta(&peer, "widthEmu", Some(Any::from(1.0)));
    assert!(here.take(&here.news(&peer), "width"));
}

#[test]
fn a_package_written_into_the_open_document_is_read_with_the_next_update() {
    let here = Judged::deck(LAYOUTS);
    let peer = DeckSession::open(LAYOUTS, 2).unwrap();
    for session in [&here.session, &here.judge] {
        write_meta(session, "packageJson", buffer(b"{"));
    }
    assert!(!here.take(&here.letter(&peer), "letter"));
}

#[test]
#[cfg(feature = "test-counters")]
fn only_an_update_after_a_written_package_reads_it() {
    use crate::test_counters::take_packages_read;

    let session = DeckSession::open(LAYOUTS, 1).unwrap();
    let peer = DeckSession::open(LAYOUTS, 2).unwrap();
    let reads = |package: Option<Any>| {
        if package.is_some() {
            write_meta(&peer, "packageJson", package);
        }
        write_meta(&peer, "heightEmu", Some(Any::from(6_858_000.0)));
        let known = session.encode_state_vector_v1();
        let update = peer.encode_diff_v1(&known).unwrap();
        take_packages_read();
        session.apply_update_v1(&update).unwrap();
        take_packages_read()
    };
    assert_eq!(reads(None), 0);
    assert_eq!(reads(buffer(&stored_package(LAYOUTS))), 1);
    assert_eq!(reads(None), 1);
}
