use std::cell::Cell;

#[derive(Clone, Copy, Debug, Default, PartialEq, Eq)]
pub struct AttachWork {
    pub story_reads: usize,
    pub replayed_reads: usize,
    pub visible_builds: usize,
    pub replay_seeds: usize,
    pub seeded_snapshots: usize,
    pub live_snapshots: usize,
}

thread_local! {
    static WORK: Cell<AttachWork> = Cell::new(AttachWork::default());
    static SLIDES_READ: Cell<usize> = const { Cell::new(0) };
    static SOURCE_SLIDES_READ: Cell<usize> = const { Cell::new(0) };
    static PACKAGES_READ: Cell<usize> = const { Cell::new(0) };
}

/// The work counted on this thread since the last call, which resets it.
pub fn take() -> AttachWork {
    WORK.with(|work| work.take())
}

/// The slides read on this thread since the last call, which resets the count.
pub fn take_slides_read() -> usize {
    SLIDES_READ.take()
}

/// The slides of the source read on this thread since the last call, which resets the count.
pub fn take_source_slides_read() -> usize {
    SOURCE_SLIDES_READ.take()
}

/// The stored packages read on this thread since the last call, which resets the count.
pub fn take_packages_read() -> usize {
    PACKAGES_READ.take()
}

pub(crate) fn note_package_read() {
    PACKAGES_READ.set(PACKAGES_READ.get() + 1);
}

pub(crate) fn note_slide_read() {
    SLIDES_READ.set(SLIDES_READ.get() + 1);
}

pub(crate) fn note_source_slide_read() {
    SOURCE_SLIDES_READ.set(SOURCE_SLIDES_READ.get() + 1);
}

pub(crate) fn bump(count: impl FnOnce(&mut AttachWork)) {
    WORK.with(|work| {
        let mut current = work.get();
        count(&mut current);
        work.set(current);
    });
}
