//! Whole numbers that travel to a page.

/// A whole number on its way to a page, which holds none beyond 2^53 exactly: one that is larger
/// is the last one it can hold. Only an engine that is not ours stores such a number, and it must
/// not cost the answer to an edit that is made already.
#[derive(Clone, Copy, Debug, hyperfly_core::typed::Typed)]
pub struct PageWhole(i64);

/// A list of [`PageWhole`]s.
#[derive(Clone, Debug, hyperfly_core::typed::Typed)]
pub struct PageWholes(Vec<PageWhole>);

impl From<i64> for PageWhole {
    fn from(whole: i64) -> Self {
        const LARGEST: i64 = (1 << 53) - 1;
        Self(whole.clamp(-LARGEST, LARGEST))
    }
}

impl From<PageWhole> for i64 {
    fn from(PageWhole(whole): PageWhole) -> Self {
        whole
    }
}

impl From<Vec<i64>> for PageWholes {
    fn from(wholes: Vec<i64>) -> Self {
        Self(wholes.into_iter().map(PageWhole::from).collect())
    }
}

impl From<PageWholes> for Vec<i64> {
    fn from(PageWholes(wholes): PageWholes) -> Self {
        wholes.into_iter().map(i64::from).collect()
    }
}
