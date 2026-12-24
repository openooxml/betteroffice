use serde::{Deserialize, Serialize};

/// CSS pixels from the top left of a page, slide, or sheet.
#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct Rect {
    pub x: f64,
    pub y: f64,
    pub width: f64,
    pub height: f64,
}

#[cfg(feature = "raster")]
impl Rect {
    pub(crate) fn contains(&self, x: f64, y: f64) -> bool {
        (self.x..self.x + self.width).contains(&x) && (self.y..self.y + self.height).contains(&y)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct PageRect {
    /// One-based page or slide number.
    pub page: u32,
    pub bounds: Rect,
    pub rects: Vec<Rect>,
}
