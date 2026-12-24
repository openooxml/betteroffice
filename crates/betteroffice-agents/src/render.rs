use serde::{Deserialize, Serialize};

use crate::crop::{CropPlan, plan_crop, png_size};
use crate::{DocumentToolError, PageRect, Rect, Result};

pub(crate) fn union(rects: &[Rect]) -> Rect {
    let left = rects
        .iter()
        .map(|rect| rect.x)
        .fold(f64::INFINITY, f64::min);
    let top = rects
        .iter()
        .map(|rect| rect.y)
        .fold(f64::INFINITY, f64::min);
    let right = rects
        .iter()
        .map(|rect| rect.x + rect.width)
        .fold(f64::NEG_INFINITY, f64::max);
    let bottom = rects
        .iter()
        .map(|rect| rect.y + rect.height)
        .fold(f64::NEG_INFINITY, f64::max);
    Rect {
        x: left,
        y: top,
        width: right - left,
        height: bottom - top,
    }
}

#[derive(Debug, Clone, Copy, PartialEq, Serialize, Deserialize)]
#[serde(
    tag = "unit",
    content = "amount",
    rename_all = "camelCase",
    deny_unknown_fields
)]
pub enum Margin {
    Px(f64),
    Lines(f64),
}

impl Default for Margin {
    fn default() -> Self {
        Self::Px(0.0)
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct RenderAround<A> {
    pub anchor: A,
    #[serde(default)]
    pub margin: Margin,
    #[serde(default = "default_scale")]
    pub scale: f32,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max_width: Option<u32>,
    #[serde(skip_serializing_if = "Option::is_none")]
    pub max_height: Option<u32>,
}

pub(crate) fn default_scale() -> f32 {
    1.0
}

impl<A> RenderAround<A> {
    pub fn new(anchor: A) -> Self {
        Self {
            anchor,
            margin: Margin::default(),
            scale: default_scale(),
            max_width: None,
            max_height: None,
        }
    }

    pub(crate) fn plan(
        &self,
        hit: &PageRect,
        line_height: Option<f64>,
        size: (f64, f64),
        page_pixels: impl Fn(f32) -> (u32, u32),
    ) -> Result<CropPlan> {
        let (amount, unit) = match self.margin {
            Margin::Px(px) => (px, 1.0),
            Margin::Lines(lines) => {
                let height = line_height
                    .unwrap_or_else(|| hit.rects.iter().map(|r| r.height).fold(0.0, f64::max));
                (lines, height)
            }
        };
        if !amount.is_finite() || amount < 0.0 {
            return Err(DocumentToolError::new(
                "INVALID_ARGUMENT",
                "margin must be finite and nonnegative",
            ));
        }
        let bounds = hit.bounds;
        plan_crop(
            [bounds.x, bounds.y, bounds.width, bounds.height],
            amount * unit,
            size,
            self.scale,
            self.max_width,
            self.max_height,
            page_pixels,
        )
    }
}

#[derive(Debug, Clone, PartialEq, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
pub struct RenderedArea {
    #[serde(skip)]
    pub png: Vec<u8>,
    pub page: u32,
    pub page_count: u32,
    pub width: u32,
    pub height: u32,
    pub warnings: Vec<String>,
    pub bounds: Rect,
    /// The whole anchor, which may reach past `bounds` where it hangs over the page edge. Empty
    /// for a whole page.
    pub anchor_bounds: Vec<Rect>,
    pub scale: f32,
}

impl RenderedArea {
    /// A whole page. `page` is its number and the number of pages.
    pub(crate) fn whole(
        png: Vec<u8>,
        page: (u32, u32),
        bounds: Rect,
        scale: f32,
        warnings: Vec<String>,
    ) -> Result<Self> {
        let (width, height) =
            png_size(&png).ok_or_else(|| DocumentToolError::engine("invalid PNG header"))?;
        Ok(Self {
            png,
            page: page.0,
            page_count: page.1,
            width,
            height,
            warnings,
            bounds,
            anchor_bounds: Vec::new(),
            scale,
        })
    }

    pub(crate) fn from_page(
        bytes: &[u8],
        hit: PageRect,
        page_count: u32,
        plan: CropPlan,
        warnings: Vec<String>,
    ) -> Result<Self> {
        let [x, y, width, height] = plan.bounds;
        Ok(Self {
            png: plan.crop(bytes)?,
            page: hit.page,
            page_count,
            width: plan.width,
            height: plan.height,
            warnings,
            bounds: Rect {
                x,
                y,
                width,
                height,
            },
            anchor_bounds: hit.rects,
            scale: plan.scale,
        })
    }
}

pub(crate) fn image_warnings(skipped: usize) -> Vec<String> {
    match skipped {
        0 => Vec::new(),
        1 => vec!["1 image was skipped.".into()],
        n => vec![format!("{n} images were skipped.")],
    }
}
