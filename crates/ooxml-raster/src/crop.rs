//! The pixel rectangle a crop around an anchor takes out of a page raster.

/// A crop in the pixels of a page rendered at `scale`, and the page-unit rectangle it covers.
#[derive(Debug, Clone, Copy, PartialEq)]
pub struct CropPlan {
    pub scale: f32,
    pub x: u32,
    pub y: u32,
    pub width: u32,
    pub height: u32,
    pub bounds: [f64; 4],
}

const SHRINK: f32 = 0.995;
const MAX_SHRINKS: usize = 4096;

/// `page_pixels` gives the raster extent the renderer allocates at a scale.
/// Clamps `target` (`[x, y, width, height]` in page units) to the page, lowers `scale` until the
/// pixel crop fits `max_width` and `max_height`, and snaps the crop outward to whole pixels.
pub fn plan_crop(
    target: [f64; 4],
    page: (f64, f64),
    scale: f32,
    max_width: Option<u32>,
    max_height: Option<u32>,
    page_pixels: impl Fn(f32) -> (u32, u32),
) -> Result<CropPlan, String> {
    if !scale.is_finite() || scale <= 0.0 {
        return Err("scale must be finite and positive".to_owned());
    }
    let left = target[0].max(0.0);
    let top = target[1].max(0.0);
    let right = (target[0] + target[2]).min(page.0);
    let bottom = (target[1] + target[3]).min(page.1);
    if !(right > left && bottom > top) {
        return Err("the area lies outside the page".to_owned());
    }
    let mut scale = scale;
    if let Some(limit) = max_width {
        scale = scale.min((f64::from(limit) / (right - left)) as f32);
    }
    if let Some(limit) = max_height {
        scale = scale.min((f64::from(limit) / (bottom - top)) as f32);
    }
    for _ in 0..MAX_SHRINKS {
        let factor = f64::from(scale);
        let (page_width, page_height) = page_pixels(scale);
        let (page_width, page_height) =
            (f64::from(page_width.max(1)), f64::from(page_height.max(1)));
        let x0 = (left * factor).floor().clamp(0.0, page_width - 1.0);
        let y0 = (top * factor).floor().clamp(0.0, page_height - 1.0);
        let x1 = (right * factor).ceil().clamp(x0 + 1.0, page_width);
        let y1 = (bottom * factor).ceil().clamp(y0 + 1.0, page_height);
        let (width, height) = (x1 - x0, y1 - y0);
        let fits = max_width.is_none_or(|limit| width <= f64::from(limit))
            && max_height.is_none_or(|limit| height <= f64::from(limit));
        if fits {
            return Ok(CropPlan {
                scale,
                x: x0 as u32,
                y: y0 as u32,
                width: width as u32,
                height: height as u32,
                bounds: [x0 / factor, y0 / factor, width / factor, height / factor],
            });
        }
        scale *= SHRINK;
    }
    Err("the area does not fit the size limits".to_owned())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_target_is_clamped_and_snapped_outward() {
        let plan = plan_crop(
            [-10.0, 10.5, 50.0, 20.2],
            (100.0, 40.0),
            2.0,
            None,
            None,
            |s| {
                (
                    (100.0 * s as f64).ceil() as u32,
                    (40.0 * s as f64).ceil() as u32,
                )
            },
        )
        .unwrap();
        assert_eq!((plan.x, plan.y, plan.width, plan.height), (0, 21, 80, 41));
        assert_eq!(plan.bounds, [0.0, 10.5, 40.0, 20.5]);
    }

    #[test]
    fn limits_lower_the_scale() {
        let plan = plan_crop(
            [0.0, 0.0, 100.0, 50.0],
            (200.0, 200.0),
            2.0,
            Some(50),
            None,
            |s| {
                (
                    (200.0 * s as f64).ceil() as u32,
                    (200.0 * s as f64).ceil() as u32,
                )
            },
        )
        .unwrap();
        assert!(plan.scale < 1.0 && plan.width <= 50);
        assert!(
            plan_crop(
                [300.0, 0.0, 10.0, 10.0],
                (200.0, 200.0),
                1.0,
                None,
                None,
                |_| (200, 200)
            )
            .is_err()
        );
    }

    #[test]
    fn the_page_extent_is_the_renderers() {
        let plan = plan_crop(
            [0.0, 0.0, 1280.0, 10.0],
            (1280.0, 720.0),
            1.1,
            None,
            None,
            |s| ((1280.0f32 * s).ceil() as u32, (720.0f32 * s).ceil() as u32),
        )
        .unwrap();
        assert_eq!(plan.width, 1408);
    }
}
