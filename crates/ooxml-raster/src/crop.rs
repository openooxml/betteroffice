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

const SIZE_ERROR: &str = "the area does not fit the size limits";

/// Plans a pixel crop containing `anchor` and as much of `margin` as fits.
/// `page_pixels` gives the renderer's raster extent, which must grow monotonically with scale.
pub fn plan_crop(
    anchor: [f64; 4],
    margin: f64,
    page: (f64, f64),
    scale: f32,
    max_width: Option<u32>,
    max_height: Option<u32>,
    page_pixels: impl Fn(f32) -> (u32, u32),
) -> Result<CropPlan, String> {
    if !scale.is_finite() || scale <= 0.0 {
        return Err("scale must be finite and positive".to_owned());
    }
    if !margin.is_finite() || margin < 0.0 {
        return Err("margin must be finite and nonnegative".to_owned());
    }
    if max_width == Some(0) || max_height == Some(0) {
        return Err(SIZE_ERROR.to_owned());
    }
    let [left, top, width, height] = anchor;
    let right = left + width;
    let bottom = top + height;
    if ![left, top, right, bottom, page.0, page.1]
        .into_iter()
        .all(f64::is_finite)
        || page.0 <= 0.0
        || page.1 <= 0.0
        || width < 0.0
        || height < 0.0
    {
        return Err("invalid crop geometry".to_owned());
    }
    if left < 0.0 || top < 0.0 || right > page.0 || bottom > page.1 {
        return Err("the anchor lies outside the page".to_owned());
    }

    let horizontal = ((left - margin).max(0.0), (right + margin).min(page.0));
    let vertical = ((top - margin).max(0.0), (bottom + margin).min(page.1));
    let max_width = max_width.unwrap_or(u32::MAX);
    let max_height = max_height.unwrap_or(u32::MAX);
    let scale_limit = f64::from(scale)
        .min(f64::from(max_width) / (horizontal.1 - horizontal.0))
        .min(f64::from(max_height) / (vertical.1 - vertical.0));
    let mut scale = scale_at_most(scale_limit)?;
    let fits = |scale| {
        let (width, height) = page_pixels(scale);
        super::surface_fits(width, height)
    };
    if !fits(scale) {
        // Positive floats have the same ordering as their bit patterns.
        let mut low = 0;
        let mut high = scale.to_bits();
        while high - low > 1 {
            let mid = low + (high - low) / 2;
            if fits(f32::from_bits(mid)) {
                low = mid;
            } else {
                high = mid;
            }
        }
        if low == 0 {
            return Err(SIZE_ERROR.to_owned());
        }
        scale = f32::from_bits(low);
    }
    let (mut page_width, mut page_height) = page_pixels(scale);
    let visible_limit = (f64::from(page_width) / right).min(f64::from(page_height) / bottom);
    if visible_limit < f64::from(scale) {
        scale = scale_at_most(visible_limit)?;
        (page_width, page_height) = page_pixels(scale);
    }
    let factor = f64::from(scale);
    let (x, width) = crop_axis((left, right), horizontal, page_width, max_width, factor)?;
    let (y, height) = crop_axis((top, bottom), vertical, page_height, max_height, factor)?;
    Ok(CropPlan {
        scale,
        x,
        y,
        width,
        height,
        bounds: [
            f64::from(x) / factor,
            f64::from(y) / factor,
            f64::from(width) / factor,
            f64::from(height) / factor,
        ],
    })
}

fn scale_at_most(limit: f64) -> Result<f32, String> {
    let mut scale = limit as f32;
    if f64::from(scale) > limit {
        scale = scale.next_down();
    }
    if !scale.is_finite() || scale <= 0.0 {
        return Err(SIZE_ERROR.to_owned());
    }
    Ok(scale)
}

fn crop_axis(
    anchor: (f64, f64),
    target: (f64, f64),
    page: u32,
    cap: u32,
    factor: f64,
) -> Result<(u32, u32), String> {
    if page == 0 || anchor.1 > f64::from(page) / factor {
        return Err(SIZE_ERROR.to_owned());
    }
    let pixel_start = |position: f64| ((position * factor).floor() as u32).min(page - 1);
    let pixel_end = |position: f64| ((position * factor).ceil() as u32).min(page);
    let anchor_start = pixel_start(anchor.0);
    let anchor_end = pixel_end(anchor.1).max(anchor_start + 1);
    if anchor_end - anchor_start > cap {
        return Err(SIZE_ERROR.to_owned());
    }
    let target_start = pixel_start(target.0);
    let target_end = pixel_end(target.1).max(anchor_end);
    let extent = (target_end - target_start).min(cap);
    Ok((target_start.max(anchor_end.saturating_sub(extent)), extent))
}

#[cfg(test)]
mod tests {
    use super::*;

    fn plan_around(
        anchor: [f64; 4],
        margin: f64,
        page: (f64, f64),
        scale: f32,
        max_width: Option<u32>,
        max_height: Option<u32>,
    ) -> Result<CropPlan, String> {
        plan_crop(
            anchor,
            margin,
            page,
            scale,
            max_width,
            max_height,
            |scale| {
                let extent = |size: f64| (size * f64::from(scale)).ceil() as u32;
                (extent(page.0), extent(page.1))
            },
        )
    }

    #[test]
    fn invalid_geometry_scale_and_caps_are_rejected_before_planning() {
        for (target, scale, cap) in [
            ([0.0, 0.0, 10.0, 10.0], 0.0, Some(1)),
            ([0.0, 0.0, 10.0, 10.0], f32::NAN, Some(1)),
            ([0.0, 0.0, 10.0, 10.0], f32::INFINITY, Some(1)),
            ([0.0, 0.0, 10.0, 10.0], 1.0, Some(0)),
            ([0.0, 0.0, f64::INFINITY, 10.0], 1.0, Some(1)),
            ([f64::NAN, 0.0, 10.0, 10.0], 1.0, Some(1)),
            ([0.0, 0.0, 1e46, 10.0], 1.0, Some(1)),
        ] {
            assert!(
                plan_crop(target, 0.0, (1e46, 100.0), scale, cap, None, |_| {
                    panic!("invalid input reached the renderer's dimensions")
                })
                .is_err()
            );
        }
    }

    #[test]
    fn a_zero_margin_caret_or_connector_gets_at_least_one_pixel() {
        for (anchor, expected_size) in [
            ([5.0, 4.0, 0.0, 3.0], (1, 3)),
            ([5.0, 4.0, 3.0, 0.0], (3, 1)),
            ([10.0, 10.0, 0.0, 0.0], (1, 1)),
        ] {
            let plan = plan_around(anchor, 0.0, (10.0, 10.0), 1.0, None, None).unwrap();
            assert_eq!((plan.width, plan.height), expected_size);
        }
    }

    #[test]
    fn a_small_crop_uses_the_largest_scale_the_full_surface_can_render() {
        for (anchor, page, cap) in [
            ([100.0, 100.0, 8.0, 8.0], (1280.0, 720.0), 64),
            ([100.0, 100.0, 60.0, 30.0], (816.0, 1056.0), 500),
        ] {
            let plan = plan_around(anchor, 0.0, page, 8.0, Some(cap), None).unwrap();
            assert!(plan.scale < 8.0 && plan.width <= cap);
            let surface_area = |scale| {
                (page.0 * f64::from(scale)).ceil() * (page.1 * f64::from(scale)).ceil()
            };
            assert!(surface_area(plan.scale) <= 16_777_216.0);
            assert!(surface_area(plan.scale.next_up()) > 16_777_216.0);
            let [x, y, width, height] = plan.bounds;
            assert!(x <= anchor[0] && y <= anchor[1]);
            assert!(x + width >= anchor[0] + anchor[2]);
            assert!(y + height >= anchor[1] + anchor[3]);
        }
    }

    #[test]
    fn negative_and_non_finite_margins_are_rejected() {
        for margin in [-0.5, f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            assert!(
                plan_around([2.0, 2.0, 4.0, 4.0], margin, (10.0, 10.0), 1.0, None, None)
                    .is_err()
            );
        }
    }

    #[test]
    fn a_cap_that_cannot_hold_the_anchor_after_scaling_is_rejected() {
        assert!(
            plan_around([8.5, 2.0, 1.5, 2.0], 0.0, (10.0, 10.0), 1.0, Some(1), None)
                .is_err()
        );
    }

    #[test]
    fn a_cap_trims_only_margin_at_the_page_edge() {
        let plan = plan_around([7.5, 2.0, 2.5, 2.0], 2.0, (10.0, 10.0), 1.0, Some(4), None)
            .unwrap();
        assert_eq!(plan.width, 4);
        assert!(plan.scale > 0.88 && plan.scale < 1.0);
        let [x, y, width, height] = plan.bounds;
        assert!(x > 5.5 && x <= 7.5 && x + width >= 10.0);
        assert!(y <= 2.0 && y + height >= 4.0);
    }

    #[test]
    fn an_anchor_partly_outside_the_page_is_rejected() {
        assert!(
            plan_around([9.0, 2.0, 2.0, 4.0], 0.0, (10.0, 10.0), 1.0, None, None).is_err()
        );
    }

    #[test]
    fn margin_is_clamped_and_snapped_outward() {
        let plan = plan_around(
            [0.0, 12.5, 38.0, 16.2],
            2.0,
            (100.0, 40.0),
            2.0,
            None,
            None,
        )
        .unwrap();
        assert_eq!((plan.x, plan.y, plan.width, plan.height), (0, 21, 80, 41));
        assert_eq!(plan.bounds, [0.0, 10.5, 40.0, 20.5]);
    }

    #[test]
    fn limits_lower_the_scale() {
        let plan = plan_around(
            [0.0, 0.0, 100.0, 50.0],
            0.0,
            (200.0, 200.0),
            2.0,
            Some(50),
            None,
        )
        .unwrap();
        assert!(plan.scale < 1.0 && plan.width <= 50);
        assert!(
            plan_crop(
                [300.0, 0.0, 10.0, 10.0],
                0.0,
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
            0.0,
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
