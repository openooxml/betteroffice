//! Numbers of a display list in a message: each `f32` travels as the number its digits in JSON
//! text stand for, so 0.1 arrives as 0.1 and not as 0.10000000149011612.

use hyperfly_core::typed::Encode;

#[derive(Encode)]
pub struct Digits(f64);

const POWERS: [f64; 13] = [
    1e0, 1e1, 1e2, 1e3, 1e4, 1e5, 1e6, 1e7, 1e8, 1e9, 1e10, 1e11, 1e12,
];

/// The closest `f64` to the shortest decimal that reads back as `value`, the one JSON text shows.
/// A number that is not finite, which no message can hold, is 0.
pub fn digits(value: f32) -> f64 {
    let wide = f64::from(value);
    let size = wide.abs();
    if size < 16_777_216.0 && wide.trunc() == wide {
        return wide;
    }
    // A power of two has a smaller gap below it than above, so its nearest decimal need not be
    // the shortest.
    if !(1e-4..16_777_216.0).contains(&size) || value.to_bits() & 0x007f_ffff == 0 {
        return by_text(value);
    }
    // A 24-bit number times one of these powers is exact, so this is the nearest decimal with that
    // many places, and the division rounds once, as reading the decimal does.
    let decimal = |places: usize| (wide * POWERS[places]).round_ties_even() / POWERS[places];
    let fits = |decimal: f64| decimal as f32 == value;
    if fits(decimal(2)) {
        let one = decimal(1);
        return if fits(one) { one } else { decimal(2) };
    }
    // So many places are no wider apart than two neighbours of `value`, so they always fit; fewer
    // fit as long as the next fewer do.
    let exponent = ((value.to_bits() >> 23) & 0xff) as i32 - 127;
    let mut places = (((23 - exponent) * 1233) >> 12) as usize + 1;
    let mut shortest = decimal(places);
    while places > 3 {
        let shorter = decimal(places - 1);
        if !fits(shorter) {
            break;
        }
        shortest = shorter;
        places -= 1;
    }
    shortest
}

#[cold]
fn by_text(value: f32) -> f64 {
    if !value.is_finite() {
        return 0.0;
    }
    let mut buffer = zmij::Buffer::new();
    let text = buffer.format_finite(value);
    text.parse().unwrap_or(f64::from(value))
}

impl From<f32> for Digits {
    fn from(value: f32) -> Self {
        Self(digits(value))
    }
}

#[derive(Encode)]
pub struct DigitsByName(std::collections::BTreeMap<String, Digits>);

impl From<std::collections::BTreeMap<String, f32>> for DigitsByName {
    fn from(values: std::collections::BTreeMap<String, f32>) -> Self {
        Self(
            values
                .into_iter()
                .map(|(name, value)| (name, value.into()))
                .collect(),
        )
    }
}

#[cfg(test)]
mod tests {
    use super::digits;

    fn as_json(value: f32) -> f64 {
        serde_json::to_string(&value).unwrap().parse().unwrap()
    }

    #[test]
    fn a_number_that_is_not_finite_is_zero() {
        for value in [f32::NAN, f32::INFINITY, f32::NEG_INFINITY] {
            assert_eq!(digits(value), 0.0);
        }
    }

    #[test]
    fn digits_are_those_of_json_text() {
        for value in [
            0.1,
            1.0,
            64.0,
            1e-7,
            1.0 / 4096.0,
            6.103_515_6e-5,
            3.4e38,
            1.0e-45,
            8_283_805.0 / 4.0,
            16_777_216.0,
            9.5367e-7,
            123.456_79,
        ] {
            assert_eq!(digits(value).to_bits(), as_json(value).to_bits(), "{value}");
            assert_eq!(
                digits(-value).to_bits(),
                as_json(-value).to_bits(),
                "-{value}"
            );
        }
        let mut bits = 1_u32;
        for _ in 0..2_000_000 {
            bits = bits.wrapping_mul(1_664_525).wrapping_add(1_013_904_223);
            let value = f32::from_bits(bits);
            if value.is_finite() {
                assert_eq!(digits(value).to_bits(), as_json(value).to_bits(), "{value}");
            }
        }
    }

    /// Every `f32` there is: minutes, so only by name.
    #[test]
    #[ignore = "reads four billion numbers"]
    fn digits_of_every_number() {
        fn by_text(value: f32) -> f64 {
            let mut buffer = zmij::Buffer::new();
            buffer.format_finite(value).parse().unwrap()
        }
        let threads = std::thread::available_parallelism().map_or(1, usize::from) as u32;
        std::thread::scope(|scope| {
            for thread in 0..threads {
                scope.spawn(move || {
                    let mut bits = thread;
                    loop {
                        let value = f32::from_bits(bits);
                        if value.is_finite() {
                            assert_eq!(
                                digits(value).to_bits(),
                                by_text(value).to_bits(),
                                "{value}"
                            );
                        }
                        let Some(next) = bits.checked_add(threads) else {
                            break;
                        };
                        bits = next;
                    }
                });
            }
        });
    }
}
