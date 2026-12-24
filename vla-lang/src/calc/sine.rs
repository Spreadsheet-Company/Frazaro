//! The sine and the cosine, correctly rounded (KERNEL.77's third slice):
//! `sin(x)` and `cos(x)` are the double nearest the true value, whatever the
//! angle's size, 1E+22 reduced as exactly as 1 is. The answer is then the
//! mathematics' and no method's, as the power's is (`power.rs`). What of the
//! claim is proven and what is judged is said at [`ways`].
//!
//! There is no exact way here. The sine of 0 is 0 and the cosine of 0 is 1,
//! and no other double's is a double or stands exactly between two: an angle
//! that is a double and not 0 is a fraction, and by the theorem of Lindemann
//! and Weierstrass the sine and the cosine of a fraction that is not 0 are
//! transcendental, so neither is a fraction, as a double and a tie both are.
//! So a way that narrows its error must settle every other angle.
//!
//! **Quickly.** In whole numbers of fixed width and no heap ([`approached`]).
//! An angle at most the double under a quarter of pi is its own reduced
//! angle, exactly. Any other is multiplied by 320 binary digits of 2/pi, read
//! from a table at the angle's own place, so that an angle of any size keeps
//! 256 digits of its fraction of a quarter turn; the fraction is folded to at
//! most a half and multiplied by a half of pi. Then one series of seventeen
//! terms in the angle's square, the sine's or the cosine's as the quarter
//! turns say, in units of 2^-127, every truncation counted into a bound.
//! Where the bound leaves one double, that is the answer; it nearly always
//! does.
//!
//! **Patiently.** The same in whole numbers as wide as it takes, by series
//! alone and no table ([`by_series`], over `wide.rs`): a half of pi by
//! Machin's formula, the angle's remainder by it by long division, the fold,
//! and the series, the width doubling until the bound leaves one double.
//!
//! An infinity and a NaN have no sine and no cosine: each answers a NaN, which
//! the library turns into `#NUM!`.

use core::cmp::Ordering;

use super::power::{high, parts, settled_quickly, Parts, Way, WIDEST};
use super::sine_tables::{COSINE_SERIES, HALF_PI, SINE_SERIES, TWO_OVER_PI};
use super::wide::{self, nearest, settled, Wide};

/// Which of the two is asked.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Wave {
    Sine,
    Cosine,
}

/// 2^-26, under which a sine is its angle.
const SINE_ITS_ANGLE: f64 = 1.0 / 67_108_864.0;

/// 2^-27, under which a cosine is 1.
const COSINE_ONE: f64 = 1.0 / 134_217_728.0;

/// The sine of an angle in radians: the double nearest it.
pub(crate) fn sin(x: f64) -> f64 {
    if !x.is_finite() {
        return f64::NAN;
    }
    // Under 2^-26 the sine is its angle, a zero's sign with it. The sine of a
    // positive x is under x and over x - x^3/6, which is x less under
    // 2^-54.5 of itself; and the number halfway to the double under x is x
    // less at least 2^-54 of itself, a double's spacing being 2^-53 of it at
    // the least and a subnormal's more. So the sine is nearer x than any
    // other double. The ways answer the same, which the tests ask of them.
    if x.abs() < SINE_ITS_ANGLE {
        return x;
    }
    let (z, _) = ways(Way::Quickly, Wave::Sine, parts(x.abs()));
    if x < 0.0 {
        -z
    } else {
        z
    }
}

/// The cosine of an angle in radians: the double nearest it.
pub(crate) fn cos(x: f64) -> f64 {
    if !x.is_finite() {
        return f64::NAN;
    }
    // Under 2^-27 the cosine is 1: it is at most 1 and over 1 - x^2/2, which
    // is over 1 - 2^-55, and the number halfway from 1 to the double under it
    // is 1 - 2^-54. The ways answer the same.
    if x.abs() < COSINE_ONE {
        return 1.0;
    }
    ways(Way::Quickly, Wave::Cosine, parts(x.abs())).0
}

/// The width the patient way begins at, in limbs.
const NARROWEST: usize = 4;

/// The sine or the cosine of a positive angle by the ways from `first` on,
/// and the way that answered: the first, but for the tests, which ask the
/// patient way what the quick one answered. There is no exact way and no
/// brief one, so either asked for is the quick way.
///
/// The claim has two parts, as the power's has (`power::WIDEST`). That no
/// sine or cosine of a double but 0's is a double or a tie is proven, and
/// every answer given short of the widest width is certified by its own
/// bound, which leaves one double. That no angle needs more than the widest
/// width is a judgment, which no theorem makes: the theorem says a sine
/// stands off every tie and not by how much. Were the answers scattered as
/// dice scatter, the quick way's bound would leave two doubles open for one
/// angle in some 2^70, and the doubles are 2^64: more likely than not no
/// double at all asks the patient way, whose first width is twice the quick
/// way's and whose widest is 4,096 bits. The nearest to a tie met, the cosine
/// of the double nearest the root of 2 over 2^27, is within 2^-54 of its
/// answer's last place of one, and the quick way settles it (`sine_held.rs`).
/// An angle the widest could not settle would be answered by the double
/// nearest the digits it had there, one of the two doubles beside the true
/// value, under [`Way::Tied`], the power's word for its end, though no tie is
/// there to fall on.
pub(crate) fn ways(first: Way, wave: Wave, x: Parts) -> (f64, Way) {
    if matches!(first, Way::Exactly | Way::Briefly | Way::Quickly) {
        if let Some(z) = quickly(wave, x) {
            return (z, Way::Quickly);
        }
    }
    let limbs = match first {
        Way::Patiently(limbs) => limbs,
        _ => NARROWEST,
    };
    widening(wave, x, limbs, WIDEST)
}

/// The patient way from a width on, the width doubling until its bound leaves
/// one double, and at the widest the double nearest the digits it has there.
/// The widest is [`WIDEST`] but for the tests, which give a narrow one to see
/// the widths double and the end answer, no angle known reaching either.
pub(crate) fn widening(wave: Wave, x: Parts, mut limbs: usize, widest: usize) -> (f64, Way) {
    loop {
        let near = by_series(wave, x, limbs);
        if let Some(z) = settled(&near.digits, near.place, near.error) {
            return (signed(z, near.negative), Way::Patiently(limbs));
        }
        if limbs >= widest {
            let z = nearest(&near.digits, near.place);
            return (signed(z, near.negative), Way::Tied);
        }
        limbs *= 2;
    }
}

fn signed(z: f64, negative: bool) -> f64 {
    if negative {
        -z
    } else {
        z
    }
}

/// A sine or a cosine as a way has it: `digits × 2^place` in size, within
/// `error` units of the digits, whether it is negative, and which of the two
/// the reduced angle's quarter turns made of it.
#[derive(Debug)]
pub(crate) struct Near<D> {
    // Which of the two, the tests alone read: each kind's bound is measured
    // apart.
    #[allow(dead_code)]
    pub(crate) wave: Wave,
    pub(crate) negative: bool,
    pub(crate) place: i64,
    pub(crate) digits: D,
    pub(crate) error: u128,
}

/// The digits of the double under a quarter of pi, whose place is -53: a
/// quarter of pi's first fifty-three binary digits.
pub(crate) const QUARTER: u64 = 0x19_21fb_5444_2d18;

/// Whether an angle is its own reduced angle: at most the double under a
/// quarter of pi.
fn within_a_quarter(x: Parts) -> bool {
    x.place < -53 || (x.place == -53 && x.digits <= QUARTER)
}

/// What an angle's sine or cosine comes to after `quarter` quarter turns and
/// a reduced angle a, measured on from the last of them or, where `back`,
/// back from it: the sine of a or its cosine, and whether it is negative.
///
/// sin(a + n·pi/2) is sin a, cos a, -sin a and -cos a as n is 0, 1, 2 and 3,
/// and cos(a + n·pi/2) is cos a, -sin a, -cos a and sin a. An angle measured
/// back is -a, whose sine is the sine's negative and whose cosine is the same.
fn turned(wave: Wave, quarter: u8, back: bool) -> (Wave, bool) {
    match (wave, quarter & 3) {
        (Wave::Sine, 0) => (Wave::Sine, back),
        (Wave::Sine, 1) => (Wave::Cosine, false),
        (Wave::Sine, 2) => (Wave::Sine, !back),
        (Wave::Sine, _) => (Wave::Cosine, true),
        (Wave::Cosine, 0) => (Wave::Cosine, false),
        (Wave::Cosine, 1) => (Wave::Sine, !back),
        (Wave::Cosine, 2) => (Wave::Cosine, true),
        (Wave::Cosine, _) => (Wave::Sine, back),
    }
}

/// A reduced angle as the quick way has it: `digits × 2^(-128 - zeros)`, the
/// digits of 128 bits with the top one set, after `quarter` quarter turns,
/// measured back from the last of them where `back`.
struct Reduced {
    digits: u128,
    zeros: i64,
    quarter: u8,
    back: bool,
}

/// An angle past the double under a quarter of pi, reduced. Nothing where its
/// fraction of a quarter turn begins with more than 120 zeros, past which the
/// bound below is not counted; no double comes near that, the nearest any
/// comes to a multiple of a quarter turn leaving some sixty.
///
/// The angle is d × 2^p, and 2/pi is 0.b1 b2 b3 and so on in binary digits.
/// The digits before b(p-1) make whole multiples of four quarter turns, which
/// turn nothing, so a window of 320 digits is read from there, or from b1 for
/// an angle under 4. The product d × window has its point 318 bits up, or
/// 320 - p for an angle under 4: the two bits over the point are the quarter
/// turns, and the 256 under it the fraction of one, short of the true
/// fraction by under a unit for what the product holds below them, and by
/// under 2^-9 of one more for the digits of 2/pi past the window, all of which
/// come to under 2^(53 - 318) of a quarter turn.
///
/// A fraction of a half or more is folded: 1 less it, measured back from the
/// next quarter turn. Its leading zeros z are moved out and its top 128 bits
/// kept, within 1.004 units of the true ones while z is at most 120. Times a
/// half of pi, which the table has to within half a unit of 2^-127, the
/// product's top 128 bits are the angle, in units of 2^(-128 - z) where the
/// product is moved up a bit to fill them and of 2^(-127 - z) where it is
/// not: within 3.6 units of the true angle in the first case and 2.3 in the
/// second, counted as four.
fn reduced(x: Parts) -> Option<Reduced> {
    let place = i64::from(x.place);
    debug_assert!(place >= -53);
    // The window: 320 digits of 2/pi from the first that turns anything.
    let start = (place - 2).max(0) as usize;
    let (limb, bits) = (start / 64, start % 64);
    let mut window = [0u64; 5];
    for (k, digits) in window.iter_mut().enumerate() {
        *digits = if bits == 0 {
            TWO_OVER_PI[limb + k]
        } else {
            (TWO_OVER_PI[limb + k] << bits) | (TWO_OVER_PI[limb + k + 1] >> (64 - bits))
        };
    }
    // The angle's digits times the window, least limb first.
    let mut product = [0u64; 6];
    let mut carry = 0u64;
    for (k, &digits) in window.iter().rev().enumerate() {
        let part = u128::from(digits) * u128::from(x.digits) + u128::from(carry);
        product[k] = part as u64;
        carry = (part >> 64) as u64;
    }
    product[5] = carry;
    let point = (start as i64 + 320 - place) as usize;
    let quarter = (wide::field(&product, point) & 3) as u8;
    let low = u128::from(wide::field(&product, point - 256))
        | (u128::from(wide::field(&product, point - 192)) << 64);
    let top = u128::from(wide::field(&product, point - 128))
        | (u128::from(wide::field(&product, point - 64)) << 64);
    // A half or more: 1 less the fraction, back from the next quarter turn.
    let back = top >> 127 == 1;
    let (top, low, quarter) = if back {
        let borrowed = u128::from(low == 0);
        (
            (!top).wrapping_add(borrowed),
            low.wrapping_neg(),
            quarter + 1,
        )
    } else {
        (top, low, quarter)
    };
    if top == 0 {
        return None;
    }
    let zeros = top.leading_zeros();
    if zeros > 120 {
        return None;
    }
    let fraction = if zeros == 0 {
        top
    } else {
        (top << zeros) | (low >> (128 - zeros))
    };
    // Times a half of pi: from 0.785 to 1.571 of 2^127, so its top bit is
    // set or the one under it is.
    let angle = high(fraction, HALF_PI);
    let (digits, zeros) = if angle >> 127 == 1 {
        (angle, i64::from(zeros) - 1)
    } else {
        let under = fraction.wrapping_mul(HALF_PI) >> 127;
        ((angle << 1) | under, i64::from(zeros))
    };
    debug_assert!(zeros >= 0 && digits >> 127 == 1);
    Some(Reduced {
        digits,
        zeros,
        quarter,
        back,
    })
}

/// A series of seventeen terms in an angle's square by Horner's rule: the
/// terms in units of 2^-127, the square in units of 2^-128, each term less
/// the square times what follows it.
fn series(terms: &[u128; 17], square: u128) -> u128 {
    let mut sum = terms[16];
    for term in terms[..16].iter().rev() {
        sum = term - high(sum, square);
    }
    sum
}

/// The quick way's approach: the sine or the cosine in whole numbers of fixed
/// width, to a bound it counts.
///
/// The reduced angle is a = m × 2^(-128 - z), m of 128 bits with its top one
/// set: exactly, for an angle within a quarter of pi, and to within four units
/// of m for one that was reduced ([`reduced`]). Its square in units of 2^-128
/// is short by under a unit. The series is seventeen terms in units of 2^-127:
/// each step drops under a unit and rounds its term by half of one, and a
/// step's error reaches the next times the square, which is under 5/8, so the
/// sum is within four units of the series of the square it was given. The
/// square's own unit moves the sine's series by under a twelfth of a unit and
/// the cosine's by under a quarter, and the terms left out are under a
/// thousandth.
///
/// The sine is a times its series, in units of 2^(-127 - z): the product drops
/// under a unit, the series' error comes through at under itself, a being
/// under 1, and each unit m is off moves the sine by at most half a unit. So
/// an exact angle's sine is within 5.1 units, counted as 6, and a reduced
/// one's within 7.1, counted as 8. The cosine is its series, in units of
/// 2^-127: within 4.3 units for an exact angle, counted as 5, and each unit m
/// is off moves it by under 0.36, its slope being under 0.71 and m's unit at
/// most half of its own: within 5.7 for a reduced one, counted as 6.
pub(crate) fn approached(wave: Wave, x: Parts) -> Option<Near<u128>> {
    let (angle, exact) = if within_a_quarter(x) {
        let angle = Reduced {
            digits: u128::from(x.digits) << 75,
            zeros: -(i64::from(x.place) + 53),
            quarter: 0,
            back: false,
        };
        (angle, true)
    } else {
        (reduced(x)?, false)
    };
    let shift = 2 * angle.zeros;
    let square = if shift < 128 {
        high(angle.digits, angle.digits) >> shift
    } else {
        0
    };
    let (wave, negative) = turned(wave, angle.quarter, angle.back);
    Some(match wave {
        Wave::Sine => Near {
            wave,
            negative,
            place: -127 - angle.zeros,
            digits: high(angle.digits, series(&SINE_SERIES, square)),
            error: if exact { 6 } else { 8 },
        },
        Wave::Cosine => Near {
            wave,
            negative,
            place: -127,
            digits: series(&COSINE_SERIES, square),
            error: if exact { 5 } else { 6 },
        },
    })
}

/// The quick way: its approach, where the bound leaves one double.
fn quickly(wave: Wave, x: Parts) -> Option<f64> {
    let near = approached(wave, x)?;
    let z = settled_quickly(near.digits, near.place, near.error)?;
    Some(signed(z, near.negative))
}

/// `v × 2^shift` as a number of `n` limbs of fraction, what falls under a unit
/// dropped; the number is under 1.
fn placed(v: u128, shift: i64, n: usize) -> Wide {
    let mut out = vec![0u64; n + 1];
    if shift <= -128 {
        return out;
    }
    if shift < 0 {
        let v = v >> -shift;
        out[0] = v as u64;
        out[1] = (v >> 64) as u64;
        return out;
    }
    let (limbs, bits) = ((shift / 64) as usize, (shift % 64) as u32);
    for (i, limb) in [v as u64, (v >> 64) as u64].into_iter().enumerate() {
        if limb == 0 {
            continue;
        }
        out[limbs + i] |= limb << bits;
        if bits != 0 && limb >> (64 - bits) != 0 {
            out[limbs + i + 1] |= limb >> (64 - bits);
        }
    }
    out
}

/// The patient way's approach, in numbers of `n` limbs of fraction: the sine
/// or the cosine by series alone.
///
/// An angle within a quarter of pi is d × 2^p exactly. Its square is placed
/// in the limbs, short by under a unit, which moves the sine's series by
/// under a sixth of one and the cosine's by under a half. The sine is the
/// series times d, in units 2^p of the limbs': off by d times the series'
/// bound and one. The cosine is its series, off by the series' bound and one.
///
/// Any other angle is divided by a half of pi, which is taken to as many
/// limbs more as hold the angle's whole part and sixteen bits over. The
/// angle's digits stand with those limbs under them, less fifty-three bits,
/// and are doubled once for each bit of the angle's place past that, a half
/// of pi taken out wherever it goes: what is left is the remainder, and the
/// last two bits of the count the quarter turns. The count is under 2^(p+53),
/// so the remainder is off by under that many of a half of pi's errors, which
/// the limbs more put under a unit of the limbs asked for, to the 65,536th of
/// the error and one; a remainder past half of a half of pi is folded, taken
/// from it, for one more of its errors, which the count's bound holds too;
/// and the cut to the limbs asked for drops under a unit. So the reduced
/// angle a is off by the error's part and two, and so is its sine at the
/// most, and its cosine by less. The square of the a that was computed is
/// short by under a unit, and the sine of that a is a times its series: off
/// by the series' bound and two, for the two products. Its cosine is its
/// series: off by the series' bound and one.
pub(crate) fn by_series(wave: Wave, x: Parts, n: usize) -> Near<Wide> {
    let width = 64 * n as i64;
    let place = i64::from(x.place);
    if within_a_quarter(x) {
        let square = placed(
            u128::from(x.digits) * u128::from(x.digits),
            width + 2 * place,
            n,
        );
        return match wave {
            Wave::Sine => {
                let (mut digits, short) = wide::sine_series(&square);
                let carry = wide::times_small(&mut digits, x.digits);
                debug_assert_eq!(carry, 0);
                Near {
                    wave,
                    negative: false,
                    place: place - width,
                    digits,
                    error: u128::from(short + 1) * u128::from(x.digits),
                }
            }
            Wave::Cosine => {
                let (digits, short) = wide::cosine_series(&square);
                Near {
                    wave,
                    negative: false,
                    place: -width,
                    digits,
                    error: u128::from(short + 1),
                }
            }
        };
    }
    let steps = (place + 53) as usize;
    let more = (steps + 16).div_ceil(64);
    let (half, half_off) = wide::half_pi(n + more);
    // The angle's digits over 2^53, in the limbs of the half of pi: under 1.
    let mut rest = vec![0u64; n + more + 1];
    rest[n + more - 1] = x.digits << 11;
    let mut quarter = 0u8;
    for _ in 0..steps {
        wide::up(&mut rest, 1);
        quarter = (quarter << 1) & 3;
        if wide::order(&rest, &half) != Ordering::Less {
            wide::take(&mut rest, &half);
            quarter |= 1;
        }
    }
    // Past half of a half of pi: the rest of it, back from the next turn.
    let mut twice = rest.clone();
    wide::up(&mut twice, 1);
    let back = wide::order(&twice, &half) == Ordering::Greater;
    if back {
        let mut folded = half.clone();
        wide::take(&mut folded, &rest);
        rest = folded;
        quarter += 1;
    }
    let angle = rest[more..].to_vec();
    let off = (u128::from(half_off) >> (64 * more - steps)) + 2;
    let square = wide::times(&angle, &angle);
    let (wave, negative) = turned(wave, quarter, back);
    match wave {
        Wave::Sine => {
            let (series, short) = wide::sine_series(&square);
            Near {
                wave,
                negative,
                place: -width,
                digits: wide::times(&angle, &series),
                error: u128::from(short) + off + 2,
            }
        }
        Wave::Cosine => {
            let (digits, short) = wide::cosine_series(&square);
            Near {
                wave,
                negative,
                place: -width,
                digits,
                error: u128::from(short) + off + 1,
            }
        }
    }
}
