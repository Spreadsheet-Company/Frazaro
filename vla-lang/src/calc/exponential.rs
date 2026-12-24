//! e to a number and the logarithms, correctly rounded (KERNEL.77's fourth
//! slice): `EXP`, `LN`, `LOG10` and `LOG` to a base each answer the double
//! nearest their true value, a tie going to the even double, by the power's
//! kernel (`power.rs` over `wide.rs`). What of the claim is proven and what
//! is judged is said here as it is at `power::WIDEST`.
//!
//! **What is proven.** e to a rational number other than 0 is no rational
//! number, and neither is the natural logarithm of a rational number other
//! than 1: both are transcendental (the theorem of Lindemann and
//! Weierstrass). A double is a rational number, and so is the number halfway
//! between two doubles. So `exp(0) = 1` and `ln(1) = 0` are those two
//! functions' only exact answers, and no other answer of theirs is a double
//! or a tie. A logarithm to a base, of rational numbers, is a rational number
//! or a transcendental one (the theorem of Gelfond and Schneider), and the
//! rational ones are found in whole numbers ([`rational`]): with the number
//! m·2^e and the base n·2^f, m and n odd, the logarithm is u/v exactly where
//! m = g^u, n = g^v and e·v = f·u, or e/f where both are powers of two, and
//! is rational nowhere else. It is then answered by one division of two small
//! whole numbers, which IEEE 754 rounds to the nearest double. The logarithm
//! to the base 10 is rational at the powers of ten a double holds, 1 to
//! 10^22, and there alone.
//!
//! **What is certified.** Every other answer comes from a way that
//! approaches, with a bound that travels with the value, and is given only
//! where the bound leaves one double ([`settled`]). Quickly, in whole numbers
//! of fixed width from the quick power's two halves, to about 2^-120 of the
//! answer; patiently, in whole numbers as wide as it takes, by series alone,
//! the width doubling from four limbs to `power::WIDEST`.
//!
//! **What is judged.** That no answer needs more than the widest is a
//! judgment, which no theorem makes, as it is for the power. The nearest to a
//! tie met is a logarithm to a base, both beside 1, 2^-154 of the answer off
//! one, settled at the first width (`exponential_held.rs`). An answer the
//! widest could not settle would be the double nearest the digits it had,
//! which is one of the two doubles beside the true value ([`Way::Judged`]).
//!
//! The values that have no such answer, a NaN, an infinity, a zero, a
//! negative number, are answered as C's `exp`, `log` and `log10` answer them,
//! and a logarithm to a base as IEEE 754 divides what C answers for the two
//! natural logarithms; `library.rs` turns them into Excel's errors. An answer
//! that is nothing is +0 and never a negative zero: the true value 0 has no
//! sign, so the logarithm of 1 is +0 to a base under 1 as to one over it.

use super::power::{
    e_to_the, high, logarithm, natural, parts, settled_quickly, two_to_the, Approached, Logarithm,
    Natural, Parts, WIDEST,
};
use super::power_tables::{LOG10_OF_TWO, LOG2_OF_E, LOG_OF_TWO};
use super::wide::{self, nearest, settled, Wide};

/// The ways, in the order they are asked.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Way {
    /// In whole numbers: a logarithm that is a rational number.
    Exactly,
    Quickly,
    /// At a width in limbs.
    Patiently(usize),
    /// At the widest, its bound still leaving two doubles: the one nearest
    /// the digits it had.
    Judged,
}

/// The width the patient way begins at, in limbs.
const NARROWEST: usize = 4;

/// Under this in size, 2^-54, e to a number is 1.
///
/// For x from 0 up to it, e^x is under 1 + x + x^2, which is under 1 + 2^-53,
/// the number halfway from 1 to the double above it. For x from 0 down to it,
/// e^x is over 1 + x, which is over 1 - 2^-54, the number halfway from 1 to
/// the double below it. So the double nearest e^x is 1.
const TINY: f64 = f64::EPSILON / 4.0;

/// From this in size, 2^10, e to a number is past the doubles: e is over 2,
/// so e^1024 is over 2^1024, past the greatest of them; and e^4 is over 32, so
/// e^-1024 is under 2^-1280, far under 2^-1075, half the least of them.
const FAR: f64 = 1024.0;

/// e to `x`: the double nearest it.
pub(crate) fn exp(x: f64) -> f64 {
    if x.is_nan() {
        return f64::NAN;
    }
    // e to nothing is 1, the one answer that is exact.
    if x == 0.0 {
        return 1.0;
    }
    let size = x.abs();
    if size < TINY {
        return 1.0;
    }
    if size >= FAR {
        return if x < 0.0 { 0.0 } else { f64::INFINITY };
    }
    exp_by(Way::Quickly, x).0
}

/// The natural logarithm of `x`: the double nearest it.
pub(crate) fn ln(x: f64) -> f64 {
    match stand_in(x) {
        Some(z) => z,
        None => ln_by(Way::Quickly, x).0,
    }
}

/// The logarithm of `x` to the base 10: the double nearest it.
pub(crate) fn log10(x: f64) -> f64 {
    match stand_in(x) {
        Some(z) => z,
        None => log10_by(Way::Exactly, x).0,
    }
}

/// The logarithm of `x` to a base: the double nearest it.
pub(crate) fn log(x: f64, base: f64) -> f64 {
    let (top, bottom) = (stand_in(x), stand_in(base));
    if top.is_some() || bottom.is_some() {
        // A quotient of what C answers for the two natural logarithms, to
        // which one that is an ordinary number brings its sign alone. A
        // quotient that is nothing is 0 and has no sign: the logarithm of 1
        // is nothing to every base that has a logarithm, whichever side of 1
        // the base is on, and dividing it by a negative would sign it.
        let sign = |v: f64| if v < 1.0 { -1.0 } else { 1.0 };
        let quotient = top.unwrap_or_else(|| sign(x)) / bottom.unwrap_or_else(|| sign(base));
        return if quotient == 0.0 { 0.0 } else { quotient };
    }
    if base == 10.0 {
        return log10_by(Way::Exactly, x).0;
    }
    log_by(Way::Exactly, x, base).0
}

/// What a natural logarithm that is no finite number other than 0 is, as C
/// answers it: NaN for a NaN and for a negative number, an infinity for 0 and
/// for infinity, and 0 for 1, the one answer that is exact; nothing for every
/// other number, which the ways answer.
fn stand_in(x: f64) -> Option<f64> {
    if x.is_nan() || x < 0.0 {
        Some(f64::NAN)
    } else if x == 0.0 {
        Some(f64::NEG_INFINITY)
    } else if x == f64::INFINITY {
        Some(f64::INFINITY)
    } else if x == 1.0 {
        Some(0.0)
    } else {
        None
    }
}

/// Whether a positive double is under 1, where its logarithm is negative.
fn under_one(x: Parts) -> bool {
    x.place < -52
}

fn signed(z: f64, negative: bool) -> f64 {
    if negative {
        -z
    } else {
        z
    }
}

/// What the quick way's approach settles, where its bound leaves one double.
fn quick(near: Approached<u128>) -> Option<f64> {
    match near {
        Approached::Over => Some(f64::INFINITY),
        Approached::Under => Some(0.0),
        Approached::Near {
            place,
            digits,
            error,
        } => settled_quickly(digits, place, error),
    }
}

/// The patient way: an approach asked at widths doubling from the first, until
/// its bound leaves one double; at the widest, the double nearest its digits.
/// The first width is the way's own, or the narrowest; the widest is
/// `power::WIDEST` but for the tests, which hold the last answer by a lesser.
pub(crate) fn patiently(
    first: Way,
    widest: usize,
    approach: impl Fn(usize) -> Approached<Wide>,
) -> (f64, Way) {
    let mut limbs = match first {
        Way::Patiently(limbs) => limbs,
        _ => NARROWEST,
    };
    loop {
        match approach(limbs) {
            Approached::Over => return (f64::INFINITY, Way::Patiently(limbs)),
            Approached::Under => return (0.0, Way::Patiently(limbs)),
            Approached::Near {
                place,
                digits,
                error,
            } => {
                if let Some(z) = settled(&digits, place, error) {
                    return (z, Way::Patiently(limbs));
                }
                if limbs >= widest {
                    return (nearest(&digits, place), Way::Judged);
                }
            }
        }
        limbs *= 2;
    }
}

/// e to a finite number that is not 0, by the ways from `first` on, and the
/// way that answered: the quick way first, but for the tests, which ask the
/// patient way what the quick one answered.
pub(crate) fn exp_by(first: Way, x: f64) -> (f64, Way) {
    let (size, down) = (parts(x.abs()), x < 0.0);
    if matches!(first, Way::Exactly | Way::Quickly) {
        if let Some(z) = exp_approached(size, down).and_then(quick) {
            return (z, Way::Quickly);
        }
    }
    patiently(first, WIDEST, |n| exp_raised(size, down, n))
}

/// The quick way's e to a number, its size's parts and whether it is
/// negative: 2 to the number times the logarithm of e to the base 2, by the
/// quick power's second half. Nothing for a number of 2^11 or more, which
/// the count below does not cover and [`exp`] has answered before it asks.
///
/// The logarithm of e is the table's, within half a unit of 2^-189, which is
/// 2^-190. Times a number under 2^11, whose digits are under 2^53 at a place
/// of -42 or less, that is under 2^-179: nothing of a unit of 2^-128. The
/// half counts it so: the unit handed on as `loose`, times digits under 2^53
/// and moved down 103 places or more, is nothing. So the product is known to
/// within the two units its moves drop, and the answer, in units of 2^-126
/// of a number from 1 to 2, to within 6: about 2^-123 of it.
pub(crate) fn exp_approached(size: Parts, down: bool) -> Option<Approached<u128>> {
    if size.place > -42 {
        return None;
    }
    let log = Logarithm {
        size: [LOG2_OF_E[0], LOG2_OF_E[1], LOG2_OF_E[2], 0],
        negative: false,
        loose: 1,
    };
    two_to_the(log, size, down)
}

/// The patient way's e to a number, in numbers of `n` limbs of fraction: the
/// patient power's second half, of a logarithm that is 1 exactly.
pub(crate) fn exp_raised(size: Parts, down: bool, n: usize) -> Approached<Wide> {
    let one = Natural {
        size: wide::whole(n, 1),
        negative: false,
        short: 0,
    };
    e_to_the(one, size, down, wide::log_two(n))
}

/// The natural logarithm of a positive finite number that is not 1, by the
/// ways from `first` on, and the way that answered.
pub(crate) fn ln_by(first: Way, x: f64) -> (f64, Way) {
    let x = parts(x);
    let negative = under_one(x);
    if matches!(first, Way::Exactly | Way::Quickly) {
        if let Some(z) = quick(ln_approached(x)) {
            return (signed(z, negative), Way::Quickly);
        }
    }
    let (z, way) = patiently(first, WIDEST, |n| ln_raised(x, n));
    (signed(z, negative), way)
}

/// The logarithm to the base 10 of a positive finite number that is not 1, by
/// the ways from `first` on, and the way that answered.
pub(crate) fn log10_by(first: Way, x: f64) -> (f64, Way) {
    let (x, ten) = (parts(x), parts(10.0));
    if first == Way::Exactly {
        if let Some((over, under)) = rational(x, ten) {
            return (over as f64 / under as f64, Way::Exactly);
        }
    }
    let negative = under_one(x);
    if matches!(first, Way::Exactly | Way::Quickly) {
        if let Some(z) = quick(log10_approached(x)) {
            return (signed(z, negative), Way::Quickly);
        }
    }
    let (z, way) = patiently(first, WIDEST, |n| log_raised(x, ten, n));
    (signed(z, negative), way)
}

/// The logarithm of a positive finite number that is not 1 to a base that is
/// one too, by the ways from `first` on, and the way that answered.
pub(crate) fn log_by(first: Way, x: f64, base: f64) -> (f64, Way) {
    let (x, base) = (parts(x), parts(base));
    if first == Way::Exactly {
        if let Some((over, under)) = rational(x, base) {
            return (over as f64 / under as f64, Way::Exactly);
        }
    }
    let negative = under_one(x) != under_one(base);
    if matches!(first, Way::Exactly | Way::Quickly) {
        if let Some(z) = quick(log_approached(x, base)) {
            return (signed(z, negative), Way::Quickly);
        }
    }
    let (z, way) = patiently(first, WIDEST, |n| log_raised(x, base, n));
    (signed(z, negative), way)
}

/// A positive double as an odd whole number times a power of two.
fn odd(x: Parts) -> (u64, i64) {
    let zeros = x.digits.trailing_zeros();
    (x.digits >> zeros, i64::from(x.place) + i64::from(zeros))
}

/// How many times a whole number over 1 is multiplied to make one of its
/// whole powers.
fn count(mut power: u64, root: u64) -> i64 {
    let mut times = 0;
    while power > 1 {
        debug_assert_eq!(power % root, 0);
        power /= root;
        times += 1;
    }
    times
}

/// A logarithm that is a rational number, as the two whole numbers it is one
/// over the other; nothing where it is no rational number. The number and the
/// base are positive and finite, and the base is not 1.
///
/// With the number m·2^e and the base n·2^f, m and n odd, the logarithm is
/// p/q exactly where the number to the q is the base to the p: m^q = n^p and
/// e·q = f·p. Where m and n are both 1 that is e/f. Where one alone is 1
/// there is no such pair, but for the number 1, whose logarithm is 0. Where
/// neither is, whole numbers factor in one way alone, so m^q = n^p asks m and
/// n to be whole powers of one whole number, g^u and g^v, and p/q to be u/v;
/// the root g is found by division, as Euclid finds a common measure, the
/// greater of the two over the lesser until they are one number or do not
/// divide. An odd number under 2^53 is at most a 33rd power, 3^34 being past
/// it.
pub(crate) fn rational(x: Parts, base: Parts) -> Option<(i64, i64)> {
    let (m, e) = odd(x);
    let (n, f) = odd(base);
    if m == 1 && e == 0 {
        return Some((0, 1));
    }
    if m == 1 && n == 1 {
        return Some((e, f));
    }
    if m == 1 || n == 1 {
        return None;
    }
    let (mut greater, mut lesser) = (m, n);
    while greater != lesser {
        if greater < lesser {
            core::mem::swap(&mut greater, &mut lesser);
        }
        if greater % lesser != 0 {
            return None;
        }
        greater /= lesser;
    }
    let (u, v) = (count(m, lesser), count(n, lesser));
    (e * v == f * u).then_some((u, v))
}

/// The top 128 bits of a quick logarithm's size, how many bits were cut from
/// under them, and the units of those 128 bits the size may be off by: the
/// logarithm's own error moved down, rounded up, and the unit the cut drops.
///
/// A logarithm to the base 2 that is not nothing is at least 2^-53 in size,
/// 2^136 units of 2^-189, so there are 128 bits to take and the top one is
/// set.
fn leading(log: Logarithm) -> (u128, i64, u128) {
    let length = wide::length(&log.size);
    debug_assert!(length > 128);
    let cut = length - 128;
    let top = (u128::from(wide::field(&log.size, cut + 64)) << 64)
        | u128::from(wide::field(&log.size, cut));
    (top, cut as i64, (log.loose >> cut) + 2)
}

/// A quick logarithm to the base 2 times a constant under 1, the constant in
/// units of 2^-`units` to the nearest: a logarithm to another base.
///
/// The top 128 bits, off by under `off` of their units, times a constant
/// under 1 are off by under that; the constant's half unit times a number
/// under 2^128 adds under a half; and the product rounded down drops under a
/// unit: `off + 2` in all. The quick logarithm is within about 2^-125.5 of
/// itself, so `off` is under 8 and the answer good to about 2^-123.
fn scaled(log: Logarithm, constant: u128, units: i64) -> Approached<u128> {
    let (top, cut, off) = leading(log);
    Approached::Near {
        place: cut - 189 + 128 - units,
        digits: high(top, constant),
        error: off + 2,
    }
}

/// The quick way's natural logarithm, its size: the logarithm to the base 2
/// ([`logarithm`]) times the logarithm of 2.
pub(crate) fn ln_approached(x: Parts) -> Approached<u128> {
    scaled(logarithm(x), LOG_OF_TWO, 128)
}

/// The quick way's logarithm to the base 10, its size: the logarithm to the
/// base 2 times that of 2 to the base 10.
pub(crate) fn log10_approached(x: Parts) -> Approached<u128> {
    scaled(logarithm(x), LOG10_OF_TWO, 129)
}

/// `a × 2^127 ÷ b`, rounded down, for two numbers with their top bits set: a
/// number under 2^128, found as a division is done on paper, in two digits
/// of 2^64 ([`digit`]). The dividend is a's top 127 bits over its last bit
/// and 127 of nothing, and its top half is under b, so each digit is one.
pub(crate) fn quotient(a: u128, b: u128) -> u128 {
    debug_assert!(a >> 127 == 1 && b >> 127 == 1);
    let (top, bottom) = (a >> 1, (a & 1) << 127);
    let (first, left) = digit(top, (bottom >> 64) as u64, b);
    let (second, _) = digit(left, bottom as u64, b);
    (u128::from(first) << 64) | u128::from(second)
}

/// One digit of a division on paper: `(left × 2^64 + next) ÷ b`, rounded down,
/// and what is left of it, for a divisor whose top bit is set and a `left`
/// under it, so that the digit is under 2^64.
///
/// The digit is guessed from `left` over the divisor's top digit, at most
/// 2^64 - 1. The guess is never under the digit, and what the guess leaves is
/// counted exactly from the divisor's two digits: `spare × 2^64 + next`, less
/// the guess times the bottom digit. While that is under nothing the guess is
/// one too great. It is too great by 2 at most, the divisor's top bit being
/// set (Knuth, The Art of Computer Programming, 4.3.1, theorem B), and a
/// `spare` of 2^64 or more is over any such product, which ends the count.
fn digit(left: u128, next: u64, b: u128) -> (u64, u128) {
    debug_assert!(left < b && b >> 127 == 1);
    let (top, bottom) = (b >> 64, b & u128::from(u64::MAX));
    let mut guess = (left / top).min(u128::from(u64::MAX));
    let mut spare = left - guess * top;
    while spare >> 64 == 0 && guess * bottom > ((spare << 64) | u128::from(next)) {
        guess -= 1;
        spare += top;
    }
    // What is left is under the divisor, so 128 bits of the subtraction are it.
    let taken = ((left << 64) | u128::from(next)).wrapping_sub(guess.wrapping_mul(b));
    debug_assert!(taken < b);
    (guess as u64, taken)
}

/// The quick way's logarithm to a base, its size: one logarithm to the base 2
/// over another.
///
/// Each one's top 128 bits a, b are off by under `off` units ([`leading`]).
/// The quotient q = a·2^127 ÷ b, rounded down, is off from the true one by
/// under (2^127·off_a + (q + 1)·off_b) ÷ (b - off_b) and the unit the
/// division drops; b is at least 2^127, off_b under 2^49 and q under 2^128,
/// so that is under 2·off_a + 4·off_b + 1. Both logarithms keep their bound
/// relative to themselves beside 1, so a base beside 1 and a number beside 1
/// are as near as any other: about 2^-120 of the answer.
pub(crate) fn log_approached(x: Parts, base: Parts) -> Approached<u128> {
    let (top, top_cut, top_off) = leading(logarithm(x));
    let (bottom, bottom_cut, bottom_off) = leading(logarithm(base));
    Approached::Near {
        place: top_cut - bottom_cut - 127,
        digits: quotient(top, bottom),
        error: 2 * top_off + 4 * bottom_off + 1,
    }
}

/// The patient way's natural logarithm, its size in numbers of `n` limbs of
/// fraction: the patient power's first half, with its bound.
pub(crate) fn ln_raised(x: Parts, n: usize) -> Approached<Wide> {
    let log = natural(x, &wide::log_two(n));
    Approached::Near {
        place: -64 * n as i64,
        digits: log.size,
        error: log.short,
    }
}

/// `v × 2^places`, rounded up; nothing where it is past 128 bits.
fn moved(v: u128, places: i64) -> Option<u128> {
    if places >= 0 {
        let places = u32::try_from(places).ok().filter(|&p| p < 128)?;
        (v.leading_zeros() >= places).then(|| v << places)
    } else if places <= -128 {
        Some(u128::from(v != 0))
    } else {
        Some((v >> -places) + 1)
    }
}

/// The patient way's logarithm to a base, its size in numbers of `n` limbs of
/// fraction: one natural logarithm over another.
///
/// Each is moved up until its leading bit is the second of its whole limb
/// (`wide::lifted`), by i and j places, so that the quotient is from a half
/// to 2 and keeps every limb. With W the bits of the fraction, the bottom is
/// then at least 2^(W+62) units and, where its error s_b·2^j is at most
/// 2^(W+61), at least 2^(W+61) less it. The quotient q, rounded down, is off
/// by under (2^W·s_a·2^i + (q + 1)·s_b·2^j) ÷ 2^(W+61) and the unit the
/// division drops, and q + 1 is at most 2^(W+1): under s_a·2^(i-61) +
/// s_b·2^(j-60) + 1. Where an error is too great to count, at a width too
/// narrow for its logarithm, the bound is the greatest there is, which
/// settles nothing and sends the answer on to the next width.
pub(crate) fn log_raised(x: Parts, base: Parts, n: usize) -> Approached<Wide> {
    let two = wide::log_two(n);
    let (top, bottom) = (natural(x, &two), natural(base, &two));
    let (mut a, mut b) = (top.size, bottom.size);
    let width = 64 * n as i64;
    if wide::nothing(&a) || wide::nothing(&b) {
        return Approached::Near {
            place: -width,
            digits: a,
            error: u128::MAX,
        };
    }
    let (i, j) = (wide::lifted(&mut a) as i64, wide::lifted(&mut b) as i64);
    let counted = || {
        let length = i64::from(128 - bottom.short.leading_zeros());
        if length + j > width + 61 {
            return None;
        }
        moved(top.short, i - 61)?
            .checked_add(moved(bottom.short, j - 60)?)?
            .checked_add(1)
    };
    Approached::Near {
        place: j - i - width,
        digits: wide::over(&a, &b),
        error: counted().unwrap_or(u128::MAX),
    }
}
