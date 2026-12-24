//! The power, correctly rounded (KERNEL.77's second slice): `x^y` is the
//! double nearest the true power, a tie going to the even double. The answer
//! is then the mathematics' and no method's: a faster method later cannot
//! move a bit of it, and anyone with a calculator of many digits can check
//! one. What of the claim is proven and what is judged is said at [`WIDEST`].
//!
//! Four ways, each asked only where the one before has no answer.
//!
//! **Exactly.** Write the base m·2^e and the exponent n·2^f, m and n odd. The
//! power is a fraction over a power of two, and so can be a double or stand
//! exactly between two, only where m is 1 and e·y is whole; or y is whole and
//! positive; or y is positive, n over 2^-f, with m a perfect 2^-f-th power and
//! e a multiple of 2^-f. Those are computed in whole numbers and rounded as an
//! exact number is ([`exactly`]). Everything else is no such fraction, so it
//! is never a tie, and a way that narrows its error must settle it.
//!
//! **Briefly.** The quick way's method a word wide wherever a word will do, a
//! quarter of its multiplications, to about 2^-68 of the answer ([`sketched`],
//! the item's fifth slice). Its bound leaves one double for all but one in
//! some tens of thousands of everyday powers, and the rest it hands on.
//!
//! **Quickly.** In whole numbers of fixed width, by two tables and two short
//! series, to about 2^-120 of the answer, every truncation counted into a
//! bound that travels with the value ([`approached`]). Where the bound leaves
//! one double, that is the answer; it nearly always does.
//!
//! **Patiently.** The same in whole numbers as wide as it takes, by series
//! alone and no table, the width doubling until the bound leaves one double
//! ([`raised`], over `wide.rs`).
//!
//! The values that are no number's power, a zero, an infinity, a NaN, a
//! negative base, are answered as C's `pow` answers them, which is what the
//! port in `libm.rs` answered and what `eval.rs` turns into Excel's errors.

use core::cmp::Ordering;

use super::power_tables::{
    EXP_SERIES, FOLD, LOGARITHMS, LOG_OF_TWO, LOG_SERIES, RECIPROCALS, ROOTS,
};
use super::wide::{self, nearest, settled, Wide};

/// A positive double as its digits and their place: `digits × 2^place`, the
/// digits from 2^52 up to 2^53, a subnormal's moved up to them.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Parts {
    pub(crate) digits: u64,
    pub(crate) place: i32,
}

/// A positive double's parts.
pub(crate) fn parts(x: f64) -> Parts {
    let bits = x.to_bits();
    let exponent = ((bits >> 52) & 0x7ff) as i32;
    let fraction = bits & ((1 << 52) - 1);
    if exponent == 0 {
        let shift = fraction.leading_zeros() - 11;
        Parts {
            digits: fraction << shift,
            place: -1074 - shift as i32,
        }
    } else {
        Parts {
            digits: fraction | (1 << 52),
            place: exponent - 1075,
        }
    }
}

/// Whether a number is whole, and of which kind: a negative base keeps its
/// sign through an odd whole power alone.
#[derive(Clone, Copy, PartialEq, Eq)]
enum Wholeness {
    Fraction,
    Odd,
    Even,
}

fn wholeness(y: f64) -> Wholeness {
    let size = y.abs();
    if size >= 9_007_199_254_740_992.0 {
        Wholeness::Even
    } else if size.floor() != size {
        Wholeness::Fraction
    } else if size as u64 & 1 == 1 {
        Wholeness::Odd
    } else {
        Wholeness::Even
    }
}

/// `x` to the power `y`: the double nearest it.
pub(crate) fn pow(x: f64, y: f64) -> f64 {
    // Anything to the power 0 is 1, and 1 to any power, a NaN's among them.
    if y == 0.0 || x == 1.0 {
        return 1.0;
    }
    if x.is_nan() || y.is_nan() {
        return f64::NAN;
    }
    if y.is_infinite() {
        let size = x.abs();
        return if size == 1.0 {
            1.0
        } else if (size > 1.0) == (y > 0.0) {
            f64::INFINITY
        } else {
            0.0
        };
    }
    // The powers that are one operation, each rounded by IEEE 754 itself.
    if y == 1.0 {
        return x;
    }
    if y == -1.0 {
        return 1.0 / x;
    }
    if y == 2.0 {
        return x * x;
    }
    if y == 0.5 && x.is_sign_positive() {
        return x.sqrt();
    }
    let kind = wholeness(y);
    if x == 0.0 || x.is_infinite() || x == -1.0 {
        let mut z = x.abs();
        if y < 0.0 {
            z = 1.0 / z;
        }
        if x.is_sign_negative() {
            if x == -1.0 && kind == Wholeness::Fraction {
                return f64::NAN;
            }
            if kind == Wholeness::Odd {
                z = -z;
            }
        }
        return z;
    }
    if x < 0.0 && kind == Wholeness::Fraction {
        return f64::NAN;
    }
    let z = positive(x.abs(), y);
    if x < 0.0 && kind == Wholeness::Odd {
        -z
    } else {
        z
    }
}

/// What an exponent too small or too great for the ways answers, for a
/// positive base that is not 1; nothing for an exponent between.
///
/// No base's logarithm to the base 2 is past 1075 either way, or within 2^-53
/// of 0. So under 2^-65 an exponent moves no answer off 1, and from 2^65 up it
/// carries every answer past the doubles' end, at one end or the other.
pub(crate) fn beyond(x: f64, y: f64) -> Option<f64> {
    let reach = ((y.to_bits() >> 52) & 0x7ff) as i32 - 1023;
    if reach < -65 {
        Some(1.0)
    } else if reach >= 65 {
        Some(if (x > 1.0) == (y < 0.0) {
            0.0
        } else {
            f64::INFINITY
        })
    } else {
        None
    }
}

/// A positive base that is not 1 to a finite power that is not 0.
fn positive(x: f64, y: f64) -> f64 {
    match beyond(x, y) {
        Some(z) => z,
        None => ways(Way::Exactly, parts(x), parts(y.abs()), y < 0.0).0,
    }
}

/// The ways, in the order they are asked.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub(crate) enum Way {
    Exactly,
    Briefly,
    Quickly,
    /// At a width in limbs.
    Patiently(usize),
    /// At the widest and still on a tie no way found: the tie's answer.
    Tied,
}

/// The width the patient way begins at, in limbs.
const NARROWEST: usize = 4;

/// The widest the patient way goes, in limbs: 4,096 bits. A power that is no
/// tie stands off one by some distance, and the widths double until the bound
/// is under it. Were the powers scattered as dice scatter, the least distance
/// among all the pairs of doubles would be near 2^-180 of the answer, which
/// the second width passes; this is twenty times that in bits. The end keeps a
/// mistake in this file from holding a page forever, and what is answered
/// there is the tie's answer.
///
/// So the claim has two parts. That every power which is a double or a tie is
/// the exact way's is proven, and every answer a way that approaches gives is
/// certified by its own bound, which leaves one double. That no power needs
/// more than this width is a judgment, which no theorem makes: the nearest to
/// a tie met, a base a double under 1 to its own negative, is 2^-160 of the
/// answer off one and settled at the first width (`power_held.rs`). A power
/// this width could not tell from a tie would be answered by one of the two
/// doubles beside it.
pub(crate) const WIDEST: usize = 64;

/// The power by the ways from `first` on, and the way that answered: the
/// first, but for the tests, which ask a later way what an earlier one
/// answered. The base's and the exponent's parts, and whether the exponent is
/// negative.
pub(crate) fn ways(first: Way, base: Parts, exponent: Parts, down: bool) -> (f64, Way) {
    if first == Way::Exactly {
        if let Some(z) = exactly(base, exponent, down) {
            return (z, Way::Exactly);
        }
    }
    if matches!(first, Way::Exactly | Way::Briefly) {
        if let Some(z) = briefly(base, exponent, down) {
            return (z, Way::Briefly);
        }
    }
    if matches!(first, Way::Exactly | Way::Briefly | Way::Quickly) {
        if let Some(z) = quickly(base, exponent, down) {
            return (z, Way::Quickly);
        }
    }
    let mut limbs = match first {
        Way::Patiently(limbs) => limbs,
        _ => NARROWEST,
    };
    loop {
        match raised(base, exponent, down, limbs) {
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
                if limbs >= WIDEST {
                    // The two doubles the bound leaves stand either side of a
                    // tie: its answer is the even one.
                    let z = match wide::ends(&digits, place, error) {
                        Some((low, _)) if low.to_bits() & 1 == 0 => low,
                        Some((_, high)) => high,
                        None => nearest(&digits, place),
                    };
                    return (z, Way::Tied);
                }
            }
        }
        limbs *= 2;
    }
}

/// The whole root of a whole number under 2^53, where it has one.
fn whole_root(v: u64) -> Option<u64> {
    let mut root = (v as f64).sqrt() as u64;
    while root * root > v {
        root -= 1;
    }
    while (root + 1) * (root + 1) <= v {
        root += 1;
    }
    (root * root == v).then_some(root)
}

/// The power where it is a fraction over a power of two whose top is under
/// 2^128, computed in whole numbers and rounded as an exact number is; nothing
/// where it is no such fraction, or one too long to stand between two doubles.
///
/// With the base m·2^e and the exponent n·2^f, m and n odd: m = 1 and e·y
/// whole give 2^(e·y); y whole and positive gives m^y·2^(e·y); y positive
/// with a root a of m, a^(2^-f) = m, and 2^-f dividing e gives
/// a^n·2^(e·n/2^-f). A double's top is under 2^53 and a tie's an odd number
/// under 2^54, so a top past 2^128 is neither, and is left to the ways that
/// approach.
fn exactly(base: Parts, exponent: Parts, down: bool) -> Option<f64> {
    let zeros = base.digits.trailing_zeros();
    let m = base.digits >> zeros;
    let e = i64::from(base.place) + i64::from(zeros);
    let zeros = exponent.digits.trailing_zeros() as i32;
    let n = exponent.digits >> zeros;
    let f = exponent.place + zeros;
    if m == 1 {
        // A power of two to a power: 2^(e·y), where e·y is whole. Past 4096
        // either way it is past the doubles, and is held there.
        let far = 4096 * e.signum();
        let whole = if f >= 0 {
            if f >= 12 || (n << f) >= 4096 {
                far
            } else {
                e * (n << f) as i64
            }
        } else {
            if f < -11 || e % (1 << -f) != 0 {
                return None;
            }
            if n >= 4096 {
                far
            } else {
                e / (1 << -f) * n as i64
            }
        };
        return Some(nearest(&[1], if down { -whole } else { whole }));
    }
    if down {
        return None;
    }
    let (root, count, place) = if f >= 0 {
        if f > 6 || (n << f) >= 128 {
            return None;
        }
        (m, (n << f) as u32, e)
    } else {
        // An odd number under 2^53 is no 64th power: 3^64 is past it.
        if f < -5 || n >= 128 || e % (1 << -f) != 0 {
            return None;
        }
        let mut root = m;
        for _ in 0..-f {
            root = whole_root(root)?;
        }
        (root, n as u32, e / (1 << -f))
    };
    let top = u128::from(root).checked_pow(count)?;
    Some(nearest(
        &[top as u64, (top >> 64) as u64],
        place * i64::from(count),
    ))
}

/// What a way that approaches the power has: past the doubles at one end or
/// the other for certain, or digits within an error.
#[derive(Debug)]
pub(crate) enum Approached<D> {
    Over,
    Under,
    /// The power is `digits × 2^place`, within `error` units of the digits.
    Near {
        place: i64,
        digits: D,
        error: u128,
    },
}

/// The top half of a product of two numbers of 128 bits, rounded down.
pub(crate) fn high(a: u128, b: u128) -> u128 {
    let low = u128::from(u64::MAX);
    let (a1, a0) = (a >> 64, a & low);
    let (b1, b0) = (b >> 64, b & low);
    let (first, second) = (a1 * b0, a0 * b1);
    let carried = (((a0 * b0) >> 64) + (first & low) + (second & low)) >> 64;
    a1 * b1 + (first >> 64) + (second >> 64) + carried
}

/// A number in units of 2^-126 times r in units of 2^-63, in the first's
/// units, rounded down.
fn times_r(a: i128, r: i64) -> i128 {
    let r = i128::from(r);
    (a >> 64) * r * 2 + (((a & i128::from(u64::MAX)) * r) >> 63)
}

/// A number of 256 bits, least limb first, a negative one as its complement.
pub(crate) type Four = [u64; 4];

fn sum(a: Four, b: Four) -> Four {
    let mut out = [0; 4];
    let mut carry = false;
    for i in 0..4 {
        let (s, first) = a[i].overflowing_add(b[i]);
        let (s, second) = s.overflowing_add(u64::from(carry));
        out[i] = s;
        carry = first || second;
    }
    out
}

fn negated(a: Four) -> Four {
    sum([!a[0], !a[1], !a[2], !a[3]], [1, 0, 0, 0])
}

/// The quick way's approach: the power in whole numbers of fixed width, to a
/// bound it counts. Its two halves are the base's logarithm to the base 2
/// ([`logarithm`]) and 2 to that logarithm times the exponent
/// ([`two_to_the`]), each with its own count, so that a function which is one
/// half alone, a logarithm or e to a number, is computed by the same numbers
/// (`exponential.rs`).
pub(crate) fn approached(base: Parts, exponent: Parts, down: bool) -> Option<Approached<u128>> {
    two_to_the(logarithm(base), exponent, down)
}

/// A positive double's logarithm to the base 2 as the quick way has it: its
/// size in units of 2^-189, whether it is negative, and the units the size may
/// be off by, either way.
#[derive(Clone, Copy, Debug)]
pub(crate) struct Logarithm {
    pub(crate) size: Four,
    pub(crate) negative: bool,
    pub(crate) loose: u128,
}

/// The quick way's first half: a positive double's logarithm to the base 2.
///
/// The base is 2^k·w and w·c = 1 + r exactly, c its interval's reciprocal, so
/// its logarithm to the base 2 is k + T + r·Q(r): T the table's, Q a series of
/// sixteen terms in units of 2^-126, off by under 1.6 of them (each step drops
/// under a unit and rounds its term by half of one, a step's error reaching
/// the next divided by 256; the terms left out are under 2^-131). So the
/// logarithm, in units of 2^-189, is within 1.6·|r·2^63| + 1/2 of the truth: a
/// number relative to r, which is what keeps a base beside 1, whose k and T
/// are nothing, as near as any other. What is handed on as `loose` is twice
/// |r·2^63| and one, which is over that.
pub(crate) fn logarithm(base: Parts) -> Logarithm {
    let interval = ((base.digits >> 44) & 0xff) as usize;
    let fold = u32::from(interval >= FOLD);
    let k = i64::from(base.place) + 52 + i64::from(fold);
    // r in units of 2^-63, exactly: the digits times the reciprocal, less 1.
    let product = base.digits * u64::from(RECIPROCALS[interval]);
    let r = (product as i64 - (1 << (61 + fold))) << (2 - fold);
    // Under 2^-8 in size, which the series' bounds count on.
    debug_assert!(r.unsigned_abs() < 1 << 55);
    let mut series = LOG_SERIES[15];
    for term in LOG_SERIES[..15].iter().rev() {
        series = term + times_r(series, r);
    }
    // r times the series, in units of 2^-189, with r's sign.
    let size = u128::from(r.unsigned_abs());
    let low = (series as u128 & u128::from(u64::MAX)) * size;
    let top = (series as u128 >> 64) * size + (low >> 64);
    let mut tail: Four = [low as u64, top as u64, (top >> 64) as u64, 0];
    if r < 0 {
        tail = negated(tail);
    }
    let table = LOGARITHMS[interval];
    let above = if table[2] >> 63 == 1 { u64::MAX } else { 0 };
    let table: Four = [table[0], table[1], table[2], above];
    let count: Four = [0, 0, (k as u64) << 61, (k >> 3) as u64];
    let mut log = sum(sum(count, table), tail);
    let negative = log[3] >> 63 == 1;
    if negative {
        log = negated(log);
    }
    Logarithm {
        size: log,
        negative,
        loose: 2 * size + 1,
    }
}

/// The quick way's second half: 2 to a logarithm to the base 2 times a number,
/// the number's digits and place, and whether it is negative.
///
/// The logarithm is in units of 2^-189, within `loose` of them. Times the
/// number's digits, exactly, and moved to units of 2^-128, which drops under a
/// unit: that is y·log2(x), a whole number and a fraction, known to within
/// `short` units. The fraction's top eight bits choose a root of 2 from the
/// table (within half a unit of 2^-127); the rest, times the logarithm of 2
/// (under 1.01 units of 2^-128 off), goes through twelve terms of e's series
/// in units of 2^-127 (each step drops under a unit and rounds its term by
/// half of one; what is left out is under 2^-130; in all under 2.1 units).
/// Their product, in units of 2^-126, is under 3.4 units off, and each unit
/// the exponent is off moves it by under 0.35 of one.
///
/// The number is under 2^65 in size, so that its place is at most 12.
pub(crate) fn two_to_the(log: Logarithm, exponent: Parts, down: bool) -> Option<Approached<u128>> {
    let Logarithm {
        size: mut log,
        negative: log_negative,
        loose,
    } = log;
    // Times the exponent: its digits now, its place in the move below.
    let carry = wide::times_small(&mut log, exponent.digits);
    debug_assert_eq!(carry, 0);
    let negative = log_negative != down;
    let shift = (61 - exponent.place) as usize;
    if wide::length(&log) > shift + 128 + 11 {
        // Past 2^11 either way: past both ends of the doubles.
        return Some(if negative {
            Approached::Under
        } else {
            Approached::Over
        });
    }
    let whole = wide::field(&log, shift + 128) as i64;
    let fraction =
        (u128::from(wide::field(&log, shift + 64)) << 64) | u128::from(wide::field(&log, shift));
    // How far the exponent may be off, in units of 2^-128: the logarithm's
    // error times the digits, moved as the product was, and two units more,
    // what the product's move drops and what this one does.
    let loose = u128::from(exponent.digits) * loose;
    let moved = if shift < 128 { loose >> shift } else { 0 };
    let short = moved + 2;
    if short > 1 << 48 {
        return None;
    }
    // 2 to a negative number is 2 to the whole number under it, times 2 to
    // what is left over, which is positive.
    let (place, fraction) = if !negative {
        (whole, fraction)
    } else if fraction == 0 {
        (-whole, 0)
    } else {
        (-whole - 1, fraction.wrapping_neg())
    };
    let root = ROOTS[(fraction >> 120) as usize];
    let rest = high(fraction & ((1 << 120) - 1), LOG_OF_TWO);
    let mut series = EXP_SERIES[11];
    for term in EXP_SERIES[..11].iter().rev() {
        series = term + high(series, rest);
    }
    Some(Approached::Near {
        place: place - 126,
        digits: high(root, series),
        error: 5 + short.div_ceil(2),
    })
}

/// [`settled`] for digits of 128 bits, with no number on the heap: by shifts
/// of a word where the two ends are ordinary, of one length and that 118
/// bits or more, among the normal doubles and neither exactly between two of
/// them, which is the rule's own answer there; and by the rule itself where
/// an end is none of those.
pub(crate) fn settled_quickly(digits: u128, place: i64, error: u128) -> Option<f64> {
    let slack = error.checked_add(1)?;
    let under = digits.checked_sub(slack).filter(|&u| u > 0)?;
    let (over, carry) = digits.overflowing_add(slack);
    let zeros = under.leading_zeros();
    let top = place + 127 - i64::from(zeros);
    if !carry && over.leading_zeros() == zeros && zeros < 11 && (-1022..1024).contains(&top) {
        // A double drops the low word of a number this long and some bits of
        // the high one, half of which is one bit of it: a number that is no
        // tie rounds up where its dropped bits reach the half.
        let dropped = 11 - zeros;
        let half = 1u64 << (dropped - 1);
        let rest = (half << 1) - 1;
        let tie = |end: u128| (end >> 64) as u64 & rest == half && end as u64 == 0;
        if !tie(under) && !tie(over) {
            if let Some(raised) = ((over >> 64) as u64).checked_add(half) {
                let kept = (((under >> 64) as u64) + half) >> dropped;
                return (kept == raised >> dropped).then(|| wide::built(kept, top - 52));
            }
        }
    }
    let lower = nearest(&[under as u64, (under >> 64) as u64], place);
    let upper = nearest(&[over as u64, (over >> 64) as u64, u64::from(carry)], place);
    (lower.to_bits() == upper.to_bits()).then_some(lower)
}

/// The quick way: its approach, where the bound leaves one double.
fn quickly(base: Parts, exponent: Parts, down: bool) -> Option<f64> {
    match approached(base, exponent, down)? {
        Approached::Over => Some(f64::INFINITY),
        Approached::Under => Some(0.0),
        Approached::Near {
            place,
            digits,
            error,
        } => settled_quickly(digits, place, error),
    }
}

/// The brief way's terms of the logarithm's series past its first, those of r
/// to r^8, in units of 2^-63: the size of the table's, each rounded down.
const LOG_BRIEF: [u64; 8] = {
    let mut terms = [0; 8];
    let mut k = 0;
    while k < 8 {
        terms[k] = (LOG_SERIES[k + 1].unsigned_abs() >> 63) as u64;
        k += 1;
    }
    terms
};

/// The brief way's terms of (e^t - 1) / t, those of 1 to t^5, in units of
/// 2^-63: the table's of e's series from its second, each rounded down, and
/// the first of them, which is 1, held exactly.
const EXP_BRIEF: [u64; 6] = {
    let mut terms = [0; 6];
    let mut k = 0;
    while k < 6 {
        terms[k] = (EXP_SERIES[k + 1] >> 64) as u64;
        k += 1;
    }
    assert!(terms[0] == 1 << 63);
    terms
};

/// The natural logarithm of 2 in units of 2^-64, rounded down.
const LOG_OF_TWO_BRIEF: u64 = (LOG_OF_TWO >> 64) as u64;

/// The product of two words, its low word and its high, by the halves of
/// each: four products of 32 bits by 32. A target with no product of 128
/// bits of its own, a wasm32 module's, multiplies this way.
#[cfg(any(test, target_arch = "wasm32"))]
#[inline(always)]
pub(crate) fn product_by_halves(a: u64, b: u64) -> (u64, u64) {
    let half = 0xffff_ffff;
    let (a1, a0) = (a >> 32, a & half);
    let (b1, b0) = (b >> 32, b & half);
    let low = a0 * b0;
    let first = a1 * b0 + (low >> 32);
    let second = a0 * b1 + (first & half);
    (
        (second << 32) | (low & half),
        a1 * b1 + (first >> 32) + (second >> 32),
    )
}

/// The product of two words, its low word and its high.
#[cfg(not(target_arch = "wasm32"))]
#[inline(always)]
pub(crate) fn product(a: u64, b: u64) -> (u64, u64) {
    let whole = u128::from(a) * u128::from(b);
    (whole as u64, (whole >> 64) as u64)
}

/// The product of two words, its low word and its high.
#[cfg(target_arch = "wasm32")]
#[inline(always)]
pub(crate) fn product(a: u64, b: u64) -> (u64, u64) {
    product_by_halves(a, b)
}

/// The top word of a product of two words.
#[inline(always)]
fn top(a: u64, b: u64) -> u64 {
    product(a, b).1
}

/// The top word of a product of two words, short by under three: the three
/// products of their halves that reach it, each product's own top taken. A
/// step of a series is this and no more, on every target alike.
#[inline(always)]
fn top_nearly(a: u64, b: u64) -> u64 {
    let half = 0xffff_ffff;
    let (a1, a0) = (a >> 32, a & half);
    let (b1, b0) = (b >> 32, b & half);
    a1 * b1 + ((a1 * b0) >> 32) + ((a0 * b1) >> 32)
}

/// A number of two words, its low and its high, moved down by some bits.
fn lowered((low, high): (u64, u64), bits: usize) -> u128 {
    match bits {
        0 => (u128::from(high) << 64) | u128::from(low),
        1..=63 => {
            (u128::from(high >> bits) << 64) | u128::from((high << (64 - bits)) | (low >> bits))
        }
        64..=127 => u128::from(high >> (bits - 64)),
        _ => 0,
    }
}

/// The brief way's approach: the quick way's method again, a word wide
/// wherever a word will do, which is a quarter of its multiplications. Its
/// bound is near 2^-68 of the answer where the quick way's is 2^-113, and
/// that leaves one double all but once in some tens of thousands of powers.
///
/// The logarithm to the base 2, in units of 2^-116, is k + T + c0·r - r²·S:
/// T the table's, moved down, and c0·r the series' first term at its full
/// width, each short by under a unit. S is the size of the rest of the series
/// over r², the terms of r to r^8 in units of 2^-63: their signs turn, so an
/// r under 0 adds each term to the next and one over 0 takes it away, and
/// what is taken is under a 256th of what it is taken from. S is off by under
/// 2.09 units (a term is the table's rounded down; a step, three products of
/// halves moved down eight bits, is short by under 1.01; a step's error
/// reaches the next divided by 256; the terms left out are under 0.08 of a
/// unit, r being under 2^-8, where a term fewer would leave out as much as
/// 20). r² is exact and its top word is taken, so that a base beside 1 keeps
/// its digits; r²·S is then off by under 2.82 times r² in units of 2^-63, and
/// a unit for its move. In all the logarithm is within 4 units and r²·2^55 of
/// them, and what `loose` counts, 5 and that, times the exponent's digits.
///
/// Times the exponent's digits, exactly, and read at 72 bits of fraction,
/// which drops under a unit: y·log2(x), known to within `short` units of
/// 2^-72. Its top eight bits choose a root of 2; the rest times the logarithm
/// of 2 is t, under 2^-8 of that logarithm, in units of 2^-72, within 2 units
/// and 0.7 of `short`. The series of (e^t - 1) / t, six terms in units of
/// 2^-63, is off by under 1.74 units: its first term is exact, its last step
/// short by under 1.01, the steps before it reaching that one divided by 369,
/// and the terms left out under 0.73 of a unit, where a term fewer would
/// leave out as much as 1,800. Times t that is under 2.41 units of 2^-72, a
/// unit more for the product's move, and t's own error once more: e^t - 1
/// within 5.42 units and 0.7 of `short`. The root is under 2, and its top
/// word is taken where it is multiplied, which costs under 1.39 units. So the
/// digits, in units of 2^-126, are within 12.18 units of 2^-72 and 1.39 of
/// `short`, and two units of their own; the bound taken is 14 and twice
/// `short`.
pub(crate) fn sketched(base: Parts, exponent: Parts, down: bool) -> Option<Approached<u128>> {
    let interval = ((base.digits >> 44) & 0xff) as usize;
    let fold = u32::from(interval >= FOLD);
    let k = i64::from(base.place) + 52 + i64::from(fold);
    // r in units of 2^-63, exactly, as the quick way has it.
    let scaled = base.digits * u64::from(RECIPROCALS[interval]);
    let r = (scaled as i64 - (1 << (61 + fold))) << (2 - fold);
    let size = r.unsigned_abs();
    debug_assert!(size < 1 << 55);
    let lifted = size << 9;
    let mut series = LOG_BRIEF[7];
    for term in LOG_BRIEF[..7].iter().rev() {
        let step = top_nearly(series, lifted) >> 8;
        series = if r < 0 { term + step } else { term - step };
    }
    // The first term times r, from units of 2^-189 down to those of 2^-116.
    let first = LOG_SERIES[0] as u128;
    let first =
        lowered(product((first >> 64) as u64, size), 0) + u128::from(top(first as u64, size));
    let first = (first >> 9) as i128;
    // r's square, in units of 2^-126: its top word and the zeros over it,
    // times the rest of the series, moved to the logarithm's units.
    let square = product(size, size);
    let (kept, zeros) = if square.1 != 0 {
        let zeros = square.1.leading_zeros();
        ((square.1 << zeros) | (square.0 >> (64 - zeros)), zeros)
    } else {
        let zeros = square.0.leading_zeros();
        (square.0.checked_shl(zeros).unwrap_or(0), 64 + zeros)
    };
    let second = lowered(product(kept, series), 9 + zeros as usize) as i128;
    let table = LOGARITHMS[interval];
    let table =
        (i128::from(table[2] as i64 >> 9) << 64) | i128::from((table[1] >> 9) | (table[2] << 55));
    let log = (i128::from(k) << 116) + table - second + if r < 0 { -first } else { first };
    // Times the exponent: its digits now, its place in the reading below.
    let negative = (log < 0) != down;
    let log = log.unsigned_abs();
    let low = product(log as u64, exponent.digits);
    let high = product((log >> 64) as u64, exponent.digits);
    let (middle, carry) = high.0.overflowing_add(low.1);
    let times = [low.0, middle, high.1 + u64::from(carry)];
    let shift = (116 - exponent.place) as usize;
    if wide::length(&times) > shift + 11 {
        // Past 2^11 either way: past both ends of the doubles.
        return Some(if negative {
            Approached::Under
        } else {
            Approached::Over
        });
    }
    let whole = wide::field(&times, shift) as i64;
    let mut index = wide::field(&times, shift - 8) & 0xff;
    let mut rest = wide::field(&times, shift - 72);
    // How far the exponent may be off, in units of 2^-72: the logarithm's
    // error times the digits, moved as the product was, and two units more,
    // what the reading drops and what this move does.
    let loose = product(exponent.digits, 5 + (square.1 >> 7));
    let short = lowered(loose, shift - 72) + 2;
    if short > 1 << 40 {
        return None;
    }
    // 2 to a negative number is 2 to the whole number under it, times 2 to
    // what is left over, which is positive: 2^72 units less the fraction.
    let place = if !negative {
        whole
    } else if index == 0 && rest == 0 {
        -whole
    } else {
        index = if rest == 0 { 256 - index } else { 255 - index };
        rest = rest.wrapping_neg();
        -whole - 1
    };
    let root = ROOTS[index as usize];
    let t = top(rest, LOG_OF_TWO_BRIEF);
    let mut series = EXP_BRIEF[5];
    for term in EXP_BRIEF[..5].iter().rev() {
        series = term + (top_nearly(series, t) >> 8);
    }
    // e^t - 1 in units of 2^-72, and the root times it in those of 2^-126.
    let grown = product(series, t);
    let grown = (grown.1 << 1) | (grown.0 >> 63);
    let more = lowered(product((root >> 64) as u64, grown), 9);
    Some(Approached::Near {
        place: place - 126,
        digits: (root >> 1) + more,
        error: (14 + 2 * short) << 54,
    })
}

/// The brief way: its approach, where the bound leaves one double.
fn briefly(base: Parts, exponent: Parts, down: bool) -> Option<f64> {
    match sketched(base, exponent, down)? {
        Approached::Over => Some(f64::INFINITY),
        Approached::Under => Some(0.0),
        Approached::Near {
            place,
            digits,
            error,
        } => settled_quickly(digits, place, error),
    }
}

/// The patient way's approach, in numbers of `n` limbs of fraction: e to the
/// exponent times the base's natural logarithm, by series alone. Its two
/// halves are that logarithm ([`natural`]) and e to it times the exponent
/// ([`e_to_the`]), as the quick way's are.
pub(crate) fn raised(base: Parts, exponent: Parts, down: bool, n: usize) -> Approached<Wide> {
    let two = wide::log_two(n);
    let log = natural(base, &two);
    e_to_the(log, exponent, down, two)
}

/// A positive double's natural logarithm as the patient way has it: its size
/// in a number of `n` limbs of fraction, whether it is negative, and the
/// units the size may be off by, either way.
#[derive(Clone, Debug)]
pub(crate) struct Natural {
    pub(crate) size: Wide,
    pub(crate) negative: bool,
    pub(crate) short: u128,
}

/// The patient way's first half: a positive double's natural logarithm, to
/// the limbs of the logarithm of 2 it is handed with that one's error.
///
/// The base is 2^k·w, w from 3/4 up to 3/2, and its logarithm k's of 2 and
/// w's own, each short by what its series says; the sum is off by their sum,
/// either way, since one may be taken from the other.
pub(crate) fn natural(base: Parts, two: &(Wide, u64)) -> Natural {
    let (two, two_short) = (&two.0, two.1);
    let n = two.len() - 1;
    let (k, under) = if base.digits >= 3 << 51 {
        (i64::from(base.place) + 53, 1u64 << 53)
    } else {
        (i64::from(base.place) + 52, 1u64 << 52)
    };
    let (small, small_negative, small_short) = wide::log_of(base.digits, under, n);
    // The base's natural logarithm: its size, its sign and its error.
    let (size, negative, short) = if k == 0 {
        (small, small_negative, u128::from(small_short))
    } else {
        let mut log = two.clone();
        let carry = wide::times_small(&mut log, k.unsigned_abs());
        debug_assert_eq!(carry, 0);
        if (k < 0) == small_negative {
            wide::add(&mut log, &small);
        } else {
            wide::take(&mut log, &small);
        }
        let short = u128::from(k.unsigned_abs()) * u128::from(two_short) + u128::from(small_short);
        (log, k < 0, short)
    };
    Natural {
        size,
        negative,
        short,
    }
}

/// The patient way's second half: e to a natural logarithm times a number,
/// the number's digits and place, and whether it is negative; the logarithm
/// of 2 at the logarithm's limbs, with its error, is handed in.
///
/// Times the number the logarithm's error is the number's times that, and the
/// move down to its place adds two units: what the move drops, and what the
/// bound's own move drops. Out of that come as many logarithms of 2 as it
/// holds, each off by the logarithm of 2's own error, and e to the rest is a
/// number from 1 to 2: off by its series' bound and by the rest's error times
/// itself, under three times that error.
pub(crate) fn e_to_the(
    log: Natural,
    exponent: Parts,
    down: bool,
    two: (Wide, u64),
) -> Approached<Wide> {
    let Natural {
        size: mut log,
        negative: log_negative,
        mut short,
    } = log;
    let (two, two_short) = two;
    let n = two.len() - 1;
    let width = 64 * n as i64;
    // Times the exponent: its digits, then its place.
    let carry = wide::times_small(&mut log, exponent.digits);
    debug_assert_eq!(carry, 0);
    short *= u128::from(exponent.digits);
    let negative = log_negative != down;
    let place = i64::from(exponent.place);
    if wide::length(&log) as i64 + place > width + 11 {
        // Past 2^11 either way: past both ends of the doubles.
        return if negative {
            Approached::Under
        } else {
            Approached::Over
        };
    }
    if place >= 0 {
        wide::up(&mut log, place as usize);
        short <<= place;
    } else {
        wide::down(&mut log, -place as usize);
        // A move of every bit and more leaves nothing of the error either.
        short = if place > -128 { short >> -place } else { 0 } + 2;
    }
    // How many logarithms of 2 it holds: a first count by a double's
    // arithmetic, made exact by the wide numbers.
    let leading = log[n] as f64 + (log[n - 1] >> 11) as f64 / 9_007_199_254_740_992.0;
    let mut count = (leading * core::f64::consts::LOG2_E) as u64;
    let mut span = two.clone();
    let carry = wide::times_small(&mut span, count);
    debug_assert_eq!(carry, 0);
    while wide::order(&span, &log) == Ordering::Greater {
        count -= 1;
        wide::take(&mut span, &two);
    }
    wide::take(&mut log, &span);
    while wide::order(&log, &two) != Ordering::Less {
        count += 1;
        wide::take(&mut log, &two);
    }
    short += u128::from(count + 2) * u128::from(two_short);
    // 2 to a negative number is 2 to the whole number under it, times e to
    // what is left of a logarithm of 2.
    let (whole, rest) = if negative {
        let mut rest = two;
        wide::take(&mut rest, &log);
        (-(count as i64) - 1, rest)
    } else {
        (count as i64, log)
    };
    let (digits, series_short) = wide::e_to(&rest);
    Approached::Near {
        place: whole - width,
        digits,
        error: u128::from(series_short) + 3 * short + 8,
    }
}
