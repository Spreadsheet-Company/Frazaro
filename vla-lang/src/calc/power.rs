//! The power, correctly rounded (KERNEL.77's second slice): `x^y` is the
//! double nearest the true power, a tie going to the even double. The answer
//! is then the mathematics' and no method's: a faster method later cannot
//! move a bit of it, and anyone with a calculator of many digits can check
//! one. What of the claim is proven and what is judged is said at [`WIDEST`].
//!
//! Three ways, each asked only where the one before has no answer.
//!
//! **Exactly.** Write the base m·2^e and the exponent n·2^f, m and n odd. The
//! power is a fraction over a power of two, and so can be a double or stand
//! exactly between two, only where m is 1 and e·y is whole; or y is whole and
//! positive; or y is positive, n over 2^-f, with m a perfect 2^-f-th power and
//! e a multiple of 2^-f. Those are computed in whole numbers and rounded as an
//! exact number is ([`exactly`]). Everything else is no such fraction, so it
//! is never a tie, and a way that narrows its error must settle it.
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
    if matches!(first, Way::Exactly | Way::Quickly) {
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
fn high(a: u128, b: u128) -> u128 {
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
type Four = [u64; 4];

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
/// bound it counts.
///
/// The base is 2^k·w and w·c = 1 + r exactly, c its interval's reciprocal, so
/// its logarithm to the base 2 is k + T + r·Q(r): T the table's, Q a series of
/// sixteen terms in units of 2^-126, off by under 1.6 of them (each step drops
/// under a unit and rounds its term by half of one, a step's error reaching
/// the next divided by 256; the terms left out are under 2^-131). So the
/// logarithm, in units of 2^-189, is within 1.6·|r·2^63| + 1/2 of the truth: a
/// number relative to r, which is what keeps a base beside 1, whose k and T
/// are nothing, as near as any other.
///
/// Times the exponent's digits, exactly, and moved to units of 2^-128, which
/// drops under a unit: that is y·log2(x), a whole number and a fraction, known
/// to within `short` units. The fraction's top eight bits choose a root of 2
/// from the table (within half a unit of 2^-127); the rest, times the
/// logarithm of 2 (under 1.01 units of 2^-128 off), goes through twelve terms
/// of e's series in units of 2^-127 (each step drops under a unit and rounds
/// its term by half of one; what is left out is under 2^-130; in all under 2.1
/// units). Their product, in units of 2^-126, is under 3.4 units off, and
/// each unit the exponent is off moves it by under 0.35 of one.
pub(crate) fn approached(base: Parts, exponent: Parts, down: bool) -> Option<Approached<u128>> {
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
    let log_negative = log[3] >> 63 == 1;
    if log_negative {
        log = negated(log);
    }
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
    let loose = u128::from(exponent.digits) * (2 * size + 1);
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

/// [`settled`] for digits of 128 bits, with no number on the heap.
fn settled_quickly(digits: u128, place: i64, error: u128) -> Option<f64> {
    let slack = error.checked_add(1)?;
    let under = digits.checked_sub(slack).filter(|&u| u > 0)?;
    let (over, carry) = digits.overflowing_add(slack);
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

/// The patient way's approach, in numbers of `n` limbs of fraction: e to the
/// exponent times the base's natural logarithm, by series alone.
///
/// The base is 2^k·w, w from 3/4 up to 3/2, and its logarithm k's of 2 and
/// w's own, each short by what its series says; the sum is off by their sum,
/// either way, since one may be taken from the other. Times the exponent the
/// error is the exponent's times that, and the move down to its place adds
/// two units: what the move drops, and what the bound's own move drops.
/// Out of that come as many logarithms of 2 as it holds, each off by the
/// logarithm of 2's own error, and e to the rest is a number from 1 to 2: off
/// by its series' bound and by the rest's error times itself, under three
/// times that error.
pub(crate) fn raised(base: Parts, exponent: Parts, down: bool, n: usize) -> Approached<Wide> {
    let width = 64 * n as i64;
    let (k, under) = if base.digits >= 3 << 51 {
        (i64::from(base.place) + 53, 1u64 << 53)
    } else {
        (i64::from(base.place) + 52, 1u64 << 52)
    };
    let (two, two_short) = wide::log_two(n);
    let (small, small_negative, small_short) = wide::log_of(base.digits, under, n);
    // The base's natural logarithm: its size, its sign and its error.
    let (mut log, log_negative, mut short) = if k == 0 {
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
        short = (short >> -place) + 2;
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
