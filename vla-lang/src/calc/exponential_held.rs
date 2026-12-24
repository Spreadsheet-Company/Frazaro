//! What holds e to a number and the logarithms to their claim (KERNEL.77's
//! fourth slice), the tests' alone: that `exp`, `ln`, `log10` and `log` to a
//! base each answer the double nearest their true value.
//!
//! The claim is the mathematics', so its witness shares no line with the
//! crate: `tools/power_oracle.py`, Python's decimal arithmetic at as many
//! digits as an answer takes, and whole numbers where a logarithm is a
//! rational number. It read every answer of the four tables below, 1,100,000
//! of them, and found each the nearest double; the four digests are those
//! answers', so that a change which moves one fails here by name. It wrote
//! the hard cases of `testdata/exponential_cases.txt` itself, which are held
//! one by one.
//!
//! The rest holds the ways to each other, since the oracle sees an answer and
//! not the way it came: the quick way's bound against the patient way's
//! digits, the patient way's against its own at twice the width, every way
//! asked alone for the same double, and every rational logarithm against a
//! second finding of it, by the primes of its two numbers.

use core::cmp::Ordering;
use core::fmt::Write as _;

use super::exponential::{
    exp, exp_approached, exp_by, exp_raised, ln, ln_approached, ln_by, ln_raised, log, log10,
    log10_approached, log10_by, log_approached, log_by, log_raised, patiently, quotient, rational,
    Way,
};
use super::libm_held::{digest, held_bits, Dice};
use super::power::{high, parts, Approached, WIDEST};
use super::wide::{self, Wide};

/// A power of two, a double's own.
fn power_of_two(k: i32) -> f64 {
    assert!((-1074..=1023).contains(&k));
    if k >= -1022 {
        f64::from_bits(((1023 + k) as u64) << 52)
    } else {
        f64::from_bits(1u64 << (k + 1074))
    }
}

/// The double `steps` doubles from one that is not 0: away from 0 for a count
/// over 0, toward it for one under.
fn stepped(x: f64, steps: i64) -> f64 {
    f64::from_bits((x.to_bits() as i64 + steps) as u64)
}

/// A natural logarithm by a double's four operations alone, good to nine
/// digits, so that every target aims the same arguments. It aims an argument
/// and decides no answer.
fn aimed_ln(x: f64) -> f64 {
    let p = parts(x);
    let w = p.digits as f64 / 4_503_599_627_370_496.0;
    let s = (w - 1.0) / (w + 1.0);
    let (square, mut sum, mut odd) = (s * s, 0.0, 23.0);
    while odd >= 1.0 {
        sum = sum * square + 1.0 / odd;
        odd -= 2.0;
    }
    f64::from(p.place + 52) * core::f64::consts::LN_2 + 2.0 * s * sum
}

/// e to a number between the doubles' ends by a double's four operations
/// alone, good to a dozen digits; it aims an argument and decides no answer.
fn aimed_exp(t: f64) -> f64 {
    let k = (t * core::f64::consts::LOG2_E).round();
    let r = t - k * core::f64::consts::LN_2;
    let (mut sum, mut term) = (1.0, 1.0);
    for i in 1..=20 {
        term *= r / f64::from(i);
        sum += term;
    }
    sum * power_of_two(k as i32)
}

/// A number of a sheet's range, 2^-33 to 2^34.
fn sheet(dice: &mut Dice) -> f64 {
    let exponent = 990 + dice.next() % 67;
    f64::from_bits((exponent << 52) | (dice.next() >> 12))
}

/// Any positive double, the subnormals among them.
fn any_positive(dice: &mut Dice) -> f64 {
    loop {
        let x = f64::from_bits(dice.next() >> 1);
        if x > 0.0 && x.is_finite() {
            return x;
        }
    }
}

/// A number beside 1, from one double off it to 2^30 of them, either side.
fn beside_one(dice: &mut Dice) -> f64 {
    let most = 1u64 << (dice.next() % 31);
    let k = (1 + dice.next() % most) as f64;
    if dice.next() & 1 == 0 {
        1.0 + k * f64::EPSILON
    } else {
        1.0 - k * (f64::EPSILON / 2.0)
    }
}

/// A number a few doubles off 1, at most 4,096 of them, either side.
fn close_to_one(dice: &mut Dice) -> f64 {
    let k = (1 + dice.next() % 4096) as f64;
    if dice.next() & 1 == 0 {
        1.0 + k * f64::EPSILON
    } else {
        1.0 - k * (f64::EPSILON / 2.0)
    }
}

/// A sign by the dice.
fn either(dice: &mut Dice, x: f64) -> f64 {
    if dice.next() & 1 == 0 {
        x
    } else {
        -x
    }
}

/// The natural logarithms of the doubles' ends, each to a double: of the
/// greatest, of the least normal, of the least and of half the least.
const ENDS: [f64; 4] = [
    709.782_712_893_384,
    -708.396_418_532_264_1,
    -744.440_071_921_381_2,
    -745.133_219_101_941_2,
];

/// The arguments e is raised to, by rule and by dice, a regime a run, 300,000
/// in all: across the answers' whole range and past both its ends, where an
/// answer stands beside 1 or beside a tie, and where it leaves the doubles.
pub(crate) fn exp_inputs() -> Vec<f64> {
    let mut dice = Dice(7701);
    let dice = &mut dice;
    let mut xs = Vec::with_capacity(300_000);
    // Any double at all: the zeros, the infinities and the NaNs among them.
    for _ in 0..20_000 {
        xs.push(f64::from_bits(dice.next()));
    }
    // Across the answers' range, from the least double's logarithm to the
    // greatest's, and a little past both.
    for _ in 0..60_000 {
        xs.push((dice.unit() - 0.5) * 1500.0);
    }
    // A size at every place from 2^-60 to 2^10.
    for _ in 0..80_000 {
        let size = (1.0 + dice.unit()) * power_of_two((dice.next() % 71) as i32 - 60);
        xs.push(either(dice, size));
    }
    // An answer beside 1 and beside a tie: a few halves of the distance
    // between 1 and the doubles beside it, at every place down to 2^-60.
    for _ in 0..30_000 {
        let k = (1 + dice.next() % 4096) as f64;
        let size = k * power_of_two(-52 - (dice.next() % 9) as i32);
        xs.push(either(dice, size));
    }
    // An answer beside a whole number, a half and a thousandth: the
    // logarithm of one, aimed to nine digits and stepped a few doubles.
    for _ in 0..30_000 {
        let target = match dice.next() % 3 {
            0 => (1 + dice.next() % 1_000_000) as f64,
            1 => (1 + dice.next() % 100_000) as f64 / 2.0,
            _ => (1 + dice.next() % 1_000_000) as f64 / 1000.0,
        };
        xs.push(stepped(aimed_ln(target), (dice.next() % 5) as i64 - 2));
    }
    // An answer beside a power of two: so many logarithms of 2, either way.
    for _ in 0..20_000 {
        let k = (dice.next() % 2110) as f64 - 1080.0;
        let x = k * core::f64::consts::LN_2;
        xs.push(if x == 0.0 {
            x
        } else {
            stepped(x, (dice.next() % 9) as i64 - 4)
        });
    }
    // The doubles' ends and the ways' reach, each within 4,096 doubles.
    for _ in 0..30_000 {
        let end = match dice.next() % 8 {
            0 => ENDS[0],
            1 => ENDS[1],
            2 => ENDS[2],
            3 => ENDS[3],
            4 => 1024.0,
            5 => -1024.0,
            6 => f64::EPSILON / 4.0,
            _ => -f64::EPSILON / 4.0,
        };
        xs.push(stepped(end, (dice.next() % 8193) as i64 - 4096));
    }
    // A sheet's own: a fraction of small parts, in halves and in tenths.
    for _ in 0..30_000 {
        let n = (1 + dice.next() % 4095) as f64;
        let size = if dice.next() & 1 == 0 {
            n / f64::from(1u32 << (dice.next() % 13))
        } else {
            n / [10.0, 100.0, 1000.0, 10_000.0][(dice.next() % 4) as usize]
        };
        xs.push(either(dice, size));
    }
    xs
}

/// The numbers whose natural logarithm is taken, 300,000 in all.
pub(crate) fn ln_inputs() -> Vec<f64> {
    let mut dice = Dice(7702);
    let dice = &mut dice;
    let mut xs = Vec::with_capacity(300_000);
    // Any double at all: the zeros, the infinities, the NaNs and the
    // negative numbers among them.
    for _ in 0..20_000 {
        xs.push(f64::from_bits(dice.next()));
    }
    for _ in 0..60_000 {
        xs.push(any_positive(dice));
    }
    for _ in 0..60_000 {
        xs.push(sheet(dice));
    }
    // Beside 1, where the logarithm is the distance and a little.
    for _ in 0..50_000 {
        xs.push(beside_one(dice));
    }
    for _ in 0..20_000 {
        xs.push(close_to_one(dice));
    }
    // A power of two and the doubles next to it.
    for _ in 0..20_000 {
        let x = power_of_two((dice.next() % 2098) as i32 - 1074);
        xs.push(stepped(x, (dice.next() % 3) as i64));
    }
    // An answer beside a fraction of small parts: e to one, aimed to a dozen
    // digits and stepped a few doubles.
    for _ in 0..30_000 {
        let n = (1 + dice.next() % 4095) as f64;
        let size = n / f64::from(1u32 << (dice.next() % 13));
        let t = either(dice, size);
        let x = aimed_exp(t.clamp(-700.0, 700.0));
        xs.push(stepped(x, (dice.next() % 5) as i64 - 2));
    }
    // A sheet's own: a whole number, a thousandth, a count of millions.
    for _ in 0..30_000 {
        let n = (1 + dice.next() % 1_000_000) as f64;
        xs.push(match dice.next() % 3 {
            0 => n,
            1 => n / 1000.0,
            _ => n * 1_000_000.0,
        });
    }
    // A subnormal.
    for _ in 0..10_000 {
        xs.push(f64::from_bits(1 + dice.next() % ((1 << 52) - 1)));
    }
    xs
}

/// A power of ten as a sheet reads it from its digits, which the standard
/// library reads to the nearest double.
fn ten_to(k: i32) -> f64 {
    format!("1e{k}").parse().unwrap()
}

/// The numbers whose logarithm to the base 10 is taken, 200,000 in all.
pub(crate) fn log10_inputs() -> Vec<f64> {
    let mut dice = Dice(7703);
    let dice = &mut dice;
    let mut xs = Vec::with_capacity(200_000);
    for _ in 0..10_000 {
        xs.push(f64::from_bits(dice.next()));
    }
    for _ in 0..40_000 {
        xs.push(any_positive(dice));
    }
    for _ in 0..40_000 {
        xs.push(sheet(dice));
    }
    for _ in 0..20_000 {
        xs.push(beside_one(dice));
    }
    for _ in 0..10_000 {
        xs.push(close_to_one(dice));
    }
    // Every power of ten a double is near, and the doubles next to each.
    for _ in 0..30_000 {
        let x = ten_to((dice.next() % 632) as i32 - 323);
        xs.push(stepped(x, (dice.next() % 5) as i64 - 2));
    }
    // A sheet's own: a few digits at a power of ten, as its text is read.
    for _ in 0..30_000 {
        let digits = 1 + dice.next() % 99_999;
        let k = (dice.next() % 61) as i32 - 30;
        xs.push(format!("{digits}e{k}").parse().unwrap());
    }
    for _ in 0..20_000 {
        xs.push((1 + dice.next() % 10_000_000) as f64);
    }
    xs
}

/// The bases a sheet names.
const BASES: [f64; 16] = [
    2.0,
    10.0,
    core::f64::consts::E,
    0.5,
    3.0,
    7.0,
    1.5,
    0.1,
    16.0,
    100.0,
    1.1,
    1024.0,
    0.01,
    12.0,
    60.0,
    365.0,
];

/// A number and a base whose logarithm is a rational number: both whole
/// powers of one odd number, at places in the same proportion, or both
/// powers of two.
fn rational_pair(dice: &mut Dice) -> (f64, f64) {
    if dice.next() % 4 == 0 {
        let e = (dice.next() % 2098) as i32 - 1074;
        let f = (dice.next() % 2098) as i32 - 1074;
        let f = if f == 0 { 1 } else { f };
        return (power_of_two(e), power_of_two(f));
    }
    let root = 3 + 2 * (dice.next() % 49);
    // The greatest power of the root under 2^53.
    let mut most = 1u32;
    while root.pow(most + 1) < 1 << 53 {
        most += 1;
    }
    let most = u64::from(most);
    let (u, v) = (
        (1 + dice.next() % most) as u32,
        (1 + dice.next() % most) as u32,
    );
    let t = (dice.next() % 13) as i32 - 6;
    (
        root.pow(u) as f64 * power_of_two(u as i32 * t),
        root.pow(v) as f64 * power_of_two(v as i32 * t),
    )
}

/// The numbers and the bases of the logarithm to a base, 300,000 pairs.
pub(crate) fn log_inputs() -> Vec<(f64, f64)> {
    let mut dice = Dice(7704);
    let dice = &mut dice;
    let mut xs = Vec::with_capacity(300_000);
    // Any two doubles at all.
    for _ in 0..20_000 {
        xs.push((f64::from_bits(dice.next()), f64::from_bits(dice.next())));
    }
    for _ in 0..50_000 {
        xs.push((any_positive(dice), any_positive(dice)));
    }
    for _ in 0..50_000 {
        xs.push((sheet(dice), sheet(dice)));
    }
    // The bases a sheet names, of a number of its range, of any, and of a
    // whole one.
    for _ in 0..40_000 {
        let base = BASES[(dice.next() % 16) as usize];
        let x = match dice.next() % 3 {
            0 => sheet(dice),
            1 => any_positive(dice),
            _ => (1 + dice.next() % 1_000_000) as f64,
        };
        xs.push((x, base));
    }
    // The rational logarithms, and the doubles next to their numbers and
    // their bases, whose logarithms are none.
    for _ in 0..40_000 {
        let (x, base) = rational_pair(dice);
        xs.push(match dice.next() % 4 {
            0 => (stepped(x, 1), base),
            1 => (x, stepped(base, 1)),
            _ => (x, base),
        });
    }
    // A base beside 1, whose logarithm is as small as a double's last place.
    for _ in 0..30_000 {
        let base = beside_one(dice);
        let x = if dice.next() & 1 == 0 {
            sheet(dice)
        } else {
            any_positive(dice)
        };
        xs.push((x, base));
    }
    // A number beside 1 to a base of a sheet's range.
    for _ in 0..20_000 {
        xs.push((beside_one(dice), sheet(dice)));
    }
    // Both beside 1, a few doubles off: the quotient of two small whole
    // numbers and a little, which stands beside a double or beside a tie.
    for _ in 0..29_000 {
        let step = |dice: &mut Dice| {
            let k = (1 + dice.next() % 64) as f64;
            if dice.next() & 1 == 0 {
                1.0 + k * f64::EPSILON
            } else {
                1.0 - k * (f64::EPSILON / 2.0)
            }
        };
        xs.push((step(dice), step(dice)));
    }
    // And the nearest to a tie met: a number c doubles under 1 to the base
    // 2c doubles over it, c twice an odd number ([`beside_a_tie`]).
    for j in 0..1_000u64 {
        xs.push(beside_a_tie(2 * (2 * j + 1)));
    }
    // Whole numbers to a whole base.
    for _ in 0..20_000 {
        let x = (1 + dice.next() % 1_000_000) as f64;
        xs.push((x, (2 + dice.next() % 99) as f64));
    }
    xs
}

/// A number c doubles under 1 and the base 2c doubles over 1. With h the
/// distance between 1 and the double over it, the number is 1 - c·h/2 and
/// the base 1 + 2c·h, and the logarithm is less a quarter of 1 + 5c·h/4 +
/// 35c³·h³/96 and on: the term of h² is nothing. Where c is twice an odd
/// number the first two terms stand exactly between two doubles, and the
/// logarithm is 2^-154 of itself past that tie, times the cube of c's half.
fn beside_a_tie(c: u64) -> (f64, f64) {
    (
        1.0 - c as f64 * (f64::EPSILON / 2.0),
        1.0 + (2 * c) as f64 * f64::EPSILON,
    )
}

/// The four tables' answers, as they are held.
fn exps() -> Vec<u64> {
    exp_inputs().iter().map(|&x| held_bits(exp(x))).collect()
}

fn lns() -> Vec<u64> {
    ln_inputs().iter().map(|&x| held_bits(ln(x))).collect()
}

fn log10s() -> Vec<u64> {
    log10_inputs()
        .iter()
        .map(|&x| held_bits(log10(x)))
        .collect()
}

fn logs() -> Vec<u64> {
    log_inputs()
        .iter()
        .map(|&(x, base)| held_bits(log(x, base)))
        .collect()
}

/// Whether a number is the ways' to take a logarithm of: positive, finite
/// and not 1.
fn ordinary(x: f64) -> bool {
    x > 0.0 && x.is_finite() && x != 1.0
}

/// `digits` moved `bits` places up, in a number of `limbs` limbs.
fn moved(digits: &[u64], bits: usize, limbs: usize) -> Wide {
    let mut out = vec![0u64; limbs];
    let (whole, rest) = (bits / 64, bits % 64);
    for (i, &limb) in digits.iter().enumerate() {
        out[i + whole] |= limb << rest;
        if rest != 0 && limb >> (64 - rest) != 0 {
            out[i + whole + 1] |= limb >> (64 - rest);
        }
    }
    out
}

/// How far apart two numbers of the same limbs are.
fn apart(a: &[u64], b: &[u64]) -> Wide {
    let (mut more, less) = if wide::order(a, b) == Ordering::Less {
        (b.to_vec(), a)
    } else {
        (a.to_vec(), b)
    };
    wide::take(&mut more, less);
    more
}

/// A way's digits, their place and their bound.
type Had<'a> = (&'a [u64], i64, u128);

/// How much of its bound a way's digits take, in thousandths, against a
/// truer number's at its own place and within its own error: how far apart
/// the two are, less the truer's error, over the bound. Over a thousand, the
/// bound does not hold.
fn taken((digits, place, error): Had, (truer, truer_place, truer_error): Had) -> u64 {
    const ROOM: usize = 20;
    let up = usize::try_from(place - truer_place).expect("the truer number is the finer");
    let near = moved(digits, up, ROOM);
    let mut far = truer.to_vec();
    far.resize(ROOM, 0);
    let mut off = apart(&near, &far);
    let slack = [truer_error as u64, (truer_error >> 64) as u64];
    let mut least = vec![0u64; ROOM];
    least[..2].copy_from_slice(&slack);
    if wide::order(&off, &least) != Ordering::Greater {
        return 0;
    }
    wide::take(&mut off, &slack);
    // In thousandths of the bound, the bound at the truer number's place.
    let carry = wide::times_small(&mut off, 1000);
    assert_eq!(carry, 0);
    let bound = moved(&[error as u64, (error >> 64) as u64], up, ROOM);
    let mut thousandths = 0u64;
    while wide::order(&off, &bound) != Ordering::Less {
        wide::take(&mut off, &bound);
        thousandths += 1;
        assert!(thousandths <= 100_000, "a bound a hundred times too small");
    }
    thousandths
}

/// A quick approach's digits as limbs.
fn limbs(near: Approached<u128>) -> (Vec<u64>, i64, u128) {
    match near {
        Approached::Near {
            place,
            digits,
            error,
        } => (vec![digits as u64, (digits >> 64) as u64], place, error),
        _ => panic!("past the doubles"),
    }
}

/// A patient approach's digits.
fn wide_of(near: Approached<Wide>) -> Option<(Wide, i64, u128)> {
    match near {
        Approached::Near {
            place,
            digits,
            error,
        } => Some((digits, place, error)),
        _ => None,
    }
}

/// The primes an odd number under 2^12 is made of, each with its count; for
/// the second finding of a rational logarithm, by no division of one number
/// by the other.
fn primes(mut m: u64) -> Vec<(u64, i64)> {
    let mut found = Vec::new();
    let mut p = 3;
    while m > 1 {
        let mut times = 0;
        while m % p == 0 {
            m /= p;
            times += 1;
        }
        if times > 0 {
            found.push((p, times));
        }
        p += 2;
    }
    found
}

/// A rational logarithm by the primes of the two numbers' odd parts: of
/// m·2^e to the base n·2^f it is p/q where every prime's count in m, and e,
/// is p/q of its count in n, and f. Nothing where it is no rational number.
fn rational_by_primes((m, e): (u64, i64), (n, f): (u64, i64)) -> Option<(i64, i64)> {
    let (top, bottom) = (primes(m), primes(n));
    if top.is_empty() && e == 0 {
        return Some((0, 1));
    }
    let mut pairs: Vec<(i64, i64)> = vec![(e, f)];
    if top.len() != bottom.len() {
        return None;
    }
    for (&(p, a), &(q, b)) in top.iter().zip(&bottom) {
        if p != q {
            return None;
        }
        pairs.push((a, b));
    }
    // Every pair in one proportion, and not nothing over nothing alone.
    let &(a, b) = pairs.iter().find(|&&(a, b)| a != 0 || b != 0)?;
    if b == 0 {
        return None;
    }
    pairs.iter().all(|&(c, d)| c * b == d * a).then_some((a, b))
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The four tables as the functions answer them, each answer the nearest
    /// double by the oracle's reading of the witness file.
    const EXP: &str = "da9afc8ba785e0065fee64927a349e3f80b47692aa5d7f8406243673cc3862a2";
    const LN: &str = "e242b5e26c0a3761f75e8f452f571856a8c45bd7272a659488c37205c32c3baf";
    const LOG10: &str = "df3ca11657f398c506c8e88879213e92216bdbb06e00f9418f9e61bef5e62e22";
    const LOG: &str = "89402073283a62848d57fa667d8c5e73003301c9939e2eb25a30346a24d580e3";

    #[test]
    fn the_tables_are_these() {
        let (exps, lns) = (exp_inputs(), ln_inputs());
        let (log10s, logs) = (log10_inputs(), log_inputs());
        assert_eq!(
            (exps.len(), lns.len(), log10s.len(), logs.len()),
            (300_000, 300_000, 200_000, 300_000)
        );
        let theirs = [
            exps.iter()
                .filter(|x| x.is_finite() && x.abs() >= f64::EPSILON / 4.0 && x.abs() < 1024.0)
                .count(),
            lns.iter().filter(|&&x| ordinary(x)).count(),
            log10s.iter().filter(|&&x| ordinary(x)).count(),
            logs.iter()
                .filter(|&&(x, base)| ordinary(x) && ordinary(base))
                .count(),
        ];
        assert!(
            theirs[0] > 250_000
                && theirs[1] > 280_000
                && theirs[2] > 190_000
                && theirs[3] > 280_000,
            "{theirs:?} of them the ways' to answer"
        );
    }

    #[test]
    fn every_answer_is_the_nearest_double_as_an_oracle_read_it() {
        assert_eq!(digest(&exps()), EXP, "e to a number");
        assert_eq!(digest(&lns()), LN, "the natural logarithm");
        assert_eq!(digest(&log10s()), LOG10, "the logarithm to the base 10");
        assert_eq!(digest(&logs()), LOG, "the logarithm to a base");
    }

    #[test]
    fn the_answers_are_written_out_where_a_witness_asks_for_them() {
        // `VLA_EXPONENTIAL_WITNESS=<file>`: every argument and answer of the
        // four tables, a line each under its function's name, for
        // `tools/power_oracle.py` to read.
        let Ok(path) = std::env::var("VLA_EXPONENTIAL_WITNESS") else {
            return;
        };
        let mut text = String::new();
        for (x, z) in exp_inputs().into_iter().zip(exps()) {
            writeln!(text, "exp {:016x} {z:016x}", x.to_bits()).unwrap();
        }
        for (x, z) in ln_inputs().into_iter().zip(lns()) {
            writeln!(text, "ln {:016x} {z:016x}", x.to_bits()).unwrap();
        }
        for (x, z) in log10_inputs().into_iter().zip(log10s()) {
            writeln!(text, "log10 {:016x} {z:016x}", x.to_bits()).unwrap();
        }
        for ((x, base), z) in log_inputs().into_iter().zip(logs()) {
            writeln!(
                text,
                "log {:016x} {:016x} {z:016x}",
                x.to_bits(),
                base.to_bits()
            )
            .unwrap();
        }
        std::fs::write(path, text).unwrap();
    }

    #[test]
    fn the_hard_cases_are_answered_as_the_oracle_wrote_them() {
        let text = include_str!("../../testdata/exponential_cases.txt");
        let mut held = [0usize; 4];
        for line in text.lines() {
            let line = line.split('#').next().unwrap().trim();
            if line.is_empty() {
                continue;
            }
            let mut fields = line.split_whitespace();
            let name = fields.next().unwrap();
            let bits: Vec<u64> = fields
                .map(|field| u64::from_str_radix(field, 16).unwrap())
                .collect();
            let x = f64::from_bits(bits[0]);
            let (answer, which) = match (name, bits.len()) {
                ("exp", 2) => (exp(x), 0),
                ("ln", 2) => (ln(x), 1),
                ("log10", 2) => (log10(x), 2),
                ("log", 3) => (log(x, f64::from_bits(bits[1])), 3),
                _ => panic!("the line {line}"),
            };
            assert_eq!(held_bits(answer), bits[bits.len() - 1], "the line {line}");
            held[which] += 1;
        }
        assert!(
            held.iter().all(|&count| count >= 100),
            "{held:?} cases read, where the file holds more"
        );
    }

    #[test]
    fn every_way_asked_alone_answers_the_same_double() {
        let mut tried = [0usize; 4];
        let mut exact = [0usize; 2];
        for &x in exp_inputs().iter().step_by(23) {
            if !x.is_finite() || x == 0.0 {
                continue;
            }
            let (answer, way) = exp_by(Way::Quickly, x);
            // Past 2^11 the quick way reads nothing and the patient way says
            // which end of the doubles the answer is past.
            let quick = x.abs() < 2048.0;
            assert_eq!(way == Way::Quickly, quick, "e to {x:?}");
            assert_eq!(exp(x).to_bits(), answer.to_bits(), "e to {x:?}");
            let (patient, patient_way) = exp_by(Way::Patiently(4), x);
            assert_eq!(patient.to_bits(), answer.to_bits(), "e to {x:?}");
            assert_eq!(patient_way, Way::Patiently(4), "e to {x:?}");
            tried[0] += 1;
        }
        for &x in ln_inputs().iter().step_by(23).filter(|&&x| ordinary(x)) {
            let (answer, way) = ln_by(Way::Quickly, x);
            assert_eq!(way, Way::Quickly, "ln {x:?}");
            assert_eq!(
                ln_by(Way::Patiently(4), x),
                (answer, Way::Patiently(4)),
                "ln {x:?}"
            );
            tried[1] += 1;
        }
        for &x in log10_inputs().iter().step_by(17).filter(|&&x| ordinary(x)) {
            let (answer, way) = log10_by(Way::Exactly, x);
            // What the exact way answers, a way that approaches answers
            // alike: a rational logarithm is no tie.
            let (quick, quick_way) = log10_by(Way::Quickly, x);
            assert_eq!(quick.to_bits(), answer.to_bits(), "log10 {x:?}");
            assert_eq!(quick_way, Way::Quickly, "log10 {x:?}");
            assert_eq!(
                log10_by(Way::Patiently(4), x),
                (answer, Way::Patiently(4)),
                "log10 {x:?}"
            );
            exact[0] += usize::from(way == Way::Exactly);
            tried[2] += 1;
        }
        for &(x, base) in log_inputs()
            .iter()
            .step_by(29)
            .filter(|&&(x, base)| ordinary(x) && ordinary(base))
        {
            let (answer, way) = log_by(Way::Exactly, x, base);
            if way == Way::Patiently(4) {
                // The quick way's bound left two doubles: it has no answer.
                assert_eq!(log_by(Way::Quickly, x, base), (answer, way));
                continue;
            }
            let (quick, quick_way) = log_by(Way::Quickly, x, base);
            assert_eq!(quick.to_bits(), answer.to_bits(), "log {x:?} to {base:?}");
            assert_eq!(quick_way, Way::Quickly, "log {x:?} to {base:?}");
            assert_eq!(
                log_by(Way::Patiently(4), x, base),
                (answer, Way::Patiently(4)),
                "log {x:?} to {base:?}"
            );
            exact[1] += usize::from(way == Way::Exactly);
            tried[3] += 1;
        }
        assert!(
            tried.iter().all(|&count| count > 8_000) && exact[0] > 5 && exact[1] > 500,
            "{tried:?} tried, {exact:?} exact"
        );
    }

    #[test]
    fn a_way_s_bound_holds_its_error() {
        // Each way's digits against the patient way's at eight limbs, and
        // the most of its bound a way takes anywhere in the sample, in
        // thousandths: the quick ways' and the patient way's at four limbs.
        let mut most = [0u64; 8];
        let mut tried = [0usize; 4];
        let mut hold = |which: usize, had: (&[u64], i64, u128), truer: (&[u64], i64, u128)| {
            let thousandths = taken(had, truer);
            assert!(thousandths <= 1000, "way {which} takes {thousandths}");
            most[which] = most[which].max(thousandths);
        };
        for &x in exp_inputs().iter().step_by(37) {
            if !x.is_finite() || x.abs() < power_of_two(-60) || x.abs() >= 2048.0 {
                continue;
            }
            let (size, down) = (parts(x.abs()), x < 0.0);
            let Some((truer, place, error)) = wide_of(exp_raised(size, down, 8)) else {
                continue;
            };
            let truer = (&truer[..], place, error);
            if let Some(Approached::Near {
                place,
                digits,
                error,
            }) = exp_approached(size, down)
            {
                let digits = [digits as u64, (digits >> 64) as u64];
                hold(0, (&digits[..], place, error), truer);
            }
            let (digits, place, error) = wide_of(exp_raised(size, down, 4)).unwrap();
            hold(4, (&digits[..], place, error), truer);
            tried[0] += 1;
        }
        for &x in ln_inputs().iter().step_by(37).filter(|&&x| ordinary(x)) {
            let x = parts(x);
            let (truer, place, error) = wide_of(ln_raised(x, 8)).unwrap();
            let truer = (&truer[..], place, error);
            let (digits, place, error) = limbs(ln_approached(x));
            hold(1, (&digits[..], place, error), truer);
            let (digits, place, error) = wide_of(ln_raised(x, 4)).unwrap();
            hold(5, (&digits[..], place, error), truer);
            tried[1] += 1;
        }
        let ten = parts(10.0);
        for &x in log10_inputs().iter().step_by(29).filter(|&&x| ordinary(x)) {
            let x = parts(x);
            let (truer, place, error) = wide_of(log_raised(x, ten, 8)).unwrap();
            let truer = (&truer[..], place, error);
            let (digits, place, error) = limbs(log10_approached(x));
            hold(2, (&digits[..], place, error), truer);
            let (digits, place, error) = wide_of(log_raised(x, ten, 4)).unwrap();
            hold(6, (&digits[..], place, error), truer);
            tried[2] += 1;
        }
        for &(x, base) in log_inputs()
            .iter()
            .step_by(37)
            .filter(|&&(x, base)| ordinary(x) && ordinary(base))
        {
            let (x, base) = (parts(x), parts(base));
            let (truer, place, error) = wide_of(log_raised(x, base, 8)).unwrap();
            let truer = (&truer[..], place, error);
            let (digits, place, error) = limbs(log_approached(x, base));
            hold(3, (&digits[..], place, error), truer);
            let (digits, place, error) = wide_of(log_raised(x, base, 4)).unwrap();
            hold(7, (&digits[..], place, error), truer);
            tried[3] += 1;
        }
        assert!(tried.iter().all(|&count| count > 5_000), "{tried:?} tried");
        // The most taken, as measured: the quick ways of e to a number, the
        // natural logarithm, the logarithm to the base 10 and to a base, then
        // the patient way's of each at four limbs. No way takes more than
        // 52 hundredths of its bound, so each bound holds with as much to
        // spare, and a change that takes more of one moves its number here.
        assert_eq!(
            most,
            [416, 518, 455, 230, 157, 299, 134, 128],
            "the most of each bound taken, in thousandths"
        );
    }

    #[test]
    fn a_rational_logarithm_is_found_exactly_and_every_one_is() {
        // Every pair of whole powers of an odd number under 100, at places
        // in every proportion from six down to six up, and the powers of
        // two: the logarithm is the one whole number over the other, as
        // IEEE 754 divides them.
        let mut found = 0;
        for root in (3..100u64).step_by(2) {
            let mut most = 1u32;
            while root.pow(most + 1) < 1 << 53 {
                most += 1;
            }
            for u in 1..=most {
                for v in 1..=most {
                    for t in -6..=6i32 {
                        let x = root.pow(u) as f64 * power_of_two(u as i32 * t);
                        let base = root.pow(v) as f64 * power_of_two(v as i32 * t);
                        let wanted = f64::from(u) / f64::from(v);
                        assert_eq!(
                            log_by(Way::Exactly, x, base),
                            (wanted, Way::Exactly),
                            "{root}^{u} to {root}^{v} at {t}"
                        );
                        assert_eq!(log(x, base), wanted);
                        // A double off, the logarithm is no rational number.
                        let (_, way) = log_by(Way::Exactly, stepped(x, 1), base);
                        assert_ne!(way, Way::Exactly, "{root}^{u} to {root}^{v} at {t}");
                        found += 1;
                    }
                }
            }
        }
        for e in -1074..=1023i32 {
            for f in [-1074, -52, -3, -2, -1, 1, 2, 3, 7, 10, 64, 1023] {
                let wanted = f64::from(e) / f64::from(f);
                let (x, base) = (power_of_two(e), power_of_two(f));
                if e == 0 {
                    continue;
                }
                assert_eq!(log_by(Way::Exactly, x, base), (wanted, Way::Exactly));
                assert_eq!(log(x, base).to_bits(), wanted.to_bits(), "2^{e} to 2^{f}");
                found += 1;
            }
            // A power of two has no rational logarithm to a base that is
            // none, nor a number that is none to a power of two.
            if e != 0 {
                assert_eq!(rational(parts(power_of_two(e)), parts(3.0)), None);
                assert_eq!(rational(parts(3.0), parts(power_of_two(e))), None);
            }
        }
        // The powers of ten a double holds, 10 to 10^22, and no other.
        let mut tens = 0;
        for k in 1..=22i32 {
            let x = ten_to(k);
            assert_eq!(log10_by(Way::Exactly, x), (f64::from(k), Way::Exactly));
            assert_eq!(log10(x), f64::from(k));
            assert_eq!(log(x, 10.0), f64::from(k));
            assert_eq!(log_by(Way::Exactly, x, 10.0), (f64::from(k), Way::Exactly));
            tens += 1;
        }
        for k in (-307..=308i32).filter(|k| !(0..=22).contains(k)) {
            let (answer, way) = log10_by(Way::Exactly, ten_to(k));
            assert_eq!(way, Way::Quickly, "10^{k}");
            // The double nearest a power of ten no double holds is so near
            // it that its logarithm rounds to the whole number all the same.
            assert_eq!(answer, f64::from(k), "10^{k}");
        }
        assert_eq!((found, tens), (105_933, 22));
    }

    #[test]
    fn the_rational_logarithms_are_the_primes_too() {
        // Every pair of small numbers, m·2^e to the base n·2^f: what the
        // division finds is what the primes of the two numbers find.
        let (mut rationals, mut none) = (0, 0);
        let odds: Vec<u64> = (1..=243u64).step_by(2).collect();
        for &m in &odds {
            for &n in &odds {
                for (e, f) in [
                    (0, 0),
                    (0, 1),
                    (1, 0),
                    (1, 1),
                    (2, 1),
                    (1, 2),
                    (3, 2),
                    (-2, 4),
                    (6, -4),
                    (5, 5),
                ] {
                    if (m == 1 && e == 0) || (n == 1 && f == 0) {
                        continue;
                    }
                    let x = m as f64 * power_of_two(e);
                    let base = n as f64 * power_of_two(f);
                    let ours = rational(parts(x), parts(base));
                    let theirs = rational_by_primes((m, i64::from(e)), (n, i64::from(f)));
                    match (ours, theirs) {
                        (None, None) => none += 1,
                        (Some((a, b)), Some((c, d))) => {
                            assert_eq!(a * d, c * b, "{m}·2^{e} to {n}·2^{f}");
                            rationals += 1;
                        }
                        _ => panic!("{m}·2^{e} to {n}·2^{f}: {ours:?} and {theirs:?}"),
                    }
                }
            }
        }
        // 420 of the pairs a rational logarithm, by both findings, and
        // 147,933 none by both.
        assert_eq!((rationals, none), (420, 147_933));
    }

    #[test]
    fn a_logarithm_a_hundred_digits_short_of_a_tie_is_the_patient_way_s() {
        // [`beside_a_tie`]: the logarithm is under nothing, and its size a
        // quarter and 5c/16 of the distance h between 1 and the double over
        // it. The doubles over a quarter are h/4 apart, so that is 5c/4 of
        // them: with c twice an odd number, exactly between two. It is past
        // that tie by 35c³h³/384, 2^-154 of itself times the cube of c's
        // half. No logarithm of these is a rational number, so no way
        // answers it exactly; the quick way's 120 bits cannot tell it from
        // the tie; and the first of the patient way's widths can. The answer
        // is the double past the tie.
        for odd in [1u64, 3, 5, 7, 9, 101] {
            let c = 2 * odd;
            let (x, base) = beside_a_tie(c);
            // 5c/4 of them is a whole number and a half: the double past it.
            let past = -f64::from_bits(0.25f64.to_bits() + (5 * c / 2).div_ceil(2));
            let patiently = (past, Way::Patiently(4));
            assert_eq!(log_by(Way::Exactly, x, base), patiently, "{c}");
            assert_eq!(log_by(Way::Quickly, x, base), patiently, "{c}");
            assert_eq!(log(x, base), past, "{c}");
            // The same pair asked for more width answers the same double.
            assert_eq!(log_by(Way::Patiently(8), x, base).0, past, "{c}");
        }
        assert_eq!(WIDEST, 64);
    }

    #[test]
    fn an_answer_the_widest_cannot_settle_is_the_double_nearest_its_digits() {
        // e to 2^-26 is 1 + 2^-26 + 2^-53 and 2^-80 more: 2^-80 past a tie.
        // A width of one limb cannot tell it from the tie; held to that
        // width as the widest, the patient way answers one of the two
        // doubles beside it, and says that it judged. Two limbs settle it.
        let x = power_of_two(-26);
        let (under, over) = (1.0 + x, 1.0 + x + f64::EPSILON);
        let size = parts(x);
        let (judged, way) = patiently(Way::Patiently(1), 1, |n| exp_raised(size, false, n));
        assert_eq!(way, Way::Judged);
        assert!(judged == under || judged == over, "{judged:?}");
        assert_eq!(
            patiently(Way::Patiently(1), 2, |n| exp_raised(size, false, n)),
            (over, Way::Patiently(2))
        );
        assert_eq!(exp_by(Way::Patiently(1), x), (over, Way::Patiently(2)));
        assert_eq!(exp(x), over);
        // A logarithm at one limb, its number beside 1: the bound is too
        // great to count, and the width after settles it.
        let (x, base) = (1.0 + f64::EPSILON, 3.0);
        let (answer, way) = log_by(Way::Exactly, x, base);
        assert_eq!(way, Way::Quickly);
        let (wide, wide_way) = log_by(Way::Patiently(1), x, base);
        assert_eq!(wide.to_bits(), answer.to_bits());
        assert!(matches!(wide_way, Way::Patiently(2 | 4)), "{wide_way:?}");
    }

    #[test]
    fn e_to_a_number_at_the_ends_of_its_reach() {
        // Under 2^-54 in size the answer is 1, which the ways find too, at
        // the least double as at the bound.
        for k in [-54, -55, -60, -100, -500, -1022, -1074] {
            for x in [power_of_two(k), -power_of_two(k)] {
                assert_eq!(exp(x), 1.0, "e to {x:?}");
                assert_eq!(exp_by(Way::Quickly, x), (1.0, Way::Quickly), "e to {x:?}");
                assert_eq!(
                    exp_by(Way::Patiently(4), x),
                    (1.0, Way::Patiently(4)),
                    "e to {x:?}"
                );
            }
        }
        // The doubles next to the bound, which the ways answer: the one
        // under 1 is e to the first number past it.
        let bound = f64::EPSILON / 4.0;
        assert_eq!(exp(stepped(bound, -1)), 1.0);
        assert_eq!(exp(bound), 1.0);
        assert_eq!(exp(-bound), 1.0);
        assert_eq!(exp(stepped(-bound, 1)), 1.0 - f64::EPSILON / 2.0);
        // Twice the bound is the distance from 1 to the tie over it, and e
        // to it is past that tie by 2^-107.
        assert_eq!(exp(stepped(2.0 * bound, -1)), 1.0);
        assert_eq!(exp(2.0 * bound), 1.0 + f64::EPSILON);
        // From 2^10 in size the answer is past the doubles, which the
        // patient way finds too, at the greatest double as at the bound.
        for x in [1024.0, 1500.0, 2048.0, 1e10, 1e300, f64::MAX] {
            assert_eq!(exp(x), f64::INFINITY);
            assert_eq!(exp(-x), 0.0);
            let patient = exp_by(Way::Patiently(4), x);
            assert_eq!(patient, (f64::INFINITY, Way::Patiently(4)), "e to {x:?}");
            assert_eq!(exp_by(Way::Patiently(4), -x), (0.0, Way::Patiently(4)));
        }
        // The greatest double's logarithm and the double after it; the least
        // double's, and half the least double's, a subnormal answer kept.
        assert_eq!(exp(ENDS[0]), 1.797_693_134_862_273_2e308);
        assert_eq!(exp(stepped(ENDS[0], 1)), f64::INFINITY);
        assert_eq!(exp(709.0), 8.218_407_461_554_972e307);
        assert_eq!(exp(710.0), f64::INFINITY);
        assert_eq!(exp(ENDS[1]).to_bits(), 0x0010_0000_0000_007c);
        assert_eq!(exp(stepped(ENDS[1], 1)).to_bits(), 0x000f_ffff_ffff_fe7c);
        assert_eq!(exp(-745.0).to_bits(), 1);
        assert_eq!(exp(stepped(ENDS[3], -1)).to_bits(), 1);
        assert_eq!(exp(ENDS[3]), 0.0);
        assert_eq!(exp(-746.0), 0.0);
    }

    #[test]
    fn the_values_that_have_no_answer_are_c_s() {
        let (nan, inf) = (f64::NAN, f64::INFINITY);
        assert!(exp(nan).is_nan());
        assert_eq!(exp(inf), inf);
        assert_eq!(exp(-inf).to_bits(), 0);
        assert_eq!(exp(0.0), 1.0);
        assert_eq!(exp(-0.0), 1.0);
        for f in [ln, log10] {
            assert!(f(nan).is_nan());
            assert!(f(-1.0).is_nan());
            assert!(f(-inf).is_nan());
            assert!(f(-f64::from_bits(1)).is_nan());
            assert_eq!(f(0.0), -inf);
            assert_eq!(f(-0.0), -inf);
            assert_eq!(f(inf), inf);
            assert_eq!(f(1.0).to_bits(), 0);
        }
        // A logarithm to a base is one natural logarithm over another, as
        // IEEE 754 divides what C answers for the two; but a quotient that is
        // nothing is 0 with no sign, whatever it was divided by, and the
        // bits are compared, which tell a negative zero from 0.
        for (x, base, wanted) in [
            (8.0, 1.0, inf),
            (0.5, 1.0, -inf),
            (0.0, 2.0, -inf),
            (0.0, 0.5, inf),
            (inf, 2.0, inf),
            (inf, 0.5, -inf),
            (2.0, 0.0, 0.0),
            (0.5, 0.0, 0.0),
            (2.0, inf, 0.0),
            (0.5, inf, 0.0),
            (1.0, 2.0, 0.0),
            (1.0, 0.5, 0.0),
            (1.0, 0.0, 0.0),
            (1.0, inf, 0.0),
            (0.0, 1.0, -inf),
            (inf, 1.0, inf),
        ] {
            assert_eq!(
                log(x, base).to_bits(),
                wanted.to_bits(),
                "log {x:?} to {base:?}"
            );
        }
        for (x, base) in [
            (1.0, 1.0),
            (0.0, 0.0),
            (inf, inf),
            (0.0, inf),
            (inf, 0.0),
            (-1.0, 2.0),
            (2.0, -1.0),
            (nan, 2.0),
            (2.0, nan),
            (-0.5, 1.0),
            (1.0, -3.0),
        ] {
            assert!(log(x, base).is_nan(), "log {x:?} to {base:?}");
        }
    }

    #[test]
    fn nothing_has_no_sign() {
        // The logarithm of 1 is 0 exactly, the one answer of a logarithm
        // that is exact for every base, and a true 0 has no sign: it is +0 to
        // a base on either side of 1, where one natural logarithm over
        // another would give it the sign of the base's. The bits are
        // compared, since -0 equals 0 as numbers.
        let mut dice = Dice(12);
        let mut bases = vec![
            0.5,
            2.0,
            10.0,
            0.1,
            f64::from_bits(1),
            f64::from_bits(0x0000_0020_0000_0001),
            f64::MIN_POSITIVE,
            f64::MAX,
            stepped(1.0, 1),
            stepped(1.0, -1),
            0.0,
            f64::INFINITY,
        ];
        for _ in 0..2_000 {
            bases.push(any_positive(&mut dice));
            bases.push(beside_one(&mut dice));
        }
        let mut under = 0;
        for base in bases {
            if base == 1.0 {
                continue;
            }
            assert_eq!(log(1.0, base).to_bits(), 0, "log 1 to {base:?}");
            under += usize::from(base < 1.0);
        }
        assert!(under > 500, "{under} bases under 1");
        assert_eq!(ln(1.0).to_bits(), 0);
        assert_eq!(log10(1.0).to_bits(), 0);
        // e to a number is never under nothing, and where it is nothing it
        // is +0.
        for x in [-746.0, -1e300, f64::NEG_INFINITY] {
            assert_eq!(exp(x).to_bits(), 0, "e to {x:?}");
        }
        // And no answer of the four tables is a negative zero.
        let answers = [exps(), lns(), log10s(), logs()];
        let zeros = answers.iter().flatten().filter(|&&z| z == 0).count();
        assert!(answers.iter().flatten().all(|&z| z != 1 << 63));
        assert!(zeros > 1_000, "{zeros} answers of the tables nothing");
    }

    #[test]
    fn a_logarithm_keeps_what_it_stands_for() {
        let mut dice = Dice(11);
        for round in 0..20_000 {
            let x = if round % 2 == 0 {
                sheet(&mut dice)
            } else {
                any_positive(&mut dice)
            };
            if x == 1.0 {
                continue;
            }
            // A number to its own base is 1, and to its reciprocal's, where
            // that is a double, less 1.
            assert_eq!(log(x, x), 1.0, "{x:?}");
            // To the base 10 it is the logarithm to the base 10.
            assert_eq!(log(x, 10.0).to_bits(), log10(x).to_bits(), "{x:?}");
            // A logarithm changes its sign with the side of 1 its number is on.
            assert_eq!(ln(x) < 0.0, x < 1.0, "{x:?}");
            assert_eq!(log10(x) < 0.0, x < 1.0, "{x:?}");
        }
        // Every power of two to the base 2 is its place, to a half less
        // its place, and to 4 half its place.
        for e in -1074..=1023i32 {
            let x = power_of_two(e);
            assert_eq!(log(x, 2.0).to_bits(), f64::from(e).to_bits(), "2^{e}");
            if e != 0 {
                assert_eq!(log(x, 0.5), -f64::from(e), "2^{e}");
                assert_eq!(log(x, 4.0), f64::from(e) / 2.0, "2^{e}");
                assert_eq!(log(x, 0.125), f64::from(e) / -3.0, "2^{e}");
            }
        }
    }

    #[test]
    fn the_quick_way_answers_what_the_exact_way_leaves() {
        // Of each table: the arguments that are no way's, the exact way's,
        // the quick way's and the patient way's.
        let mut counts = [[0usize; 4]; 4];
        let mut count = |which: usize, way: Option<Way>| {
            counts[which][match way {
                None => 0,
                Some(Way::Exactly) => 1,
                Some(Way::Quickly) => 2,
                Some(Way::Patiently(_) | Way::Judged) => 3,
            }] += 1;
        };
        for x in exp_inputs() {
            let theirs = x.is_finite() && x.abs() >= f64::EPSILON / 4.0 && x.abs() < 1024.0;
            count(0, theirs.then(|| exp_by(Way::Quickly, x).1));
        }
        for x in ln_inputs() {
            count(1, ordinary(x).then(|| ln_by(Way::Quickly, x).1));
        }
        for x in log10_inputs() {
            count(2, ordinary(x).then(|| log10_by(Way::Exactly, x).1));
        }
        let beside: Vec<(u64, u64)> = (0..1_000u64)
            .map(|j| beside_a_tie(2 * (2 * j + 1)))
            .map(|(x, base)| (x.to_bits(), base.to_bits()))
            .collect();
        for (x, base) in log_inputs() {
            let theirs = ordinary(x) && ordinary(base);
            let way = theirs.then(|| log_by(Way::Exactly, x, base).1);
            if matches!(way, Some(Way::Patiently(_) | Way::Judged)) {
                // The first width settles it, and it is one of the thousand.
                assert_eq!(way, Some(Way::Patiently(4)), "log {x:?} to {base:?}");
                assert!(
                    beside.contains(&(x.to_bits(), base.to_bits())),
                    "log {x:?} to {base:?}"
                );
            }
            count(3, way);
        }
        // As counted. No argument of the first three tables asks the patient
        // way, and of the fourth's 913 that do, every one is of the thousand a
        // hundred digits short of a tie, [`beside_a_tie`].
        assert_eq!(
            counts,
            [
                [36_343, 0, 263_657, 0],
                [10_037, 0, 289_963, 0],
                [4_981, 208, 194_811, 0],
                [15_065, 20_167, 263_855, 913],
            ]
        );
    }

    /// `a × 2^127 ÷ b`, rounded down, a bit at a time: what [`quotient`]
    /// is held to.
    fn quotient_by_bits(a: u128, b: u128) -> u128 {
        let (mut rest, mut found) = if a >= b { (a - b, 1u128) } else { (a, 0) };
        for _ in 0..127 {
            // What is left is under the divisor; twice it may pass 128 bits,
            // and is then over the divisor for certain.
            let carried = rest >> 127 == 1;
            rest <<= 1;
            found <<= 1;
            if carried || rest >= b {
                rest = rest.wrapping_sub(b);
                found |= 1;
            }
        }
        found
    }

    #[test]
    fn the_quotient_in_two_digits_is_the_quotient() {
        // q = a·2^127 ÷ b rounded down: q·b is at most a·2^127 and (q + 1)·b
        // is over it, each a number of 256 bits as its two halves; and q is
        // the quotient found a bit at a time.
        let mut dice = Dice(13);
        let top = 1u128 << 127;
        let any = |dice: &mut Dice| {
            top | (((u128::from(dice.next()) << 64) | u128::from(dice.next())) >> 1)
        };
        // The divisors a guessed digit is most often too great for: the least
        // top digit over the greatest bottom one, and those beside them.
        let hard = |dice: &mut Dice| {
            let top_digit = match dice.next() % 3 {
                0 => 1u64 << 63,
                1 => (1u64 << 63) + dice.next() % 4,
                _ => u64::MAX - dice.next() % 4,
            };
            let bottom_digit = match dice.next() % 3 {
                0 => u64::MAX - dice.next() % 4,
                1 => dice.next() % 4,
                _ => dice.next(),
            };
            (u128::from(top_digit) << 64) | u128::from(bottom_digit)
        };
        let mut guessed = [0usize; 2];
        for round in 0..200_000 {
            let b = match round % 5 {
                0 => top,
                1 => u128::MAX - u128::from(dice.next() % 5),
                2 | 3 => hard(&mut dice),
                _ => any(&mut dice),
            };
            let a = match round % 7 {
                0 => b,
                1 => top | (b.wrapping_add(u128::from(dice.next() % 3)) >> 1),
                // A dividend whose top digits are the divisor's top digit, where
                // a guess is the greatest digit there is.
                2 => top | (b & (u128::from(u64::MAX) << 64)) | u128::from(dice.next()),
                3 => top | (b - 1),
                _ => any(&mut dice),
            };
            let q = quotient(a, b);
            assert_eq!(q, quotient_by_bits(a, b), "{a:x} over {b:x}");
            let dividend = (a >> 1, (a & 1) << 127);
            let product = (high(q, b), q.wrapping_mul(b));
            assert!(product <= dividend, "{a:x} over {b:x}");
            let (low, carry) = product.1.overflowing_add(b);
            assert!(
                (product.0 + u128::from(carry), low) > dividend,
                "{a:x} over {b:x}"
            );
            // How often the top digit's guess was the digit, and how often not.
            let guess = ((a >> 1) / (b >> 64)).min(u128::from(u64::MAX));
            guessed[usize::from(guess != q >> 64)] += 1;
        }
        assert!(
            guessed[0] > 50_000 && guessed[1] > 50_000,
            "{guessed:?} guesses right and too great"
        );
        assert_eq!(quotient(top, top), top);
        assert_eq!(quotient(u128::MAX, top), u128::MAX);
        assert_eq!(quotient(top, u128::MAX), 1 << 126);
    }

    #[test]
    fn a_number_is_lifted_to_the_second_bit_of_its_whole_limb() {
        let mut dice = Dice(17);
        for _ in 0..2_000 {
            let n = 1 + (dice.next() % 6) as usize;
            let mut a: Wide = (0..=n).map(|_| dice.next()).collect();
            // A leading bit anywhere under the top one.
            let length = 1 + (dice.next() as usize) % (64 * (n + 1) - 1);
            for (i, limb) in a.iter_mut().enumerate() {
                let under = length.saturating_sub(64 * i).min(64);
                *limb = if under == 0 { 0 } else { *limb >> (64 - under) };
            }
            a[(length - 1) / 64] |= 1 << ((length - 1) % 64);
            let before = a.clone();
            let places = wide::lifted(&mut a);
            assert_eq!(wide::length(&a), 64 * (n + 1) - 1);
            assert_eq!(places, 64 * (n + 1) - 1 - length);
            // Moved back down, it is the number it was.
            wide::down(&mut a, places);
            assert_eq!(a, before);
        }
        // One number over another, both lifted: 3 over 2 is 1 1/2.
        let (mut a, mut b) = (wide::whole(2, 3), wide::whole(2, 2));
        let (i, j) = (wide::lifted(&mut a), wide::lifted(&mut b));
        assert_eq!((i, j), (61, 61));
        assert_eq!(wide::over(&a, &b), vec![0, 1 << 63, 1]);
    }
}
