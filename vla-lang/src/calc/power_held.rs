//! What holds the power to its claim (KERNEL.77's second slice), the tests'
//! alone: that `x^y` is the double nearest the true power.
//!
//! The claim is the mathematics', so its witness is an instrument that shares
//! no line with the crate: `tools/power_oracle.py`, Python's decimal
//! arithmetic at as many digits as an answer takes, and whole numbers where a
//! power is exact. It read every answer of two tables, the powers' table of
//! `libm_held.rs` and the million and more of [`more_inputs`], and found each
//! the nearest double; the two digests below are those answers', so that a
//! change which moves one of them fails here by name. It wrote the hard
//! cases of `testdata/power_cases.txt` itself, which are held one by one.
//!
//! The rest holds the ways to each other, since the oracle sees an answer and
//! not the way it came: the quick way's bound against the patient way's
//! digits, the patient way's against its own at twice the width, every way
//! asked alone for the same double, a tie found exactly and by no other way,
//! and the tables against the kernel's own writing of them.

use core::cmp::Ordering;
use core::fmt::Write as _;

use super::libm;
use super::libm_held::{digest, held_bits, power_inputs, powers, Dice};
use super::libm_held::{EDGE_BASES, EDGE_EXPONENTS};
use super::power::{approached, beyond, parts, pow, raised, settled_quickly, sketched, ways};
use super::power::{product, product_by_halves, Approached, Parts, Way, WIDEST};
use super::power_tables::{FOLD, RECIPROCALS};
use super::wide::{self, Wide};

/// The limbs the tables are computed in: 384 bits, twice an entry's and more.
const LIMBS: usize = 6;

/// The whole number of units of 2^-`bits` nearest a number of [`LIMBS`] limbs
/// known to within `error` of its own units; the error must leave one.
fn rounded(value: &[u64], error: u64, bits: usize) -> Wide {
    let shift = 64 * LIMBS - bits;
    let mut half = vec![0u64; LIMBS + 1];
    half[(shift - 1) / 64] = 1 << ((shift - 1) % 64);
    let (mut low, mut high) = (value.to_vec(), value.to_vec());
    wide::add(&mut low, &half);
    wide::take(&mut low, &[error + 1]);
    wide::add(&mut high, &half);
    wide::add(&mut high, &[error + 1]);
    wide::down(&mut low, shift);
    wide::down(&mut high, shift);
    assert_eq!(
        low, high,
        "an entry the kernel's error leaves two readings of"
    );
    low
}

/// A rounded entry as a number of 128 bits.
fn narrow(entry: &[u64]) -> u128 {
    assert!(wide::nothing(&entry[2..]), "an entry past 128 bits");
    u128::from(entry[0]) | (u128::from(entry[1]) << 64)
}

/// An interval's reciprocal: 2^18 over the interval's middle in 512ths, to the
/// nearest, and twice that from the fold on; 1 itself at the two ends.
fn reciprocal(interval: usize) -> u16 {
    if interval == 0 || interval == 255 {
        return 512;
    }
    let middle = 513 + 2 * interval as u32;
    let top: u32 = if interval < FOLD { 1 << 18 } else { 1 << 19 };
    ((2 * top + middle) / (2 * middle)) as u16
}

/// The tables' file as the kernel writes it.
fn tables_text() -> String {
    let (two, two_short) = wide::log_two(LIMBS);
    let mut text = String::from(
        "//! The quick power's tables (KERNEL.77's second slice), written by the crate's\n\
         //! own whole-number kernel and by no hand: `VLA_BLESS=1 cargo test -p vla-lang\n\
         //! --lib power_held` writes this file again, and the same test holds every\n\
         //! entry to the kernel's computation of it (`power_held.rs`).\n\
         //!\n\
         //! A base is 2^k times a number w from the root of a half to the root of 2,\n\
         //! and w times a reciprocal c of ten bits is 1 + r, r under 2^-8 either way,\n\
         //! so that the base's logarithm to the base 2 is k, less c's, plus that of\n\
         //! 1 + r, a short series. The answer is 2 to a whole number, times a 256th\n\
         //! root of 2 to a whole power, times e to what is left, a short series again.\n\
         \n\
         /// The first of the 256 intervals of a base's digits, [1, 2), whose w is half\n\
         /// the digits: from here on a base is read as under 1 and its k is one more.\n",
    );
    writeln!(text, "pub(crate) const FOLD: usize = {FOLD};\n").unwrap();
    text.push_str(
        "/// An interval's reciprocal c, in 512ths: w times it is within 2^-8 of 1. The\n\
         /// first and the last are 1 itself, so that a base beside 1 keeps its distance\n\
         /// from 1 exactly.\n\
         pub(crate) const RECIPROCALS: [u16; 256] = [\n",
    );
    for row in 0..16 {
        let entries: Vec<String> = (16 * row..16 * row + 16)
            .map(|interval| reciprocal(interval).to_string())
            .collect();
        writeln!(text, "    {},", entries.join(", ")).unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// Less the logarithm to the base 2 of each reciprocal, in units of 2^-189 to\n\
         /// the nearest, a number of 192 bits least limb first, a negative one as its\n\
         /// complement.\n\
         pub(crate) const LOGARITHMS: [[u64; 3]; 256] = [\n",
    );
    for interval in 0..256 {
        // The reciprocal over 512 has a logarithm between a half's root's and
        // 2's root's; over the logarithm of 2 it is the entry, less its sign.
        let c = u64::from(reciprocal(interval));
        let (log, _, log_short) = wide::log_of(c, 512, LIMBS);
        let quotient = wide::over(&log, &two);
        let entry = rounded(&quotient, 2 * (log_short + two_short) + 2, 189);
        assert!(wide::nothing(&entry[3..]));
        let mut limbs = [entry[0], entry[1], entry[2]];
        if c > 512 {
            // Less a logarithm that is positive: the complement.
            let mut carry = true;
            for limb in &mut limbs {
                let (flipped, carried) = (!*limb).overflowing_add(u64::from(carry));
                *limb = flipped;
                carry = carried;
            }
        }
        writeln!(
            text,
            "    [0x{:016x}, 0x{:016x}, 0x{:016x}],",
            limbs[0], limbs[1], limbs[2]
        )
        .unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// The series of the logarithm to the base 2 of 1 + r, over r: the term of\n\
         /// r^k is (-1)^k / ((k + 1) ln 2), in units of 2^-126 to the nearest.\n\
         pub(crate) const LOG_SERIES: [i128; 16] = [\n",
    );
    // 1 over the logarithm of 2: off by under three of the logarithm's errors.
    let inverse = wide::over(&wide::whole(LIMBS, 1), &two);
    for k in 0..16u64 {
        let mut term = inverse.clone();
        wide::over_small(&mut term, k + 1);
        let entry = narrow(&rounded(&term, 3 * two_short + 2, 126));
        let sign = if k % 2 == 1 { "-" } else { "" };
        writeln!(text, "    {sign}0x{entry:032x},").unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// The natural logarithm of 2, in units of 2^-128 to the nearest.\n",
    );
    writeln!(
        text,
        "pub(crate) const LOG_OF_TWO: u128 = 0x{:032x};\n",
        narrow(&rounded(&two, two_short, 128))
    )
    .unwrap();
    text.push_str(
        "/// The series of e to a number: the term of its k-th power is 1 over k's\n\
         /// factorial, in units of 2^-127 to the nearest.\n\
         pub(crate) const EXP_SERIES: [u128; 12] = [\n",
    );
    let mut factorial = 1u64;
    for k in 0..12u64 {
        factorial *= k.max(1);
        let mut term = wide::whole(LIMBS, 1);
        wide::over_small(&mut term, factorial);
        writeln!(text, "    0x{:032x},", narrow(&rounded(&term, 1, 127))).unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// 2 to each 256th from none to 255 of them, in units of 2^-127 to the nearest.\n\
         pub(crate) const ROOTS: [u128; 256] = [\n",
    );
    for j in 0..256u64 {
        // e to j 256ths of the logarithm of 2: the series' own error, and
        // under three times its argument's.
        let mut part = two.clone();
        wide::times_small(&mut part, j);
        wide::down(&mut part, 8);
        let (root, root_short) = wide::e_to(&part);
        let entry = rounded(&root, root_short + 3 * two_short + 3, 127);
        writeln!(text, "    0x{:032x},", narrow(&entry)).unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// The logarithm of e to the base 2, in units of 2^-189 to the nearest, a\n\
         /// number of 192 bits least limb first: e to a number is 2 to the number\n\
         /// times this (KERNEL.77's fourth slice, `exponential.rs`).\n\
         pub(crate) const LOG2_OF_E: [u64; 3] = [\n",
    );
    let entry = rounded(&inverse, 3 * two_short + 2, 189);
    assert!(wide::nothing(&entry[3..]));
    writeln!(
        text,
        "    0x{:016x}, 0x{:016x}, 0x{:016x},",
        entry[0], entry[1], entry[2]
    )
    .unwrap();
    text.push_str(
        "];\n\
         \n\
         /// The logarithm of 2 to the base 10, in units of 2^-129 to the nearest: a\n\
         /// logarithm to the base 10 is the one to the base 2 times this.\n",
    );
    // The logarithm of 10 is three of 2's and that of 5/4, short by the sum of
    // their errors; 2's over it is off by under that sum and 2's own.
    let (five, _, five_short) = wide::log_of(5, 4, LIMBS);
    let mut ten = two.clone();
    let carry = wide::times_small(&mut ten, 3);
    assert_eq!(carry, 0);
    wide::add(&mut ten, &five);
    let quotient = wide::over(&two, &ten);
    let entry = rounded(&quotient, 4 * two_short + five_short + 2, 129);
    writeln!(
        text,
        "pub(crate) const LOG10_OF_TWO: u128 = 0x{:032x};",
        narrow(&entry)
    )
    .unwrap();
    text
}

/// Whether a base and an exponent are the ways' to answer: a positive base
/// that is not 1, to a finite exponent that is not 0 and within their reach.
fn asked(x: f64, y: f64) -> bool {
    x > 0.0 && x.is_finite() && x != 1.0 && y != 0.0 && y.is_finite() && beyond(x, y).is_none()
}

/// The power by the ways from one on, for a pair that is theirs.
fn from(first: Way, x: f64, y: f64) -> (f64, Way) {
    ways(first, parts(x), parts(y.abs()), y < 0.0)
}

/// A logarithm to the base 2 by a double's four operations alone, good to
/// nine digits away from 1, so that every target aims the same exponents. It
/// aims an exponent and decides no answer.
fn aimed_log(x: f64) -> f64 {
    let p = parts(x);
    let w = p.digits as f64 / 4_503_599_627_370_496.0;
    let s = (w - 1.0) / (w + 1.0);
    let (square, mut sum, mut odd) = (s * s, 0.0, 23.0);
    while odd >= 1.0 {
        sum = sum * square + 1.0 / odd;
        odd -= 2.0;
    }
    f64::from(p.place + 52) + 2.0 * s * sum * core::f64::consts::LOG2_E
}

/// The exponent that brings a positive base near 2 to `target`.
fn aimed(x: f64, target: f64) -> f64 {
    let off = x - 1.0;
    if off.abs() < 1.0 / 1_048_576.0 {
        target / (off * core::f64::consts::LOG2_E)
    } else {
        target / aimed_log(x)
    }
}

/// A power of two, a double's own.
fn two_to(k: i32) -> f64 {
    assert!((-1022..=1023).contains(&k));
    f64::from_bits(((1023 + k) as u64) << 52)
}

/// A base of a sheet's range, 2^-33 to 2^34.
fn sheet_base(dice: &mut Dice) -> f64 {
    let exponent = 990 + dice.next() % 67;
    f64::from_bits((exponent << 52) | (dice.next() >> 12))
}

/// Any positive double, the subnormals among them.
fn any_base(dice: &mut Dice) -> f64 {
    loop {
        let x = f64::from_bits(dice.next() >> 1);
        if x > 0.0 && x.is_finite() {
            return x;
        }
    }
}

/// A base beside 1, from one double off it to 2^30 of them, either side.
fn beside_one(dice: &mut Dice) -> f64 {
    let most = 1u64 << (dice.next() % 31);
    let k = (1 + dice.next() % most) as f64;
    if dice.next() & 1 == 0 {
        1.0 + k * f64::EPSILON
    } else {
        1.0 - k * (f64::EPSILON / 2.0)
    }
}

/// One of the three.
fn some_base(dice: &mut Dice) -> f64 {
    match dice.next() % 3 {
        0 => sheet_base(dice),
        1 => any_base(dice),
        _ => beside_one(dice),
    }
}

/// More powers than the table of `libm_held.rs` holds, by rule and by dice, a
/// regime a run, 1,140,000 in all: where a method's branches part, where an
/// answer is exact or stands beside a tie, and where it leaves the doubles.
pub(crate) fn more_inputs() -> Vec<(f64, f64)> {
    let mut dice = Dice(2026);
    let dice = &mut dice;
    let mut xs = Vec::with_capacity(1_140_000);
    // Any base, to an exponent aimed anywhere among the doubles and past both
    // their ends.
    for _ in 0..200_000 {
        let x = any_base(dice);
        xs.push((x, aimed(x, (dice.unit() - 0.5) * 2300.0)));
    }
    // Any two doubles at all: the zeros, the infinities, the NaNs and the
    // negative bases among them.
    for _ in 0..100_000 {
        xs.push((f64::from_bits(dice.next()), f64::from_bits(dice.next())));
    }
    // A base beside 1 to an exponent as great as it takes.
    for _ in 0..150_000 {
        let x = beside_one(dice);
        xs.push((x, aimed(x, (dice.unit() - 0.5) * 2300.0)));
    }
    // The doubles' ends: the greatest, the least normal, the least subnormal
    // and the tie under it, each within a bit and a half.
    for _ in 0..150_000 {
        let x = some_base(dice);
        let end = [1024.0, 1023.0, -1022.0, -1023.0, -1074.0, -1075.0][(dice.next() % 6) as usize];
        xs.push((x, aimed(x, end + (dice.unit() - 0.5) * 3.0)));
    }
    // Whole exponents: the small ones, and one aimed anywhere.
    for _ in 0..100_000 {
        let x = some_base(dice);
        let y = if dice.next() & 1 == 0 {
            (dice.next() % 121) as f64 - 60.0
        } else {
            aimed(x, (dice.unit() - 0.5) * 2300.0).round()
        };
        xs.push((x, y));
    }
    // Halves, quarters and on to thirty-seconds, of a base that is such a
    // power exactly and of one that is not.
    for _ in 0..100_000 {
        let i = 1 + (dice.next() % 5) as u32;
        let j = (2 * (dice.next() % 200) + 1) as f64;
        let sign = if dice.next() % 8 == 0 { -1.0 } else { 1.0 };
        let y = sign * j / f64::from(1u32 << i);
        let x = if dice.next() & 1 == 0 {
            // A whole number squared as often as fifty-three bits allow, and a
            // power of two squared as often.
            let (mut whole, mut squarings) = (3 + dice.next() % 61, 0);
            for _ in 0..i {
                if whole < 1 << 26 {
                    whole *= whole;
                    squarings += 1;
                }
            }
            whole as f64 * two_to(((dice.next() % 7) as i32 - 3) << squarings)
        } else {
            sheet_base(dice)
        };
        xs.push((x, y));
    }
    // The exact families and the doubles next to them: a power of two to a
    // fraction of small parts; a whole number to a whole power, of some
    // fifty-four bits, where a tie can stand; and each a double to one side.
    for _ in 0..100_000 {
        let (x, y) = if dice.next() % 3 == 0 {
            let e = (dice.next() % 2046) as i32 - 1022;
            let n = (dice.next() % 4097) as f64 - 2048.0;
            (two_to(e), n / f64::from(1u32 << (dice.next() % 5)))
        } else {
            let count = 2 + dice.next() % 63;
            let bits = (54 / count + dice.next() % 3).max(2);
            let root = (1u64 << (bits - 1)) | (dice.next() % (1u64 << (bits - 1)));
            let scale = two_to((dice.next() % 41) as i32 - 20);
            (root as f64 * scale, count as f64)
        };
        match dice.next() % 4 {
            0 => xs.push((f64::from_bits(x.to_bits() + 1), y)),
            1 => xs.push((x, f64::from_bits(y.to_bits() + 1))),
            _ => xs.push((x, y)),
        }
    }
    // Beside a tie by structure: a base a few doubles off 1 to a fraction of
    // small parts, whose first term stands on a double's half or quarter and
    // whose second is 2^-106 of the answer or so.
    for _ in 0..150_000 {
        let k = (1 + dice.next() % 4096) as f64;
        let x = if dice.next() & 1 == 0 {
            1.0 + k * f64::EPSILON
        } else {
            1.0 - k * (f64::EPSILON / 2.0)
        };
        let j = (2 * (dice.next() % 4096) + 1) as f64;
        let sign = if dice.next() % 4 == 0 { -1.0 } else { 1.0 };
        xs.push((x, sign * j / f64::from(1u32 << (1 + dice.next() % 6))));
    }
    // An answer beside 1: the exponent that brings a base to a tie's distance
    // from 1, on either side.
    for _ in 0..50_000 {
        let x = sheet_base(dice);
        let halves = (2 * (dice.next() % 8) + 1) as f64;
        let off = if dice.next() & 1 == 0 {
            halves * (f64::EPSILON / 2.0)
        } else {
            -halves * (f64::EPSILON / 4.0)
        };
        xs.push((x, off / (aimed_log(x) * core::f64::consts::LN_2)));
    }
    // The ends of the ways' reach: an exponent so small that the answer is 1,
    // and so great that it leaves the doubles, and those next to them.
    for _ in 0..20_000 {
        let x = some_base(dice);
        let reach = [-67, -66, -65, -64, 63, 64, 65, 66][(dice.next() % 8) as usize];
        let y = two_to(reach) * (1.0 + dice.unit());
        xs.push((x, if dice.next() & 1 == 0 { y } else { -y }));
    }
    // A subnormal base.
    for _ in 0..20_000 {
        let x = f64::from_bits(1 + dice.next() % ((1 << 52) - 1));
        xs.push((x, aimed(x, (dice.unit() - 0.5) * 2300.0)));
    }
    xs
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

/// Whether a way's digits, at their place and within their error, hold a
/// truer number's, at its own place and within its own error: the two apart
/// by no more than the two errors.
fn holds(
    (digits, place, error): (&[u64], i64, u128),
    (truer, truer_place, truer_error): (&[u64], i64, u128),
) -> bool {
    const ROOM: usize = 12;
    let up = (place - truer_place) as usize;
    let near = moved(digits, up, ROOM);
    let mut far = truer.to_vec();
    far.resize(ROOM, 0);
    let mut bound = moved(&[error as u64, (error >> 64) as u64], up, ROOM);
    wide::add(
        &mut bound,
        &[truer_error as u64, (truer_error >> 64) as u64],
    );
    wide::order(&apart(&near, &far), &bound) != Ordering::Greater
}

/// How many doubles apart two answers of one sign are.
fn doubles_apart(a: u64, b: u64) -> u64 {
    a.abs_diff(b)
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The powers' table as the power answers it, each the nearest double by
    /// the oracle's reading of the witness file.
    const TABLE: &str = "b3295dbdc90b09e6b0a083520ecd629d6de0c9d19c2eebd34ed58a141dce5431";

    /// And the million and more of [`more_inputs`].
    const MORE: &str = "bce6091e52edb53c1121911df40d8bd7715c6e4229b921fe431dbff001862317";

    #[test]
    fn the_tables_are_the_kernel_s_own_writing() {
        let text = tables_text();
        if std::env::var("VLA_BLESS").as_deref() == Ok("1") {
            let path = concat!(env!("CARGO_MANIFEST_DIR"), "/src/calc/power_tables.rs");
            std::fs::write(path, &text).unwrap();
            return;
        }
        let held = include_str!("power_tables.rs");
        assert!(
            !held.contains('\r'),
            "power_tables.rs is checked out with carriage returns, which .gitattributes forbids a .rs"
        );
        let differs = held.lines().zip(text.lines()).position(|(a, b)| a != b);
        assert!(
            held == text,
            "vla-lang/src/calc/power_tables.rs is not what the kernel writes, from line {:?} on: \
             an entry of the quick power's tables moves an answer, so the file is written by \
             `VLA_BLESS=1 cargo test -p vla-lang --lib power_held` and by no hand",
            differs.map(|line| line + 1)
        );
    }

    #[test]
    fn the_more_powers_are_these() {
        let more = more_inputs();
        assert_eq!(more.len(), 1_140_000);
        let theirs = more.iter().filter(|&&(x, y)| asked(x, y)).count();
        assert!(theirs > 800_000, "{theirs} of them the ways' to answer");
    }

    #[test]
    fn every_answer_is_the_nearest_double_as_an_oracle_read_it() {
        assert_eq!(digest(&powers(pow)), TABLE);
        let more: Vec<u64> = more_inputs()
            .iter()
            .map(|&(x, y)| held_bits(pow(x, y)))
            .collect();
        assert_eq!(digest(&more), MORE);
    }

    #[test]
    fn the_hard_cases_are_answered_as_the_oracle_wrote_them() {
        let text = include_str!("../../testdata/power_cases.txt");
        let mut held = 0;
        for line in text.lines() {
            let line = line.split('#').next().unwrap().trim();
            if line.is_empty() {
                continue;
            }
            let fields: Vec<u64> = line
                .split_whitespace()
                .map(|field| u64::from_str_radix(field, 16).unwrap())
                .collect();
            let (x, y) = (f64::from_bits(fields[0]), f64::from_bits(fields[1]));
            assert_eq!(
                held_bits(pow(x, y)),
                fields[2],
                "{x:?}^{y:?}, the line {line}"
            );
            held += 1;
        }
        assert!(held >= 400, "{held} cases read, where the file holds more");
    }

    #[test]
    fn every_way_asked_alone_answers_the_same_double() {
        let table = power_inputs();
        let more = more_inputs();
        let sample = table.iter().step_by(19).chain(more.iter().step_by(53));
        let (mut tried, mut brief, mut exact, mut ties) = (0, 0, 0, 0);
        for &(x, y) in sample.filter(|&&(x, y)| asked(x, y)) {
            let (answer, way) = from(Way::Exactly, x, y);
            if way == Way::Exactly {
                // What the exact way answers, a way that approaches answers
                // alike or not at all: a tie is no way's to settle but its.
                let (base, exponent, down) = (parts(x), parts(y.abs()), y < 0.0);
                let narrow = |near| match near {
                    Approached::Over => Some(f64::INFINITY),
                    Approached::Under => Some(0.0),
                    Approached::Near {
                        place,
                        digits,
                        error,
                    } => wide::settled(&[digits as u64, (digits >> 64) as u64], place, error),
                };
                let brief = sketched(base, exponent, down).and_then(narrow);
                let quick = approached(base, exponent, down).and_then(narrow);
                let patient = match raised(base, exponent, down, 4) {
                    Approached::Over => Some(f64::INFINITY),
                    Approached::Under => Some(0.0),
                    Approached::Near {
                        place,
                        digits,
                        error,
                    } => wide::settled(&digits, place, error),
                };
                for alone in [brief, quick, patient] {
                    match alone {
                        Some(z) => assert_eq!(z.to_bits(), answer.to_bits(), "{x:?}^{y:?}"),
                        None => ties += 1,
                    }
                }
                exact += 1;
                continue;
            }
            // What the brief way answers the quick way answers alike, and
            // the patient way what either does.
            if way == Way::Briefly {
                let (quick, quick_way) = from(Way::Quickly, x, y);
                assert_eq!(quick.to_bits(), answer.to_bits(), "{x:?}^{y:?}");
                assert_eq!(quick_way, Way::Quickly, "{x:?}^{y:?}");
                brief += 1;
            } else {
                assert_eq!(way, Way::Quickly, "{x:?}^{y:?}");
            }
            let (patient, patient_way) = from(Way::Patiently(4), x, y);
            assert_eq!(patient.to_bits(), answer.to_bits(), "{x:?}^{y:?}");
            assert_eq!(patient_way, Way::Patiently(4), "{x:?}^{y:?}");
            tried += 1;
        }
        assert!(
            tried > 20_000 && brief > 19_000 && exact > 1_000 && ties > 30,
            "{tried} tried, {brief} of them briefly, {exact} exact, {ties} ties"
        );
    }

    #[test]
    fn a_way_s_bound_holds_its_error() {
        let table = power_inputs();
        let more = more_inputs();
        let sample = table.iter().step_by(89).chain(more.iter().step_by(113));
        let mut pairs: Vec<(f64, f64)> = sample.copied().collect();
        // And the bases at both ends of each of the 256 intervals, where r is
        // at its widest, to exponents in the hundreds, where the logarithm's
        // error is the most of the brief way's bound: a series a term short
        // is past its bound there, and nowhere a sample finds.
        let sampled = pairs.len();
        let mut dice = Dice(23);
        for interval in 0..256u64 {
            for field in [1022u64, 1023] {
                for round in 0..4 {
                    let aside = dice.next() >> 44;
                    let low = if round % 2 == 0 {
                        aside
                    } else {
                        (1 << 44) - 1 - aside
                    };
                    let x = f64::from_bits((field << 52) | (interval << 44) | low);
                    let y = (300 + dice.next() % 600) as f64 + dice.unit();
                    pairs.push((x, if round < 2 { y } else { -y }));
                }
            }
        }
        let (mut tried, mut at_the_ends) = (0, 0);
        for (at, &(x, y)) in pairs.iter().enumerate() {
            if !asked(x, y) {
                continue;
            }
            let (base, exponent, down) = (parts(x), parts(y.abs()), y < 0.0);
            let Approached::Near {
                place: truer_place,
                digits: truer,
                error: truer_error,
            } = raised(base, exponent, down, 8)
            else {
                continue;
            };
            let truer = (&truer[..], truer_place, truer_error);
            if let Some(Approached::Near {
                place,
                digits,
                error,
            }) = sketched(base, exponent, down)
            {
                let digits = [digits as u64, (digits >> 64) as u64];
                assert!(
                    holds((&digits, place, error), truer),
                    "the brief way's digits of {x:?}^{y:?} are past their bound of {error}"
                );
            }
            if let Some(Approached::Near {
                place,
                digits,
                error,
            }) = approached(base, exponent, down)
            {
                let digits = [digits as u64, (digits >> 64) as u64];
                assert!(
                    holds((&digits, place, error), truer),
                    "the quick way's digits of {x:?}^{y:?} are past their bound of {error}"
                );
            }
            if let Approached::Near {
                place,
                digits,
                error,
            } = raised(base, exponent, down, 4)
            {
                assert!(
                    holds((&digits, place, error), truer),
                    "the patient way's digits of {x:?}^{y:?} are past their bound of {error}"
                );
            }
            tried += 1;
            at_the_ends += u32::from(at >= sampled);
        }
        assert!(
            tried > 10_000 && at_the_ends > 2_000,
            "{tried} tried, {at_the_ends} of them at the ends of an interval"
        );
    }

    #[test]
    fn a_product_by_halves_is_the_product() {
        // What a wasm32 module multiplies by, held here to the product of
        // 128 bits every other target has: words of every length, and the
        // ends of a word and of its halves.
        let ends = [
            0,
            1,
            2,
            0xffff_ffff,
            0x1_0000_0000,
            0x1_0000_0001,
            u64::MAX - 1,
            u64::MAX,
        ];
        let mut dice = Dice(17);
        let mut pairs: Vec<(u64, u64)> = Vec::new();
        for a in ends {
            for b in ends {
                pairs.push((a, b));
            }
            pairs.push((a, dice.next()));
        }
        for _ in 0..500_000 {
            pairs.push((
                dice.next() >> (dice.next() % 64),
                dice.next() >> (dice.next() % 64),
            ));
        }
        for (a, b) in pairs {
            let whole = u128::from(a) * u128::from(b);
            let words = (whole as u64, (whole >> 64) as u64);
            assert_eq!(product_by_halves(a, b), words, "{a:#x} times {b:#x}");
            assert_eq!(product(a, b), words, "{a:#x} times {b:#x}");
        }
    }

    #[test]
    fn the_rounding_by_shifts_is_the_rule_s_own() {
        // Digits of every length, half of them of the lengths the shifts
        // answer, at places among the normal doubles, the subnormals and past
        // both ends, each within an error from none to most of the number;
        // the numbers that stand exactly on a half, or a unit off one, where
        // the shifts must stand down or agree; and the bounds that reach
        // across a power of 2, whose two ends are of two lengths and of two
        // spacings of the doubles, which the rule itself answers.
        let mut dice = Dice(13);
        let (mut one, mut two, mut on_a_half) = (0, 0, 0);
        let (mut across, mut across_settled) = (0, 0);
        for round in 0..600_000u32 {
            let length = if round % 2 == 0 {
                118 + (dice.next() % 11) as u32
            } else {
                1 + (dice.next() % 128) as u32
            };
            let mut digits =
                ((u128::from(dice.next()) << 64) | u128::from(dice.next())) >> (128 - length);
            digits |= 1 << (length - 1);
            // An error of as many bits as a double drops of the number, or fewer.
            let reach = dice.next() % u64::from(length.saturating_sub(50).max(2));
            let mut error = u128::from(dice.next()) >> (64 - reach.min(64));
            if round % 3 == 0 && length > 60 {
                // An end exactly between two doubles, or a unit beside it.
                let dropped = length - 53;
                let half = 1u128 << (dropped - 1);
                digits = (digits >> dropped << dropped) | half;
                error = (dice.next() % 4) as u128;
                digits = match dice.next() % 5 {
                    0 => digits + error + 1,
                    1 => digits - error - 1,
                    2 => digits + error,
                    3 => digits - error,
                    _ => digits,
                };
                on_a_half += 1;
            } else if round % 3 == 1 && length > 60 {
                // A power of 2 and some quarters of the half of the doubles'
                // spacing under it, either way, within some quarters more.
                let quarter = 1u128 << (length - 57);
                let power = 1u128 << (length - 1);
                let aside = u128::from(dice.next() % 13) * quarter + u128::from(dice.next() % 3);
                digits = if dice.next() % 2 == 0 {
                    power + aside
                } else {
                    power - aside
                };
                error = u128::from(dice.next() % 13) * quarter + u128::from(dice.next() % 3);
                let under = digits - error - 1;
                if under.leading_zeros() != (digits + error + 1).leading_zeros() {
                    across += 1;
                    let ends = wide::settled(&[digits as u64, (digits >> 64) as u64], 0, error);
                    across_settled += u32::from(length >= 119 && ends.is_some());
                }
            }
            let place = match round % 7 {
                0 => -1074 - i64::from(length) + (dice.next() % 60) as i64,
                1 => 1024 - i64::from(length) - (dice.next() % 3) as i64,
                _ => (dice.next() % 2000) as i64 - 1000 - i64::from(length),
            };
            let rule = wide::settled(&[digits as u64, (digits >> 64) as u64], place, error);
            let shifts = settled_quickly(digits, place, error);
            assert_eq!(
                shifts.map(f64::to_bits),
                rule.map(f64::to_bits),
                "{digits:#x} at 2^{place} within {error}"
            );
            match rule {
                Some(_) => one += 1,
                None => two += 1,
            }
        }
        assert!(
            one > 250_000 && two > 340_000 && on_a_half > 150_000,
            "{one} settled, {two} left open, {on_a_half} on a half"
        );
        assert!(
            across > 75_000 && across_settled > 5_500,
            "{across} across a power of 2, {across_settled} of them one double at a length the shifts take"
        );
    }

    /// The whole numbers a to the n that take fifty-four bits and are odd:
    /// each stands exactly between two doubles.
    fn ties() -> Vec<(u64, u32, u64)> {
        let mut found = Vec::new();
        for a in (3..=2001u64).step_by(2) {
            for n in 3..=34u32 {
                match a.checked_pow(n) {
                    Some(v) if v >> 53 == 1 => found.push((a, n, v)),
                    _ => {}
                }
            }
        }
        found
    }

    #[test]
    fn a_tie_is_found_exactly_and_by_no_way_that_approaches() {
        let ties = ties();
        assert!(ties.len() > 150, "{} ties", ties.len());
        for (i, &(a, n, v)) in ties.iter().enumerate() {
            // The even one of the two doubles it stands between.
            let half = v >> 1;
            let even = (half + (half & 1)) as f64 * 2.0;
            let (x, y) = (a as f64, f64::from(n));
            assert_eq!(pow(x, y), even, "{a}^{n}");
            assert_eq!(from(Way::Exactly, x, y), (even, Way::Exactly), "{a}^{n}");
            // The same tie a binade down, as a root's power, and negative.
            assert_eq!(pow(x * 0.5, y), even / two_to(n as i32), "({a}/2)^{n}");
            assert_eq!(pow(x * x, y * 0.5), even, "{a}^2 to {n}/2");
            let signed = if n % 2 == 1 { -even } else { even };
            assert_eq!(pow(-x, y), signed, "(-{a})^{n}");
            // The brief way's bound cannot leave one double, at any tie, nor
            // the quick way's.
            let (base, exponent) = (parts(x), parts(y));
            for near in [
                sketched(base, exponent, false),
                approached(base, exponent, false),
            ] {
                let Some(Approached::Near {
                    place,
                    digits,
                    error,
                }) = near
                else {
                    panic!("{a}^{n} past a way that approaches");
                };
                let digits = [digits as u64, (digits >> 64) as u64];
                assert_eq!(wide::settled(&digits, place, error), None, "{a}^{n}");
            }
            // Nor the patient way's, at any width: a few are walked to the
            // widest, where the tie's answer is given.
            if i % 40 == 0 {
                assert_eq!(from(Way::Briefly, x, y), (even, Way::Tied), "{a}^{n}");
            }
        }
        // A tie among the subnormals, and the one under the least of them.
        let x = 3.0 * two_to(-215);
        assert_eq!(pow(x, 5.0).to_bits(), 122, "243 halves of the least double");
        assert_eq!(from(Way::Quickly, x, 5.0), (f64::from_bits(122), Way::Tied));
        assert_eq!(pow(two_to(-215), 5.0), 0.0, "a half of the least double");
        assert_eq!(pow(two_to(-43), 25.0), 0.0);
        // 3^25 halves of it: the even one of the two whole numbers beside.
        let halves = 3u64.pow(25);
        assert_eq!(pow(3.0 * two_to(-43), 25.0).to_bits(), halves.div_ceil(2));
        assert_eq!(halves.div_ceil(2) % 2, 0);
        assert_eq!(WIDEST, 64);
    }

    #[test]
    fn a_power_a_hundred_digits_short_of_a_tie_is_the_patient_way_s() {
        // A base h under 1 to its own negative is 1 + h - h^3/2 and a little.
        // Where h is an odd count of 2^-53, 1 + h stands exactly between two
        // doubles, and the power is under it by the count's cube of 2^-160:
        // 106 digits past the one that rounds, less three for each bit of
        // the count. No power is a tie here, the base's digits being odd and
        // the exponent negative, so no way answers it exactly; the quick
        // way's 126 bits cannot tell it from the tie; and the first of the
        // patient way's widths can. The answer is the double under the tie.
        for count in [1u64, 3, 5, 7, 9, 101] {
            let x = f64::from_bits(1.0f64.to_bits() - count);
            let under = f64::from_bits(1.0f64.to_bits() + (count - 1) / 2);
            let patiently = (under, Way::Patiently(4));
            assert_eq!(from(Way::Exactly, x, -x), patiently, "{count}");
            assert_eq!(from(Way::Briefly, x, -x), patiently, "{count}");
            assert_eq!(from(Way::Quickly, x, -x), patiently, "{count}");
            assert_eq!(pow(x, -x), under, "{count}");
            // The same pair asked for more width answers the same double.
            assert_eq!(from(Way::Patiently(8), x, -x).0, under, "{count}");
        }
    }

    #[test]
    fn at_both_ends_of_every_interval_r_is_under_a_256th() {
        // The quick way's bounds count on r, the base's digits times their
        // interval's reciprocal less 1, being under 2^-8 in size. Over an
        // interval r is a line's, so its two ends are its extremes: the
        // greatest is 2,048 units of 2^-63 short of 2^-8.
        let mut greatest = 0;
        assert_eq!(RECIPROCALS.len(), 256);
        for (interval, &reciprocal) in RECIPROCALS.iter().enumerate() {
            let first = (1u64 << 52) | ((interval as u64) << 44);
            for digits in [first, first | ((1 << 44) - 1)] {
                let fold = u32::from(interval >= FOLD);
                let product = digits * u64::from(reciprocal);
                let r = (product as i64 - (1 << (61 + fold))) << (2 - fold);
                assert!(r.unsigned_abs() < 1 << 55, "interval {interval}");
                greatest = greatest.max(r.unsigned_abs());
                // The way's own r, which it asserts where it computes it.
                let base = Parts { digits, place: -52 };
                assert!(approached(base, parts(1.5), false).is_some());
            }
        }
        assert_eq!(greatest, (1 << 55) - 2048);
    }

    #[test]
    fn the_brief_way_answers_what_the_exact_way_leaves() {
        // Of the table: the pairs that are no way's, the exact way's, the
        // brief way's, the quick way's and the patient way's.
        let mut counts = [0usize; 5];
        for (x, y) in power_inputs() {
            // A negative base's power is its size's, signed; and four
            // exponents are one operation each.
            let x = if x < 0.0 && !pow(x, y).is_nan() {
                -x
            } else {
                x
            };
            let one_operation = y == 1.0 || y == -1.0 || y == 2.0 || y == 0.5;
            if !asked(x, y) || one_operation {
                counts[0] += 1;
                continue;
            }
            match from(Way::Exactly, x, y).1 {
                Way::Exactly => counts[1] += 1,
                Way::Briefly => counts[2] += 1,
                Way::Quickly => counts[3] += 1,
                Way::Patiently(_) | Way::Tied => counts[4] += 1,
            }
        }
        assert_eq!(counts, [1662, 3824, 359_986, 14, 0]);
    }

    #[test]
    fn the_port_s_power_was_a_double_off_at_most_but_in_its_far_corner() {
        let inputs = power_inputs();
        let (ours, theirs) = (powers(pow), powers(libm::pow));
        let (mut moved, mut far) = (0, 0);
        for (i, (&a, &b)) in ours.iter().zip(&theirs).enumerate() {
            if a == b {
                continue;
            }
            moved += 1;
            let (x, y) = inputs[i];
            assert!(
                asked(x.abs(), y),
                "{x:?}^{y:?}: {a:016x} where the port has {b:016x}"
            );
            if doubles_apart(a, b) > 1 {
                // A base beside 1 to an exponent past 2^31, the port's own
                // branch, right to thirteen digits.
                far += 1;
                assert!(
                    (x - 1.0).abs() < 1.0 / 1_048_576.0 && y.abs() > 2_147_483_648.0,
                    "{x:?}^{y:?}: {a:016x} where the port has {b:016x}"
                );
            }
        }
        assert_eq!((moved, far), (26_763, 248), "of {}", inputs.len());
    }

    #[test]
    fn the_values_that_are_no_number_s_power_are_the_port_s() {
        for x in EDGE_BASES {
            for y in EDGE_EXPONENTS {
                let (ours, theirs) = (held_bits(pow(x, y)), held_bits(libm::pow(x, y)));
                if ours == theirs {
                    continue;
                }
                // Where the two part, both are numbers a double apart.
                assert!(
                    asked(x.abs(), y) && doubles_apart(ours, theirs) == 1,
                    "{x:?}^{y:?}: {ours:016x} where the port has {theirs:016x}"
                );
            }
        }
        // A sign kept through an odd whole power alone, whatever its size.
        assert_eq!(pow(-2.0, 3.0), -8.0);
        assert_eq!(pow(-2.0, 4.0), 16.0);
        assert_eq!(pow(-2.0, -3.0), -0.125);
        assert!(pow(-2.0, 0.5).is_nan() && pow(-2.0, 1.5).is_nan());
        assert_eq!(pow(-1.5, 9_007_199_254_740_991.0), f64::NEG_INFINITY);
        assert_eq!(pow(-1.5, 9_007_199_254_740_992.0), f64::INFINITY);
        assert_eq!(pow(-0.5, 2_147_483_649.0).to_bits(), (-0.0f64).to_bits());
        assert_eq!(pow(-0.0, 3.0).to_bits(), (-0.0f64).to_bits());
        assert_eq!(pow(-0.0, 0.5).to_bits(), 0.0f64.to_bits());
        assert_eq!(pow(f64::NEG_INFINITY, -3.0).to_bits(), (-0.0f64).to_bits());
    }

    #[test]
    fn a_power_keeps_the_operations_it_stands_for() {
        let mut dice = Dice(5);
        for round in 0..20_000 {
            let x = if round % 2 == 0 {
                dice.unit() * 1000.0 + f64::MIN_POSITIVE
            } else {
                any_base(&mut dice)
            };
            assert_eq!(pow(x, 0.0), 1.0);
            assert_eq!(pow(x, 1.0), x);
            assert_eq!(pow(x, 2.0), x * x);
            assert_eq!(pow(x, -1.0), 1.0 / x);
            assert_eq!(pow(x, 0.5), x.sqrt());
            assert!(pow(-x, 0.5).is_nan());
            // And where the operation is not asked by name: a square root is
            // the nearest double, so the way that approaches finds it too.
            if asked(x, 0.5) {
                assert_eq!(from(Way::Briefly, x, 0.5).0, x.sqrt(), "the root of {x:?}");
                assert_eq!(from(Way::Quickly, x, 0.5).0, x.sqrt(), "the root of {x:?}");
            }
        }
    }

    #[test]
    fn a_whole_power_of_a_whole_number_is_exact() {
        // Every power of two a double holds, the subnormals' among them, and
        // those past both ends.
        for k in -1080..=1030i32 {
            let wanted = if k >= -1022 {
                if k > 1023 {
                    f64::INFINITY
                } else {
                    two_to(k)
                }
            } else if k >= -1074 {
                f64::from_bits(1u64 << (k + 1074))
            } else {
                0.0
            };
            assert_eq!(pow(2.0, f64::from(k)).to_bits(), wanted.to_bits(), "2^{k}");
            assert_eq!(
                pow(0.5, f64::from(-k)).to_bits(),
                wanted.to_bits(),
                "(1/2)^{}",
                -k
            );
            if k % 2 == 0 {
                assert_eq!(
                    pow(4.0, f64::from(k) / 2.0).to_bits(),
                    wanted.to_bits(),
                    "4^({k}/2)"
                );
            }
            if k % 4 == 0 {
                let quarter = f64::from(k) / 4.0;
                assert_eq!(pow(16.0, quarter).to_bits(), wanted.to_bits(), "16^({k}/4)");
            }
        }
        // And each whole base's, below 2^53.
        for base in 2..=20u64 {
            for exponent in 0..=45u32 {
                let Some(whole) = base.checked_pow(exponent).filter(|&w| w < 1 << 53) else {
                    continue;
                };
                let (b, e) = (base as f64, f64::from(exponent));
                assert_eq!(pow(b, e), whole as f64, "{base}^{exponent}");
                let signed = if exponent % 2 == 0 {
                    whole as f64
                } else {
                    -(whole as f64)
                };
                assert_eq!(pow(-b, e), signed, "(-{base})^{exponent}");
            }
        }
        // A root that is whole: the fourth root of 81 and the cube of its half.
        assert_eq!(pow(81.0, 0.25), 3.0);
        assert_eq!(pow(2.25, 1.5), 3.375);
        assert_eq!(pow(0.0001, -0.5), 100.0);
    }

    #[test]
    fn every_power_of_ten_is_the_double_a_sheet_reads_for_it() {
        // 641 of them, those past both ends too: each the double the
        // standard library reads from its digits, which is the nearest.
        let mut held = 0;
        for k in -330..=310i32 {
            let ten: f64 = format!("1e{k}").parse().unwrap();
            assert_eq!(pow(10.0, f64::from(k)).to_bits(), ten.to_bits(), "10^{k}");
            held += 1;
        }
        assert_eq!(held, 641);
    }

    #[test]
    fn the_powers_are_written_out_where_a_witness_asks_for_them() {
        // `VLA_POWER_WITNESS=<file>`: every base, exponent and answer of the
        // two tables, a line each, for `tools/power_oracle.py` to read.
        let Ok(path) = std::env::var("VLA_POWER_WITNESS") else {
            return;
        };
        let mut text = String::new();
        for (x, y) in power_inputs().into_iter().chain(more_inputs()) {
            let z = held_bits(pow(x, y));
            writeln!(text, "{:016x} {:016x} {z:016x}", x.to_bits(), y.to_bits()).unwrap();
        }
        std::fs::write(path, text).unwrap();
    }
}
