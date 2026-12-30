//! What holds a control's comparison to a cell's (AXM.14), the tests' alone:
//! the pairs of `testdata/compare.txt`, each with the order
//! [`compare_numbers`] gives it, the order a cell's `=`, `<` and `>` hold of
//! two numbers.
//!
//! The add-in compares a control's two numbers by a twin of that rule, written
//! a second time in `src/VLA_Runtime.bas` (`VlaCompare`), and the two are held
//! to each other pair by pair by this file: the add-in's pure suite reads it
//! (`TestCompare`), and its host suite asks Excel's own `=` the same pairs
//! (`TestCompareAsACellHost`). The file is this module's writing and never a
//! hand's: `VLA_BLESS=1 cargo test -p vla-lang --lib compare_held` writes
//! `testdata/compare.txt` again, and `scripts/compare.txt`, which the add-in's
//! tests read, is its copy (`tools/check_crate_data.ps1` holds the two alike).
//!
//! A number is written by its bits, sixteen hexadecimal digits, so that no
//! reader's conversion of a decimal text decides which double it is.

use core::cmp::Ordering;
use core::fmt::Write as _;

use super::eval::compare_numbers;

/// The double `steps` doubles from one that is not 0: away from 0 for a count
/// over 0, toward it for one under.
fn stepped(x: f64, steps: i64) -> f64 {
    f64::from_bits((x.to_bits() as i64 + steps) as u64)
}

/// A number of fifteen digits as its text is read.
fn read(text: &str) -> f64 {
    text.parse().unwrap()
}

/// The pairs, each under its family: `plain`, what a person's own sums meet;
/// `digits`, a number and the doubles a few steps from it, at sizes from the
/// least to the greatest; `tie`, a number that stands exactly half way
/// between two numbers of fifteen digits, beside each of them, and the same
/// under 0; `top`, numbers whose fifteen digits stand at or past the greatest
/// double, where Excel was found to order the greatest number's nearest
/// neighbours otherwise than the rule does (2026-12-28) and more is asked
/// before a rule is written; and `far`, pairs no fifteen digits merge, the
/// two ends of the range among them.
fn pairs() -> Vec<(&'static str, f64, f64)> {
    let mut all = Vec::new();
    let a_tenth_ten_times = (0..10).fold(0.0, |sum, _| sum + 0.1);
    for (x, y) in [
        (0.1 + 0.2, 0.3),
        (0.3, 0.1 + 0.2),
        (a_tenth_ten_times, 1.0),
        (0.1 * 3.0, 0.3),
        (1.1 + 2.2, 3.3),
        (0.7 + 0.1, 0.8),
        (4.35 * 100.0, 435.0),
        (0.57 * 100.0, 57.0),
        (1.005 * 1000.0, 1005.0),
        (3.0 * 1.1, 3.3),
        (-(0.1 + 0.2), -0.3),
        (100.1 - 100.0, 0.1),
        (1240.0, 1250.0),
        (1250.0, 1250.0),
        (1250.0, 1240.0),
        (7060.84, 7000.0),
        (0.0, 0.0),
        (0.0, -0.0),
        (0.0, 1e-20),
        (1e-20, 0.0),
        (5.0, -5.0),
        (-5.0, 5.0),
    ] {
        all.push(("plain", x, y));
    }
    for base in [
        1.0,
        0.001,
        123_456.789,
        999_999.999_999_999,
        1e6,
        1e-10,
        1e15,
        1e300,
        1e-300,
        f64::MIN_POSITIVE,
        2e-308,
        1e-310,
        f64::MAX,
    ] {
        for steps in [1, 2, 4, 8, 16, 32, 64, 1000] {
            if base < f64::MAX {
                all.push(("digits", base, stepped(base, steps)));
            }
            all.push(("digits", stepped(base, -steps), base));
        }
        all.push(("digits", -base, -stepped(base, -3)));
    }
    // Whole numbers of sixteen digits, which fifteen cannot tell apart.
    all.push(("digits", 1e15 + 1.0, 1e15 + 2.0));
    all.push(("digits", 1e15 + 4.0, 1e15 + 6.0));
    // Near, and apart at the fourteenth digit.
    all.push(("digits", 1.0, 1.000_000_000_000_05));
    for (tie, low, high) in [
        (
            1_000_000_000_000_005.0,
            1_000_000_000_000_000.0,
            1_000_000_000_000_010.0,
        ),
        (
            1_000_000_000_000_015.0,
            1_000_000_000_000_010.0,
            1_000_000_000_000_020.0,
        ),
        (
            1_234_567_890_123_455.0,
            1_234_567_890_123_450.0,
            1_234_567_890_123_460.0,
        ),
        (
            9_007_199_254_740_985.0,
            9_007_199_254_740_980.0,
            9_007_199_254_740_990.0,
        ),
        (
            1_234_567_890_123.125,
            read("1234567890123.12"),
            read("1234567890123.13"),
        ),
        (
            123_456_789_012.312_5,
            read("123456789012.312"),
            read("123456789012.313"),
        ),
        (
            12_345.0 / 65_536.0,
            read("0.188369750976562"),
            read("0.188369750976563"),
        ),
        // A whole number of seventeen digits, and a power of two.
        (
            10_000_000_000_000_050.0,
            10_000_000_000_000_000.0,
            10_000_000_000_000_100.0,
        ),
        (
            1.0 / 4_194_304.0,
            read("0.000000238418579101562"),
            read("0.000000238418579101563"),
        ),
    ] {
        all.push(("tie", tie, low));
        all.push(("tie", tie, high));
        all.push(("tie", low, high));
        all.push(("tie", stepped(tie, 1), high));
        all.push(("tie", stepped(tie, 1), low));
        all.push(("tie", stepped(tie, -1), low));
        all.push(("tie", stepped(tie, -1), high));
        // Under 0, where the rule goes by a number's size.
        all.push(("tie", -tie, -low));
        all.push(("tie", -tie, -high));
    }
    let top = f64::MAX;
    // The greatest number of fifteen digits a double reaches.
    let last = read("1.79769313486231e308");
    for (x, y) in [
        (stepped(top, -1), stepped(top, -2)),
        (stepped(top, -2), stepped(top, -3)),
        (stepped(top, -3), stepped(top, -4)),
        (stepped(top, -4), stepped(top, -5)),
        (stepped(top, -3), top),
        (last, stepped(last, 1)),
        (last, stepped(last, -1)),
        (stepped(last, 2), stepped(last, -2)),
        (
            read("1.7976931348623e308"),
            stepped(read("1.7976931348623e308"), 1),
        ),
        (
            read("9.99999999999999e307"),
            stepped(read("9.99999999999999e307"), 1),
        ),
        (read("1e308"), stepped(read("1e308"), -1)),
        (-stepped(top, -1), -stepped(top, -2)),
        (-last, -stepped(last, 1)),
    ] {
        all.push(("top", x, y));
    }
    for (x, y) in [
        (1.0, 2.0),
        (-1.0, 1.0),
        (1.0, 1.000_000_000_001),
        (1e308, 1e-308),
        (f64::MAX, -f64::MAX),
        (-f64::MAX, f64::MAX),
        (f64::from_bits(1), f64::from_bits(2)),
        (f64::from_bits(1), -f64::from_bits(1)),
        (f64::from_bits(2024), f64::from_bits(2025)),
    ] {
        all.push(("far", x, y));
    }
    all
}

/// An order as the file writes it.
fn sign(order: Ordering) -> &'static str {
    match order {
        Ordering::Less => "<",
        Ordering::Equal => "=",
        Ordering::Greater => ">",
    }
}

/// The file, as this module writes it.
fn written() -> String {
    let mut text = String::from(
        "# compare.txt: pairs of numbers, and how a cell's formula orders each (AXM.14).\n\
         # A line a pair, its fields parted by bars: the family it belongs to, the\n\
         # first number and the second by their bits, sixteen hexadecimal digits each,\n\
         # the order of the first to the second (< = >), and the two numbers as they\n\
         # are read, which no reader takes a number from. Two numbers are equal where\n\
         # they are equal to fifteen significant digits, a number exactly half way\n\
         # between two numbers of fifteen digits going to the one further from 0.\n\
         # Written by vla-lang's tests from the language's own rule and never by\n\
         # hand: VLA_BLESS=1 cargo test -p vla-lang --lib compare_held, then a copy to\n\
         # scripts/compare.txt, which the add-in's tests read (VlaCompare's).\n",
    );
    for (family, x, y) in pairs() {
        let order = sign(compare_numbers(x, y));
        writeln!(
            text,
            "{family}|{:016X}|{:016X}|{order}|{x:?}|{y:?}",
            x.to_bits(),
            y.to_bits()
        )
        .unwrap();
    }
    text
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn the_pairs_the_add_in_is_held_to_are_the_rule_s_own_writing() {
        let text = written();
        if std::env::var("VLA_BLESS").as_deref() == Ok("1") {
            let path = concat!(env!("CARGO_MANIFEST_DIR"), "/testdata/compare.txt");
            std::fs::write(path, &text).unwrap();
            return;
        }
        let held = include_str!("../../testdata/compare.txt").replace("\r\n", "\n");
        assert!(
            held == text,
            "testdata/compare.txt is not what the rule writes: write it again by \
             `VLA_BLESS=1 cargo test -p vla-lang --lib compare_held`, copy it to \
             scripts/compare.txt, and move the add-in's count of pairs (TestCompare) with it"
        );
    }

    /// The file read as the add-in's tests read it: a number from its bits, the
    /// order from its sign. The counts are the add-in's pins too.
    #[test]
    fn each_pair_is_ordered_as_its_line_says() {
        let text = include_str!("../../testdata/compare.txt");
        let (mut pairs, mut equal) = (0, 0);
        for line in text
            .lines()
            .filter(|l| !l.is_empty() && !l.starts_with('#'))
        {
            let fields: Vec<&str> = line.split('|').collect();
            assert_eq!(fields.len(), 6, "{line}");
            let number = |field: &str| f64::from_bits(u64::from_str_radix(field, 16).unwrap());
            let (x, y) = (number(fields[1]), number(fields[2]));
            assert_eq!(sign(compare_numbers(x, y)), fields[3], "{line}");
            // The other way about, the order turned.
            assert_eq!(
                compare_numbers(y, x),
                compare_numbers(x, y).reverse(),
                "{line}"
            );
            pairs += 1;
            equal += usize::from(fields[3] == "=");
        }
        assert_eq!((pairs, equal), (PAIRS, EQUAL));
    }

    /// The pairs of the file and those among them a cell holds equal.
    const PAIRS: usize = 341;
    const EQUAL: usize = 165;

    /// Fifteen digits merge only what is near: a pair the rule holds equal and
    /// VBA's own `=` would not is equal to a part in a hundred million million.
    #[test]
    fn what_the_rule_merges_is_near() {
        for (family, x, y) in pairs() {
            if compare_numbers(x, y) == Ordering::Equal && x != y {
                let apart = (x - y).abs() / x.abs().max(y.abs());
                assert!(
                    apart <= 1e-14,
                    "{family}: {x:?} and {y:?} are {apart:e} apart"
                );
            }
        }
    }
}
