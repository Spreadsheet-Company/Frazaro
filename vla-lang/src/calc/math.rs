//! The language's functions of numbers as a hand calls them (KERNEL.77): the
//! number a formula's cell holds, for a program that is no formula. A game's
//! hand, the reference a cartridge's frames are held to, computes its cells
//! again in Rust; where it asked the platform's own `sin` or `powf` it held a
//! native run only, since each platform rounds those its own way.
//!
//! Each of these is the answer the library gives its function over the same
//! numbers (`library::sin_of` and its kin, `eval::power`), so a hand's number
//! is the cell's to the last bit, natively and in a browser's module alike:
//! the double nearest the true value, a tie going to the even double, proven
//! where an answer is a double or a tie, certified by a bound that leaves one
//! double everywhere else, and at the widest numbers the ways use, 4,096
//! bits, a judgment (`power.rs`, `sine.rs`, `exponential.rs`). A zero has no
//! sign, as a cell's has none.
//!
//! Where the cell holds an error, the logarithm of a negative number, 0 to
//! the power 0, a number past the doubles, the answer here is a NaN,
//! whichever error the cell holds: a hand that needs the error's name reads
//! the function's rule, as the library's own doc says it.

use super::eval;
use super::library;
use super::value::Value;

/// A cell's value as a hand's number: an error a NaN.
fn held(value: Value) -> f64 {
    match value {
        Value::Number(n) => n,
        _ => f64::NAN,
    }
}

/// The sine of an angle in radians, of any size: `SIN`'s number.
pub fn sin(x: f64) -> f64 {
    held(library::sin_of(x))
}

/// The cosine of an angle in radians, of any size: `COS`'s number.
pub fn cos(x: f64) -> f64 {
    held(library::cos_of(x))
}

/// e to a number: `EXP`'s number.
pub fn exp(x: f64) -> f64 {
    held(library::exp_of(x))
}

/// The natural logarithm: `LN`'s number.
pub fn ln(x: f64) -> f64 {
    held(library::ln_of(x))
}

/// The logarithm to the base 10: `LOG10`'s number, and `LOG`'s of one
/// argument.
pub fn log10(x: f64) -> f64 {
    held(library::log10_of(x))
}

/// The logarithm of a number to a base: `LOG`'s number.
pub fn log(x: f64, base: f64) -> f64 {
    held(library::log_of(x, base))
}

/// A number to a power: `^`'s number, and `POWER`'s, a negative number's
/// odd root among them, as Excel takes one (`(-8)^(1/3)` is -2).
pub fn power(x: f64, y: f64) -> f64 {
    held(eval::power(x, y))
}

/// The square root: `SQRT`'s number, the processor's own, which IEEE 754
/// rounds to the nearest double on every target.
pub fn sqrt(x: f64) -> f64 {
    held(library::sqrt_of(x))
}
