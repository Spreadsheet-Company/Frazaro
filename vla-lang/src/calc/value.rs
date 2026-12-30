//! Values and their coercions (KERNEL.7, 2026-10-08): what a formula
//! computes to, and how one kind becomes another when an operator or a
//! function wants it.
//!
//! The kinds are a cell's: a number (an IEEE 754 double, Excel's own and
//! VBA's `Double`; `Alonzo/SPEC.md` section 6, rule 5), a text, a truth
//! value, one of the eight error values a cell can hold, and the empty
//! cell, which a reference to nothing yields and which a formula never
//! returns: a formula's empty result settles to 0, as Excel's does. An
//! array a formula computes is no cell's value: it lives inside the
//! evaluation, as an operand (`super::array`, KERNEL.8, slice f).
//! Coercion is where a spreadsheet's semantics hide (the roadmap's catch
//! for `KERNEL.7`), so each rule here is one method with Excel's rule in
//! its comment, and each enters the oracle with a fixture that shows it
//! (`scripts/recalc/`). The language's own functions carry no tolerance
//! but Excel's own: its comparisons hold two numbers equal to fifteen
//! significant digits equal (`super::eval::compare_numbers`, KERNEL.8). The
//! agreement of a computed value with a host's cached one carries the one
//! stated tolerance, [`agrees`], fifteen significant digits, which is the
//! precision Excel documents for its arithmetic (`Alonzo/docs/ALGEBRA.md`
//! section 7, crack 1: written here before the oracle was).

use crate::intrinsics::fold;
use crate::rows;
use crate::sheet::number_text;

/// The error values a cell can hold, Excel's spelling: the seven a formula
/// writes as a literal, `#CALC!`, Excel's answer for an array with nothing in
/// it (KERNEL.8, slice f), and `#SPILL!`, a dynamic formula's whose array
/// finds no room (KERNEL.55). Marked as a list that may grow (KERNEL.8's
/// decision 9), so that a kind added later breaks no match outside the
/// language.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
#[non_exhaustive]
pub enum ErrorKind {
    /// `#NULL!`: an intersection of two ranges that do not meet.
    Null,
    /// `#DIV/0!`
    Div0,
    /// `#VALUE!`: an operand of the wrong kind.
    Value,
    /// `#REF!`: a reference to a cell or a sheet that is not there.
    Ref,
    /// `#NAME?`: a name nothing defines.
    Name,
    /// `#NUM!`: a number no cell can hold.
    Num,
    /// `#N/A`
    NA,
    /// `#CALC!`: an array with nothing in it, `FILTER` keeping no row
    /// (KERNEL.8, slice f); a formula cannot write it as a literal.
    Calc,
    /// `#SPILL!`: a dynamic formula's array with no room to spill into, a
    /// cell in its way holding something, a merged range or the sheet's edge,
    /// as Excel's file holds it, its rich error 8 (KERNEL.55); a formula
    /// cannot write it as a literal.
    Spill,
}

impl ErrorKind {
    /// The text a cell shows, which is the text the file stores.
    pub fn text(self) -> &'static str {
        match self {
            ErrorKind::Null => "#NULL!",
            ErrorKind::Div0 => "#DIV/0!",
            ErrorKind::Value => "#VALUE!",
            ErrorKind::Ref => "#REF!",
            ErrorKind::Name => "#NAME?",
            ErrorKind::Num => "#NUM!",
            ErrorKind::NA => "#N/A",
            ErrorKind::Calc => "#CALC!",
            ErrorKind::Spill => "#SPILL!",
        }
    }

    /// The kind an error text names, without case; `None` for an error this
    /// version does not hold (`#UNKNOWN!`, `#GETTING_DATA`).
    pub fn parse(text: &str) -> Option<ErrorKind> {
        match fold(text.trim()).as_str() {
            "#null!" => Some(ErrorKind::Null),
            "#div/0!" => Some(ErrorKind::Div0),
            "#value!" => Some(ErrorKind::Value),
            "#ref!" => Some(ErrorKind::Ref),
            "#name?" => Some(ErrorKind::Name),
            "#num!" => Some(ErrorKind::Num),
            "#n/a" => Some(ErrorKind::NA),
            "#calc!" => Some(ErrorKind::Calc),
            "#spill!" => Some(ErrorKind::Spill),
            _ => None,
        }
    }

    /// Whether a formula writes the error as a literal: the seven, and not
    /// `#CALC!` or `#SPILL!`, which an evaluation alone answers.
    pub fn is_literal(self) -> bool {
        !matches!(self, ErrorKind::Calc | ErrorKind::Spill)
    }
}

/// What a cell holds or a formula computes.
#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorKind),
    /// A cell with nothing in it. An operand that is empty reads as 0, as
    /// `""` or as FALSE, whichever the operator wants; a formula whose
    /// result is empty settles to 0 ([`Value::settled`]).
    Empty,
}

impl Value {
    /// The number an arithmetic operator reads: a number itself; a truth
    /// value 1 or 0; an empty cell 0; a text its number when it spells one
    /// (`"5"`, `" 1e3 "`, `"50%"`) and `#VALUE!` otherwise; an error the
    /// error. Excel's rule for `+`, `-`, `*`, `/`, `^` and a function's
    /// numeric argument given directly (a value read out of a range follows
    /// the range rule instead, which each function states).
    pub fn number(&self) -> Result<f64, ErrorKind> {
        match self {
            Value::Number(v) => Ok(*v),
            Value::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Value::Empty => Ok(0.0),
            Value::Text(t) => text_to_number(t).ok_or(ErrorKind::Value),
            Value::Error(k) => Err(*k),
        }
    }

    /// The text `&` reads: a text itself; a number in Excel's General
    /// spelling ([`number_to_text`]); a truth value `TRUE` or `FALSE`; an
    /// empty cell `""`; an error the error.
    pub fn text(&self) -> Result<String, ErrorKind> {
        match self {
            Value::Text(t) => Ok(t.clone()),
            Value::Number(v) => Ok(number_to_text(*v)),
            Value::Bool(true) => Ok("TRUE".to_string()),
            Value::Bool(false) => Ok("FALSE".to_string()),
            Value::Empty => Ok(String::new()),
            Value::Error(k) => Err(*k),
        }
    }

    /// The truth value `IF`, `AND`, `OR` and `NOT` read: a truth value
    /// itself; a number true unless 0; an empty cell false; a text only
    /// when it spells `TRUE` or `FALSE`, `#VALUE!` otherwise; an error the
    /// error.
    pub fn truth(&self) -> Result<bool, ErrorKind> {
        match self {
            Value::Bool(b) => Ok(*b),
            Value::Number(v) => Ok(*v != 0.0),
            Value::Empty => Ok(false),
            Value::Text(t) => match fold(t).as_str() {
                "true" => Ok(true),
                "false" => Ok(false),
                _ => Err(ErrorKind::Value),
            },
            Value::Error(k) => Err(*k),
        }
    }

    /// A formula's result as its cell holds it: an empty result is 0, as
    /// `=A1` over an empty A1 shows 0 and is a number to `ISNUMBER`.
    pub fn settled(self) -> Value {
        match self {
            Value::Empty => Value::Number(0.0),
            other => other,
        }
    }

    /// The value as a datum, spelled as a `cell` row spells one
    /// (`crate::rows::datum`): a number in its shortest spelling, a text
    /// quoted, `true` or `false`, `(error "#DIV/0!")`; a number no cell can
    /// hold is `#NUM!`, as the writer spells it; an empty value is 0.
    pub fn spell(&self) -> String {
        match self {
            Value::Number(v) if *v == 0.0 => "0".to_string(),
            Value::Number(v) => match number_text(*v) {
                Some(text) => text,
                None => rows::datum(&rows::Value::Error(ErrorKind::Num.text().to_string())),
            },
            Value::Text(t) => rows::quoted(t),
            Value::Bool(true) => "true".to_string(),
            Value::Bool(false) => "false".to_string(),
            Value::Error(k) => rows::datum(&rows::Value::Error(k.text().to_string())),
            Value::Empty => "0".to_string(),
        }
    }

    /// A cached value as the file holds it, read as a computed kind: the
    /// file's number text parsed, a text, a truth value, one of the eight
    /// errors. `None` for a value this version does not compare: a date
    /// cell, a number text that is not a number, an error outside the
    /// eight.
    pub fn from_file(v: &rows::Value) -> Option<Value> {
        match v {
            rows::Value::Number(text) => {
                let n: f64 = text.trim().parse().ok()?;
                n.is_finite().then_some(Value::Number(n))
            }
            rows::Value::Text(t) => Some(Value::Text(t.clone())),
            rows::Value::Bool(b) => Some(Value::Bool(*b)),
            rows::Value::Error(text) => ErrorKind::parse(text).map(Value::Error),
            rows::Value::Date(_) => None,
        }
    }
}

/// A character as Excel's comparison of two texts leaves it (KERNEL.8):
/// lowered by Unicode's simple mapping, the one character
/// `char::to_lowercase` begins with, so that every character folds to one
/// and `"É"="é"` holds, as Excel's save of the lookups' fixture holds it
/// (`Criteria!H29`), where `"é"="e"` does not; and `İ` kept, which Excel's
/// save of the text fixture orders apart from `i` (`Order!B74`, `B120`),
/// its lower case being an `i` with a dot above. A to Z lowered as the
/// language's `fold` lowers them; `fold` itself, which decides a name's
/// identity, stays ASCII's alone. The order of texts weighs what this
/// leaves (`super::order`).
#[inline]
pub(crate) fn fold_char(c: char) -> char {
    if c.is_ascii() {
        c.to_ascii_lowercase()
    } else {
        lowered(c)
    }
}

/// [`fold_char`] beyond ASCII, out of line.
#[inline(never)]
fn lowered(c: char) -> char {
    if c == '\u{130}' {
        return c;
    }
    c.to_lowercase().next().unwrap_or(c)
}

/// A text as [`fold_char`] leaves each of its characters: a criterion's
/// pattern, which its wildcards match character by character.
pub(crate) fn fold_text(t: &str) -> String {
    if t.is_ascii() {
        t.to_ascii_lowercase()
    } else {
        t.chars().map(fold_char).collect()
    }
}

/// A number rounded to fifteen significant digits, the precision Excel
/// documents for its arithmetic; 0 and a value that is not finite stay as
/// they are.
pub fn round15(v: f64) -> f64 {
    if v == 0.0 || !v.is_finite() {
        return v;
    }
    format!("{v:.14e}").parse().unwrap_or(v)
}

/// A number at the fifteen significant digits a comparison holds it by
/// (`super::eval::compare_numbers`, KERNEL.8): [`round15`]'s, but for a
/// number that stands exactly half way between two numbers of fifteen
/// digits, which goes to the one further from 0 here, where [`round15`]
/// sends it to the even digit (AXM.14, the owner's word of 2026-12-28).
/// Measured: Excel 365's own `=`, `<` and `>` over seven such numbers, from
/// 0.1883697509765625 to 9007199254740985, the fifteenth digit even in five
/// and odd in two, hold each equal to the fifteen digits above it and
/// greater than the fifteen below (the add-in's host suite,
/// `TestCompareAsACellHost`, over `testdata/compare.txt`). A comparison's
/// alone: what Excel draws of such a number goes toward 0, by its own
/// measurement (`crate::numfmt`), and `ROUND` and `&` keep [`round15`],
/// which is not moved here.
pub fn round15_away(v: f64) -> f64 {
    match half_at_sixteen(v) {
        Some(further) => further,
        None => round15(v),
    }
}

/// For a number whose digits are exactly sixteen, the last a 5, the number
/// of fifteen digits further from 0; nothing for any other number. Found in
/// whole numbers alone, so that no rounding of a library's decides it. A
/// double is an odd whole number times a power of two. Under 2^0, say
/// 2^-n, its digits are those of the odd number times 5^n, a number that
/// ends in 5, so it is a half exactly where that product has sixteen
/// digits, and n is 22 at most. At 2^0 it is the odd number itself, of
/// sixteen digits and ending in 5; at 2^1 it is ten times such a number,
/// which is a fifth of the odd one; and from 2^2 on no double has the
/// digits for one.
fn half_at_sixteen(v: f64) -> Option<f64> {
    /// The least number of sixteen digits.
    const SIXTEEN: u128 = 1_000_000_000_000_000;
    if v == 0.0 || !v.is_finite() {
        return None;
    }
    let bits = v.to_bits();
    let exponent = ((bits >> 52) & 0x7FF) as i32;
    let fraction = bits & ((1 << 52) - 1);
    let (whole, two) = if exponent == 0 {
        (fraction, -1074)
    } else {
        (fraction | (1 << 52), exponent - 1075)
    };
    let zeros = whole.trailing_zeros();
    let odd = u128::from(whole >> zeros);
    let two = two + zeros as i32;
    // The sixteen digits, and the power of ten their last one counts.
    let (digits, ten) = match two {
        1 if odd % 5 == 0 => (odd / 5, 1),
        0 => (odd, 0),
        -22..=-1 => (odd * 5u128.pow(two.unsigned_abs()), two),
        _ => return None,
    };
    if digits % 10 != 5 || !(SIXTEEN..10 * SIXTEEN).contains(&digits) {
        return None;
    }
    let sign = if v < 0.0 { "-" } else { "" };
    format!("{sign}{}e{}", digits / 10 + 1, ten + 1)
        .parse()
        .ok()
}

/// A number's text as Excel's General format spells it for `&` and for a
/// text argument: fifteen significant digits at most, fixed while the
/// decimal exponent is between -14 and 14, and Excel's scientific spelling
/// outside that, `1E+20`, `1.5E-15`, the exponent signed and at least two
/// digits. Measured: Excel's save of the subset fixture spells 1E-7 fixed,
/// `0.0000001`, and 1E+20 and 1E+21 scientific
/// (`scripts/recalc/subset_saved.xlsx`, `Output!C21` to `C23`). The two
/// boundaries are LibreOffice's automatic number format's (`nExp <= -15 ||
/// nExp >= 15` in `sal/rtl/strtmpl.hxx`, `doubleToString`), which both
/// measured points agree with; `scripts/recalc/edges.txt` holds them for an
/// Excel save to witness.
pub fn number_to_text(v: f64) -> String {
    if v == 0.0 {
        return "0".to_string();
    }
    let r = round15(v);
    let sci = format!("{r:.14e}");
    let (mantissa, exponent) = sci.split_once('e').unwrap_or((sci.as_str(), "0"));
    let exponent: i32 = exponent.parse().unwrap_or(0);
    if (-14..=14).contains(&exponent) {
        // Fixed: the shortest spelling of a value already rounded to fifteen
        // significant digits is those digits, and Rust never writes an
        // exponent in this form.
        return format!("{r}");
    }
    let mantissa = mantissa.trim_end_matches('0').trim_end_matches('.');
    format!(
        "{mantissa}E{}{:02}",
        if exponent < 0 { '-' } else { '+' },
        exponent.abs()
    )
}

/// The number a text spells, as an arithmetic operator reads it: blanks
/// around it ignored, an optional sign, digits with at most one `.`, an
/// optional exponent, an optional `%` at the end dividing by 100. Nothing
/// else is a number here: a thousands separator, a currency sign and a
/// date are a locale's, and the locale is the host's.
pub fn text_to_number(text: &str) -> Option<f64> {
    let t = text.trim();
    let (t, percent) = match t.strip_suffix('%') {
        Some(rest) => (rest.trim_end(), true),
        None => (t, false),
    };
    let bytes = t.as_bytes();
    if bytes.is_empty() {
        return None;
    }
    let mut i = 0;
    if bytes[i] == b'+' || bytes[i] == b'-' {
        i += 1;
    }
    let mut digits = 0;
    let mut dot = false;
    while i < bytes.len() {
        match bytes[i] {
            b'0'..=b'9' => digits += 1,
            b'.' if !dot => dot = true,
            _ => break,
        }
        i += 1;
    }
    if digits == 0 {
        return None;
    }
    if i < bytes.len() && (bytes[i] == b'e' || bytes[i] == b'E') {
        let mut j = i + 1;
        if j < bytes.len() && (bytes[j] == b'+' || bytes[j] == b'-') {
            j += 1;
        }
        let first = j;
        while j < bytes.len() && bytes[j].is_ascii_digit() {
            j += 1;
        }
        if j == first {
            return None;
        }
        i = j;
    }
    if i != bytes.len() {
        return None;
    }
    let v: f64 = t.parse().ok()?;
    let v = if percent { v / 100.0 } else { v };
    v.is_finite().then_some(v)
}

/// Whether a computed value agrees with the value a host saved in the
/// file: two numbers when they agree to fifteen significant digits (the
/// stated tolerance, [`fifteen_digits`]), two texts when equal, two truth
/// values or two errors when the same; `None` when the file's value is one
/// this version does not compare (a date; see [`Value::from_file`]).
pub fn agrees(computed: &Value, cached: &rows::Value) -> Option<bool> {
    let cached = Value::from_file(cached)?;
    let computed = computed.clone().settled();
    Some(match (&computed, &cached) {
        (Value::Number(a), Value::Number(b)) => fifteen_digits(*a, *b),
        (Value::Text(a), Value::Text(b)) => a == b,
        (Value::Bool(a), Value::Bool(b)) => a == b,
        (Value::Error(a), Value::Error(b)) => a == b,
        _ => false,
    })
}

/// Whether two numbers agree to fifteen significant digits, the precision
/// Excel documents for its arithmetic: their fifteen digits, as each spells
/// them, at most one unit of the fifteenth apart, the unit the larger
/// spelling's (the owner's decision, KERNEL.8's fifth slice, 2026-10-20).
/// Two computations of one quantity a few units in the last place apart
/// agree whichever side of a rounding boundary each falls on, where the
/// texts of both rounded to fifteen digits parted 9174.208055555557 from
/// Excel's 9174.2080555555549, 0.21 of a unit apart; and 0.009999999999999998,
/// which fifteen digits spell 0.0100000000000000, agrees with Excel's
/// 0.009999999999999988, spelled 0.00999999999999999, a tenth of the
/// larger's unit apart. The spellings are compared as whole numbers of
/// units, so that no binary rounding of a difference decides; zero agrees
/// with zero alone.
fn fifteen_digits(a: f64, b: f64) -> bool {
    if a == b {
        return true;
    }
    if a == 0.0 || b == 0.0 {
        return false;
    }
    // A number as its fifteen digits, a whole number of units of the
    // fifteenth, and the power of ten of the first.
    let spelled = |x: f64| -> Option<(f64, i32)> {
        let text = format!("{x:.14e}");
        let (digits, exponent) = text.rsplit_once('e')?;
        Some((
            digits.replace('.', "").parse().ok()?,
            exponent.parse().ok()?,
        ))
    };
    let (Some((ua, ea)), Some((ub, eb))) = (spelled(a), spelled(b)) else {
        return false;
    };
    // Each spelling in units of the larger's fifteenth digit: its own where the
    // two start at one place, a tenth of them where it starts one place lower,
    // and two places lower or more it is under a tenth of the larger, which no
    // unit reaches. Written out so, and by no power of ten, a power being a
    // function each platform rounded its own way (KERNEL.77).
    let e = ea.max(eb);
    let at = |units: f64, exponent: i32| match e - exponent {
        0 => Some(units),
        1 => Some(units / 10.0),
        _ => None,
    };
    match (at(ua, ea), at(ub, eb)) {
        (Some(x), Some(y)) => (x - y).abs() <= 1.0 + 1e-9,
        _ => false,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn two_spellings_are_weighed_in_the_larger_s_units() {
        // One place apart, a tenth of the smaller's units: a tenth of a unit
        // under the larger, and eleven units under it.
        assert!(fifteen_digits(100000.0, 99999.9999999999));
        assert!(fifteen_digits(-100000.0, -99999.9999999999));
        assert!(!fifteen_digits(100000.0, 99999.999999989));
        assert!(!fifteen_digits(100000.0, -99999.9999999999));
        // Two places apart or more, never, whatever a power of ten would be:
        // KERNEL.77 wrote the rule out by no power.
        assert!(!fifteen_digits(123.0, 1.23));
        assert!(!fifteen_digits(1e30, 5.0));
        assert!(!fifteen_digits(1e300, 1e-300));
        assert!(!fifteen_digits(f64::MAX, f64::from_bits(1)));
    }

    /// The seven numbers Excel was asked (AXM.14, 2026-12-28), each with the
    /// fifteen digits above it, and three more of other shapes: a whole
    /// number of seventeen digits, a power of two, and three of them.
    const HALVES: [(f64, &str); 10] = [
        (1_000_000_000_000_005.0, "1000000000000010"),
        (1_000_000_000_000_015.0, "1000000000000020"),
        (1_234_567_890_123_455.0, "1234567890123460"),
        (9_007_199_254_740_985.0, "9007199254740990"),
        (1_234_567_890_123.125, "1234567890123.13"),
        (123_456_789_012.312_5, "123456789012.313"),
        (12_345.0 / 65_536.0, "0.188369750976563"),
        (10_000_000_000_000_050.0, "10000000000000100"),
        (1.0 / 4_194_304.0, "0.000000238418579101563"),
        (3.0 / 4_194_304.0, "0.000000715255737304688"),
    ];

    #[test]
    fn a_half_at_the_sixteenth_digit_goes_away_from_zero() {
        for (half, further) in HALVES {
            let further: f64 = further.parse().unwrap();
            assert_eq!(round15_away(half), further, "{half:?}");
            assert_eq!(round15_away(-half), -further, "{half:?}");
            // The doubles beside it are no half, and go where they went.
            for beside in [
                f64::from_bits(half.to_bits() + 1),
                f64::from_bits(half.to_bits() - 1),
            ] {
                assert_eq!(half_at_sixteen(beside), None, "{beside:?}");
                assert_eq!(round15_away(beside), round15(beside), "{beside:?}");
            }
        }
        for plain in [
            0.0,
            -0.0,
            0.1 + 0.2,
            1.0,
            1e15,
            1e15 + 4.0,
            1e16,
            0.5,
            0.25,
            5e-324,
            f64::MAX,
            f64::INFINITY,
        ] {
            assert_eq!(half_at_sixteen(plain), None, "{plain:?}");
            assert_eq!(
                round15_away(plain).to_bits(),
                round15(plain).to_bits(),
                "{plain:?}"
            );
        }
        assert!(round15_away(f64::NAN).is_nan());
    }

    /// A number's own digits, every one of them, and the power of ten its
    /// first digit counts: what a half is said in, read here from the
    /// standard library's exact writing of a double and from nothing the
    /// rule computes.
    fn digits_of(v: f64) -> (String, i32) {
        let written = format!("{:.800e}", v.abs());
        let (digits, ten) = written.split_once('e').unwrap();
        let digits = digits.replace('.', "");
        (
            digits.trim_end_matches('0').to_string(),
            ten.parse().unwrap(),
        )
    }

    /// What [`half_at_sixteen`] should say of a number, by its digits.
    fn half_by_digits(v: f64) -> Option<f64> {
        let (digits, ten) = digits_of(v);
        if digits.len() != 16 || !digits.ends_with('5') {
            return None;
        }
        let fifteen: u64 = digits[..15].parse().unwrap();
        let sign = if v < 0.0 { "-" } else { "" };
        Some(
            format!("{sign}{}e{}", fifteen + 1, ten - 14)
                .parse()
                .unwrap(),
        )
    }

    #[test]
    fn a_half_is_found_as_its_digits_say() {
        let mut state = 0x2545_F491_4F6C_DD1Du64;
        let mut next = || {
            state ^= state << 13;
            state ^= state >> 7;
            state ^= state << 17;
            state
        };
        let (mut asked, mut halves) = (0usize, 0usize);
        let mut hold = |v: f64| {
            let want = half_by_digits(v);
            assert_eq!(
                half_at_sixteen(v).map(f64::to_bits),
                want.map(f64::to_bits),
                "{v:?}"
            );
            asked += 1;
            halves += usize::from(want.is_some());
        };
        // Halves made as the rule's comment says they are: an odd number over a
        // power of two, where its product with that power of five has sixteen
        // digits; and with each the doubles beside it, and the same odd number
        // over the powers of two beside that one.
        for n in 0u32..=22 {
            let five = 5u128.pow(n);
            for _ in 0..400 {
                let low = 1_000_000_000_000_000u128.div_ceil(five);
                let high = (9_999_999_999_999_999u128 / five).min((1u128 << 53) - 1);
                let odd = (low + u128::from(next()) % (high - low + 1)) | 1;
                let v = odd as f64 / (1u64 << n) as f64;
                for w in [
                    v,
                    -v,
                    f64::from_bits(v.to_bits() + 1),
                    f64::from_bits(v.to_bits() - 1),
                    v * 2.0,
                    v * 4.0,
                    v / 2.0,
                    v * 1024.0,
                    v / 1024.0,
                ] {
                    hold(w);
                }
            }
        }
        // Whole numbers of sixteen and seventeen digits, where a half is a number
        // ending in 5 or in 50.
        for _ in 0..4_000 {
            let whole = 1_000_000_000_000_000 + next() % 8_000_000_000_000_000;
            for w in [
                whole as f64,
                (whole / 10 * 10 + 5) as f64,
                ((whole / 10 * 10 + 5) * 10) as f64,
                ((whole / 100 * 100 + 50) * 2) as f64,
            ] {
                hold(w);
            }
        }
        // And doubles of any bits at all.
        for _ in 0..20_000 {
            let v = f64::from_bits(next());
            if v.is_finite() {
                hold(v);
            }
        }
        assert!(
            asked > 80_000 && halves > 8_000,
            "{asked} asked, {halves} halves"
        );
    }

    #[test]
    fn the_nine_errors_spell_and_parse() {
        for k in [
            ErrorKind::Null,
            ErrorKind::Div0,
            ErrorKind::Value,
            ErrorKind::Ref,
            ErrorKind::Name,
            ErrorKind::Num,
            ErrorKind::NA,
            ErrorKind::Calc,
            ErrorKind::Spill,
        ] {
            assert_eq!(ErrorKind::parse(k.text()), Some(k));
            assert_eq!(ErrorKind::parse(&k.text().to_lowercase()), Some(k));
            assert_eq!(
                k.is_literal(),
                !matches!(k, ErrorKind::Calc | ErrorKind::Spill)
            );
        }
        assert_eq!(ErrorKind::parse("#CALC!"), Some(ErrorKind::Calc));
        // Excel's rich error 8 (KERNEL.55), and one this version does not hold.
        assert_eq!(ErrorKind::parse("#SPILL!"), Some(ErrorKind::Spill));
        assert_eq!(ErrorKind::parse("#UNKNOWN!"), None);
    }

    #[test]
    fn numbers_are_read_as_excel_reads_an_operand() {
        assert_eq!(Value::Text("5".into()).number(), Ok(5.0));
        assert_eq!(Value::Text(" 1e3 ".into()).number(), Ok(1000.0));
        assert_eq!(Value::Text("50%".into()).number(), Ok(0.5));
        assert_eq!(Value::Text("-.5".into()).number(), Ok(-0.5));
        assert_eq!(Value::Text("abc".into()).number(), Err(ErrorKind::Value));
        assert_eq!(Value::Text("".into()).number(), Err(ErrorKind::Value));
        assert_eq!(Value::Text("1,000".into()).number(), Err(ErrorKind::Value));
        assert_eq!(Value::Bool(true).number(), Ok(1.0));
        assert_eq!(Value::Empty.number(), Ok(0.0));
        assert_eq!(Value::Error(ErrorKind::NA).number(), Err(ErrorKind::NA));
    }

    #[test]
    fn texts_are_excel_s_general_spelling() {
        assert_eq!(number_to_text(15.0), "15");
        assert_eq!(number_to_text(0.1 + 0.2), "0.3");
        assert_eq!(number_to_text(1.0 / 3.0), "0.333333333333333");
        assert_eq!(number_to_text(-2.5), "-2.5");
        assert_eq!(number_to_text(0.000001), "0.000001");
        // Measured: Excel's save of the subset fixture (subset_saved.xlsx,
        // Output!C21 to C23).
        assert_eq!(number_to_text(0.0000001), "0.0000001");
        assert_eq!(number_to_text(1e20), "1E+20");
        assert_eq!(number_to_text(1e21), "1E+21");
        // The boundaries the rule takes from LibreOffice, held for Excel by
        // scripts/recalc/edges.txt.
        assert_eq!(number_to_text(1e14), "100000000000000");
        assert_eq!(number_to_text(1e15), "1E+15");
        assert_eq!(number_to_text(999_999_999_999_999.0), "999999999999999");
        assert_eq!(number_to_text(999_999_999_999_999.9), "1E+15");
        assert_eq!(number_to_text((1u64 << 57) as f64), "1.44115188075856E+17");
        assert_eq!(number_to_text(1e-14), "0.00000000000001");
        assert_eq!(number_to_text(1e-15), "1E-15");
        assert_eq!(number_to_text(1.5e-7), "0.00000015");
        assert_eq!(number_to_text(-0.0000001), "-0.0000001");
        assert_eq!(
            number_to_text(1.0 / 3.0 * 1e-10),
            "0.0000000000333333333333333"
        );
        assert_eq!(number_to_text(2f64.sqrt()), "1.4142135623731");
        assert_eq!(number_to_text(0.0), "0");
        assert_eq!(Value::Bool(true).text(), Ok("TRUE".to_string()));
        assert_eq!(Value::Empty.text(), Ok(String::new()));
    }

    #[test]
    fn a_character_folds_to_one_its_case_aside() {
        // KERNEL.8: a letter's case beyond ASCII is no difference, as Excel's
        // save of the lookups' fixture holds it, its accent is; a character
        // folds to one, of another length where it must (the Kelvin sign);
        // `İ` stays itself, which Excel orders apart from `i`.
        assert_eq!(fold_char('É'), 'é');
        assert_eq!(fold_char('é'), 'é');
        assert_ne!(fold_char('é'), 'e');
        assert_eq!(fold_char('\u{212A}'), 'k');
        assert_eq!(fold_char('ẞ'), 'ß');
        assert_eq!(fold_char('Σ'), 'σ');
        assert_eq!(fold_char('\u{130}'), '\u{130}');
        assert_eq!(fold_text("ÉCLAIR"), "éclair");
        assert_eq!(fold_text("STRASSE"), "strasse");
        // The identity `fold` decides is ASCII's alone, as before.
        assert_ne!(fold("É"), fold("é"));
    }

    #[test]
    fn truth_is_read_from_numbers_and_the_two_words() {
        assert_eq!(Value::Number(2.0).truth(), Ok(true));
        assert_eq!(Value::Number(0.0).truth(), Ok(false));
        assert_eq!(Value::Text("true".into()).truth(), Ok(true));
        assert_eq!(Value::Text("yes".into()).truth(), Err(ErrorKind::Value));
        assert_eq!(Value::Empty.truth(), Ok(false));
    }

    #[test]
    fn a_value_spells_as_a_cell_row_does() {
        assert_eq!(Value::Number(15.0).spell(), "15");
        assert_eq!(Value::Number(0.6).spell(), "0.6");
        assert_eq!(Value::Text("big".into()).spell(), "\"big\"");
        assert_eq!(Value::Bool(false).spell(), "false");
        assert_eq!(Value::Error(ErrorKind::Div0).spell(), "(error \"#DIV/0!\")");
        assert_eq!(Value::Number(f64::INFINITY).spell(), "(error \"#NUM!\")");
        assert_eq!(Value::Empty.spell(), "0");
        assert_eq!(Value::Empty.settled(), Value::Number(0.0));
    }

    #[test]
    fn agreement_carries_the_stated_tolerance_and_nothing_more() {
        let cached = |s: &str| rows::Value::Number(s.to_string());
        assert_eq!(
            agrees(&Value::Number(0.1 + 0.2), &cached("0.3")),
            Some(true)
        );
        assert_eq!(
            agrees(&Value::Number(0.1 + 0.2), &cached("0.30000000000000004")),
            Some(true)
        );
        assert_eq!(agrees(&Value::Number(15.0), &cached("15")), Some(true));
        assert_eq!(
            agrees(&Value::Number(15.0), &cached("15.000000000001")),
            Some(false)
        );
        // KERNEL.8, slice e: within one unit of the fifteenth digit of the
        // larger as fifteen digits spell it, whichever side of a rounding
        // boundary each falls on; two units apart, not.
        let agree = |a: f64, b: &str| agrees(&Value::Number(a), &cached(b));
        assert_eq!(agree(9174.208055555557, "9174.2080555555549"), Some(true));
        assert_eq!(
            agree(0.009999999999999998, "9.9999999999999881E-3"),
            Some(true)
        );
        assert_eq!(
            agree(0.09999999999999999, "9.9999999999999936E-2"),
            Some(true)
        );
        assert_eq!(agree(1.23456789012345, "1.23456789012346"), Some(true));
        assert_eq!(agree(1.23456789012345, "1.23456789012347"), Some(false));
        assert_eq!(agree(-1.23456789012345, "-1.23456789012346"), Some(true));
        assert_eq!(agree(-1.23456789012345, "1.23456789012345"), Some(false));
        assert_eq!(agree(0.0, "1E-300"), Some(false));
        assert_eq!(agree(0.0, "-0"), Some(true));
        assert_eq!(agree(0.009999999999999981, "0.01"), Some(true));
        assert_eq!(agree(0.009999999999999, "0.01"), Some(false));
        assert_eq!(agrees(&Value::Empty, &cached("0")), Some(true));
        assert_eq!(
            agrees(&Value::Text("big".into()), &rows::Value::Text("big".into())),
            Some(true)
        );
        assert_eq!(
            agrees(&Value::Text("big".into()), &rows::Value::Text("Big".into())),
            Some(false)
        );
        assert_eq!(
            agrees(
                &Value::Error(ErrorKind::Div0),
                &rows::Value::Error("#DIV/0!".into())
            ),
            Some(true)
        );
        assert_eq!(
            agrees(&Value::Number(1.0), &rows::Value::Date("2026-10-08".into())),
            None
        );
        assert_eq!(
            agrees(&Value::Number(1.0), &rows::Value::Bool(true)),
            Some(false)
        );
    }
}
