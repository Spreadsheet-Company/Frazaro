//! Whole numbers as wide as an answer needs (KERNEL.77's second slice): the
//! arithmetic a function is computed in where its quick way does not settle
//! the last bit, and the rule by which a number known to within an error is
//! rounded to a double or sent back for more.
//!
//! A number here is a count of units of 2^-W, W the bits of `n` limbs, least
//! limb first, under one more limb of whole part. Every operation is a whole
//! number's: nothing is rounded but downward, by dropping what lies under a
//! unit, and each function says how many units its answer may be short by, so
//! that a caller's bound is a sum it can write down. No floating-point
//! operation decides a bit of an answer, so every target computes the same
//! limbs.
//!
//! The power was the first reader (`power.rs`). e to a number and the
//! logarithms (`exponential.rs`) and the sine and the cosine (`sine.rs`) are
//! computed the same way since: a series here to as many limbs as [`settled`]
//! asks, the widths doubling until it answers.

use core::cmp::Ordering;

/// A number of `n` limbs of fraction and one of whole part, least limb first.
pub(crate) type Wide = Vec<u64>;

/// `v` with `n` limbs of fraction under it.
pub(crate) fn whole(n: usize, v: u64) -> Wide {
    let mut w = vec![0; n + 1];
    w[n] = v;
    w
}

/// Whether every limb is zero.
pub(crate) fn nothing(a: &[u64]) -> bool {
    a.iter().all(|&limb| limb == 0)
}

/// `a + b` into `a`, a `b` of fewer limbs read as zeros above; the sum fits.
pub(crate) fn add(a: &mut [u64], b: &[u64]) {
    let mut carry = false;
    for (i, limb) in a.iter_mut().enumerate() {
        let other = b.get(i).copied().unwrap_or(0);
        let (sum, first) = limb.overflowing_add(other);
        let (sum, second) = sum.overflowing_add(u64::from(carry));
        *limb = sum;
        carry = first || second;
    }
    debug_assert!(!carry, "a sum past its limbs");
}

/// `a - b` into `a`, where `a` is at least `b`.
pub(crate) fn take(a: &mut [u64], b: &[u64]) {
    let mut borrow = false;
    for (i, limb) in a.iter_mut().enumerate() {
        let other = b.get(i).copied().unwrap_or(0);
        let (rest, first) = limb.overflowing_sub(other);
        let (rest, second) = rest.overflowing_sub(u64::from(borrow));
        *limb = rest;
        borrow = first || second;
    }
    debug_assert!(!borrow, "more taken than there was");
}

/// How two numbers of the same limbs compare.
pub(crate) fn order(a: &[u64], b: &[u64]) -> Ordering {
    debug_assert_eq!(a.len(), b.len());
    for (x, y) in a.iter().rev().zip(b.iter().rev()) {
        match x.cmp(y) {
            Ordering::Equal => {}
            other => return other,
        }
    }
    Ordering::Equal
}

/// `a × m` into `a`, and what carried past its top limb.
pub(crate) fn times_small(a: &mut [u64], m: u64) -> u64 {
    let mut carry = 0u64;
    for limb in a.iter_mut() {
        let product = u128::from(*limb) * u128::from(m) + u128::from(carry);
        *limb = product as u64;
        carry = (product >> 64) as u64;
    }
    carry
}

/// `a ÷ d` into `a`, rounded down: short of the quotient by less than a unit.
pub(crate) fn over_small(a: &mut [u64], d: u64) {
    let mut rest = 0u64;
    for limb in a.iter_mut().rev() {
        let dividend = (u128::from(rest) << 64) | u128::from(*limb);
        *limb = (dividend / u128::from(d)) as u64;
        rest = (dividend % u128::from(d)) as u64;
    }
}

/// `a × b` in the units of both, rounded down: short of the product by less
/// than a unit. The product's whole part fits its one limb.
pub(crate) fn times(a: &[u64], b: &[u64]) -> Wide {
    debug_assert_eq!(a.len(), b.len());
    let n = a.len() - 1;
    let mut full = vec![0u64; 2 * (n + 1)];
    for (i, &x) in a.iter().enumerate() {
        if x == 0 {
            continue;
        }
        let mut carry = 0u64;
        for (j, &y) in b.iter().enumerate() {
            let product =
                u128::from(x) * u128::from(y) + u128::from(full[i + j]) + u128::from(carry);
            full[i + j] = product as u64;
            carry = (product >> 64) as u64;
        }
        full[i + n + 1] = carry;
    }
    debug_assert_eq!(full[2 * n + 1], 0, "a product past its whole limb");
    full[n..=2 * n].to_vec()
}

/// `a` moved `bits` places down, what falls under a unit dropped.
pub(crate) fn down(a: &mut [u64], bits: usize) {
    let old = a.to_vec();
    for (i, limb) in a.iter_mut().enumerate() {
        *limb = field(&old, 64 * i + bits);
    }
}

/// `a` moved `bits` places up, fewer than a limb's; nothing leaves the top.
pub(crate) fn up(a: &mut [u64], bits: usize) {
    debug_assert!(bits < 64);
    if bits == 0 {
        return;
    }
    let mut carry = 0u64;
    for limb in a.iter_mut() {
        let next = *limb >> (64 - bits);
        *limb = (*limb << bits) | carry;
        carry = next;
    }
    debug_assert_eq!(carry, 0, "a shift past its limbs");
}

/// How many bits a number takes: the place of its leading one, counted from 1.
pub(crate) fn length(a: &[u64]) -> usize {
    for (i, &limb) in a.iter().enumerate().rev() {
        if limb != 0 {
            return 64 * i + 64 - limb.leading_zeros() as usize;
        }
    }
    0
}

/// The bit at a place, zero past the limbs.
fn bit(a: &[u64], place: usize) -> bool {
    a.get(place / 64)
        .is_some_and(|limb| (limb >> (place % 64)) & 1 == 1)
}

/// Whether any bit under a place is set.
fn any_under(a: &[u64], place: usize) -> bool {
    let (limbs, rest) = (place / 64, place % 64);
    a.iter().take(limbs).any(|&limb| limb != 0)
        || (rest != 0 && a.get(limbs).is_some_and(|limb| limb << (64 - rest) != 0))
}

/// The sixty-four bits from a place up, zeros past the limbs.
pub(crate) fn field(a: &[u64], place: usize) -> u64 {
    let (limbs, rest) = (place / 64, place % 64);
    let low = a.get(limbs).copied().unwrap_or(0);
    let high = a.get(limbs + 1).copied().unwrap_or(0);
    if rest == 0 {
        low
    } else {
        (low >> rest) | (high << (64 - rest))
    }
}

/// A double from the digits it keeps and the place of the last of them: a
/// subnormal where that place is the least a double has, and infinity past
/// the greatest.
pub(crate) fn built(kept: u64, last: i64) -> f64 {
    debug_assert!(kept <= 1 << 53 && last >= -1074);
    let bits = (((last + 1074) as u64) << 52) + kept;
    if bits >= 0x7ff0_0000_0000_0000 {
        f64::INFINITY
    } else {
        f64::from_bits(bits)
    }
}

/// The double nearest `digits × 2^unit`, a tie going to the even one: IEEE
/// 754's rounding of a number known exactly, the subnormals and the end of the
/// doubles included.
pub(crate) fn nearest(digits: &[u64], unit: i64) -> f64 {
    let length = length(digits) as i64;
    if length == 0 {
        return 0.0;
    }
    // The leading bit's place, and the place of the last bit a double keeps.
    let top = unit + length - 1;
    if top >= 1024 {
        return f64::INFINITY;
    }
    if top < -1075 {
        return 0.0;
    }
    let last = (top - 52).max(-1074);
    let dropped = last - unit;
    if dropped <= 0 {
        return built(field(digits, 0) << -dropped, last);
    }
    let dropped = dropped as usize;
    let mut kept = field(digits, dropped);
    let half = bit(digits, dropped - 1);
    let more = any_under(digits, dropped - 1);
    if half && (more || kept & 1 == 1) {
        kept += 1;
    }
    built(kept, last)
}

/// The doubles nearest the two ends of what a number known to within `error`
/// units either way may be: the number less the error, and the number more
/// it. One unit more is taken each way, so that a number standing exactly on
/// the bound is inside it. Nothing where the error is as great as the number.
pub(crate) fn ends(digits: &[u64], unit: i64, error: u128) -> Option<(f64, f64)> {
    let slack = error.checked_add(1)?;
    let mut over = digits.to_vec();
    over.resize(digits.len().max(3) + 1, 0);
    let mut under = over.clone();
    let mut reach = vec![0u64; over.len()];
    reach[0] = slack as u64;
    reach[1] = (slack >> 64) as u64;
    if order(&under, &reach) != Ordering::Greater {
        return None;
    }
    take(&mut under, &reach);
    add(&mut over, &reach);
    Some((nearest(&under, unit), nearest(&over, unit)))
}

/// The double nearest a number known to within `error` units either way, or
/// nothing where the error leaves two doubles open: its two ends round alike,
/// and so does everything between, since rounding never turns back.
pub(crate) fn settled(digits: &[u64], unit: i64, error: u128) -> Option<f64> {
    let (low, high) = ends(digits, unit, error)?;
    (low.to_bits() == high.to_bits()).then_some(low)
}

/// The natural logarithm of 2 to `n` limbs, and the units it may be short by.
///
/// Twice the inverse hyperbolic tangent of a third: the sum of 2/((2k+1)·3^(2k+1)).
/// A power is a ninth of the one before, short of it by under 1 1/8 units; a
/// term is that over its odd number, short by under 1 1/2; and the terms left
/// when a power has gone to nothing sum to under a unit.
pub(crate) fn log_two(n: usize) -> (Wide, u64) {
    let mut power = whole(n, 2);
    over_small(&mut power, 3);
    let mut sum = power.clone();
    let (mut terms, mut odd) = (0u64, 1u64);
    loop {
        over_small(&mut power, 9);
        if nothing(&power) {
            break;
        }
        odd += 2;
        let mut term = power.clone();
        over_small(&mut term, odd);
        add(&mut sum, &term);
        terms += 1;
    }
    (sum, 2 * terms + 4)
}

/// The natural logarithm of `over / under` to `n` limbs, as its size and
/// whether it is negative, and the units the size may be short by. The two
/// are whole numbers under 2^62 whose ratio is between a half and 2.
///
/// Twice the inverse hyperbolic tangent of s = (over - under)/(over + under),
/// which is at most a third: s + s^3/3 + s^5/5 and so on. The quotient is
/// short by under a unit and its square by under 1 2/3; a power is the one
/// before times the square, short by under 1 4/5; a term is that over its odd
/// number, short by under 1 3/5; and the terms left when a power has gone to
/// nothing sum to under two units. Twice all of it is the bound.
pub(crate) fn log_of(over: u64, under: u64, n: usize) -> (Wide, bool, u64) {
    debug_assert!(over < 1 << 62 && under < 1 << 62 && over <= 2 * under && under <= 2 * over);
    let mut s = whole(n, over.abs_diff(under));
    over_small(&mut s, over + under);
    let square = times(&s, &s);
    let mut sum = s.clone();
    let mut power = s;
    let (mut terms, mut odd) = (0u64, 1u64);
    loop {
        terms += 1;
        power = times(&power, &square);
        if nothing(&power) {
            break;
        }
        odd += 2;
        let mut term = power.clone();
        over_small(&mut term, odd);
        add(&mut sum, &term);
    }
    up(&mut sum, 1);
    (sum, over < under, 4 * terms + 8)
}

/// `a` moved up until its leading bit is the second from the top of its whole
/// limb, and how many places that was: for a number that is not nothing and
/// leaves its top bit clear. Two numbers so placed are within a factor of 2
/// of each other, so that one [`over`] the other fits a whole limb and keeps
/// every limb of its fraction.
pub(crate) fn lifted(a: &mut [u64]) -> usize {
    let length = length(a);
    debug_assert!(length > 0 && length < 64 * a.len());
    let places = 64 * a.len() - 1 - length;
    // The limbs above the leading bit are nothing, and come around to the bottom.
    a.rotate_right(places / 64);
    up(a, places % 64);
    places
}

/// e to a number between 0 and 1, to that number's limbs, and the units the
/// answer may be short by where the number is exact.
///
/// The series 1 + t + t^2/2 and so on: a term is the one before times t over
/// its count, short by under 2 1/2 units, and the terms left when one has gone
/// to nothing, that one among them, sum to under 2 1/2 more.
pub(crate) fn e_to(t: &[u64]) -> (Wide, u64) {
    let n = t.len() - 1;
    debug_assert!(t[n] <= 1);
    let mut term = whole(n, 1);
    let mut sum = term.clone();
    let mut count = 0u64;
    loop {
        count += 1;
        term = times(&term, t);
        over_small(&mut term, count);
        if nothing(&term) {
            break;
        }
        add(&mut sum, &term);
    }
    (sum, 4 * count + 8)
}

/// The arctangent of 1 over `q` to `n` limbs, as the sum of its terms that add
/// and the sum of those that take away, and how many terms the two hold.
///
/// The series 1/q - 1/(3q^3) + 1/(5q^5) and so on. A power is the one before
/// over q squared, short of it by under 1 1/24 units; a term is that over its
/// odd number, short by under 1 3/8; and the terms left when a power has gone
/// to nothing sum to under 1 1/8 units. So each sum is short of its own by
/// under 1 3/8 units a term and 1 1/8 more, and the one less the other is
/// within that of the arctangent, either way: under twice the terms and two.
fn arctangent(q: u64, n: usize) -> (Wide, Wide, u64) {
    let mut power = whole(n, 1);
    over_small(&mut power, q);
    let mut adds = power.clone();
    let mut takes = vec![0u64; n + 1];
    let (mut terms, mut odd) = (1u64, 1u64);
    loop {
        over_small(&mut power, q * q);
        if nothing(&power) {
            break;
        }
        odd += 2;
        let mut term = power.clone();
        over_small(&mut term, odd);
        if odd % 4 == 3 {
            add(&mut takes, &term);
        } else {
            add(&mut adds, &term);
        }
        terms += 1;
    }
    (adds, takes, terms)
}

/// A half of pi to `n` limbs, and the units it may be off by, either way.
///
/// Machin's formula: a quarter of pi is four arctangents of a fifth less the
/// arctangent of 1 over 239, so a half of pi is eight of the one less two of
/// the other. Each arctangent comes as two sums, and what adds is summed
/// before anything is taken away, so the error is the arctangents' own: eight
/// times the one's and twice the other's.
pub(crate) fn half_pi(n: usize) -> (Wide, u64) {
    let (mut adds, mut takes, fifths) = arctangent(5, n);
    let carried = times_small(&mut adds, 8) | times_small(&mut takes, 8);
    let (mut others_add, mut others_take, others) = arctangent(239, n);
    let carried = carried | times_small(&mut others_add, 2) | times_small(&mut others_take, 2);
    debug_assert_eq!(carried, 0);
    add(&mut adds, &others_take);
    add(&mut takes, &others_add);
    take(&mut adds, &takes);
    (adds, 8 * (2 * fifths + 2) + 2 * (2 * others + 2))
}

/// 1 - u/(f(f+1)) + u^2/(f(f+1)(f+2)(f+3)) and so on, for a number `u` under
/// 5/8 and a first factor `f` of 1 or 2, to the number's limbs, and the units
/// the answer may be off by, either way, where the number is exact.
///
/// A term is the one before times u over its two factors. The product drops
/// under a unit and the division under another, so the first term is short by
/// under 1 1/2 units, and a later one, whose factors multiply to 12 at the
/// least, by under 1 1/4. The terms left when one has gone to nothing, that
/// one among them, sum to under 2 1/4 units. The terms that add and those that
/// take away are summed apart, each short of its own, so the one less the
/// other is within all of it: under twice the count and three.
fn alternating(u: &[u64], first: u64) -> (Wide, u64) {
    let n = u.len() - 1;
    debug_assert!(u[n] == 0 && (n == 0 || u[n - 1] < 5 << 61));
    let mut term = whole(n, 1);
    let mut adds = term.clone();
    let mut takes = vec![0u64; n + 1];
    let (mut count, mut factor) = (0u64, first);
    loop {
        count += 1;
        term = times(&term, u);
        over_small(&mut term, factor * (factor + 1));
        if nothing(&term) {
            break;
        }
        if count % 2 == 1 {
            add(&mut takes, &term);
        } else {
            add(&mut adds, &term);
        }
        factor += 2;
    }
    take(&mut adds, &takes);
    (adds, 2 * count + 3)
}

/// The sine of an angle over the angle, from the angle's square, which is
/// under 5/8: the series 1 - u/3! + u^2/5! and so on, as [`alternating`]
/// counts it.
pub(crate) fn sine_series(square: &[u64]) -> (Wide, u64) {
    alternating(square, 2)
}

/// The cosine of an angle from the angle's square, which is under 5/8: the
/// series 1 - u/2! + u^2/4! and so on, as [`alternating`] counts it.
pub(crate) fn cosine_series(square: &[u64]) -> (Wide, u64) {
    alternating(square, 1)
}

/// `a ÷ b` in the units of both, rounded down, a bit at a time: the tables'
/// writer's, where a quotient is taken once and its time is no one's, and the
/// patient way's of a logarithm to a base (`exponential.rs`), which is asked
/// where the quick way's bound leaves two doubles and nowhere else.
pub(crate) fn over(a: &[u64], b: &[u64]) -> Wide {
    debug_assert_eq!(a.len(), b.len());
    let n = a.len() - 1;
    let mut rest = vec![0u64; n + 2];
    let mut divisor = b.to_vec();
    divisor.push(0);
    let mut quotient = vec![0u64; n + 1];
    // The dividend is `a` with W zeros under it; its bits are taken from the top.
    for place in (0..64 * (2 * n + 1)).rev() {
        up(&mut rest, 1);
        if place >= 64 * n && bit(a, place - 64 * n) {
            rest[0] |= 1;
        }
        if order(&rest, &divisor) != Ordering::Less {
            take(&mut rest, &divisor);
            debug_assert!(place < 64 * (n + 1), "a quotient past its whole limb");
            quotient[place / 64] |= 1 << (place % 64);
        }
    }
    quotient
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A number of two limbs of fraction from a ratio of small whole numbers.
    fn ratio(over: u64, under: u64) -> Wide {
        let mut w = whole(2, over);
        over_small(&mut w, under);
        w
    }

    #[test]
    fn the_four_operations_are_whole_numbers_own() {
        let mut a = ratio(1, 3);
        add(&mut a, &ratio(1, 6));
        // A third and a sixth are a half, less the unit the two divisions dropped.
        assert_eq!(a, vec![u64::MAX, u64::MAX >> 1, 0]);
        take(&mut a, &ratio(1, 6));
        assert_eq!(a, ratio(1, 3));
        assert_eq!(order(&ratio(1, 3), &ratio(1, 2)), Ordering::Less);
        assert_eq!(times(&whole(2, 3), &whole(2, 5)), whole(2, 15));
        // A half of a half, exactly.
        assert_eq!(times(&ratio(1, 2), &ratio(1, 2)), ratio(1, 4));
        let mut b = whole(2, 7);
        assert_eq!(times_small(&mut b, 6), 0);
        assert_eq!(b, whole(2, 42));
        down(&mut b, 65);
        assert_eq!(b, vec![0, 21, 0]);
        up(&mut b, 1);
        assert_eq!(b, vec![0, 42, 0]);
        assert_eq!(length(&b), 64 + 6);
        assert_eq!(length(&[0, 0]), 0);
        assert_eq!(over(&whole(2, 1), &whole(2, 4)), ratio(1, 4));
        assert_eq!(over(&whole(2, 22), &whole(2, 7)), ratio(22, 7));
    }

    #[test]
    fn a_number_known_exactly_is_rounded_as_ieee_754_rounds() {
        // A whole number a double holds, and one it does not: 2^53 + 1 is a
        // tie and goes to the even neighbor, 2^53 + 3 to the one above.
        assert_eq!(nearest(&[5], 0), 5.0);
        assert_eq!(nearest(&[5], -1), 2.5);
        assert_eq!(nearest(&[(1 << 53) + 1], 0), 9_007_199_254_740_992.0);
        assert_eq!(nearest(&[(1 << 53) + 3], 0), 9_007_199_254_740_996.0);
        assert_eq!(nearest(&[1, 1 << 53], -64), 9_007_199_254_740_992.0);
        // The ends of the doubles: the greatest, the tie past it, the least
        // subnormal, the tie under it and the number just over the tie.
        assert_eq!(nearest(&[(1 << 53) - 1], 971), f64::MAX);
        assert_eq!(nearest(&[(1 << 54) - 1], 970), f64::INFINITY);
        assert_eq!(nearest(&[(1 << 55) - 3], 969), f64::MAX);
        assert_eq!(nearest(&[1], 1024), f64::INFINITY);
        assert_eq!(nearest(&[1], -1074), f64::from_bits(1));
        assert_eq!(nearest(&[1], -1075), 0.0);
        assert_eq!(nearest(&[3], -1076), f64::from_bits(1));
        assert_eq!(nearest(&[3], -1075), f64::from_bits(2));
        assert_eq!(nearest(&[1], -1076), 0.0);
        assert_eq!(nearest(&[1], -5000), 0.0);
        // The least normal and the subnormal under it, a bit apart.
        assert_eq!(nearest(&[1 << 52], -1074), f64::MIN_POSITIVE);
        assert_eq!(
            nearest(&[(1 << 53) - 1], -1075),
            f64::MIN_POSITIVE,
            "a tie between the greatest subnormal and the least normal"
        );
        // Every double is its own nearest, by its digits and their place.
        for bits in [
            1u64,
            0x000f_ffff_ffff_ffff,
            0x0010_0000_0000_0000,
            0x3ff8_0000_0000_0001,
        ] {
            let x = f64::from_bits(bits);
            let exponent = (bits >> 52) as i64;
            let (digits, unit) = if exponent == 0 {
                (bits, -1074)
            } else {
                (bits & ((1 << 52) - 1) | 1 << 52, exponent - 1075)
            };
            assert_eq!(nearest(&[digits], unit), x);
            assert_eq!(nearest(&[0, digits], unit - 64), x);
        }
    }

    #[test]
    fn a_number_within_an_error_is_rounded_only_where_the_error_leaves_one_double() {
        // 2^53 + 1 is a tie between 2^53 and 2^53 + 2: with no error it is not
        // settled, the unit taken each way crossing it; five units over it is
        // settled while the error's reach, and the unit more, stays over it.
        assert_eq!(settled(&[0, (1 << 53) + 1], -64, 0), None);
        assert_eq!(
            settled(&[5, (1 << 53) + 1], -64, 3),
            Some(9_007_199_254_740_994.0)
        );
        assert_eq!(settled(&[5, (1 << 53) + 1], -64, 4), None);
        assert_eq!(settled(&[5, (1 << 53) + 1], -64, 5), None);
        // Six units under it likewise: the tie itself goes to the even side,
        // which is this one's, so a reach that ends on it is still settled.
        assert_eq!(
            settled(&[u64::MAX - 5, 1 << 53], -64, 5),
            Some(9_007_199_254_740_992.0)
        );
        assert_eq!(settled(&[u64::MAX - 5, 1 << 53], -64, 6), None);
        // Far from a tie an error as wide as a quarter of the last place settles.
        assert_eq!(
            settled(&[0, 1 << 53], -64, 1 << 62),
            Some(9_007_199_254_740_992.0)
        );
        // An error as great as the number settles nothing.
        assert_eq!(settled(&[7], 0, 7), None);
        assert_eq!(settled(&[7], 0, u128::MAX), None);
    }

    #[test]
    fn the_series_are_within_their_bounds() {
        // The logarithm of 2 at four limbs, held to the same at eight.
        let (long, _) = log_two(8);
        for n in [2usize, 4] {
            let (short, bound) = log_two(n);
            let mut cut = long[8 - n..].to_vec();
            assert!(order(&short, &cut) != Ordering::Greater);
            take(&mut cut, &short);
            assert!(
                length(&cut) <= 64 && cut[0] <= bound,
                "{n} limbs: {cut:?} over {bound}"
            );
        }
        // ln 2 = 0.6931471805599453094172321214581765680755...: its first limb.
        assert_eq!(log_two(2).0[1], 0xb172_17f7_d1cf_79ab);
        // ln(3/2) + ln(4/3) is ln 2; ln(2/3) is ln(3/2), negative.
        let (a, a_negative, a_bound) = log_of(3, 2, 4);
        let (b, b_negative, b_bound) = log_of(4, 3, 4);
        assert!(!a_negative && !b_negative);
        let mut sum = a.clone();
        add(&mut sum, &b);
        let (mut two, two_bound) = log_two(4);
        // Each is short of its own truth, so the two sides differ by under the bounds' sum.
        let apart = if order(&sum, &two) == Ordering::Greater {
            take(&mut sum, &two);
            sum
        } else {
            take(&mut two, &sum);
            two
        };
        assert!(length(&apart) <= 64 && apart[0] <= a_bound + b_bound + two_bound);
        let (c, c_negative, _) = log_of(2, 3, 4);
        assert!(c_negative);
        assert_eq!(c, a);
        // e to the logarithm of 2 is 2, short by the series' bound and twice the logarithm's.
        let (two, two_bound) = log_two(4);
        let (e, e_bound) = e_to(&two);
        let mut short = whole(4, 2);
        assert!(order(&e, &short) != Ordering::Greater);
        take(&mut short, &e);
        assert!(length(&short) <= 64 && short[0] <= e_bound + 3 * two_bound);
        // e itself: 2.718281828459045235360287471352662497757...
        let (e, _) = e_to(&whole(2, 1));
        assert_eq!((e[2], e[1]), (2, 0xb7e1_5162_8aed_2a6a));
    }
}
