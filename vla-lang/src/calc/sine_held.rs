//! What holds the sine and the cosine to their claim (KERNEL.77's third
//! slice), the tests' alone: that each is the double nearest the true value.
//!
//! The claim is the mathematics', so its witness is an instrument that shares
//! no line with the crate: `tools/sine_oracle.py`, Python's whole numbers with
//! a pi of its own, each answer bracketed between two numbers that round to
//! one double. It read every sine and cosine of two tables, the sines' table
//! of `libm_held.rs` and the further angles of [`more_inputs`], and found each
//! the nearest double; the three digests below are those answers', so that a
//! change which moves one of them fails here by name. It wrote the hard cases
//! of `testdata/sine_cases.txt` itself, which are held one by one.
//!
//! The rest holds the ways to each other, since the oracle sees an answer and
//! not the way it came: the quick way's bound against the patient way's
//! digits, the patient way's against its own at twice the width, each way
//! asked alone for the same double, the answers under the two thresholds
//! asked of the ways that do not stop at them, and the tables against the
//! kernel's own writing of them.

use core::cmp::Ordering;
use core::fmt::Write as _;

use super::libm;
use super::libm_held::{digest, held_bits, sine_inputs, sines, Dice};
use super::power::{parts, Parts, Way, WIDEST};
use super::sine::{approached, by_series, cos, sin, ways, widening, Near, Wave, QUARTER};
use super::sine_tables::{COSINE_SERIES, HALF_PI, SINE_SERIES, TWO_OVER_PI};
use super::wide::{self, Wide};

/// The limbs the tables are computed in: 1,536 bits, the table of 2/pi's and
/// three limbs over.
const LIMBS: usize = 24;

/// The limbs of 2/pi the table holds: 1,344 binary digits. The greatest
/// double's place is 971, so its window of 320 digits begins at the 970th and
/// ends at the 1,289th, inside the twenty-first limb.
const DIGITS: usize = 21;

/// A number of [`LIMBS`] limbs known to within `error` of its own units, cut
/// to units of 2^-`bits` after `half` of its own units are added: the nearest
/// whole number of them where the half is a half of one, and the whole number
/// under it where the half is nothing. The error must leave one reading.
fn read(value: &[u64], error: u64, bits: usize, half: bool) -> Wide {
    let shift = 64 * LIMBS - bits;
    let mut added = vec![0u64; LIMBS + 1];
    if half {
        added[(shift - 1) / 64] = 1 << ((shift - 1) % 64);
    }
    let (mut low, mut high) = (value.to_vec(), value.to_vec());
    wide::add(&mut low, &added);
    wide::take(&mut low, &[error + 1]);
    wide::add(&mut high, &added);
    wide::add(&mut high, &[error + 1]);
    wide::down(&mut low, shift);
    wide::down(&mut high, shift);
    assert_eq!(
        low, high,
        "an entry the kernel's error leaves two readings of"
    );
    low
}

/// A read entry as a number of 128 bits.
fn narrow(entry: &[u64]) -> u128 {
    assert!(wide::nothing(&entry[2..]), "an entry past 128 bits");
    u128::from(entry[0]) | (u128::from(entry[1]) << 64)
}

/// A series' seventeen terms in units of 2^-127 to the nearest: 1, and each
/// the one before over two factors that follow on from `first`.
fn terms(first: u64) -> [u128; 17] {
    let mut term = wide::whole(LIMBS, 1);
    let mut out = [0u128; 17];
    let mut factor = first;
    for (k, entry) in out.iter_mut().enumerate() {
        if k > 0 {
            wide::over_small(&mut term, factor * (factor + 1));
            factor += 2;
        }
        // Each division drops under a unit, and what the one before dropped
        // comes through at a sixth at the most: under two units in all.
        *entry = narrow(&read(&term, 2, 127, true));
    }
    out
}

/// The tables' file as the kernel writes it.
fn tables_text() -> String {
    let (half, half_off) = wide::half_pi(LIMBS);
    // 1 over a half of pi: off by under half the half's error, and the unit
    // the division drops.
    let two_over = wide::over(&wide::whole(LIMBS, 1), &half);
    let digits = read(&two_over, half_off + 1, 64 * DIGITS, false);
    assert!(wide::nothing(&digits[DIGITS..]), "2/pi past its limbs");
    let mut text = String::from(
        "//! The quick sine's tables (KERNEL.77's third slice), written by the crate's\n\
         //! own whole-number kernel and by no hand: `VLA_BLESS=1 cargo test -p vla-lang\n\
         //! --lib sine_held` writes this file again, and the same test holds every\n\
         //! entry to the kernel's computation of it (`sine_held.rs`).\n\
         //!\n\
         //! An angle past a quarter of pi is so many quarter turns and a fraction of\n\
         //! one: its digits times a window of 2/pi's, read here at the angle's own\n\
         //! place. The fraction times a half of pi is the reduced angle, and its sine\n\
         //! or its cosine a short series in the angle's square.\n\
         \n\
         /// The first 1,344 binary digits of 2/pi after its point, the first of them\n\
         /// the top bit of the first limb: as many as the window of the greatest\n\
         /// double reads, whose 320 digits end at the 1,289th.\n",
    );
    writeln!(text, "pub(crate) const TWO_OVER_PI: [u64; {DIGITS}] = [").unwrap();
    let limbs: Vec<String> = digits[..DIGITS]
        .iter()
        .rev()
        .map(|limb| format!("0x{limb:016x}"))
        .collect();
    for row in limbs.chunks(3) {
        writeln!(text, "    {},", row.join(", ")).unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// A half of pi, in units of 2^-127 to the nearest.\n",
    );
    writeln!(
        text,
        "pub(crate) const HALF_PI: u128 = 0x{:032x};\n",
        narrow(&read(&half, half_off, 127, true))
    )
    .unwrap();
    text.push_str(
        "/// The series of an angle's sine over the angle, in the angle's square: the\n\
         /// term of its k-th power is 1 over the factorial of 2k + 1, taken away\n\
         /// where k is odd, in units of 2^-127 to the nearest.\n\
         pub(crate) const SINE_SERIES: [u128; 17] = [\n",
    );
    for term in terms(2) {
        writeln!(text, "    0x{term:032x},").unwrap();
    }
    text.push_str(
        "];\n\
         \n\
         /// The series of an angle's cosine, in the angle's square: the term of its\n\
         /// k-th power is 1 over the factorial of 2k, taken away where k is odd, in\n\
         /// units of 2^-127 to the nearest.\n\
         pub(crate) const COSINE_SERIES: [u128; 17] = [\n",
    );
    for term in terms(1) {
        writeln!(text, "    0x{term:032x},").unwrap();
    }
    text.push_str("];\n");
    text
}

/// 2 to a whole power a normal double holds.
fn two_to(k: i32) -> f64 {
    debug_assert!((-1022..=1023).contains(&k));
    f64::from_bits(((1023 + k) as u64) << 52)
}

/// The double `steps` doubles on from a positive one, or back.
fn beside(x: f64, steps: i64) -> f64 {
    f64::from_bits((x.to_bits() as i64 + steps) as u64)
}

/// A positive number's cube root by Newton's rule in a double's four
/// operations: near enough to aim a table at, and the same double on every
/// target.
fn cube_root(c: f64) -> f64 {
    let third = ((c.to_bits() >> 52) as i32 - 1023) / 3;
    let mut y = two_to(third);
    for _ in 0..40 {
        y = (2.0 * y + c / (y * y)) / 3.0;
    }
    y
}

/// The further angles a sine and a cosine are held at, in the table's order.
pub(crate) fn more_inputs() -> Vec<f64> {
    use core::f64::consts::{FRAC_PI_2, PI};
    let mut xs = Vec::new();
    // The double nearest a multiple of a half of pi of them all, some
    // 2^-62 of a quarter turn off one, with the two doubles on each side of
    // it, of each sign.
    let worst = 6_381_956_970_095_103.0 * two_to(797);
    for steps in -2..=2 {
        xs.push(beside(worst, steps));
        xs.push(-beside(worst, steps));
    }
    // Every power of two a double holds, the subnormals' among them, and the
    // doubles on each side of it.
    for k in -1074..=1023i32 {
        let at = if k >= -1022 {
            two_to(k).to_bits()
        } else {
            1u64 << (k + 1074)
        };
        for bits in [at - 1, at, at + 1] {
            xs.push(f64::from_bits(bits));
        }
    }
    let mut dice = Dice(1978);
    // Where a sine stops being its angle and a cosine 1: each power of two
    // from 2^-30 to 2^-20, the doubles beside it and a thousand after it.
    for k in -30..=-20 {
        let at = two_to(k).to_bits();
        for step in 0..64 {
            xs.push(f64::from_bits(at + step));
            xs.push(f64::from_bits(at - 1 - step));
        }
        for _ in 0..1000 {
            let x = f64::from_bits(at + (dice.next() >> 12));
            xs.push(x);
            xs.push(-x);
        }
    }
    // A cosine beside a tie: the square root of an odd count of 2^-53, whose
    // cosine is that count of 2^-54 under 1 and a little.
    for count in (1..4000u32).step_by(2) {
        let root = (f64::from(count) * two_to(-53)).sqrt();
        for steps in -1..=1 {
            xs.push(beside(root, steps));
        }
    }
    // A sine beside a tie: an angle whose cube's sixth is an odd count of
    // half the spacing of the doubles around it.
    for k in -26..=-20 {
        for count in (1..800u32).step_by(2) {
            let x = cube_root(6.0 * f64::from(count) * two_to(k - 53));
            for steps in -1..=1 {
                xs.push(beside(x, steps));
            }
        }
    }
    // A half of pi times a great count: as near a quarter turn as a
    // product's rounding leaves it.
    for _ in 0..40_000 {
        let count = dice.next() >> (11 + dice.next() % 40);
        let x = count as f64 * FRAC_PI_2;
        xs.push(if dice.next() & 1 == 1 { -x } else { x });
    }
    // Any double at all.
    for _ in 0..60_000 {
        xs.push(f64::from_bits(dice.next()));
    }
    // Every place from 2^-40 to 2^40, of each sign.
    for _ in 0..100_000 {
        let exponent = 983 + dice.next() % 81;
        let significand = dice.next() >> 12;
        let x = f64::from_bits(exponent << 52 | significand);
        xs.push(if dice.next() & 1 == 1 { -x } else { x });
    }
    // Within a hundred turns of zero.
    for _ in 0..60_000 {
        xs.push((dice.unit() - 0.5) * 400.0 * PI);
    }
    // A sheet's own: whole degrees as a product and a quotient write them,
    // whole numbers, and a row's number times a hundred thousand.
    for degrees in 0..=3600 {
        xs.push(f64::from(degrees) * PI / 180.0);
    }
    for whole in 0..=10_000 {
        xs.push(f64::from(whole));
    }
    for row in 1..=1000 {
        xs.push(f64::from(row) * 100_000.0);
    }
    // The subnormals.
    for _ in 0..10_000 {
        xs.push(f64::from_bits(dice.next() >> 12));
    }
    // From 2^53 to the greatest double, where a double is a whole number of
    // many quarter turns and the table of 2/pi alone decides.
    for _ in 0..30_000 {
        let exponent = 1076 + dice.next() % 971;
        let significand = dice.next() >> 12;
        xs.push(f64::from_bits(exponent << 52 | significand));
    }
    xs
}

/// The answers of a function over the further angles, as they are held.
fn further(f: impl Fn(f64) -> f64) -> Vec<u64> {
    more_inputs().iter().map(|&x| held_bits(f(x))).collect()
}

/// The parts of an angle the ways are asked: a finite one that is not zero,
/// its size.
fn asked(x: f64) -> Option<Parts> {
    (x.is_finite() && x != 0.0).then(|| parts(x.abs()))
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

/// How much of a way's bound its digits take, in 1024ths of a unit of the
/// digits, by a truer number at its own place and within its own error: how
/// far apart the two are, and the truer one's error more, since the true
/// value may stand that much further.
fn taken((digits, place): (&[u64], i64), truer: &Near<Wide>) -> u128 {
    const ROOM: usize = 12;
    let up = (place - truer.place) as usize;
    let near = moved(digits, up, ROOM);
    let mut far = truer.digits.clone();
    far.resize(ROOM, 0);
    let (mut more, less) = if wide::order(&near, &far) == Ordering::Less {
        (far, near)
    } else {
        (near, far)
    };
    wide::take(&mut more, &less);
    wide::add(&mut more, &[truer.error as u64, (truer.error >> 64) as u64]);
    wide::down(&mut more, up - 10);
    assert!(wide::nothing(&more[2..]), "digits far from the truer ones");
    (u128::from(more[0]) | (u128::from(more[1]) << 64)) + 1
}

#[cfg(test)]
mod tests {
    use super::*;

    /// The sines' table of `libm_held.rs` as the sine answers it, each the
    /// nearest double by the oracle's reading of the witness file.
    const SINES: &str = "edb2337aec4bc2825f711967bf3640cb950f013324f7f9ddffea04bfcf40bdde";

    /// The same table's cosines.
    const COSINES: &str = "281309d6e4959cd98dbd1e7d4be279a1f4f492fab00284087c358a8d020c58af";

    /// And the further angles of [`more_inputs`]: their sines, then their
    /// cosines.
    const MORE: &str = "6f51eb22c4f399439497fedbbcf517944eff0559beba9cea8a644b810c29d5b3";

    #[test]
    fn the_tables_are_the_kernel_s_own_writing() {
        let text = tables_text();
        if std::env::var("VLA_BLESS").as_deref() == Ok("1") {
            let path = concat!(env!("CARGO_MANIFEST_DIR"), "/src/calc/sine_tables.rs");
            std::fs::write(path, &text).unwrap();
            return;
        }
        let held = include_str!("sine_tables.rs");
        assert!(
            !held.contains('\r'),
            "sine_tables.rs is checked out with carriage returns, which .gitattributes forbids a .rs"
        );
        let differs = held.lines().zip(text.lines()).position(|(a, b)| a != b);
        assert!(
            held == text,
            "vla-lang/src/calc/sine_tables.rs is not what the kernel writes, from line {:?} on: \
             an entry of the quick sine's tables moves an answer, so the file is written by \
             `VLA_BLESS=1 cargo test -p vla-lang --lib sine_held` and by no hand",
            differs.map(|line| line + 1)
        );
    }

    #[test]
    fn the_tables_are_what_the_ways_take_them_for() {
        // 2/pi = 0.6366197723675813430755350534900574481378...: its first
        // limb; and a half of pi, 1.5707963267948966192313216916397514421.
        assert_eq!(TWO_OVER_PI[0], 0xa2f9_836e_4e44_1529);
        assert_eq!((HALF_PI >> 64) as u64, 0xc90f_daa2_2168_c234);
        // The double under a quarter of pi is a half of pi's first digits,
        // and the double the standard library names.
        assert_eq!((HALF_PI >> 75) as u64, QUARTER);
        let quarter = parts(core::f64::consts::FRAC_PI_4);
        assert_eq!((quarter.digits, quarter.place), (QUARTER, -53));
        // The series begin at 1 and end over nothing.
        assert_eq!(SINE_SERIES[0], 1 << 127);
        assert_eq!(COSINE_SERIES[0], 1 << 127);
        assert_eq!(SINE_SERIES[1], ((1u128 << 127) + 3) / 6);
        assert_eq!(COSINE_SERIES[1], 1 << 126);
        assert!(SINE_SERIES[16] > 0 && COSINE_SERIES[16] > SINE_SERIES[16]);
    }

    #[test]
    fn the_series_and_a_half_of_pi_are_within_their_bounds() {
        // A half of pi at four limbs and at twenty, held to the same at twice
        // the limbs: off by its bound at the most.
        for n in [2usize, 4, 20] {
            let (long, long_off) = wide::half_pi(2 * n);
            let (short, off) = wide::half_pi(n);
            let cut = long[n..].to_vec();
            let apart = if wide::order(&short, &cut) == Ordering::Less {
                let mut apart = cut;
                wide::take(&mut apart, &short);
                apart
            } else {
                let mut apart = short.clone();
                wide::take(&mut apart, &cut);
                apart
            };
            assert!(long_off < 1 << 32);
            assert!(
                wide::length(&apart) <= 64 && apart[0] <= off + 1,
                "{n} limbs: {apart:?} over {off}"
            );
        }
        // 1.5707963267948966192313216916397514420985846996875529...
        let (half, _) = wide::half_pi(2);
        assert_eq!((half[2], half[1]), (1, 0x921f_b544_42d1_8469));
        // The two series at an angle of a half, whose square is a quarter,
        // held to themselves at twice the limbs; and the sine of a half is
        // its series times a half, 0.479425538604203000273287935215571388...
        let quarter = |n: usize| {
            let mut u = wide::whole(n, 1);
            wide::down(&mut u, 2);
            u
        };
        for series in [wide::sine_series, wide::cosine_series] {
            let (long, _) = series(&quarter(8));
            let (short, off) = series(&quarter(4));
            let cut = long[4..].to_vec();
            let apart = if wide::order(&short, &cut) == Ordering::Less {
                let mut apart = cut;
                wide::take(&mut apart, &short);
                apart
            } else {
                let mut apart = short.clone();
                wide::take(&mut apart, &cut);
                apart
            };
            assert!(wide::length(&apart) <= 64 && apart[0] <= off + 1);
        }
        let (mut sine, _) = wide::sine_series(&quarter(2));
        wide::down(&mut sine, 1);
        assert_eq!(sine[1], 0x7abb_a1d1_2c17_bfa1);
        let (cosine, _) = wide::cosine_series(&quarter(2));
        // 0.877582561890372716116281582603829651991645197109744...
        assert_eq!(cosine[1], 0xe0a9_4032_dbea_7ced);
    }

    #[test]
    fn the_further_angles_are_these() {
        let more = more_inputs();
        assert_eq!(more.len(), 358_714);
        assert_eq!(more[0], 6_381_956_970_095_103.0 * two_to(797) - two_to(798));
        let theirs = more.iter().filter(|&&x| asked(x).is_some()).count();
        assert!(theirs > 358_000, "{theirs} of them the ways' to answer");
    }

    #[test]
    fn every_answer_is_the_nearest_double_as_an_oracle_read_it() {
        assert_eq!(digest(&sines(sin)), SINES);
        assert_eq!(digest(&sines(cos)), COSINES);
        let mut more = further(sin);
        more.extend(further(cos));
        assert_eq!(digest(&more), MORE);
    }

    #[test]
    fn the_hard_cases_are_answered_as_the_oracle_wrote_them() {
        let text = include_str!("../../testdata/sine_cases.txt");
        let mut held = 0;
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
            let answer = match name {
                "sin" => sin(x),
                "cos" => cos(x),
                other => panic!("{other} in the line {line}"),
            };
            assert_eq!(held_bits(answer), bits[1], "{name} {x:?}, the line {line}");
            held += 1;
        }
        assert!(held >= 850, "{held} cases read, where the file holds more");
    }

    #[test]
    fn every_way_asked_alone_answers_the_same_double() {
        let table = sine_inputs();
        let more = more_inputs();
        let sample = table.iter().step_by(19).chain(more.iter().step_by(17));
        let (mut tried, mut wider) = (0, 0);
        for x in sample.filter_map(|&x| asked(x)) {
            for wave in [Wave::Sine, Wave::Cosine] {
                let (answer, way) = ways(Way::Quickly, wave, x);
                assert_eq!(way, Way::Quickly, "{wave:?} of {x:?}");
                let (patient, patient_way) = ways(Way::Patiently(4), wave, x);
                assert_eq!(patient.to_bits(), answer.to_bits(), "{wave:?} of {x:?}");
                assert_eq!(patient_way, Way::Patiently(4), "{wave:?} of {x:?}");
                // The same angle asked for more width answers the same double.
                if tried % 16 == 0 {
                    let (again, _) = ways(Way::Patiently(8), wave, x);
                    assert_eq!(again.to_bits(), answer.to_bits(), "{wave:?} of {x:?}");
                    wider += 1;
                }
                tried += 1;
            }
        }
        assert!(
            tried > 86_000 && wider > 5_400,
            "{tried} tried, {wider} wider"
        );
        // And at every width to the widest, an angle of each kind: within a
        // quarter of pi, a few turns, many, and the greatest double's.
        for x in [0.5, 1e-300, 3.0, 1e22, f64::MAX] {
            for wave in [Wave::Sine, Wave::Cosine] {
                let (answer, _) = ways(Way::Quickly, wave, parts(x));
                for limbs in [16, 32, WIDEST] {
                    let patient = (answer, Way::Patiently(limbs));
                    assert_eq!(
                        ways(patient.1, wave, parts(x)),
                        patient,
                        "{wave:?} of {x:?}"
                    );
                }
            }
        }
        assert_eq!(WIDEST, 64);
    }

    #[test]
    fn a_way_s_bound_holds_its_error() {
        let table = sine_inputs();
        let more = more_inputs();
        let sample = table.iter().step_by(37).chain(more.iter().step_by(31));
        // The most of its bound each kind of the quick way's answers takes,
        // in 1024ths of a unit: an exact angle's sine and cosine, a reduced
        // one's sine and cosine. And the most of the patient way's, in
        // 1024ths of the bound itself.
        let mut most = [0u128; 4];
        let mut patient_most = 0u128;
        let mut tried = 0;
        for x in sample.filter_map(|&x| asked(x)) {
            for wave in [Wave::Sine, Wave::Cosine] {
                let truer = by_series(wave, x, 8);
                let near = approached(wave, x).expect("an angle past the quick way");
                assert_eq!(near.negative, truer.negative, "{wave:?} of {x:?}");
                let digits = [near.digits as u64, (near.digits >> 64) as u64];
                let took = taken((&digits, near.place), &truer);
                assert!(
                    took <= 1024 * near.error,
                    "the quick way's digits of the {wave:?} of {x:?} are past their bound of {}",
                    near.error
                );
                let exact = x.place < -53 || (x.place == -53 && x.digits <= QUARTER);
                let kind = match (exact, near.wave) {
                    (true, Wave::Sine) => 0,
                    (true, Wave::Cosine) => 1,
                    (false, Wave::Sine) => 2,
                    (false, Wave::Cosine) => 3,
                };
                most[kind] = most[kind].max(took);
                let patient = by_series(wave, x, 4);
                assert_eq!(patient.negative, truer.negative, "{wave:?} of {x:?}");
                let took = taken((&patient.digits, patient.place), &truer);
                assert!(
                    took <= 1024 * patient.error,
                    "the patient way's digits of the {wave:?} of {x:?} are past their bound of {}",
                    patient.error
                );
                patient_most = patient_most.max(took / patient.error);
                tried += 1;
            }
        }
        assert!(tried > 46_000, "{tried} tried");
        assert_eq!((most, patient_most), ([1138, 1271, 2128, 1805], 157));
    }

    #[test]
    fn the_quick_way_answers_every_angle_of_the_tables() {
        // Of the two tables' sines and cosines: those that are no way's (a
        // zero, an infinity, a NaN), the quick way's and the patient way's.
        let mut counts = [0usize; 3];
        for x in sine_inputs().into_iter().chain(more_inputs()) {
            for wave in [Wave::Sine, Wave::Cosine] {
                match asked(x).map(|x| ways(Way::Quickly, wave, x).1) {
                    None => counts[0] += 1,
                    Some(Way::Quickly) => counts[1] += 1,
                    Some(_) => counts[2] += 1,
                }
            }
        }
        assert_eq!(counts, [204, 1_567_116, 0]);
    }

    #[test]
    fn the_patient_way_widens_and_its_end_answers_between_its_ends() {
        // No angle known is left by the quick way, and none by the patient
        // way's first width, so the widths' doubling and the end are asked
        // from a width of one limb, which leaves many angles open.
        let table = sine_inputs();
        let more = more_inputs();
        let sample = table.iter().step_by(53).chain(more.iter().step_by(43));
        // The widths that answered, one limb and two; and at an end of one
        // limb the angles it settled, those it left between two doubles that
        // stand side by side, and those between two further apart.
        let mut widths = [0usize; 2];
        let mut ended = [0usize; 3];
        for x in sample.filter_map(|&x| asked(x)) {
            for wave in [Wave::Sine, Wave::Cosine] {
                let (answer, _) = ways(Way::Quickly, wave, x);
                let (widened, way) = widening(wave, x, 1, WIDEST);
                assert_eq!(widened.to_bits(), answer.to_bits(), "{wave:?} of {x:?}");
                match way {
                    Way::Patiently(limbs @ (1 | 2)) => widths[limbs - 1] += 1,
                    other => panic!("{wave:?} of {x:?} answered {other:?}"),
                }
                let (end, way) = widening(wave, x, 1, 1);
                if way == Way::Patiently(1) {
                    assert_eq!(end.to_bits(), answer.to_bits(), "{wave:?} of {x:?}");
                    ended[0] += 1;
                    continue;
                }
                assert_eq!(way, Way::Tied, "{wave:?} of {x:?}");
                let near = by_series(wave, x, 1);
                assert_eq!(end < 0.0, near.negative, "{wave:?} of {x:?}");
                let (low, high) = wide::ends(&near.digits, near.place, near.error)
                    .expect("a bound as great as its number");
                // The end's answer and the true one are both between the
                // bound's two ends, rounding never turning back.
                for z in [end.abs(), answer.abs()] {
                    assert!(low <= z && z <= high, "{wave:?} of {x:?}: {z:?}");
                }
                let beside = high.to_bits() - low.to_bits() == 1;
                ended[if beside { 1 } else { 2 }] += 1;
            }
        }
        assert_eq!((widths, ended), ([30_009, 2_705], [30_009, 1_419, 1_286]));
    }

    #[test]
    fn under_its_threshold_a_sine_is_its_angle_by_every_way() {
        // The sine stops at 2^-26 and the cosine at 2^-27, each proven where
        // it stops; the ways that do not stop there answer the same double.
        let mut angles = vec![
            f64::from_bits(1),
            f64::from_bits(2),
            f64::from_bits(0x000f_ffff_ffff_ffff),
            f64::MIN_POSITIVE,
            two_to(-1000),
            two_to(-600),
            two_to(-200),
            two_to(-54),
            two_to(-28),
            beside(two_to(-27), -1),
            two_to(-27),
            beside(two_to(-26), -1),
        ];
        let mut dice = Dice(26);
        for _ in 0..4000 {
            // A double under 2^-26 of any place, a subnormal now and then.
            let exponent = dice.next() % 997;
            angles.push(f64::from_bits(exponent << 52 | dice.next() >> 12));
        }
        let (mut sines, mut cosines) = (0, 0);
        for x in angles {
            assert!(x > 0.0 && x < two_to(-26));
            assert_eq!(sin(x), x);
            assert_eq!(sin(-x), -x);
            for first in [Way::Quickly, Way::Patiently(4)] {
                assert_eq!(ways(first, Wave::Sine, parts(x)), (x, first), "{x:?}");
            }
            sines += 1;
            if x < two_to(-27) {
                assert_eq!(cos(x), 1.0);
                for first in [Way::Quickly, Way::Patiently(4)] {
                    assert_eq!(ways(first, Wave::Cosine, parts(x)), (1.0, first), "{x:?}");
                }
                cosines += 1;
            }
        }
        assert!(sines > 4000 && cosines > 3900, "{sines} and {cosines}");
        // Past the thresholds: 2^-26 is still its own sine and 2^-27's cosine
        // still 1, the last double under 2^-25 has the double before it for
        // its sine, and the cosine of 2^-26 is the double under 1.
        assert_eq!(sin(two_to(-26)), two_to(-26));
        assert_eq!(sin(beside(two_to(-25), -1)), beside(two_to(-25), -2));
        assert_eq!(cos(two_to(-27)), 1.0);
        assert_eq!(cos(two_to(-26)), beside(1.0, -1));
    }

    #[test]
    fn the_port_s_sine_was_a_double_off_at_most() {
        let inputs = sine_inputs();
        let (ours, theirs) = (sines(sin), sines(libm::sin));
        let (mut moved, mut far) = (0, 0);
        for (i, (&a, &b)) in ours.iter().zip(&theirs).enumerate() {
            if a == b {
                continue;
            }
            moved += 1;
            if a.abs_diff(b) > 1 {
                far += 1;
            }
            let x = inputs[i];
            assert!(
                x.is_finite() && x.abs() >= two_to(-26),
                "{x:?}: {a:016x} where the port has {b:016x}"
            );
        }
        assert_eq!((moved, far), (10_839, 0), "of {}", inputs.len());
    }

    #[test]
    fn an_angle_that_is_no_number_has_no_sine() {
        for x in [f64::NAN, f64::INFINITY, f64::NEG_INFINITY] {
            assert!(sin(x).is_nan() && cos(x).is_nan());
        }
        // A zero keeps its sign through the sine, and its cosine is 1.
        assert_eq!(sin(0.0).to_bits(), 0.0f64.to_bits());
        assert_eq!(sin(-0.0).to_bits(), (-0.0f64).to_bits());
        assert_eq!(cos(0.0), 1.0);
        assert_eq!(cos(-0.0), 1.0);
        // The sine of an angle's negative is the sine's, and the cosine the
        // same, bit for bit.
        for &x in sine_inputs().iter().step_by(7) {
            assert_eq!(held_bits(sin(-x)), held_bits(-sin(x)), "{x:?}");
            assert_eq!(held_bits(cos(-x)), held_bits(cos(x)), "{x:?}");
        }
        // Each the double nearest, its digits as a cell shows them.
        assert_eq!(sin(0.5), 0.479425538604203);
        assert_eq!(sin(1.0), 0.8414709848078965);
        assert_eq!(cos(1.0), 0.5403023058681398);
        assert_eq!(sin(core::f64::consts::PI), 1.2246467991473532e-16);
        assert_eq!(cos(core::f64::consts::PI), -1.0);
        assert_eq!(cos(core::f64::consts::FRAC_PI_2), 6.123233995736766e-17);
        assert_eq!(sin(1e22), -0.8522008497671888);
        assert_eq!(cos(1e22), 0.523214785395139);
    }

    #[test]
    fn the_sines_are_written_out_where_a_witness_asks_for_them() {
        // `VLA_SINE_WITNESS=<file>`: every angle and answer the three digests
        // cover, a line each, for `tools/sine_oracle.py` to read.
        let Ok(path) = std::env::var("VLA_SINE_WITNESS") else {
            return;
        };
        let mut text = String::new();
        let both = [sine_inputs(), more_inputs()];
        for inputs in &both {
            for (name, f) in [("sin", sin as fn(f64) -> f64), ("cos", cos)] {
                for &x in inputs {
                    let z = held_bits(f(x));
                    writeln!(text, "{name} {:016x} {z:016x}", x.to_bits()).unwrap();
                }
            }
        }
        std::fs::write(path, text).unwrap();
    }
}
