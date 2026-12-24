//! What holds the port to its text (KERNEL.77), the tests' alone: the digest
//! of `libm.rs` as it was read, and the digests of its answers over a table of
//! inputs. Its power was the language's until the item's second slice, which
//! rounds a power correctly (`power.rs`), and its sine until the third, which
//! rounds a sine correctly (`sine.rs`); each is the reference the language's
//! own is compared with since (`power_held.rs`, `sine_held.rs`).
//!
//! The table is written here by rule, from whole numbers, a double's bits and
//! the four operations, so that every target writes the same inputs. Its two
//! digests were written by a browser's module and by no native build: a
//! `wasm32-unknown-unknown` build of these tables over the standard library's
//! own sine and power, which there are the compiler's port of musl's, its
//! answers digested by Node's SHA-256 (the item's record in
//! `docs/BETA_REARVIEW.md` says how). A native build's answers are held to
//! them on every target the tests run on, which is the item's claim: a frame
//! computed natively is the frame a browser's module computes.
//!
//! Nothing above the tests names the crate, so that a probe outside it can
//! read this file as a module of its own and write the same tables.

/// A double's bits as an answer is held: every NaN one pattern, since a NaN's
/// sign and payload are a target's to choose and no cell holds one, `#NUM!`
/// standing where an answer is no number.
pub(crate) fn held_bits(x: f64) -> u64 {
    if x.is_nan() {
        0x7ff8_0000_0000_0000
    } else {
        x.to_bits()
    }
}

/// The digest of a table's answers: SHA-256 over each answer's bits, low byte
/// first, in the table's order, as sixty-four hex digits.
pub(crate) fn digest(answers: &[u64]) -> String {
    let bytes: Vec<u8> = answers.iter().flat_map(|bits| bits.to_le_bytes()).collect();
    hex(&sha256(&bytes))
}

/// Dice by rule (SplitMix64), the same throws on every target.
pub(crate) struct Dice(pub(crate) u64);

impl Dice {
    /// The next sixty-four bits.
    pub(crate) fn next(&mut self) -> u64 {
        self.0 = self.0.wrapping_add(0x9e37_79b9_7f4a_7c15);
        let mut z = self.0;
        z = (z ^ (z >> 30)).wrapping_mul(0xbf58_476d_1ce4_e5b9);
        z = (z ^ (z >> 27)).wrapping_mul(0x94d0_49bb_1331_11eb);
        z ^ (z >> 31)
    }

    /// A number from 0 up to 1, fifty-three bits of it, exactly.
    pub(crate) fn unit(&mut self) -> f64 {
        (self.next() >> 11) as f64 * (1.0 / 9_007_199_254_740_992.0)
    }
}

/// The days of the measurement of 2026-10-14: a hundred years of them.
pub(crate) const DAYS: u32 = 36_500;

/// Its four waves' periods, in days.
const PERIODS: [f64; 4] = [1461.0, 3287.0, 6575.0, 18263.0];

/// Its four drifts, each raised to the day.
const DRIFTS: [f64; 4] = [1.0001, 1.0002, 1.0003, 1.0004];

/// The high words at which the sine's method turns: where an answer stops
/// being its argument, the quarter of pi, the multiples of it the reduction
/// tells apart, where the large reduction takes over, and infinity.
const SINE_TURNS: [u32; 10] = [
    0x3e50_0000,
    0x3fe9_21fb,
    0x4002_d97c,
    0x400f_6a7a,
    0x4012_d97c,
    0x4015_fdbc,
    0x4019_21fb,
    0x401c_463b,
    0x4139_21fb,
    0x7ff0_0000,
];

/// Every argument a sine is held at, in the table's order: the first
/// 146,000 the measurement's waves.
pub(crate) fn sine_inputs() -> Vec<f64> {
    use core::f64::consts::{FRAC_PI_2, FRAC_PI_4, TAU};
    let mut xs = Vec::new();
    // The waves: an angle a day, a turn a period.
    for period in PERIODS {
        for day in 0..DAYS {
            xs.push(TAU * f64::from(day) / period);
        }
    }
    // Each turn of the method: the double before it, the first of its high
    // word, the next, the last of the word and the first of the word after,
    // of each sign.
    for word in SINE_TURNS {
        let at = u64::from(word) << 32;
        for bits in [at - 1, at, at + 1, at + 0xffff_ffff, at + 0x1_0000_0000] {
            xs.push(f64::from_bits(bits));
            xs.push(-f64::from_bits(bits));
        }
    }
    // A zero of each sign, the subnormals' ends, the least normal, 2^53 and
    // the double after it, and three arguments far past them.
    for x in [
        0.0,
        f64::from_bits(1),
        f64::from_bits(0x000f_ffff_ffff_ffff),
        f64::MIN_POSITIVE,
        9_007_199_254_740_992.0,
        9_007_199_254_740_994.0,
        1e22,
        1e300,
        f64::MAX,
    ] {
        xs.push(x);
        xs.push(-x);
    }
    // Each multiple of a quarter of pi to sixteen turns, with the two
    // doubles on each side of it.
    for k in 1..=64u32 {
        let at = (f64::from(k) * FRAC_PI_4).to_bits();
        for bits in at - 2..=at + 2 {
            xs.push(f64::from_bits(bits));
            xs.push(-f64::from_bits(bits));
        }
    }
    // Every exponent a double has, at four significands.
    for exponent in 0..2047u64 {
        for significand in [
            0,
            0x0009_21fb_5444_2d18,
            0x0005_5555_5555_5555,
            0x000f_ffff_ffff_ffff,
        ] {
            xs.push(f64::from_bits(exponent << 52 | significand));
        }
    }
    let mut dice = Dice(77);
    // Any double at all.
    for _ in 0..100_000 {
        xs.push(f64::from_bits(dice.next()));
    }
    // Within 128 of zero, where a sheet's angles are.
    for _ in 0..100_000 {
        xs.push((dice.unit() - 0.5) * 256.0);
    }
    // Beside each multiple of half of pi, where a sine or a cosine nearly
    // vanishes and the reduction decides every bit.
    for k in 1..=20_000u32 {
        xs.push(f64::from(k) * FRAC_PI_2);
    }
    // From 2^21 to the greatest double, the large reduction's own.
    for _ in 0..50_000 {
        let exponent = 1044 + dice.next() % 1003;
        let significand = dice.next() >> 12;
        xs.push(f64::from_bits(exponent << 52 | significand));
    }
    xs
}

/// The bases the power's edges are read at.
pub(crate) const EDGE_BASES: [f64; 29] = [
    0.0,
    -0.0,
    1.0,
    -1.0,
    2.0,
    -2.0,
    0.5,
    -0.5,
    10.0,
    -10.0,
    3.0,
    -8.0,
    1.5,
    core::f64::consts::E,
    core::f64::consts::PI,
    1.224_744_871_391_589,
    1.732_050_807_568_877_2,
    1.000_000_000_000_000_2,
    0.999_999_999_999_999_9,
    -1.000_000_000_000_000_2,
    f64::MIN_POSITIVE,
    5e-324,
    -5e-324,
    2.225_073_858_507_201e-308,
    f64::MAX,
    -f64::MAX,
    f64::INFINITY,
    f64::NEG_INFINITY,
    f64::NAN,
];

/// And the exponents.
pub(crate) const EDGE_EXPONENTS: [f64; 34] = [
    0.0,
    -0.0,
    1.0,
    -1.0,
    2.0,
    -2.0,
    0.5,
    -0.5,
    3.0,
    -3.0,
    4.0,
    1.0 / 3.0,
    0.1,
    1e-300,
    5e-324,
    1023.0,
    1024.0,
    -1022.0,
    -1074.0,
    -1075.0,
    2_147_483_648.0,
    2_147_483_649.0,
    4_294_967_296.0,
    9_007_199_254_740_991.0,
    9_007_199_254_740_992.0,
    18_446_744_073_709_551_616.0,
    36_893_488_147_419_103_232.0,
    1e300,
    -1e300,
    f64::MAX,
    -f64::MAX,
    f64::INFINITY,
    f64::NEG_INFINITY,
    f64::NAN,
];

/// The exponents a sheet writes every day: the roots, a half more, a tenth, a
/// twelfth, a year of days and one day of it.
const EVERYDAY: [f64; 10] = [
    0.5,
    1.0 / 3.0,
    0.25,
    1.5,
    2.5,
    0.1,
    -0.5,
    1.0 / 12.0,
    365.0,
    1.0 / 365.0,
];

/// The counts of periods a rate is compounded over.
const COMPOUNDED: [f64; 10] = [1.0, 2.0, 4.0, 10.0, 12.0, 30.0, 52.0, 360.0, 365.0, 0.25];

/// Every base and exponent a power is held at, in the table's order: the
/// first 146,000 the measurement's drifts.
pub(crate) fn power_inputs() -> Vec<(f64, f64)> {
    let mut xs = Vec::new();
    // The drifts: each raised to the day.
    for drift in DRIFTS {
        for day in 0..DAYS {
            xs.push((drift, f64::from(day)));
        }
    }
    // The edges, every base at every exponent.
    for x in EDGE_BASES {
        for y in EDGE_EXPONENTS {
            xs.push((x, y));
        }
    }
    // The powers of two a double holds, and those on each side of them.
    for k in -1080..=1030 {
        xs.push((2.0, f64::from(k)));
    }
    // The powers of ten, likewise.
    for k in -330..=310 {
        xs.push((10.0, f64::from(k)));
    }
    // A whole base to a whole power, of each sign.
    for base in 2..=20 {
        for exponent in 0..=45 {
            xs.push((f64::from(base), f64::from(exponent)));
            xs.push((-f64::from(base), f64::from(exponent)));
        }
    }
    // A whole base to an everyday exponent.
    for base in 1..=200 {
        for exponent in EVERYDAY {
            xs.push((f64::from(base), exponent));
        }
    }
    // A rate in thousandths, compounded.
    for rate in 1..=200 {
        for periods in COMPOUNDED {
            xs.push((1.0 + f64::from(rate) / 1000.0, periods));
        }
    }
    let mut dice = Dice(1977);
    // A sheet's range: a base from 2^-33 to 2^33, an exponent within 30 of 0.
    for _ in 0..100_000 {
        let exponent = 990 + dice.next() % 67;
        let significand = dice.next() >> 12;
        let y = (dice.unit() - 0.5) * 60.0;
        xs.push((f64::from_bits(exponent << 52 | significand), y));
    }
    // Any double that is not negative, to where an answer leaves the doubles
    // at either end.
    for _ in 0..50_000 {
        let x = f64::from_bits(dice.next() >> 1);
        let y = (dice.unit() - 0.5) * 2200.0;
        xs.push((x, y));
    }
    // A base beside 1 to an exponent past 2^31, the method's own branch.
    for _ in 0..20_000 {
        let x = 1.0 + (dice.unit() - 0.5) / 2_097_152.0;
        let scale = f64::from_bits((1055 + dice.next() % 20) << 52);
        let y = (dice.unit() - 0.5) * scale;
        xs.push((x, y));
    }
    // A negative base to a whole power.
    for _ in 0..10_000 {
        let x = -(1.0 + dice.unit() * 3.0);
        let y = (dice.next() % 141) as f64 - 70.0;
        xs.push((x, y));
    }
    // Answers among the subnormals and under them, where the last scale by a
    // power of two rounds.
    for _ in 0..30_000 {
        let x = 1.5 + dice.unit() * 1.5;
        let y = -(640.0 + dice.unit() * 1260.0);
        xs.push((x, y));
    }
    xs
}

/// The answers of a sine over the sines' table, as they are held.
pub(crate) fn sines(sin: impl Fn(f64) -> f64) -> Vec<u64> {
    sine_inputs().iter().map(|&x| held_bits(sin(x))).collect()
}

/// The answers of a power over the powers' table, as they are held.
pub(crate) fn powers(pow: impl Fn(f64, f64) -> f64) -> Vec<u64> {
    power_inputs()
        .iter()
        .map(|&(x, y)| held_bits(pow(x, y)))
        .collect()
}

const K: [u32; 64] = [
    0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
    0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
    0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
    0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
    0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
    0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
    0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
    0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
];

const H0: [u32; 8] = [
    0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19,
];

fn compress(state: &mut [u32; 8], block: &[u8]) {
    let mut w = [0u32; 64];
    for (i, chunk) in block.chunks_exact(4).enumerate().take(16) {
        w[i] = u32::from_be_bytes([chunk[0], chunk[1], chunk[2], chunk[3]]);
    }
    for i in 16..64 {
        let s0 = w[i - 15].rotate_right(7) ^ w[i - 15].rotate_right(18) ^ (w[i - 15] >> 3);
        let s1 = w[i - 2].rotate_right(17) ^ w[i - 2].rotate_right(19) ^ (w[i - 2] >> 10);
        w[i] = w[i - 16]
            .wrapping_add(s0)
            .wrapping_add(w[i - 7])
            .wrapping_add(s1);
    }
    let [mut a, mut b, mut c, mut d, mut e, mut f, mut g, mut h] = *state;
    for i in 0..64 {
        let s1 = e.rotate_right(6) ^ e.rotate_right(11) ^ e.rotate_right(25);
        let ch = (e & f) ^ (!e & g);
        let t1 = h
            .wrapping_add(s1)
            .wrapping_add(ch)
            .wrapping_add(K[i])
            .wrapping_add(w[i]);
        let s0 = a.rotate_right(2) ^ a.rotate_right(13) ^ a.rotate_right(22);
        let maj = (a & b) ^ (a & c) ^ (b & c);
        let t2 = s0.wrapping_add(maj);
        h = g;
        g = f;
        f = e;
        e = d.wrapping_add(t1);
        d = c;
        c = b;
        b = a;
        a = t1.wrapping_add(t2);
    }
    for (s, v) in state.iter_mut().zip([a, b, c, d, e, f, g, h]) {
        *s = s.wrapping_add(v);
    }
}

/// SHA-256 (FIPS 180-4), the core's `sha256.rs` here for the tests, the
/// language depending on nothing.
pub(crate) fn sha256(data: &[u8]) -> [u8; 32] {
    let mut state = H0;
    let mut blocks = data.chunks_exact(64);
    for block in &mut blocks {
        compress(&mut state, block);
    }
    // The padding: 0x80, zeros to 56 mod 64, then the bit length big-endian.
    let rest = blocks.remainder();
    let mut tail = Vec::with_capacity(128);
    tail.extend_from_slice(rest);
    tail.push(0x80);
    while tail.len() % 64 != 56 {
        tail.push(0);
    }
    tail.extend_from_slice(&((data.len() as u64) * 8).to_be_bytes());
    for block in tail.chunks_exact(64) {
        compress(&mut state, block);
    }
    let mut out = [0u8; 32];
    for (i, word) in state.iter().enumerate() {
        out[i * 4..i * 4 + 4].copy_from_slice(&word.to_be_bytes());
    }
    out
}

/// A digest as `sha256sum` prints it.
pub(crate) fn hex(digest: &[u8; 32]) -> String {
    digest.iter().map(|b| format!("{b:02x}")).collect()
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::calc::eval::{finite, power};
    use crate::calc::libm;
    use crate::calc::library::sin_of;
    use crate::calc::value::{ErrorKind, Value};

    /// `sha256sum vla-lang/src/calc/libm.rs`, the file stored and checked out
    /// with line feeds alone.
    const TEXT: &str = "e898d5b60efa3c7b606da5309e72d5b120a3c063f071220bd0296e7690e3ff3b";

    /// The sines' table as a browser's module answered it.
    const SINES: &str = "b46b9ff5df04620488736e86f792f4ba14ae0e407da671089df84e1071eb2b62";

    /// The powers' table as a browser's module answered it.
    const POWERS: &str = "424ad4ddf95805f70c2fff88aeea8542af901fa6e607a69d46cdb5735d3688ef";

    #[test]
    fn the_digest_is_sha_256() {
        assert_eq!(
            hex(&sha256(b"abc")),
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad"
        );
        assert_eq!(
            hex(&sha256(&[b'x'; 65])),
            "9537c5fdf120482f7d58d25e9ed583f52c02b4e304ea814db1633ad565aed7e9"
        );
    }

    #[test]
    fn the_sine_and_the_power_are_the_text_that_was_read() {
        let text = include_bytes!("libm.rs");
        assert!(
            !text.contains(&b'\r'),
            "libm.rs is checked out with carriage returns, which .gitattributes forbids a .rs"
        );
        assert_eq!(
            hex(&sha256(text)),
            TEXT,
            "vla-lang/src/calc/libm.rs is not the file this digest was written over. A change \
             to it changes what the language's own sine and power are compared with: read the \
             source it was ported from again, run the tables in a browser's module, and write \
             the three digests together (docs/BETA_REARVIEW.md, KERNEL.77)"
        );
    }

    #[test]
    fn the_tables_are_the_measurement_s_and_more() {
        let sines = sine_inputs();
        assert_eq!(sines.len(), 424_946);
        assert_eq!(sines[0], 0.0);
        assert_eq!(sines[1], core::f64::consts::TAU / 1461.0);
        let powers = power_inputs();
        assert_eq!(powers.len(), 365_486);
        assert_eq!(powers[146_000 - 1], (1.0004, 36_499.0));
    }

    #[test]
    fn a_sine_is_the_sine_a_browser_s_module_computes() {
        assert_eq!(digest(&sines(libm::sin)), SINES);
    }

    #[test]
    fn a_power_is_the_power_a_browser_s_module_computes() {
        assert_eq!(digest(&powers(libm::pow)), POWERS);
    }

    #[test]
    fn a_sine_at_its_edges() {
        assert_eq!(libm::sin(0.0).to_bits(), 0.0f64.to_bits());
        assert_eq!(libm::sin(-0.0).to_bits(), (-0.0f64).to_bits());
        let least = f64::from_bits(1);
        assert_eq!(libm::sin(least), least);
        assert_eq!(libm::sin(-1e-10), -1e-10);
        assert!(libm::sin(f64::INFINITY).is_nan());
        assert!(libm::sin(f64::NAN).is_nan());
        // Each the double nearest the sine, its digits as a cell shows them.
        assert_eq!(libm::sin(0.5), 0.479425538604203);
        assert_eq!(libm::sin(1.0), 0.8414709848078965);
        assert_eq!(libm::sin(core::f64::consts::PI), 1.2246467991473532e-16);
        // Past 2^53, where only the reduction's 1,584 bits of 2/pi decide.
        assert_eq!(libm::sin(1e22), -0.8522008497671888);
    }

    #[test]
    fn a_whole_power_of_a_whole_number_is_exact() {
        // Every power of two a double holds, the subnormals' among them.
        for k in -1074..=1023i32 {
            let bits = if k >= -1022 {
                ((1023 + k) as u64) << 52
            } else {
                1u64 << (k + 1074)
            };
            assert_eq!(
                libm::pow(2.0, f64::from(k)).to_bits(),
                bits,
                "2^{k}, a mask's bit and a scale"
            );
        }
        assert_eq!(libm::pow(2.0, -1075.0), 0.0);
        assert_eq!(libm::pow(2.0, 1024.0), f64::INFINITY);
        // Every power of ten a double holds exactly.
        for k in 0..=22u32 {
            let ten: f64 = format!("1e{k}").parse().unwrap();
            assert_eq!(libm::pow(10.0, f64::from(k)), ten, "10^{k}");
        }
        // And each whole base's, below 2^53.
        for base in 2..=20u64 {
            for exponent in 0..=45u32 {
                let Some(whole) = base.checked_pow(exponent).filter(|&w| w < 1 << 53) else {
                    continue;
                };
                let (b, e) = (base as f64, f64::from(exponent));
                assert_eq!(libm::pow(b, e), whole as f64, "{base}^{exponent}");
                let signed = if exponent % 2 == 0 {
                    whole as f64
                } else {
                    -(whole as f64)
                };
                assert_eq!(libm::pow(-b, e), signed, "(-{base})^{exponent}");
            }
        }
    }

    #[test]
    fn a_power_keeps_the_operations_it_stands_for() {
        let mut dice = Dice(5);
        for _ in 0..10_000 {
            let x = dice.unit() * 1000.0 + f64::MIN_POSITIVE;
            assert_eq!(libm::pow(x, 0.0), 1.0);
            assert_eq!(libm::pow(x, 1.0), x);
            assert_eq!(libm::pow(x, 2.0), x * x);
            assert_eq!(libm::pow(x, -1.0), 1.0 / x);
            assert_eq!(libm::pow(x, 0.5), x.sqrt());
            assert!(libm::pow(-x, 0.5).is_nan());
        }
    }

    #[test]
    fn a_cell_s_sine_and_power_are_these() {
        for &x in &sine_inputs() {
            assert_eq!(sin_of(x), finite(crate::calc::sine::sin(x)), "SIN({x})");
        }
        for &(x, y) in &power_inputs() {
            let wanted = if x == 0.0 && y == 0.0 {
                Value::Error(ErrorKind::Num)
            } else if x == 0.0 && y < 0.0 {
                Value::Error(ErrorKind::Div0)
            } else if x < 0.0 && y == 1.0 / 3.0 {
                // The one root among these exponents: Excel's, of a negative
                // base, the size's own power made negative.
                finite(-crate::calc::power::pow(-x, y))
            } else {
                finite(crate::calc::power::pow(x, y))
            };
            assert_eq!(power(x, y), wanted, "{x}^{y}");
        }
        // The errors that stay the errors they are, and a number no cell holds.
        assert_eq!(power(0.0, 0.0), Value::Error(ErrorKind::Num));
        assert_eq!(power(0.0, -1.0), Value::Error(ErrorKind::Div0));
        assert_eq!(power(-8.0, 0.5), Value::Error(ErrorKind::Num));
        assert_eq!(power(10.0, 309.0), Value::Error(ErrorKind::Num));
        assert_eq!(sin_of(f64::INFINITY), Value::Error(ErrorKind::Num));
        assert_eq!(sin_of(-0.0), Value::Number(0.0));
        assert_eq!(power(-2.0, 3.0), Value::Number(-8.0));
        assert_eq!(power(2.0, 10.0), Value::Number(1024.0));
    }
}
