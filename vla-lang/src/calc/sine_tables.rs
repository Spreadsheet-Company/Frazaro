//! The quick sine's tables (KERNEL.77's third slice), written by the crate's
//! own whole-number kernel and by no hand: `VLA_BLESS=1 cargo test -p vla-lang
//! --lib sine_held` writes this file again, and the same test holds every
//! entry to the kernel's computation of it (`sine_held.rs`).
//!
//! An angle past a quarter of pi is so many quarter turns and a fraction of
//! one: its digits times a window of 2/pi's, read here at the angle's own
//! place. The fraction times a half of pi is the reduced angle, and its sine
//! or its cosine a short series in the angle's square.

/// The first 1,344 binary digits of 2/pi after its point, the first of them
/// the top bit of the first limb: as many as the window of the greatest
/// double reads, whose 320 digits end at the 1,289th.
pub(crate) const TWO_OVER_PI: [u64; 21] = [
    0xa2f9836e4e441529, 0xfc2757d1f534ddc0, 0xdb6295993c439041,
    0xfe5163abdebbc561, 0xb7246e3a424dd2e0, 0x06492eea09d1921c,
    0xfe1deb1cb129a73e, 0xe88235f52ebb4484, 0xe99c7026b45f7e41,
    0x3991d639835339f4, 0x9c845f8bbdf9283b, 0x1ff897ffde05980f,
    0xef2f118b5a0a6d1f, 0x6d367ecf27cb09b7, 0x4f463f669e5fea2d,
    0x7527bac7ebe5f17b, 0x3d0739f78a5292ea, 0x6bfb5fb11f8d5d08,
    0x56033046fc7b6bab, 0xf0cfbc209af4361d, 0xa9e391615ee61b08,
];

/// A half of pi, in units of 2^-127 to the nearest.
pub(crate) const HALF_PI: u128 = 0xc90fdaa22168c234c4c6628b80dc1cd1;

/// The series of an angle's sine over the angle, in the angle's square: the
/// term of its k-th power is 1 over the factorial of 2k + 1, taken away
/// where k is odd, in units of 2^-127 to the nearest.
pub(crate) const SINE_SERIES: [u128; 17] = [
    0x80000000000000000000000000000000,
    0x15555555555555555555555555555555,
    0x01111111111111111111111111111111,
    0x00068068068068068068068068068068,
    0x0000171de3a556c7338faac1c88e5001,
    0x00000035cc8acfea89c71fce8fc97070,
    0x000000005849184ea1b425f28e0cc749,
    0x00000000006b9fcf9ccee07c476195ac,
    0x000000000000654b1dc0c2b529ac9814,
    0x000000000000004bd26d1a05055c9328,
    0x00000000000000002e371dedb9eae318,
    0x0000000000000000001761b41316381a,
    0x0000000000000000000009f9e66e8b30,
    0x000000000000000000000003a356385c,
    0x00000000000000000000000001259f99,
    0x000000000000000000000000000050d3,
    0x00000000000000000000000000000014,
];

/// The series of an angle's cosine, in the angle's square: the term of its
/// k-th power is 1 over the factorial of 2k, taken away where k is odd, in
/// units of 2^-127 to the nearest.
pub(crate) const COSINE_SERIES: [u128; 17] = [
    0x80000000000000000000000000000000,
    0x40000000000000000000000000000000,
    0x05555555555555555555555555555555,
    0x002d82d82d82d82d82d82d82d82d82d8,
    0x0000d00d00d00d00d00d00d00d00d00d,
    0x0000024fc9f6ef13eb8e5de02da7d4cd,
    0x000000047bb63bfe3625ed5136a61eb4,
    0x00000000064e5d2a301f27482eb7c517,
    0x000000000006b9fcf9ccee07c476195b,
    0x00000000000005a09e18ee5f65deec01,
    0x0000000000000003ca8574804044a0f5,
    0x00000000000000000219c72db6ff0a53,
    0x00000000000000000000f96780cb97ac,
    0x0000000000000000000000623a17f1a9,
    0x0000000000000000000000002143144c,
    0x0000000000000000000000000009c996,
    0x00000000000000000000000000000287,
];
