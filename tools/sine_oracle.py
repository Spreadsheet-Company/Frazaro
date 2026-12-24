"""
sine_oracle.py - the witness of the language's sine and cosine (KERNEL.77's third slice).

DEV-ONLY ORACLE, as tools/power_oracle.py is for the power: nothing in Frazaro
calls it, no check runs it and the crates do not need Python. It is run by
hand when the sine's method changes, and what it says is pinned in the crate
as three digests and a file of cases (vla-lang/src/calc/sine_held.rs).

WHY. The language's claim is that SIN and the kernel's cosine are the double
nearest the true value. A claim about the mathematics wants a witness that
shares no line with the code it judges. This one is Python's whole numbers:

  - a half of pi is bracketed between two whole numbers of some 6,400 binary
    digits by a formula the crate does not use (Gauss's three arctangents,
    each an alternating series whose two bounds are summed apart), and the
    bracket is held to pi as decimal arithmetic computes it another way (the
    arithmetic-geometric mean);
  - an angle is a fraction, so the count of quarter turns nearest it and what
    is left of it are whole-number arithmetic on that bracket, a lower and an
    upper bound;
  - the sine and the cosine of what is left are series whose terms are
    bounded below and above in whole numbers, every division rounded the way
    that keeps the bound;
  - the two bounds of the answer are rounded to doubles exactly. If they round
    to one double, that is the answer, and if not the digits are doubled and
    it is asked again, to 5,120 binary digits, past which the line is
    reported as undecided and the run fails.

No sine or cosine of a double but 0's is a double or a tie (Lindemann and
Weierstrass), so every line must come to be decided, and a bracket that
straddles a tie is never read as an answer.

USE, from the repository's root, Python 3.9 or later and nothing installed:

  python -I tools/sine_oracle.py <witness file>
      Every line "sin x z" or "cos x z", x and z each a double's sixteen hex
      digits, is read as sin(x) = z or cos(x) = z and held. The crate writes
      such a file of its tables with
        VLA_SINE_WITNESS=<file> cargo test -p vla-lang --lib sine_held

  python -I tools/sine_oracle.py --cases vla-lang/testdata/sine_cases.txt
      Writes the hard cases with the oracle's own answers, which a test of
      the crate holds the sine and the cosine to.

  python -I tools/sine_oracle.py --tables vla-lang/src/calc/sine_tables.rs
      Computes every entry of the quick sine's tables again and holds the
      file to them.

The last line printed is the verdict, PASS or FAIL.
"""

import math
import re
import struct
import sys
from decimal import Context, Decimal, localcontext

SIGN = 1 << 63
INF = 0x7FF0000000000000
NAN = 0x7FF8000000000000
ONE = 0x3FF0000000000000
FRACTION = (1 << 52) - 1

# The binary digits an answer is bracketed at, each rung twice the one before.
LADDER = (160, 320, 640, 1280, 2560, 5120)
# The digits of a half of pi past an answer's: a double's whole part is under
# 2^1024, and the double nearest a multiple of a half of pi is 2^-62 of one off.
REACH = 1200
MASTER = LADDER[-1] + REACH + 64


def double_of(bits):
    return struct.unpack("<d", struct.pack("<Q", bits))[0]


def bits_of(number):
    return struct.unpack("<Q", struct.pack("<d", number))[0]


def parts(bits):
    """A positive finite double as d * 2**p, d a whole number."""
    field, d = bits >> 52, bits & FRACTION
    if field == 0:
        return d, -1074
    return d | (1 << 52), field - 1075


def nearest(number, shift):
    """The bits of the double nearest number * 2**shift, number a positive
    whole number: IEEE 754's rounding, a tie to the even double."""
    top = number.bit_length() - 1 + shift
    if top > 1023:
        return INF
    last = max(top - 52, -1074)
    drop = last - shift
    if drop <= 0:
        kept = number << -drop
    else:
        kept, rest = number >> drop, number & ((1 << drop) - 1)
        half = 1 << (drop - 1)
        if rest > half or (rest == half and kept & 1):
            kept += 1
    if kept >> 53:
        kept, last = kept >> 1, last + 1
    if kept < 1 << 52:
        return kept
    field = last + 1075
    if field >= 2047:
        return INF
    return (field << 52) | (kept - (1 << 52))


def arctangent_between(q, scale):
    """Two whole numbers the arctangent of 1/q, times 2**scale, lies between:
    1/q - 1/(3 q^3) + 1/(5 q^5) and so on, each term between its floor and
    one more, the terms that are taken away bounded the other way round."""
    one = 1 << scale
    low = high = 0
    power, k = q, 0
    while True:
        term = one // ((2 * k + 1) * power)
        if k % 2 == 0:
            low, high = low + term, high + term + 1
        else:
            low, high = low - term - 1, high - term
        if term == 0:
            break
        power *= q * q
        k += 1
    # The terms left alternate and shrink, and the first of them is under a unit.
    return low - 1, high + 1


def half_pi_between(scale):
    """Two whole numbers a half of pi, times 2**scale, lies between, at most
    two apart. Gauss: a quarter of pi is 12 arctan(1/18) + 8 arctan(1/57)
    - 5 arctan(1/239)."""
    guard = 64
    a_low, a_high = arctangent_between(18, scale + guard)
    b_low, b_high = arctangent_between(57, scale + guard)
    c_low, c_high = arctangent_between(239, scale + guard)
    low = 24 * a_low + 16 * b_low - 10 * c_high
    high = 24 * a_high + 16 * b_high - 10 * c_low
    assert 0 < high - low < 1 << (guard - 1)
    return low >> guard, -(-high >> guard)


def pi_by_the_mean(digits):
    """Pi to so many decimal digits by the arithmetic-geometric mean (Gauss
    and Legendre), in decimal arithmetic: another road to the same number."""
    with localcontext(Context(prec=digits + 20)):
        a, b, t, p = Decimal(1), 1 / Decimal(2).sqrt(), Decimal(1) / 4, Decimal(1)
        for _ in range(digits.bit_length() + 2):
            mean = (a + b) / 2
            b = (a * b).sqrt()
            t -= p * (a - mean) ** 2
            a, p = mean, 2 * p
        return (a + b) ** 2 / (4 * t)


def checked_half_pi():
    """The master bracket of a half of pi, held to the mean's pi."""
    low, high = half_pi_between(MASTER)
    assert 0 < high - low <= 2
    digits = MASTER * 30103 // 100000
    with localcontext(Context(prec=digits + 20)):
        ours = Decimal(low) / Decimal(1 << MASTER)
        apart = abs(2 * ours - pi_by_the_mean(digits))
        assert apart < Decimal(10) ** (15 - digits), "the two roads to pi part"
    return low, high


MASTER_LOW, MASTER_HIGH = checked_half_pi()
HALF_PI = {
    digits: (
        MASTER_LOW >> (MASTER - digits - REACH),
        -(-MASTER_HIGH >> (MASTER - digits - REACH)),
    )
    for digits in LADDER
}


def left_over(d, p, digits):
    """The angle d * 2**p as quarter turns and what is left of it: the count
    of turns, the sign of what is left, and whole numbers low and high with
    its size between low * 2**e and high * 2**e. None where the bracket of pi
    cannot tell which side of the turn the angle is on."""
    low, high = HALF_PI[digits]
    scale = digits + REACH
    number, down = (d << p, 0) if p >= 0 else (d, -p)
    angle = number << scale
    low, high = low << down, high << down
    turns = (2 * angle + low) // (2 * low)
    if turns == 0:
        return 0, 1, d, d, p
    e = -(scale + down)
    rest_low, rest_high = angle - turns * high, angle - turns * low
    if rest_low <= 0 <= rest_high:
        return None
    if rest_low > 0:
        return turns, 1, rest_low, rest_high, e
    return turns, -1, -rest_high, -rest_low, e


def series_between(u_low, u_high, scale, first):
    """1 - u/(f(f+1)) + u^2/(f(f+1)(f+2)(f+3)) and so on, f the first factor,
    for a u between u_low and u_high in units of 2**-scale: two whole numbers
    of those units the sum lies between. With f = 2 that is sin(a)/a for
    u = a^2, and with f = 1 it is cos(a)."""
    one = 1 << scale
    term_low = term_high = one
    low = high = one
    factor, k = first, 0
    while term_high > 1:
        k += 1
        under = (factor * (factor + 1)) << scale
        term_low = term_low * u_low // under
        term_high = -(-(term_high * u_high) // under)
        if k % 2:
            low, high = low - term_high, high - term_low
        else:
            low, high = low + term_low, high + term_high
        factor += 2
    # The terms left alternate and shrink, and the last one summed was at most a unit.
    return low - 1, high + 1


def bracket(name, d, p, digits):
    """The sine or the cosine of the positive angle d * 2**p: whether it is
    negative, and whole numbers low and high with its size between
    low * 2**e and high * 2**e. None where this many digits cannot say."""
    left = left_over(d, p, digits)
    if left is None:
        return None
    turns, side, a_low, a_high, e = left
    keep = digits + 64
    extra = a_low.bit_length() - keep
    if extra > 0:
        a_low, a_high, e = a_low >> extra, -(-a_high >> extra), e + extra
    shift = 2 * e + keep
    if shift >= 0:
        u_low, u_high = (a_low * a_low) << shift, (a_high * a_high) << shift
    else:
        u_low, u_high = (a_low * a_low) >> -shift, -(-(a_high * a_high) >> -shift)
    # The cosine and the sine of what is left, as which series and which sign;
    # then a quarter turn at a time: the cosine becomes the sine's negative and
    # the sine the cosine.
    cosine, sine = ("cosine", 1), ("sine", side)
    for _ in range(turns % 4):
        cosine, sine = (sine[0], -sine[1]), cosine
    which, sign = sine if name == "sin" else cosine
    if which == "sine":
        low, high = series_between(u_low, u_high, keep, 2)
        low, high, e = a_low * low, a_high * high, e - keep
    else:
        low, high = series_between(u_low, u_high, keep, 1)
        e = -keep
    if low <= 0:
        return None
    return sign < 0, low, high, e


def off_a_tie(low, high, e, bits):
    """How far a bracket stands off the nearer of the two ties beside its
    double, as a power of two of the double's last place: -60 says 2^-60 of
    it. The lower the nearer."""
    field, m = bits >> 52, bits & FRACTION
    if field == 0:
        q = -1074
    else:
        m, q = m | (1 << 52), field - 1075
    lift = q - 2 - e
    assert lift >= 0
    above = (4 * m + 2) << lift
    # Under a power of two the doubles are half as far apart.
    below = (4 * m - 1) << lift if m == 1 << 52 and field > 1 else (4 * m - 2) << lift
    gap = min(above - high, low - below)
    assert gap >= 0
    return gap.bit_length() + e - q


def oracle(name, x_bits):
    """sin(x) or cos(x): the bits of the nearest double, every NaN one
    pattern; how they were found, "special" or the digits it took; and how
    far off a tie the answer stands (None for a special)."""
    size = x_bits & ~SIGN
    if size >= INF:
        return NAN, "special", None
    if size == 0:
        return (x_bits if name == "sin" else ONE), "special", None
    d, p = parts(size)
    for digits in LADDER:
        found = bracket(name, d, p, digits)
        if found is None:
            continue
        negative, low, high, e = found
        bits = nearest(low, e)
        if bits != nearest(high, e):
            continue
        if name == "sin" and x_bits & SIGN:
            negative = not negative
        return (bits | SIGN if negative else bits), digits, off_a_tie(low, high, e, bits)
    return None, LADDER[-1], None


def held(path):
    """Hold every line of a witness file; the verdict's words and whether it
    passed."""
    counts, wrong, undecided, lines = {}, [], [], 0
    hardest = (0, None)
    with open(path, encoding="ascii") as file:
        for line in file:
            fields = line.split("#")[0].split()
            if not fields:
                continue
            name, x, z = fields[0], int(fields[1], 16), int(fields[2], 16)
            assert name in ("sin", "cos"), line
            if z & ~SIGN > INF:
                z = NAN
            lines += 1
            bits, how, off = oracle(name, x)
            counts[how] = counts.get(how, 0) + 1
            if bits is None:
                undecided.append((name, x, z))
            elif bits != z:
                wrong.append((name, x, z, bits))
            elif off is not None and off < hardest[0]:
                hardest = (off, f"{name} {x:016x}")
            if lines % 100000 == 0:
                print(f"  {lines} read, {len(wrong)} wrong", file=sys.stderr, flush=True)
    for name, x, z, bits in wrong[:40]:
        print(
            f"WRONG {name} {x:016x}: the file has {z:016x}, the nearest double is {bits:016x}"
            f"  ({name}({double_of(x)!r}))"
        )
    for name, x, z in undecided[:40]:
        print(f"UNDECIDED at {LADDER[-1]} digits: {name} {x:016x} {z:016x}")
    ways = ", ".join(
        f"{count} {'at ' + str(how) + ' binary digits' if isinstance(how, int) else how}"
        for how, count in sorted(counts.items(), key=lambda item: str(item[0]))
    )
    passed = lines > 0 and not wrong and not undecided
    if passed:
        return (
            f"PASS: {lines} sines and cosines, each the nearest double ({ways}; the nearest "
            f"to a tie, {hardest[1]}, within 2^{hardest[0]} of its last place of one)",
            True,
        )
    return f"FAIL: {len(wrong)} wrong and {len(undecided)} undecided of {lines} ({ways})", False


def beside(bits, steps):
    return bits + steps


def nearest_a_tie(name, candidates):
    """Of some angles' bits, the one whose sine or cosine stands nearest a
    tie, and how near."""
    best = None
    for x in candidates:
        _, how, off = oracle(name, x)
        if off is not None and (best is None or off < best[0]):
            best = (off, x)
    return best


def near_quarter_turns(p):
    """A double of the place p, d * 2**p with d of fifty-three bits, as near
    a multiple of a half of pi as the continued fraction of 2**p over a half
    of pi puts one: a denominator of a convergent in the doubles' range, a
    multiple of one under it, or the last of the fractions between two
    convergents that is in the range."""
    low, _ = HALF_PI[LADDER[-1]]
    scale = LADDER[-1] + REACH
    over, under = (1 << (scale + p), low) if p >= 0 else (1 << scale, low << -p)
    before, last = 0, 1
    over, under = under, over % under
    candidates = []
    while under:
        quotient = over // under
        following = quotient * last + before
        if following >= 1 << 53:
            # The fractions between the last convergent and this one.
            steps = ((1 << 53) - 1 - before) // last
            if steps >= 1:
                candidates.append(before + steps * last)
            break
        before, last = last, following
        over, under = under, over % under
    if last >= 1 << 52:
        candidates.append(last)
    else:
        candidates.append(last * -(-(1 << 52) // last))
    best = None
    for d in candidates:
        if not 1 << 52 <= d < 1 << 53:
            continue
        left = left_over(d, p, LADDER[-1])
        if left is None or left[0] == 0:
            continue
        nearness = math.log2(left[3]) + left[4]
        if best is None or nearness < best[0]:
            best = (nearness, d)
    return best


def the_cases():
    """The hard cases, a heading and its lines' names and angles at a time."""

    def both(x):
        return [("sin", x), ("cos", x)]

    known = []
    for x in (0.5, 1.0, 2.0, 3.0, math.pi, math.pi / 2, math.pi / 4, 2 * math.pi, 1e22, 1e300):
        known += both(bits_of(x)) + both(bits_of(-x))
    # Whole numbers beside a multiple of pi: the tops of pi's convergents.
    for whole in (22, 355, 103993, 104348, 208341, 312689, 833719, 1146408, 4272943, 5419351):
        known += both(bits_of(float(whole)))
    for whole in (80143857, 165707065, 245850922, 411557987, 1068966896, 2549491779):
        known += both(bits_of(float(whole)))
    yield "A sheet's own, and whole numbers beside a multiple of pi", known

    ends = []
    for bits in (1, 2, FRACTION, FRACTION + 1, 0x7FEFFFFFFFFFFFFF, 0x7FE0000000000000):
        ends += both(bits) + both(bits | SIGN)
    for k in (-27, -26, -25):
        at = bits_of(2.0**k)
        for steps in (-2, -1, 0, 1, 2):
            ends += both(beside(at, steps))
    quarter = bits_of(math.pi / 4)
    for steps in (-2, -1, 0, 1, 2):
        ends += both(beside(quarter, steps))
    yield (
        "The doubles' ends, where a sine stops being its angle and a cosine 1, "
        "and a quarter of pi, where an angle stops being its own reduced angle"
    ), ends

    worst = bits_of(6381956970095103.0 * 2.0**797)
    turns = []
    for steps in (-1, 0, 1):
        turns += both(beside(worst, steps)) + both(beside(worst, steps) | SIGN)
    found = 0
    for p in range(-52, 972):
        if p % 4 and p != 797:
            continue
        best = near_quarter_turns(p)
        if best is None:
            continue
        turns += both(bits_of(math.ldexp(float(best[1]), p)))
        found += 1
    assert found >= 250 and worst in [x for _, x in turns[12:]], "the worst reduction was not found"
    yield (
        "Beside a multiple of a half of pi: the nearest of all the doubles, "
        "6381956970095103 * 2^797, and at every fourth place a double has the "
        "nearest the continued fraction of 2/pi finds"
    ), turns

    cosines = []
    for count in range(1, 300, 2):
        # 1 - cos x is count * 2^-54 where x^2 is twice that and a little.
        c = count * 2.0**-54
        aim = bits_of(math.sqrt(2 * c) * (1 + c / 12))
        off, x = nearest_a_tie("cos", [beside(aim, steps) for steps in range(-3, 4)])
        cosines.append(("cos", x))
    yield (
        "A cosine beside a tie: 1 less an odd count of 2^-54, as near as a "
        "double's square comes to it"
    ), cosines

    sines = []
    for k in range(-26, -21):
        for count in range(1, 60, 2):
            # x - sin x is count halves of the spacing of the doubles at x.
            aim = (6 * count * 2.0 ** (k - 53)) ** (1 / 3)
            if not 2.0**k <= aim < 2.0 ** (k + 1):
                continue
            at = bits_of(aim)
            off, x = nearest_a_tie("sin", [beside(at, steps) for steps in range(-3, 4)])
            sines.append(("sin", x))
    yield (
        "A sine beside a tie: its angle less an odd count of half the spacing "
        "of the doubles there, as near as a double's cube comes to it"
    ), sines


def write_cases(path):
    lines = [
        "# The sine's and the cosine's hard cases (KERNEL.77's third slice), written",
        "# by tools/sine_oracle.py --cases and by no hand: which of the two, an angle",
        "# and the double nearest its sine or its cosine, each double as sixteen hex",
        "# digits, with the call as a sheet would write it and how near a tie the true",
        "# value stands, as the power of two of the answer's last place it is within.",
        "# The answers are the oracle's own, Python's whole numbers; the test",
        "# the_hard_cases_are_answered_as_the_oracle_wrote_them holds the two to them.",
    ]
    count, undecided = 0, 0
    for heading, cases in the_cases():
        lines += ["", "# " + heading + "."]
        for name, x in cases:
            bits, how, off = oracle(name, x)
            if bits is None:
                undecided += 1
                continue
            near = "" if off is None else f", within 2^{off} of a last place of a tie"
            lines.append(f"{name} {x:016x} {bits:016x}  # {name}({double_of(x)!r}){near}")
            count += 1
    with open(path, "w", encoding="ascii", newline="\r\n") as file:
        file.write("\n".join(lines) + "\n")
    if undecided:
        return f"FAIL: {undecided} cases undecided, {count} written to {path}", False
    return f"PASS: {count} cases written to {path}", True


def the_tables():
    """The quick sine's tables, each entry from the master bracket of a half
    of pi or from a factorial: the names and their whole numbers."""
    digits = 21 * 64
    over = 1 << (MASTER + digits)
    two_over_pi = over // MASTER_HIGH
    assert two_over_pi == over // MASTER_LOW, "2/pi's digits are not settled"
    half = 1 << (MASTER - 128)
    half_pi = (MASTER_LOW + half) >> (MASTER - 127)
    assert half_pi == (MASTER_HIGH + half) >> (MASTER - 127), "a half of pi is not settled"
    limbs = [(two_over_pi >> (64 * (20 - i))) & ((1 << 64) - 1) for i in range(21)]

    def nearest_ratio(under):
        return ((1 << 128) + under) // (2 * under)

    return {
        "TWO_OVER_PI": limbs,
        "HALF_PI": [half_pi],
        "SINE_SERIES": [nearest_ratio(math.factorial(2 * k + 1)) for k in range(17)],
        "COSINE_SERIES": [nearest_ratio(math.factorial(2 * k)) for k in range(17)],
    }


def hold_tables(path):
    with open(path, encoding="utf-8") as file:
        text = file.read()
    wrong, entries = [], 0
    for name, wanted in the_tables().items():
        found = re.search(r"const " + name + r": [^=]*= ([^;]*);", text)
        if not found:
            wrong.append(f"no {name} in {path}")
            continue
        numbers = [int(number, 16) for number in re.findall(r"0x([0-9a-f]+)", found.group(1))]
        if len(numbers) != len(wanted):
            wrong.append(f"{name} has {len(numbers)} entries, not {len(wanted)}")
            continue
        for index, (have, want) in enumerate(zip(numbers, wanted)):
            entries += 1
            if have != want:
                wrong.append(f"{name}[{index}] is {have:#x}, where whole numbers have {want:#x}")
    for line in wrong[:40]:
        print("WRONG", line)
    if wrong:
        return f"FAIL: {len(wrong)} of {entries} entries of {path}", False
    return f"PASS: {entries} entries of {path}, each as whole numbers compute it", True


def main(arguments):
    if len(arguments) == 2 and arguments[0] == "--cases":
        verdict, passed = write_cases(arguments[1])
    elif len(arguments) == 2 and arguments[0] == "--tables":
        verdict, passed = hold_tables(arguments[1])
    elif len(arguments) == 1 and not arguments[0].startswith("-"):
        verdict, passed = held(arguments[0])
    else:
        print(__doc__)
        return 2
    print(verdict)
    return 0 if passed else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
