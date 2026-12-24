"""
power_oracle.py - the witness of the language's power (KERNEL.77's second slice).

DEV-ONLY ORACLE, as tools/proofs_lp.ps1 is for the proofs: nothing in Frazaro
calls it, no check runs it and the crates do not need Python. It is run by
hand when the power's method changes, and what it says is pinned in the crate
as two digests and a file of cases (vla-lang/src/calc/power_held.rs).

WHY. The language's claim is that x^y is the double nearest the true power, a
tie going to the even double. A claim about the mathematics wants a witness
that shares no line with the code it judges. This one is Python's whole
numbers and its decimal arithmetic, which rounds a logarithm and an
exponential correctly at any number of digits:

  - where the power is a fraction over a power of two (a whole power, a root
    that comes out whole, a power of two to a fraction that lands on a whole
    exponent) it is computed exactly in whole numbers and rounded exactly;
  - everywhere else e^(y ln x) is computed at fifty digits and bracketed by a
    guard a hundred thousand times its error bound; if both ends of the
    bracket round to one double, that is the answer, and if not the digits
    are doubled and it is asked again, to 6,400 digits, past which the line
    is reported as undecided and the run fails.

So a tie the first rule misses cannot pass unnoticed: it never leaves the
second.

USE, from the repository's root, Python 3.9 or later and nothing installed:

  python -I tools/power_oracle.py <witness file>
      Every line "x y z", each a double's sixteen hex digits, is read as
      x^y = z and held. The crate writes such a file of its two tables with
        VLA_POWER_WITNESS=<file> cargo test -p vla-lang --lib power_held

  python -I tools/power_oracle.py --cases vla-lang/testdata/power_cases.txt
      Writes the hard cases with the oracle's own answers, which a test of
      the crate holds the power to.

  python -I tools/power_oracle.py --tables vla-lang/src/calc/power_tables.rs
      Computes every entry of the quick power's tables again and holds the
      file to them.

The last line printed is the verdict, PASS or FAIL.
"""

import math
import re
import struct
import sys
from decimal import MAX_EMAX, MIN_EMIN, ROUND_HALF_EVEN, Context, Decimal, localcontext

SIGN = 1 << 63
INF = 0x7FF0000000000000
NAN = 0x7FF8000000000000
ONE = 0x3FF0000000000000
FRACTION = (1 << 52) - 1


def double_of(bits):
    return struct.unpack("<d", struct.pack("<Q", bits))[0]


def bits_of(number):
    return struct.unpack("<Q", struct.pack("<d", number))[0]


def assembled(kept, last):
    """The bits of kept * 2**last, kept at most 2**53 and last the place of
    the last digit a double keeps there."""
    if kept == 0:
        return 0
    if kept == 1 << 53:
        kept, last = 1 << 52, last + 1
    if kept < 1 << 52:
        assert last == -1074
        return kept
    field = last + 1075
    if field >= 2047:
        return INF
    return (field << 52) | (kept - (1 << 52))


def nearest_whole(number, shift):
    """The bits of the double nearest number * 2**shift, number a positive
    whole number: IEEE 754's rounding, a tie to the even double."""
    top = shift + number.bit_length() - 1
    if top > 1023:
        return INF
    if top < -1076:
        return 0
    last = max(top - 52, -1074)
    drop = last - shift
    if drop <= 0:
        return assembled(number << -drop, last)
    kept, rest = number >> drop, number & ((1 << drop) - 1)
    half = 1 << (drop - 1)
    if rest > half or (rest == half and kept & 1):
        kept += 1
    return assembled(kept, last)


def nearest_ratio(over, under):
    """The bits of the double nearest over / under, both positive whole
    numbers, by whole-number division alone."""
    top = over.bit_length() - under.bit_length()
    if top >= 0:
        reaches = over >= (under << top)
    else:
        reaches = (over << -top) >= under
    if not reaches:
        top -= 1
    if top > 1023:
        return INF
    if top < -1076:
        return 0
    last = max(top - 52, -1074)
    if last >= 0:
        under <<= last
    else:
        over <<= -last
    kept, rest = divmod(over, under)
    if 2 * rest > under or (2 * rest == under and kept & 1):
        kept += 1
    return assembled(kept, last)


def odd_parts(bits):
    """A positive double as m * 2**e, m odd."""
    field, m = bits >> 52, bits & FRACTION
    if field == 0:
        e = -1074
    else:
        m, e = m | (1 << 52), field - 1075
    zeros = (m & -m).bit_length() - 1
    return m >> zeros, e + zeros


def exactly(m, e, n, f, negative):
    """x = m * 2**e to the power of plus or minus n * 2**f, m and n odd, where
    that is a whole number over a power of two that can be written out; None
    where it is not one, or is too long to write."""
    if m == 1 and e == 0:
        return ONE
    if f >= 0:
        if m == 1:
            if f > 20 or (n << f) * abs(e) > 5000:
                return INF if (e > 0) != negative else 0
            whole = e * (n << f)
            return nearest_whole(1, -whole if negative else whole)
        if negative or f > 15:
            return None
        count = n << f
        if count * m.bit_length() > 20000:
            return None
        return nearest_whole(m**count, e * count)
    q = -f
    if m == 1:
        if q > 11 or e % (1 << q):
            return None
        whole = (e >> q) * n
        if abs(whole) > 5000:
            return INF if (whole > 0) != negative else 0
        return nearest_whole(1, -whole if negative else whole)
    if negative or q > 6 or e % (1 << q):
        return None
    root = m
    for _ in range(q):
        smaller = math.isqrt(root)
        if smaller * smaller != root:
            return None
        root = smaller
    if n * root.bit_length() > 20000:
        return None
    return nearest_whole(root**n, (e >> q) * n)


LADDER = (50, 100, 200, 400, 800, 1600, 3200, 6400)


def rungs():
    """For each number of digits: the context an answer is computed in, a
    wider one its guard is laid in, and 1 less and 1 more the guard, which is
    10^(5 - digits) and exact in the wider context."""
    for digits in LADDER:
        context = Context(prec=digits, rounding=ROUND_HALF_EVEN, Emax=MAX_EMAX, Emin=MIN_EMIN)
        wider = Context(prec=digits + 10, rounding=ROUND_HALF_EVEN, Emax=MAX_EMAX, Emin=MIN_EMIN)
        guard = Decimal(1).scaleb(5 - digits)
        less, more = wider.subtract(1, guard), wider.add(1, guard)
        assert less < 1 < more and more - less == 2 * guard
        yield digits, context, wider, less, more


RUNGS = tuple(rungs())


def by_digits(x_bits, y_bits):
    """e^(y ln x) for a positive x, at as many digits as it takes for the
    guard's two ends to round to one double; the bits and the digits, or None
    and the digits where 6,400 do not decide."""
    x, y = Decimal(double_of(x_bits)), Decimal(double_of(y_bits))
    for digits, context, wider, less, more in RUNGS:
        # A logarithm and a product, each within half a digit's last place:
        # the exponent is off by under 760 * 10^(1 - digits), the exponential
        # by under 10^(4 - digits) of itself, and the guard is ten times that.
        exponent = context.multiply(y, context.ln(x))
        if exponent > 720:
            return INF, digits
        if exponent < -760:
            return 0, digits
        power = context.exp(exponent)
        low = wider.multiply(power, less)
        high = wider.multiply(power, more)
        assert low < power < high
        low_bits = nearest_ratio(*low.as_integer_ratio())
        if low_bits == nearest_ratio(*high.as_integer_ratio()):
            return low_bits, digits
    return None, LADDER[-1]


def positive(x_bits, y_bits):
    """A positive finite base to a finite exponent that is not 0: the bits,
    and how they were found."""
    m, e = odd_parts(x_bits)
    n, f = odd_parts(y_bits & ~SIGN)
    exact = exactly(m, e, n, f, y_bits & SIGN != 0)
    if exact is not None:
        return exact, "exact"
    return by_digits(x_bits, y_bits)


def oracle(x_bits, y_bits):
    """x^y as IEEE 754 and C say it: the bits, every NaN one pattern, and how
    they were found: "special", "exact", or the digits it took."""
    x, y = double_of(x_bits), double_of(y_bits)
    if y == 0 or x == 1:
        return ONE, "special"
    if x != x or y != y:
        return NAN, "special"
    if math.isinf(y):
        size = abs(x)
        if size == 1:
            return ONE, "special"
        return (INF if (size > 1) == (y > 0) else 0), "special"
    whole = abs(y) >= 2.0**53 or y == math.floor(y)
    odd = abs(y) < 2.0**53 and whole and int(abs(y)) % 2 == 1
    negative = x_bits & SIGN != 0
    if x == 0 or math.isinf(x):
        great = (x == 0) == (y < 0)
        return (INF if great else 0) | (SIGN if negative and odd else 0), "special"
    if negative and not whole:
        return NAN, "special"
    bits, how = positive(x_bits & ~SIGN, y_bits)
    if bits is not None and negative and odd:
        bits |= SIGN
    return bits, how


def held(path):
    """Hold every line of a witness file; the verdict's words and whether it
    passed."""
    counts, wrong, undecided, lines = {}, [], [], 0
    with open(path, encoding="ascii") as file:
        for line in file:
            fields = line.split("#")[0].split()
            if not fields:
                continue
            x, y, z = (int(field, 16) for field in fields)
            if z & ~SIGN > INF:
                z = NAN
            lines += 1
            bits, how = oracle(x, y)
            counts[how] = counts.get(how, 0) + 1
            if bits is None:
                undecided.append((x, y, z))
            elif bits != z:
                wrong.append((x, y, z, bits))
            if lines % 100000 == 0:
                print(f"  {lines} read, {len(wrong)} wrong", file=sys.stderr, flush=True)
    for x, y, z, bits in wrong[:40]:
        print(
            f"WRONG {x:016x} {y:016x}: the file has {z:016x}, the nearest double is {bits:016x}"
            f"  ({double_of(x)!r} ^ {double_of(y)!r})"
        )
    for x, y, z in undecided[:40]:
        print(f"UNDECIDED at {LADDER[-1]} digits: {x:016x} {y:016x} {z:016x}")
    ways = ", ".join(
        f"{count} {'at ' + str(how) + ' digits' if isinstance(how, int) else how}"
        for how, count in sorted(counts.items(), key=lambda item: str(item[0]))
    )
    passed = lines > 0 and not wrong and not undecided
    if passed:
        return f"PASS: {lines} powers, each the nearest double ({ways})", True
    return f"FAIL: {len(wrong)} wrong and {len(undecided)} undecided of {lines} ({ways})", False


def the_cases():
    """The hard cases, a heading and its pairs of bits at a time."""
    ulp = 2.0**-52

    def pair(x, y):
        return bits_of(x), bits_of(y)

    def beside(number, steps):
        return double_of(bits_of(number) + steps)

    ties = []
    for base, count in ((3, 34), (5, 23), (7, 19), (9, 17), (10, 23), (12, 34), (18, 17), (20, 23)):
        ties.append(pair(float(base), float(count)))
        ties.append(pair(-float(base), float(count)))
        ties.append(pair(base / 4.0, float(count)))
    ties += [pair(81.0, 8.5), pair(6561.0, 4.25), pair(25.0, 11.5), pair(49.0, 9.5)]
    ties += [pair(3.0 * 2.0**-215, 5.0), pair(2.0**-215, 5.0), pair(3.0 * 2.0**-43, 25.0)]
    ties += [pair(2.0**-43, 25.0), pair(4.0, -537.5), pair(2.0, -1075.0), pair(0.25, 537.5)]
    yield "Ties, each a whole number of fifty-four bits or a half of the least double", ties

    near = []
    for k in range(1, 17):
        for halves in (3, 5, 7, 9, 11, 13, 15, 17):
            near.append(pair(1.0 + k * ulp, halves / 2.0))
            near.append(pair(1.0 - k * ulp / 2.0, halves / 2.0))
    yield (
        "Beside a tie: a base a few doubles off 1 to a whole number and a half, "
        "about 2^-106 of the answer from the tie"
    ), near

    tens = [pair(10.0, float(k)) for k in (-324, -323, -308, -100, -23, -22, -10, -5, -1)]
    tens += [pair(10.0, float(k)) for k in (15, 16, 22, 23, 24, 100, 308, 309)]
    tens += [pair(0.1, float(k)) for k in (1, 2, 3, 5, 10, 22, 23, 100, 308, 323, 324)]
    yield "Powers of ten, and of a tenth", tens

    far = [pair(0.9999998293487014, -4142879069.0211945)]
    for k in (1, 3, 1000, 2**20 + 1, 2**29 + 7):
        for target in (1020.0, -1020.0, 500.5, -1070.25):
            x = 1.0 + k * ulp
            far.append(pair(x, target / ((x - 1.0) * 1.4426950408889634)))
            x = 1.0 - k * ulp / 2.0
            far.append(pair(x, target / ((x - 1.0) * 1.4426950408889634)))
    yield "The port's far corner: a base beside 1 to an exponent past 2^31", far

    ends = []
    log_two = Decimal(2).ln(Context(prec=40))
    for base in (3.0, 10.0, 1.5, 0.1, 1.0 + 2.0**-30, 7.25e-200, 1.7e308):
        log_base = Decimal(base).ln(Context(prec=40))
        for end in (1024, -1022, -1074, -1075):
            aimed = float(Decimal(end) * log_two / log_base)
            for steps in (-2, -1, 0, 1, 2):
                ends.append(pair(base, beside(aimed, steps)))
    ends += [pair(2.0, beside(1024.0, -1)), pair(2.0, beside(-1074.0, 1)), pair(2.0, -1074.5)]
    ends += [pair(2.0, beside(-1075.0, -1)), pair(2.0, beside(-1075.0, 1)), pair(0.5, 1074.5)]
    yield "The doubles' ends: the greatest, the least normal, the least and the tie under it", ends

    days = [pair(1.1, 10.0), pair(1.05, 30.0), pair(1.0004, 36499.0), pair(2.0, 1.0 / 3.0)]
    days += [pair(8.0, 1.0 / 3.0), pair(27.0, 1.0 / 3.0), pair(1000.0, 1.0 / 3.0), pair(0.5, 0.5)]
    days += [pair(3.0, -2.0), pair(7.0, -3.0), pair(math.e, math.pi), pair(math.pi, math.e)]
    days += [pair(1.5, 1.0 / 3.0), pair(1.5, 2.0 / 3.0), pair(1.5, 4.0 / 3.0), pair(2.0, 0.1)]
    days += [pair(1.0 + rate / 1200.0, 360.0) for rate in (3.0, 4.5, 6.0, 7.25)]
    days += [pair(float(base), 1.0 / 12.0) for base in (2, 3, 5, 10, 100)]
    days += [pair(float(base), 0.25) for base in (2, 16, 81, 100, 625)]
    days += [pair(float(base), 1.5) for base in (2, 3, 4, 9, 10, 2.25)]
    days += [pair(float(base), 50.0) for base in (3, 7, 1.5, 0.3)]
    yield "A sheet's own", days

    reach = []
    for base in (2.0, 3.0, 1.0 + ulp, 1.0 - ulp / 2.0, 0.5, 1e300, 5e-324):
        for exponent in (2.0**-66, 2.0**-65, 2.0**-64, 2.0**-54, 2.0**63, 2.0**64, 2.0**65):
            reach.append(pair(base, exponent))
            reach.append(pair(base, -exponent))
    yield "An exponent so small that the answer is 1, and so great that it leaves the doubles", reach


def write_cases(path):
    lines = [
        "# The power's hard cases (KERNEL.77's second slice), written by",
        "# tools/power_oracle.py --cases and by no hand: a base, an exponent and the",
        "# double nearest the base to the exponent, each a double's sixteen hex",
        "# digits, with the pair as a sheet would write it. The answers are the",
        "# oracle's own, Python's whole numbers and decimal arithmetic; the test",
        "# the_hard_cases_are_answered_as_the_oracle_wrote_them holds the power to them.",
    ]
    count, undecided = 0, 0
    for heading, pairs in the_cases():
        lines += ["", "# " + heading + "."]
        for x, y in pairs:
            bits, _ = oracle(x, y)
            if bits is None:
                undecided += 1
                continue
            lines.append(f"{x:016x} {y:016x} {bits:016x}  # {double_of(x)!r} ^ {double_of(y)!r}")
            count += 1
    with open(path, "w", encoding="ascii", newline="\r\n") as file:
        file.write("\n".join(lines) + "\n")
    if undecided:
        return f"FAIL: {undecided} cases undecided, {count} written to {path}", False
    return f"PASS: {count} cases written to {path}", True


def the_tables():
    """The quick power's tables, each entry by decimal arithmetic at 150
    digits: the names and their whole numbers."""

    def rounded(value):
        return int(value.to_integral_value(rounding=ROUND_HALF_EVEN))

    fold = 106
    reciprocals = []
    for interval in range(256):
        middle = 513 + 2 * interval
        top = 1 << 18 if interval < fold else 1 << 19
        reciprocals.append((2 * top + middle) // (2 * middle))
    reciprocals[0] = reciprocals[255] = 512
    # Every operation below is the context's, at 150 digits.
    with localcontext(Context(prec=150, rounding=ROUND_HALF_EVEN)):
        log_two = Decimal(2).ln()
        logarithms = [
            rounded((9 - Decimal(c).ln() / log_two) * (1 << 189)) & ((1 << 192) - 1)
            for c in reciprocals
        ]
        log_series = [
            rounded(Decimal((-1) ** k * (1 << 126)) / ((k + 1) * log_two)) for k in range(16)
        ]
        log_of_two = rounded(log_two * (1 << 128))
        roots = [rounded((log_two * j / 256).exp() * (1 << 127)) for j in range(256)]
    exp_series = [
        ((1 << 128) + math.factorial(k)) // (2 * math.factorial(k)) for k in range(12)
    ]
    return {
        "FOLD": [fold],
        "RECIPROCALS": reciprocals,
        "LOGARITHMS": logarithms,
        "LOG_SERIES": log_series,
        "LOG_OF_TWO": [log_of_two],
        "EXP_SERIES": exp_series,
        "ROOTS": roots,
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
        numbers = [
            int(number.replace("0x", ""), 16) if "0x" in number else int(number)
            for number in re.findall(r"-?(?:0x[0-9a-f]+|\d+)", found.group(1))
        ]
        if name == "LOGARITHMS":
            numbers = [
                numbers[i] | (numbers[i + 1] << 64) | (numbers[i + 2] << 128)
                for i in range(0, len(numbers), 3)
            ]
        if len(numbers) != len(wanted):
            wrong.append(f"{name} has {len(numbers)} entries, not {len(wanted)}")
            continue
        for index, (have, want) in enumerate(zip(numbers, wanted)):
            entries += 1
            if have != want:
                wrong.append(f"{name}[{index}] is {have:#x}, where decimal arithmetic has {want:#x}")
    for line in wrong[:40]:
        print("WRONG", line)
    if wrong:
        return f"FAIL: {len(wrong)} of {entries} entries of {path}", False
    return f"PASS: {entries} entries of {path}, each as decimal arithmetic computes it", True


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
