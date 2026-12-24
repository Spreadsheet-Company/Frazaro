"""
power_oracle.py - the witness of the language's power (KERNEL.77's second
slice), and of e to a number and the logarithms (its fourth).

DEV-ONLY ORACLE, as tools/proofs_lp.ps1 is for the proofs: nothing in Frazaro
calls it, no check runs it and the crates do not need Python. It is run by
hand when the power's method changes, and what it says is pinned in the crate
as two digests and a file of cases (vla-lang/src/calc/power_held.rs); and when
e to a number's or a logarithm's changes, pinned as four digests and a file of
cases (vla-lang/src/calc/exponential_held.rs).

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

E TO A NUMBER AND THE LOGARITHMS are held the same way. e^x, ln x and log10 x
are decimal arithmetic's own, at fifty digits and on up the same ladder; a
logarithm to a base is one natural logarithm over another. Where a logarithm
to a base is a rational number, the number and the base whole powers of one
whole number at places in the same proportion, it is found in whole numbers
and rounded exactly, and decimal arithmetic's answer is required to agree.
The values with no such answer are C's exp, log and log10, and for a
logarithm to a base the quotient IEEE 754 makes of C's two answers, but that
a quotient which is nothing is +0: the true value 0 has no sign, so the
logarithm of 1 is +0 to a base under 1 as it is to one over it.

USE, from the repository's root, Python 3.9 or later and nothing installed:

  python -I tools/power_oracle.py <witness file>
      Every line "x y z", each a double's sixteen hex digits, is read as
      x^y = z and held. The crate writes such a file of its two tables with
        VLA_POWER_WITNESS=<file> cargo test -p vla-lang --lib power_held
      A line that begins with a name is that function's: "exp x z",
      "ln x z", "log10 x z" and "log x base z". The crate writes its four
      tables of them with
        VLA_EXPONENTIAL_WITNESS=<file> cargo test -p vla-lang --lib exponential_held

  python -I tools/power_oracle.py --cases vla-lang/testdata/power_cases.txt
      Writes the hard cases with the oracle's own answers, which a test of
      the crate holds the power to.

  python -I tools/power_oracle.py --exponential-cases vla-lang/testdata/exponential_cases.txt
      Writes the hard cases of e to a number and the logarithms likewise.

  python -I tools/power_oracle.py --tables vla-lang/src/calc/power_tables.rs
      Computes every entry of the quick power's tables again, the two
      logarithms' constants among them, and holds the file to them.

The last line printed is the verdict, PASS or FAIL.
"""

import math
import re
import struct
import sys
from decimal import MAX_EMAX, MIN_EMIN, ROUND_HALF_EVEN, Context, Decimal, localcontext
from fractions import Fraction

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


def bracketed(value, wider, less, more):
    """The bits both ends of a positive value's guard round to, where they
    round to one double; else None."""
    low = wider.multiply(value, less)
    high = wider.multiply(value, more)
    assert low < value < high
    low_bits = nearest_ratio(*low.as_integer_ratio())
    if low_bits == nearest_ratio(*high.as_integer_ratio()):
        return low_bits
    return None


def by_ladder(compute):
    """A value that is not 0, computed in each rung's context to within a few
    of its last digits, until its guard's two ends round to one double: the
    bits with the value's sign, and the digits; or None and the digits where
    6,400 do not decide."""
    for digits, context, wider, less, more in RUNGS:
        value = compute(context)
        bits = bracketed(value.copy_abs(), wider, less, more)
        if bits is not None:
            return (bits | SIGN if value < 0 else bits), digits
    return None, LADDER[-1]


def exp_oracle(x_bits):
    """e to x as C's exp says it: the bits, and how they were found."""
    x = double_of(x_bits)
    if x != x:
        return NAN, "special"
    if x == 0:
        return ONE, "special"
    # e^710 is 2^1024.3, past the greatest double and half its last place;
    # e^-746 is 2^-1076.2, under half the least double. Infinities are these.
    if x >= 710:
        return INF, "special"
    if x <= -746:
        return 0, "special"
    exact = Decimal(x)
    return by_ladder(lambda context: context.exp(exact))


def no_logarithm(x):
    """What C answers for the natural logarithm of a number where that is no
    finite number other than 0: a NaN for a NaN and for a negative number, an
    infinity for 0 and for infinity, 0 for 1. None for every other number."""
    if x != x or x < 0:
        return math.nan
    if x == 0:
        return -math.inf
    if x == math.inf:
        return math.inf
    if x == 1:
        return 0.0
    return None


def held_bits(number):
    return NAN if number != number else bits_of(number)


def ln_oracle(x_bits):
    """The natural logarithm of x as C's log says it."""
    x = double_of(x_bits)
    special = no_logarithm(x)
    if special is not None:
        return held_bits(special), "special"
    exact = Decimal(x)
    return by_ladder(lambda context: context.ln(exact))


def log10_oracle(x_bits):
    """The logarithm of x to the base 10 as C's log10 says it. A power of ten
    a double holds, 10 to 10^22, is found in whole numbers, and decimal
    arithmetic is required to agree."""
    x = double_of(x_bits)
    special = no_logarithm(x)
    if special is not None:
        return held_bits(special), "special"
    exact = Decimal(x)
    bits, how = by_ladder(lambda context: context.log10(exact))
    if x == math.floor(x) and x >= 10:
        whole = int(x)
        k = len(str(whole)) - 1
        if whole == 10**k:
            assert bits == nearest_whole(k, 0), "the oracle's two ways part"
            return nearest_whole(k, 0), "exact"
    return bits, how


def rational_logarithm(x_bits, base_bits):
    """The logarithm of x to a base as a Fraction where it is a rational
    number, else None; both positive, finite and not 1.

    With x = m * 2**e and the base n * 2**f, m and n odd, it is p/q where
    x**q == base**p: m**q == n**p and e*q == f*p. Two powers of two give e/f.
    Else m and n are whole powers of one whole number, at most its 33rd, so
    the least q is at most 33; it is searched to 53."""
    m, e = odd_parts(x_bits)
    n, f = odd_parts(base_bits)
    if m == 1 and n == 1:
        return Fraction(e, f)
    if m == 1 or n == 1:
        return None
    ratio = math.log(m) / math.log(n)
    for q in range(1, 54):
        p = round(q * ratio)
        if p >= 1 and m**q == n**p:
            return Fraction(p, q) if e * q == f * p else None
    return None


def ieee_quotient(a, b):
    """The bits of a / b as IEEE 754 divides two numbers each of which is a
    NaN, an infinity, a zero, or 1 with a sign."""
    if a != a or b != b:
        return NAN
    if (math.isinf(a) and math.isinf(b)) or (a == 0 and b == 0):
        return NAN
    sign = SIGN if (math.copysign(1.0, a) < 0) != (math.copysign(1.0, b) < 0) else 0
    if math.isinf(a) or b == 0:
        return INF | sign
    if a == 0 or math.isinf(b):
        return sign
    return ONE | sign


def log_oracle(x_bits, base_bits):
    """The logarithm of x to a base: one natural logarithm over another, as
    IEEE 754 divides what C answers for the two where either is no finite
    number other than 0; else the bits and how they were found."""
    x, base = double_of(x_bits), double_of(base_bits)
    top, bottom = no_logarithm(x), no_logarithm(base)
    if top is not None or bottom is not None:
        # An ordinary logarithm brings its sign to such a quotient, and no more.
        if top is None:
            top = -1.0 if x < 1 else 1.0
        if bottom is None:
            bottom = -1.0 if base < 1 else 1.0
        bits = ieee_quotient(top, bottom)
        # A quotient that is nothing has no sign, whatever divided it.
        return (0 if bits == SIGN else bits), "special"
    exact_x, exact_base = Decimal(x), Decimal(base)
    # Each logarithm and their quotient are within half a last digit, so the
    # quotient is within 2 * 10^(1 - digits) of itself; the guard is 10^(5 - digits).
    bits, how = by_ladder(
        lambda context: context.divide(context.ln(exact_x), context.ln(exact_base))
    )
    rational = rational_logarithm(x_bits, base_bits)
    if rational is not None:
        exact = nearest_ratio(abs(rational.numerator), rational.denominator)
        if rational < 0:
            exact |= SIGN
        assert bits == exact, "the oracle's two ways part"
        return exact, "exact"
    return bits, how


def power_text(x, y):
    return f"{double_of(x)!r} ^ {double_of(y)!r}"


# A witness line's function by its first word: how many arguments it reads
# before its answer, its oracle, what it is called in a verdict and how one of
# its lines is spelled for a person. A line with no such word is a power's.
KINDS = {
    "power": (2, oracle, "powers", power_text),
    "exp": (1, exp_oracle, "of e to a number", lambda x: f"e ^ {double_of(x)!r}"),
    "ln": (1, ln_oracle, "natural logarithms", lambda x: f"ln {double_of(x)!r}"),
    "log10": (1, log10_oracle, "logarithms to the base 10", lambda x: f"log10 {double_of(x)!r}"),
    "log": (
        2,
        log_oracle,
        "logarithms to a base",
        lambda x, b: f"log {double_of(x)!r} to the base {double_of(b)!r}",
    ),
}


def held(path):
    """Hold every line of a witness file; the verdict's words and whether it
    passed."""
    counts, wrong, undecided, lines = {}, [], [], 0
    with open(path, encoding="ascii") as file:
        for line in file:
            fields = line.split("#")[0].split()
            if not fields:
                continue
            kind = fields[0] if fields[0] in KINDS else "power"
            if kind != "power" or fields[0] == "power":
                fields = fields[1:]
            *arguments, z = (int(field, 16) for field in fields)
            arity, answer, _, spelled = KINDS[kind]
            assert len(arguments) == arity, line
            if z & ~SIGN > INF:
                z = NAN
            lines += 1
            bits, how = answer(*arguments)
            counts[(kind, how)] = counts.get((kind, how), 0) + 1
            if bits is None:
                undecided.append((kind, arguments, z))
            elif bits != z:
                wrong.append((kind, arguments, z, bits))
            if lines % 100000 == 0:
                print(f"  {lines} read, {len(wrong)} wrong", file=sys.stderr, flush=True)
    for kind, arguments, z, bits in wrong[:40]:
        name = "" if kind == "power" else kind + " "
        print(
            f"WRONG {name}{' '.join(f'{a:016x}' for a in arguments)}: the file has {z:016x}, "
            f"the nearest double is {bits:016x}  ({KINDS[kind][3](*arguments)})"
        )
    for kind, arguments, z in undecided[:40]:
        name = "" if kind == "power" else kind + " "
        print(
            f"UNDECIDED at {LADDER[-1]} digits: "
            f"{name}{' '.join(f'{a:016x}' for a in arguments)} {z:016x}"
        )

    def ways(kind):
        return ", ".join(
            f"{count} {'at ' + str(how) + ' digits' if isinstance(how, int) else how}"
            for (its, how), count in sorted(counts.items(), key=lambda item: str(item[0][1]))
            if its == kind
        )

    kinds = [kind for kind in KINDS if any(its == kind for its, _ in counts)]
    passed = lines > 0 and not wrong and not undecided
    if kinds == ["power"]:
        found = ways("power")
        if passed:
            return f"PASS: {lines} powers, each the nearest double ({found})", True
        return f"FAIL: {len(wrong)} wrong and {len(undecided)} undecided of {lines} ({found})", False
    found = "; ".join(
        f"{sum(count for (its, _), count in counts.items() if its == kind)} "
        f"{KINDS[kind][2]}: {ways(kind)}"
        for kind in kinds
    )
    if passed:
        return f"PASS: {lines} answers, each the nearest double ({found})", True
    return f"FAIL: {len(wrong)} wrong and {len(undecided)} undecided of {lines} ({found})", False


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


def the_exponential_cases():
    """The hard cases of e to a number and the logarithms, a heading and its
    lines at a time: a function's name and its arguments' bits."""
    ulp = 2.0**-52

    def beside(number, steps):
        return double_of(bits_of(number) + steps)

    def of(kind, *numbers):
        return (kind,) + tuple(bits_of(float(number)) for number in numbers)

    near_one = []
    for k in range(1, 33):
        for unit in (2.0**-53, 2.0**-54):
            near_one += [of("exp", k * unit), of("exp", -k * unit)]
    yield (
        "e to a few halves of the distance between 1 and the doubles beside it: "
        "an answer beside 1, and beside a tie by the square of the number"
    ), near_one

    powers = []
    for j in range(1, 61):
        powers += [of("exp", 2.0**-j), of("exp", -(2.0**-j))]
    yield "e to a power of two, 2^-26 the nearest of them to a tie, 2^-80 of the answer", powers

    ends = []
    log_two = Decimal(2).ln(Context(prec=40))
    for end in (1024, -1022, -1074, -1075):
        aimed = float(Decimal(end) * log_two)
        for steps in (-2, -1, 0, 1, 2):
            ends.append(of("exp", beside(aimed, steps)))
    ends += [of("exp", x) for x in (709.0, 710.0, -708.0, -745.0, -746.0, 1023.0, -1023.0)]
    ends += [of("exp", x) for x in (1024.0, -1024.0, 1e300, -1e300, 2.0**-55, -(2.0**-55))]
    ends += [of("exp", x) for x in (5e-324, -5e-324, 2.0**-1022, 1.7976931348623157e308)]
    ends += [of("exp", x) for x in (float("inf"), float("-inf"), float("nan"), 0.0, -0.0)]
    yield "e to the doubles' ends, the ways' reach and the values that are no number", ends

    days = [of("exp", x) for x in (1, 2, 3, 10, 100, 700, 0.5, 0.1, 0.05, 0.25, 1.5, 20, 50)]
    days += [of("exp", -x) for x in (1, 2, 3, 10, 100, 700, 0.5, 0.1, 0.05, 0.25, 1.5, 20, 50)]
    days += [of("exp", x) for x in (math.pi, math.e, math.log(2), math.log(10), 1 / 3, 2 / 3)]
    days += [of("exp", rate / 1200.0) for rate in (3.0, 4.5, 6.0, 7.25)]
    days += [of("exp", 7.5417527749959590085206221e-10)]
    yield "e to a sheet's own", days

    beside_one = []
    for k in range(1, 33):
        beside_one += [of("ln", 1.0 + k * ulp), of("ln", 1.0 - k * ulp / 2.0)]
    for j in range(1, 13):
        k = 2**j * (2**j + 1)
        beside_one += [of("ln", 1.0 + k * ulp), of("ln", 1.0 - k * ulp)]
    yield (
        "The natural logarithm beside 1: the distance, less half its square; "
        "2^j(2^j + 1) doubles over 1 the nearest of them to a tie"
    ), beside_one

    plain = [of("ln", x) for x in (2, 3, 5, 7, 10, 100, 1000, 0.5, 0.1, 0.25, 1.5, 1e300, 1e-300)]
    plain += [of("ln", x) for x in (math.e, math.pi, beside(math.e, 1), beside(math.e, -1))]
    plain += [of("ln", x) for x in (5e-324, 2.0**-1022, 1.7976931348623157e308, 2.0**1023)]
    plain += [of("ln", 2.0**k) for k in (-1074, -1000, -52, -1, 1, 52, 1000)]
    plain += [of("ln", beside(2.0**k, 1)) for k in (-1000, -52, -1, 1, 52, 1000)]
    plain += [of("ln", x) for x in (0.0, -0.0, 1.0, -1.0, float("inf"), float("-inf"), float("nan"))]
    plain += [of("ln", float(n)) for n in range(11, 41)]
    yield "The natural logarithm of a sheet's own, of the doubles' ends and of no number", plain

    tens = [of("log10", 10.0**k) for k in range(0, 23)]
    for k in (1, 2, 3, 15, 16, 22):
        tens += [of("log10", beside(10.0**k, 1)), of("log10", beside(10.0**k, -1))]
    tens += [of("log10", float(f"1e{k}")) for k in (-323, -308, -100, -23, -5, -2, -1, 23, 24, 100, 308)]
    yield (
        "The logarithm to the base 10 of a power of ten: exact from 1 to 10^22, "
        "and of the doubles beside one"
    ), tens

    plain = [of("log10", x) for x in (2, 3, 5, 7, 20, 50, 0.5, 0.2, 0.3, 1.5, 1e300, 5e-324)]
    plain += [of("log10", x) for x in (math.sqrt(10), 1 / 3, math.e, math.pi, 31.622776601683793)]
    plain += [of("log10", 1.0 + k * ulp) for k in range(1, 17)]
    plain += [of("log10", 1.0 - k * ulp / 2.0) for k in range(1, 17)]
    plain += [of("log10", float(n)) for n in range(11, 41)]
    plain += [of("log10", x) for x in (0.0, -0.0, 1.0, -10.0, float("inf"), float("nan"))]
    plain += [of("log10", x) for x in (2.0**-1022, 1.7976931348623157e308, 2.0**10, 2.0**-10)]
    yield "The logarithm to the base 10 of a sheet's own, beside 1 and of no number", plain

    rational = [of("log", x, b) for x, b in ((8, 2), (2, 8), (0.125, 2), (8, 0.5), (243, 3))]
    rational += [of("log", x, b) for x, b in ((27, 9), (9, 27), (2.25, 1.5), (0.5625, 0.75))]
    rational += [of("log", x, b) for x, b in ((1024, 2), (2, 1024), (7, 7), (0.1, 0.1))]
    rational += [of("log", x, b) for x, b in ((3.0**33, 3), (3, 3.0**33), (3.0**33, 27))]
    rational += [of("log", x, b) for x, b in ((5e-324, 2), (2.0**1023, 5e-324), (2, 2.0**-1022))]
    rational += [of("log", 10.0**k, 10) for k in (1, 2, 3, 22)]
    rational += [of("log", 10.0**k, 100) for k in (1, 3, 22)]
    rational += [of("log", 1e22, 1e11), of("log", 1e11, 1e22), of("log", 4, 0.5)]
    for x, b in ((8, 2), (243, 3), (27, 9), (2.25, 1.5), (1000, 10), (1e22, 10)):
        rational += [of("log", beside(float(x), 1), b), of("log", x, beside(float(b), 1))]
        rational += [of("log", beside(float(x), -1), b), of("log", x, beside(float(b), -1))]
    yield (
        "The logarithm to a base that is a rational number, found in whole numbers, "
        "and those of the doubles beside, which are none"
    ), rational

    ties = []
    for odd in range(1, 50, 2):
        c = 2 * odd
        ties.append(of("log", 1.0 - c * ulp / 2.0, 1.0 + 2 * c * ulp))
    yield (
        "The nearest to a tie met: a number c doubles under 1 to the base 2c doubles "
        "over it, c twice an odd number, 2^-154 of the answer past a tie"
    ), ties

    halves = []
    for b in range(1, 32, 2):
        halves.append(of("log", 1.0 + b * ulp, 1.0 + 2 * b * ulp))
        halves.append(of("log", 1.0 - b * ulp / 2.0, 1.0 - b * ulp))
        halves.append(of("log", 1.0 + 2 * b * ulp, 1.0 + b * ulp))
        halves.append(of("log", 1.0 + b * ulp, 1.0 - 2 * b * ulp))
    yield (
        "Both beside 1: the quotient of two small whole numbers and a little, "
        "beside a double or 2^-106 of the answer from a tie"
    ), halves

    plain = [of("log", x, b) for x in (2, 3, 10, 86, 100, 0.5, 1e300, 5e-324) for b in (2.7182818, math.e, 3, 7)]
    plain += [of("log", x, 2) for x in (3, 5, 6, 7, 10, 1000, 0.1, 1e-300, 1.7976931348623157e308)]
    plain += [of("log", x, 10) for x in (2, 3, 5, 0.5, 31.622776601683793, 1e23, 1e-5)]
    plain += [of("log", x, 1.0 + ulp) for x in (2, 10, 0.5, 1.7976931348623157e308, 5e-324)]
    plain += [of("log", x, 1.0 - ulp / 2.0) for x in (2, 10, 0.5, 1.7976931348623157e308, 5e-324)]
    plain += [of("log", 1.0 + ulp, b) for b in (2, 10, 0.5, 1.7976931348623157e308, 5e-324)]
    plain += [of("log", 1.0 - ulp / 2.0, b) for b in (2, 10, 0.5, 1.7976931348623157e308, 5e-324)]
    nothing = (0.0, -0.0, 1.0, -1.0, float("inf"), float("nan"), 2.0, 0.5)
    plain += [of("log", x, b) for x in nothing for b in nothing if not (x in (2.0, 0.5) and b in (2.0, 0.5))]
    yield "The logarithm to a base of a sheet's own, to a base beside 1 and of no number", plain


def write_exponential_cases(path):
    lines = [
        "# The hard cases of e to a number and the logarithms (KERNEL.77's fourth",
        "# slice), written by tools/power_oracle.py --exponential-cases and by no",
        "# hand: a function's name, its arguments and the double nearest its true",
        "# value, each a double's sixteen hex digits, with the line as a person would",
        "# write it. The answers are the oracle's own, Python's whole numbers and",
        "# decimal arithmetic; the test",
        "# the_hard_cases_are_answered_as_the_oracle_wrote_them holds each function to",
        "# its lines (vla-lang/src/calc/exponential_held.rs).",
    ]
    count, undecided = 0, 0
    for heading, cases in the_exponential_cases():
        lines += ["", "# " + heading + "."]
        for kind, *arguments in cases:
            _, answer, _, spelled = KINDS[kind]
            bits, _ = answer(*arguments)
            if bits is None:
                undecided += 1
                continue
            fields = " ".join(f"{argument:016x}" for argument in arguments)
            lines.append(f"{kind} {fields} {bits:016x}  # {spelled(*arguments)}")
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
        log2_of_e = rounded((1 << 189) / log_two)
        log10_of_two = rounded(log_two / Decimal(10).ln() * (1 << 129))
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
        "LOG2_OF_E": [log2_of_e],
        "LOG10_OF_TWO": [log10_of_two],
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
        if name in ("LOGARITHMS", "LOG2_OF_E"):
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
    elif len(arguments) == 2 and arguments[0] == "--exponential-cases":
        verdict, passed = write_exponential_cases(arguments[1])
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
