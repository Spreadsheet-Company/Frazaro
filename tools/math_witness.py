"""
math_witness.py - a second witness of the language's functions of numbers
(KERNEL.77): the power, the sine and the cosine, e to a number, the
logarithms and the square root.

DEV-ONLY, as tools/power_oracle.py is: nothing in Frazaro calls it, no check
runs it and the crates do not need Python. It is run by hand beside the
oracles, when a function's method changes.

WHY A SECOND. The oracles (tools/power_oracle.py, tools/sine_oracle.py) hold
the crate's answers by Python's decimal arithmetic. A witness shares a
mistake with what it judges only where it shares a line or a method with it,
and this one shares neither with the crate nor with the oracles: it has no
decimal, and no float decides anything. It is whole numbers alone:

  - a function's true value is bracketed in fixed point at 300 bits, its
    series summed in whole numbers some hundreds of bits wider than the
    bracket's guard, which holds every truncation;
  - the bracket's two ends are rounded by IEEE 754's rule, written out here
    again; where they round to one double that is the answer, and where they
    do not the bracket is asked again at 1,200 bits and at 5,000;
  - what is exact is found in whole numbers and proven by them: a power that
    is a fraction over a power of two, a logarithm that is a fraction (x^v =
    b^u), a root that comes out whole;
  - an angle is reduced by a pi as long as the angle asks for, by Machin's
    formula.

A line it cannot settle is reported as undecided, and the run fails.

USE, from the repository's root, Python 3.9 or later and nothing installed:

  python -I tools/math_witness.py <witness file> [--quiet] [--only <name>]

A line is doubles' bits, sixteen hex digits each, the last the answer:

  <x> <y> <z>          z is x to the power y
  sin <x> <z>          and cos, exp, ln, log10, sqrt the same way
  log <x> <b> <z>      z is the logarithm of x to the base b

which are the files the crate's tests write of their tables:

  VLA_POWER_WITNESS=<file> cargo test -p vla-lang --lib power_held
  VLA_SINE_WITNESS=<file> cargo test -p vla-lang --lib sine_held
  VLA_EXPONENTIAL_WITNESS=<file> cargo test -p vla-lang --lib exponential_held

A value that is no number's (a NaN, the logarithm of a negative number) is
held to C's answer. A logarithm to a base whose argument or base is no
positive finite number, or whose base is 1, is passed over and counted
apart: those are the library's errors and no number. An answer that is
nothing is +0, the logarithm of 1 to a base under 1 among them.

The last line printed is the verdict, PASS or FAIL.
"""

import sys
from math import isqrt

INF = 0x7FF0000000000000
SIGN = 1 << 63
FRAC = (1 << 52) - 1
ONE = 0x3FF0000000000000
PRECISIONS = (300, 1200, 5000)


def is_nan(b):
    return (b & ~SIGN) > INF


def split(b):
    """A positive finite double's bits as (m, e): its value is m * 2**e, m a whole number."""
    field = (b >> 52) & 0x7FF
    frac = b & FRAC
    return (frac, -1074) if field == 0 else (frac | (1 << 52), field - 1075)


def encode(k, q):
    """The bits of k * 2**q, k at most 2**53, q the place of the last digit a double keeps at that size."""
    if k == 0:
        return 0
    if k == 1 << 53:
        k, q = 1 << 52, q + 1
    if k < 1 << 52:
        assert q == -1074, (k, q)
        return k
    field = q + 1075
    return INF if field >= 2047 else (field << 52) | (k - (1 << 52))


def nearest(n, shift):
    """The bits of the double nearest n * 2**shift, n a positive whole number, a tie to the even double."""
    top = n.bit_length() - 1 + shift
    if top >= 1024:
        return INF
    q = max(top - 52, -1074)
    move = shift - q
    if move >= 0:
        return encode(n << move, q)
    d = -move
    k, rest, half = n >> d, n & ((1 << d) - 1), 1 << (d - 1)
    if rest > half or (rest == half and k & 1):
        k += 1
    return encode(k, q)


def rounded(n, shift):
    """The bits of the double nearest n * 2**shift, n any whole number."""
    if n == 0:
        return 0
    return nearest(n, shift) if n > 0 else SIGN | nearest(-n, shift)


def nearest_ratio(a, b):
    """The bits of the double nearest a / b, both positive whole numbers."""
    top = a.bit_length() - b.bit_length()
    if (a << max(0, -top)) < (b << max(0, top)):
        top -= 1
    if top >= 1024:
        return INF
    q = max(top - 52, -1074)
    if q >= 0:
        b <<= q
    else:
        a <<= -q
    k, rest = divmod(a, b)
    if 2 * rest > b or (2 * rest == b and k & 1):
        k += 1
    return encode(k, q)


# ---- the series, each a whole number's: the value times 2**w, within a few units ----

def ln2(w):
    """ln 2 times 2**w: twice the inverse hyperbolic tangent of a third."""
    wx = w + 40
    term, total, k = (1 << wx) // 3, 0, 0
    while term:
        total += term // (2 * k + 1)
        term //= 9
        k += 1
    return (2 * total) >> 40


def ln_ratio(num, den, w):
    """ln(num / den) times 2**w, for a ratio from 3/4 to 3/2."""
    wx = w + 72
    s = ((num - den) << wx) // (num + den)
    square = (s * s) >> wx
    term, total, k = s, 0, 0
    while term not in (0, -1):
        total += term // (2 * k + 1)
        term = (term * square) >> wx
        k += 1
    return (2 * total) >> 72


def exp_of(r, w):
    """e to r times 2**w, r a number from 0 to 1 times 2**w."""
    wx = w + 72
    r <<= 72
    term = total = 1 << wx
    k = 0
    while term:
        k += 1
        term = ((term * r) >> wx) // k
        total += term
    return total >> 72


def arc_tangent_of_one_over(n, w):
    """The arc tangent of 1/n times 2**w: 1/n - 1/(3 n^3) + 1/(5 n^5) and so on."""
    wx = w + 64
    power, total, k, square = (1 << wx) // n, 0, 0, n * n
    while power:
        term = power // (2 * k + 1)
        total += -term if k & 1 else term
        power //= square
        k += 1
    return total >> 64


def sine_and_cosine(r, w):
    """The sine and the cosine of r, each times 2**w, r a number from 0 to 2 times 2**w."""
    wx = w + 72
    r <<= 72
    square = (r * r) >> wx
    term, sine, k = r, r, 1
    while True:
        term = ((term * square) >> wx) // ((2 * k) * (2 * k + 1))
        if term == 0:
            break
        sine += -term if k & 1 else term
        k += 1
    term, cosine, k = 1 << wx, 1 << wx, 1
    while True:
        term = ((term * square) >> wx) // ((2 * k - 1) * (2 * k))
        if term == 0:
            break
        cosine += -term if k & 1 else term
        k += 1
    return sine >> 72, cosine >> 72


KEPT = {}


def kept(name, w, make):
    """A constant times 2**w, computed once a width."""
    if (name, w) not in KEPT:
        KEPT[name, w] = make(w)
    return KEPT[name, w]


def ln2_at(w):
    return kept('ln2', w, ln2)


def pi_at(w):
    """Pi times 2**w, by Machin's formula: 16 arc tangents of a fifth less 4 of one over 239."""
    return kept('pi', w, lambda v: (16 * arc_tangent_of_one_over(5, v + 8) - 4 * arc_tangent_of_one_over(239, v + 8)) >> 8)


def ln_fixed(xb, w):
    """The natural logarithm of a positive finite double times 2**w, signed, within some thousands of units."""
    m, e = split(xb)
    shift = 53 - m.bit_length()          # a subnormal's digits moved up
    m, e = m << shift, e - shift
    if m >= 3 << 51:
        return (e + 53) * ln2_at(w) + ln_ratio(m, 1 << 53, w)
    return (e + 52) * ln2_at(w) + ln_ratio(m, 1 << 52, w)


def both(low, high, shift):
    """The doubles nearest the two ends of a bracket, or None where the bracket holds zero."""
    if low <= 0 <= high:
        return None
    return rounded(low, shift), rounded(high, shift)


# ---- each function's bracket at a precision: the doubles nearest its two ends, or None ----

def power_bracket(xb, yb, p):
    """x**y, x positive, finite and not 1, y finite and not 0."""
    w = p + 200
    two = ln2_at(w)
    log = ln_fixed(xb, w)
    n, f = split(yb & ~SIGN)
    t = log * n
    t = t << f if f >= 0 else t >> -f
    if yb & SIGN:
        t = -t
    k = t // two
    if k > 1100:
        return INF, INF
    if k < -1200:
        return 0, 0
    value = exp_of(t - k * two, w)
    guard = 1 << (w - p)
    return nearest(value - guard, k - w), nearest(value + guard, k - w)


def exp_bracket(xb, p):
    """e**x, x finite and not 0."""
    negative = bool(xb & SIGN)
    m, e = split(xb & ~SIGN)
    if m.bit_length() + e <= -200:
        # Under 2**-200 in size: 1 + x < e**x < 1 + x + x*x, as fractions over 2**(-2e).
        under = 1 << (-2 * e)
        low = under - (m << -e) if negative else under + (m << -e)
        return nearest_ratio(low, under), nearest_ratio(low + m * m, under)
    w = p + 300
    x = m << (w + e)
    if negative:
        x = -x
    two = ln2_at(w)
    k = x // two
    if k > 1100:
        return INF, INF
    if k < -1200:
        return 0, 0
    value = exp_of(x - k * two, w)
    guard = 1 << (w - p)
    return nearest(value - guard, k - w), nearest(value + guard, k - w)


def ln_bracket(xb, p):
    """ln x, x positive, finite and not 1."""
    w = p + 300
    value = ln_fixed(xb, w)
    guard = 1 << (w - p)
    return both(value - guard, value + guard, -w)


def quotient_bracket(top, under, w, p):
    """top / under, each a value times 2**w within the guard, neither holding zero."""
    guard = 1 << (w - p)
    if abs(top) <= guard or abs(under) <= guard:
        return None
    negative = (top < 0) != (under < 0)
    top, under = abs(top), abs(under)
    low = ((top - guard) << w) // (under + guard)
    high = ((top + guard) << w) // (under - guard) + 1
    if negative:
        low, high = -high, -low
    return both(low, high, -w)


def log_bracket(xb, bb, p):
    """The logarithm of x to the base b, both positive and finite, b not 1, x not 1."""
    w = p + 300
    return quotient_bracket(ln_fixed(xb, w), ln_fixed(bb, w), w, p)


def odd_part(b):
    m, e = split(b)
    while m % 2 == 0:
        m, e = m >> 1, e + 1
    return m, e


def log_rational(xb, bb):
    """(u, v), v positive, with x**v == b**u exactly, the least such v; or None where the logarithm is no fraction.
    Found by trying each denominator against a close value of the logarithm, and proven by the whole numbers."""
    w = 700
    top, under = ln_fixed(xb, w), ln_fixed(bb, w)
    q = (top << w) // under                    # the logarithm times 2**w, signed, near enough to guess by
    mx, ex = odd_part(xb)
    mb, eb = odd_part(bb)
    most = 1100 if mx == 1 and mb == 1 else 64
    for v in range(1, most + 1):
        u = (q * v + (1 << (w - 1))) >> w
        if abs(q * v - (u << w)) >> (w - 100):  # not within 2**-100 of a whole number
            continue
        if ex * v != eb * u:
            continue
        if u >= 0 and mx ** v == mb ** u:
            return u, v
        if u < 0 and mx == 1 and mb == 1:
            return u, v
    return None


def trig_bracket(xb, name, p):
    """The sine or the cosine of a finite double that is not 0."""
    negative = bool(xb & SIGN)
    m, e = split(xb & ~SIGN)
    if m.bit_length() + e <= -30:
        # Under 2**-30 in size: x - x^3/6 < sin x < x - x^3/6 + x^5/120, as fractions over 120 * 2**(-5e), and
        # 1 - x^2/2 < cos x < 1 - x^2/2 + x^4/24, over 24 * 2**(-4e).
        if name == 'sin':
            under = 120 << (-5 * e)
            low = ((120 * m) << (-4 * e)) - ((20 * m ** 3) << (-2 * e))
            ends = nearest_ratio(low, under), nearest_ratio(low + m ** 5, under)
            return (SIGN | ends[0], SIGN | ends[1]) if negative else ends
        under = 24 << (-4 * e)
        low = under - ((12 * m * m) << (-2 * e))
        return nearest_ratio(low, under), nearest_ratio(low + m ** 4, under)
    w = p + 300
    if m.bit_length() + e <= -1:
        turns, r = 0, m << (w + e)               # under a half: its own reduced angle, exactly
    else:
        wide = w + max(e, 0) + 80
        turns, rest = divmod(m << (e + wide), pi_at(wide - 1))   # quarter turns, and what is left of one
        r = rest >> (wide - w)
    sine, cosine = sine_and_cosine(r, w)
    quarter = turns % 4
    if name == 'sin':
        value = (sine, cosine, -sine, -cosine)[quarter]
        if negative:
            value = -value
    else:
        value = (cosine, -sine, -cosine, sine)[quarter]
    guard = 1 << (w - p)
    return both(value - guard, value + guard, -w)


def root_of(xb):
    """The double nearest the square root of a positive finite double: a whole root and whether anything is left."""
    m, e = split(xb)
    if e % 2:
        m, e = m << 1, e - 1
    m, e = m << 128, e - 128
    root = isqrt(m)
    return nearest((root << 1) | (1 if root * root != m else 0), e // 2 - 1)


# ---- the power's exact cases, and C's rule for what is no number's power ----

def exact_power(xb, yb):
    """x**y where it is a ratio of whole numbers this can write: (a, b, s) for a / b * 2**s, or None."""
    m, e = odd_part(xb)
    n, f = odd_part(yb & ~SIGN)
    down = bool(yb & SIGN)
    if f < 0:
        j = -f
        if j > 60 or e % (1 << j):
            return None
        for _ in range(j):
            root = isqrt(m)
            if root * root != m:
                return None
            m = root
        e //= 1 << j
        count = n
    else:
        if f > 20:
            count = None if m > 1 else n << f
        else:
            count = n << f
    if count is None or (m > 1 and count > 6000):
        return None
    if m == 1 and abs(e * count) > 5000:
        s = 5000 if e > 0 else -5000
        return (1, 1, -s) if down else (1, 1, s)
    top, s = m ** count, e * count
    return (1, top, -s) if down else (top, 1, s)


def whole_kind(yb):
    """0 for a fraction, 1 for an odd whole number, 2 for an even one."""
    n, f = split(yb & ~SIGN)
    if n == 0:
        return 2
    if f >= 0:
        return 2 if f > 0 else 1 + (1 - (n & 1))
    if n & ((1 << -f) - 1) if -f < 64 else True:
        return 0
    return 2 - ((n >> -f) & 1)


def settled(bracket_at):
    """The double a bracket settles on at the first precision that leaves one, or None."""
    for p in PRECISIONS:
        ends = bracket_at(p)
        if ends is not None and ends[0] == ends[1]:
            return ends[0]
    return None


def power_expected(xb, yb):
    xs, ys = xb & ~SIGN, yb & ~SIGN
    if ys == 0 or xb == ONE:
        return ONE
    if is_nan(xb) or is_nan(yb):
        return 'nan'
    negative_y = bool(yb & SIGN)
    if ys == INF:
        if xs == ONE:
            return ONE
        return INF if (xs > ONE) != negative_y else 0
    kind = whole_kind(yb)
    sign = SIGN if (xb & SIGN) and kind == 1 else 0
    if xs == 0:
        return sign | (INF if negative_y else 0)
    if xs == INF:
        return sign | (0 if negative_y else INF)
    if (xb & SIGN) and kind == 0:
        return 'nan'
    found = settled(lambda p: power_bracket(xs, yb, p))
    if found is not None:
        return sign | found
    value = exact_power(xs, yb)
    if value is None:
        return 'undecided'
    a, b, s = value
    return sign | nearest_ratio(a << max(s, 0), b << max(-s, 0))


def expected(name, args):
    """The bits the answer must have; 'nan' for a NaN; 'undecided' where this witness cannot tell; 'passed' for a
    line it does not judge."""
    if name == 'pow':
        return power_expected(*args)
    xb = args[0]
    xs = xb & ~SIGN
    if name == 'log':
        bb = args[1]
        for v in (xb, bb):
            if is_nan(v) or v & SIGN or v == 0 or v == INF:
                return 'passed'
        if bb == ONE:
            return 'passed'
        if xb == ONE:
            return 0
        ends = log_bracket(xb, bb, PRECISIONS[0])
        if ends is not None and ends[0] == ends[1]:
            return ends[0]
        fraction = log_rational(xb, bb)
        if fraction is not None:
            u, v = fraction
            return 0 if u == 0 else (SIGN if u < 0 else 0) | nearest_ratio(abs(u), v)
        found = settled(lambda p: log_bracket(xb, bb, p))
        return 'undecided' if found is None else found
    if is_nan(xb):
        return 'nan'
    if name in ('sin', 'cos'):
        if xs == INF:
            return 'nan'
        if xs == 0:
            return xb if name == 'sin' else ONE
        found = settled(lambda p: trig_bracket(xb, name, p))
    elif name == 'exp':
        if xs == INF:
            return 0 if xb & SIGN else INF
        if xs == 0:
            return ONE
        found = settled(lambda p: exp_bracket(xb, p))
    elif name in ('ln', 'log10'):
        if xs == 0:
            return SIGN | INF
        if xb & SIGN:
            return 'nan'
        if xb == INF:
            return INF
        if xb == ONE:
            return 0
        if name == 'ln':
            found = settled(lambda p: ln_bracket(xb, p))
        else:
            ten = 0x4024000000000000
            ends = log_bracket(xb, ten, PRECISIONS[0])
            if ends is not None and ends[0] == ends[1]:
                return ends[0]
            fraction = log_rational(xb, ten)
            if fraction is not None:
                u, v = fraction
                return (SIGN if u < 0 else 0) | nearest_ratio(abs(u), v)
            found = settled(lambda p: log_bracket(xb, ten, p))
    elif name == 'sqrt':
        if xs == 0:
            return xb
        if xb & SIGN:
            return 'nan'
        return INF if xb == INF else root_of(xb)
    else:
        raise SystemExit('no function named ' + name)
    return 'undecided' if found is None else found


NAMES = ('sin', 'cos', 'exp', 'ln', 'log10', 'sqrt', 'log')


def read(fields):
    """A line's function, its arguments and its answer, or None for a line that is none of these."""
    named = fields[0] in NAMES
    count = (2 if fields[0] == 'log' else 1) if named else 2
    words = fields[1:count + 2] if named else fields[:3]
    if len(words) != count + 1 or any(len(v) != 16 for v in words):
        return None
    try:
        bits = [int(v, 16) for v in words]
    except ValueError:
        return None
    return fields[0] if named else 'pow', bits[:-1], bits[-1]


def main():
    quiet = '--quiet' in sys.argv
    only = sys.argv[sys.argv.index('--only') + 1] if '--only' in sys.argv else None
    tally = {}
    shown = 0
    done = 0
    unread = 0
    for line in open(sys.argv[1], encoding='ascii'):
        fields = line.split('#')[0].split()
        if not fields:
            continue
        row = read(fields)
        if row is None:
            # A line that holds anything and is no line of these fails the run: a file half read is not held.
            unread += 1
            if unread <= 5:
                print('NOT READ', ' '.join(fields))
            continue
        if only and row[0] != only:
            continue
        name, args, zb = row
        counts = tally.setdefault(name, {'held': 0, 'wrong': 0, 'undecided': 0, 'passed': 0})
        want = expected(name, args)
        if want in ('undecided', 'passed'):
            counts[want] += 1
            if want == 'undecided' and shown < 20:
                print('UNDECIDED', ' '.join(fields))
                shown += 1
            continue
        ok = is_nan(zb) if want == 'nan' else zb == want
        counts['held' if ok else 'wrong'] += 1
        if not ok and shown < 20:
            print('WRONG', ' '.join(fields), 'want', want if want == 'nan' else '%016x' % want)
            shown += 1
        done += 1
        if not quiet and done % 20000 == 0:
            print('...', done, flush=True)
    held = wrong = undecided = 0
    for name in sorted(tally):
        c = tally[name]
        print('%-6s held %d, wrong %d, undecided %d, passed over %d' % (name, c['held'], c['wrong'], c['undecided'], c['passed']))
        held, wrong, undecided = held + c['held'], wrong + c['wrong'], undecided + c['undecided']
    print('held %d, wrong %d, undecided %d, lines not read %d' % (held, wrong, undecided, unread))
    print('PASS' if wrong == 0 and undecided == 0 and unread == 0 and held > 0 else 'FAIL')


if __name__ == '__main__':
    main()
