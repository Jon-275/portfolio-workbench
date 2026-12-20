"""Independent decimal calculations limited to the historical H3 test envelopes.

Federal brackets and benefit thresholds follow tests/reference/law.json (fixtures 1, 2, 5).
The state inputs reproduce the saved 2027 scenario using the 2026 chart anchors.
They are fixture assumptions, including the Single chart and Marketplace example,
and do not extend the source verification in law.json. For the original Oregon chart
see 4a28c8cd, oregon_tax.py. Use the printed chart only to trace the design.
"""

from dataclasses import dataclass
from decimal import Decimal as D, ROUND_HALF_UP
from functools import lru_cache

PAYING = D.from_float(-1e-9)

# Fixed bill, first and last paying cent before the Oregon amounts changed.
FIXED = {'CA': (D('378435.13'), 149, 299), 'OR': (D('159619.18'), 151, 300),
         'MO': (D('110974.56'), 150, 300)}


@dataclass(frozen=True)
class Price:
    """Unrounded components of the quote in dollars."""

    federal: D
    state: D
    taxable: D
    margin: D
    benefit: D = D(0)
    magi: D = D(0)
    credit: D = D(0)
    subtraction: D = D(0)
    base: D = D(0)


def select(margins: list[D], edge: tuple[int, int]) -> tuple[int, bool]:
    """The only legal requests here are whole dollars, the two edge cents and exhaustion."""
    legal = sorted({*range(0, len(margins), 100), *edge, len(margins) - 1})
    for point in legal:
        if margins[point] >= PAYING:
            return point, True
    return max(legal, key=lambda point: (margins[point], -point)), False


def federal(agi: D, joint: bool, aged: int, scale: D) -> D:
    """Progressive ordinary tax in just the brackets these examples occupy."""
    standard = 33200 + 1700 * aged if joint else 16600
    floors = (0, 25600, 104050, 218250, 416650) if joint else (0, 12800, 52025)
    rates = (10, 12, 22, 24, 32)
    taxable = max(D(0), agi - standard * scale)
    if taxable >= (529100 if joint else 109125) * scale:
        raise ValueError('outside the priced federal bands')
    total = D(0)
    for k, floor in enumerate(floors):
        upper = floors[k + 1] * scale if k + 1 < len(floors) else taxable
        total += max(D(0), min(upper, taxable) - floor * scale) * rates[k] / 100
    return total


def sweep(key: str, cents: int, bills: D, fixed: bool, stage: str) -> Price:
    """Married, both 66. The 2.5% fixed-bill path and the zero-inflation probe have different bases."""
    if not 0 <= cents <= 500 or stage not in ('active', 'frozen'):
        raise ValueError('outside the five-dollar control')
    scale = D(40) / 41 if fixed else D(1)
    gross = {'CA': D('529058.50'), 'OR': D(199997), 'MO': D(124997)}[key] + D(cents) / 100
    fed = federal(gross, True, 2, scale)
    if key == 'CA':
        # Form 540 phaseout, four credits. Rounding to the nearest dollar puts $529061.50 on the far side.
        taxable = gross - 11800
        steps = (int(gross.quantize(D(1), rounding=ROUND_HALF_UP)) - 521561 + 2499) // 2500
        state = D('6621.76') + (taxable - 150394) * D('.093') - 4 * (158 - 6 * steps)
    elif key == 'OR':
        deduction, exemption = (5800, 260) if stage == 'active' else (5820, 263)
        taxable = gross - deduction - 2000 - min(fed, 8750)
        state = 1357 + (taxable - 22800) * D('.0875') - (2 * exemption if gross <= 200000 else 0)
    else:
        # MO-1040ES. Both owners remain in the top band, so their taxable amounts can be summed.
        taxable = gross - 36600 * scale - (fed / 20 if gross <= 125000 else 0)
        state = 2 * 271 * scale + (taxable - 2 * 9737 * scale) * D('.047')
    return Price(fed, state, taxable, gross - fed - state - bills)


@lru_cache(maxsize=None)
def intercept(filers: int, third: bool, stage: str) -> D:
    """Trace the printed chart, frozen engine, deduction change and whole-band change separately."""
    bands = [D('0.0475') * 4550 * filers]
    if third:
        bands.append(D('0.0675') * 6850 * filers)
    if stage == 'printed':
        return sum(bands, D(0)).quantize(D(1), rounding=ROUND_HALF_UP)
    if stage == 'active':
        return sum((value.quantize(D(1), rounding=ROUND_HALF_UP) for value in bands), D(0))
    if stage not in ('frozen', 'transition'):
        raise ValueError('unknown chart')
    return sum(bands, D(0))


def oregon(filing: str, income: D, benefits: D, bills: D, draw: D, stage: str, *, market: bool = False) -> Price:
    """Oregon design rows and the combined premium-credit case, ages below 65."""
    joint = filing == 'MFJ'
    filers = 2 if joint else 1
    lower, upper = (32000, 44000) if joint else (25000, 34000)
    other = income + draw
    provisional = other + benefits / 2
    first = min(benefits, max(D(0), min(provisional, upper) - lower)) / D(2)
    included = min(benefits * D('.85'), first + max(D(0), provisional - upper) * D('.85'))
    agi = other + included
    fed = federal(agi, joint, 0, D(1))
    magi = other + benefits
    credit = max(D(0), min(D(10000), 14000 - magi * D('.1022'))) if market and magi <= 4 * 15960 else D(0)
    deduction, exemption = (2900, 260) if stage in ('transition', 'active') else (2910, 263)
    subtraction = max(D(0), min(fed - credit, 8750))
    taxable = other - deduction * filers - subtraction
    if not 4550 * filers < taxable < 125000 * filers or agi >= 125000 * filers:
        raise ValueError('outside the priced Oregon bands')
    third = taxable > 11400 * filers
    base = intercept(filers, third, stage)
    floor, rate = (11400, D('.0875')) if third else (4550, D('.0675'))
    relief = exemption * filers if agi <= 100000 * filers else 0
    state = base + (taxable - floor * filers) * rate - relief
    return Price(fed, state, taxable, magi + credit - fed - state - bills, included, magi, credit, subtraction, base)
