"""Six households in which the policy rules of v1.8.0 meet (task cp5-m1): several of them change one year's tax together.

- CX1, Oregon, 73 and 66 in 2027: a required withdrawal, a sale at a loss and a conversion that takes AGI across 150,000.
- CX2, California, 74 and 63 in 2027: a required withdrawal, a sale and a conversion across the limit of the Marketplace credit, and one
  person on Medicare with an earlier income over the first floor.
- CX3, Missouri, 74 in 2028: a required withdrawal across 75,000.
- CX4, Kansas, 70 and 68 in 2028: the last year of the deduction for people of 65 or over, and the next one.
- CX5, Oregon: the twin of the audit case that needs a draw of 732.
- CX6, Missouri, 62 and 66 in 2027: wages, two claimed benefits, one of them partly withheld, saving over the limit and a capped match.

Each is checked for its first year against the figures worked by hand (``cx*`` and ``m1.oregon.*`` of ``reference/worked_cases.json``, from
``reference/combined_households.py``), for the identities of every year, for the points of its tax quote, and VBA against Python. No hand
figure exists for the California, Kansas and Missouri tax or for the size of the Marketplace credit, so those are held by the parity only.
"""
from __future__ import annotations

import unittest
from collections.abc import Mapping
from dataclasses import replace
from types import MappingProxyType

import engine_identities
import policy_moves as chain
import python_baseline as baseline
import python_baseline_model
import test_policy_c1 as c1
import test_policy_h1_2 as h12
import test_policy_h1_4 as h14
import test_policy_h1_5 as h15
import test_policy_h5b as h5b
import test_policy_m1 as m1
import test_written_rows as written_rows
from risk_engine.plan_inputs import PlanInputs
from risk_engine.quote import quote_cash
from risk_engine.quote_local import local_quote

HAND = m1.HAND
CLOSE = m1.CLOSE
RMD, CONVERTED = 'projection.rmd_required', 'projection.roth_conversion'
SOLD, GAIN = 'projection.taxable_withdrawal', 'projection.realized_gain_or_loss'
LOSS_LEFT, SURCHARGE = 'projection.federal_capital_loss_carryforward', 'projection.irmaa_surcharge'
CREDIT = 'healthcare.marketplace_tax_credit'
FIRST_YEAR = {'CX1': 2027, 'CX2': 2027, 'CX3': 2028, 'CX4': 2028, 'CX5': 2027, 'CX6': 2027}


def cx1(conversion: float = 30_000) -> PlanInputs:
    """Return CX1: a pension of 110,000, 530,000 owned by the person of 73, brokerage of 20,000 that cost 28,000, and a conversion.

    The spending needs the whole brokerage account and leaves less than a dollar, so no more is drawn."""
    return m1.pair(110_000, (72, 65), r136='OR', r25=20_000, r26=530_000, r37=125_752, r47=conversion, r50=80, r51=28_000)


def cx2(conversion: float = 10_000, spending: float = 68_892) -> PlanInputs:
    """Return CX2: a pension of 50,000, 510,000 owned by the person of 74, brokerage of 20,000 that cost 10,000, and a conversion.

    The spending needs the whole brokerage account and no more. The person of 63 has Marketplace cover, the one of 74 has Medicare."""
    return m1.pair(50_000, (73, 62), r136='CA', r25=20_000, r26=510_000, r51=10_000, r37=spending, r47=conversion, r50=80, r101=1, r102=4, r103=4,
                   r107=12_000, r108=2_400, r117=1, r120=14_000, r122=230_000, r123=80_000, r138='MFJ', r139='MFJ', r140=2025, r141=2026)


def cx3() -> PlanInputs:
    """Return CX3: a pension of 65,000 and 510,000 at the opening of 2028. The income pays the spending."""
    return m1.from_2027(m1.alone(65_000, 72, r136='MO', r26=510_000, r37=70_000))


def cx4() -> PlanInputs:
    """Return CX4: a pension of 120,000 and a Roth account that pays the rest."""
    return m1.from_2027(m1.pair(120_000, (68, 66), r136='KS'))


def cx5() -> PlanInputs:
    """Return CX5: the Oregon audit case with a spending of 161,383."""
    plan = python_baseline_model.inputs(baseline.read('audit-other-oregon'))
    return replace(plan, values=MappingProxyType({**plan.values, 37: 161_383}))


def cx6() -> PlanInputs:
    """Return CX6: wages of 90,000 of the person of 62, who asks to save 30,000 and for a match of 70,000, and claims of 40,000 and 20,000."""
    return h15.couple(r33=70_000)


def households() -> dict[str, PlanInputs]:
    """Return the six households."""
    return {'CX1': cx1(), 'CX2': cx2(), 'CX3': cx3(), 'CX4': cx4(), 'CX5': cx5(), 'CX6': cx6()}


class FirstYear(unittest.TestCase):
    """The year each household was chosen for, against the figures worked by hand."""

    def holds(self, found: chain.Priced, year: int, wanted: Mapping[str, str | float]) -> None:
        """Hold ledger fields of a year to hand figures."""
        for field, figure in wanted.items():
            with self.subTest(field=field, year=year):
                self.assertAlmostEqual(found.ledger(field, year), float(figure), delta=CLOSE)

    def test_cx1_a_conversion_across_the_start(self) -> None:
        """The conversion takes AGI from 127,000 to 157,000 and 840 of the deduction. The loss used is 3,000 of 8,000."""
        found = m1.view(cx1())
        self.holds(found, 2027, {RMD: HAND['cx1.rmd'], m1.AGI: HAND['cx1.agi'], m1.DEDUCTION: HAND['cx1.senior'], m1.TAX: HAND['cx1.federal'],
                                 m1.STATE_TAX: HAND['cx1.oregon'], LOSS_LEFT: HAND['cx1.loss_carried'], CONVERTED: 30_000, SOLD: 20_000, GAIN: -8_000,
                                 m1.DRAW: 20_000, m1.SHORT: 0})
        self.holds(m1.view(cx1(0)), 2027, {m1.DEDUCTION: HAND['cx1.senior_without_conversion']})

    def test_cx2_a_conversion_across_the_credit_limit(self) -> None:
        """The conversion takes AGI over 86,560, so the credit ends. The deduction moves neither that income nor the surcharge's."""
        found = m1.view(cx2())
        self.holds(found, 2027, {RMD: 20_000, SOLD: 20_000, GAIN: 10_000, m1.DRAW: 20_000, CONVERTED: 10_000, m1.AGI: HAND['cx2.agi'],
                                 m1.DEDUCTION: HAND['cx2.senior'], m1.TAX: HAND['cx2.federal'], m1.GAINS_TAX: 0, SURCHARGE: HAND['cx2.surcharge'],
                                 CREDIT: 0, 'projection.aca_magi': HAND['cx2.agi'], 'healthcare.irmaa_lookback_magi': 230_000})
        self.assertEqual(HAND['cx2.credit'], 'none')
        plain = m1.view(cx2(0))
        self.assertEqual((HAND['cx2.credit_without_conversion'], plain.ledger(CREDIT, 2027) > 0), ('allowed', True))
        self.assertLessEqual(plain.ledger(m1.AGI, 2027), 86_560)

    def test_cx2_the_credit_limit_itself(self) -> None:
        """At 86,560 the household has the credit and a cent above it has none, with the deduction the same."""
        for income, allowed in ((86_560.0, HAND['cx2.credit_at_86560']), (86_560.01, HAND['cx2.credit_at_86560.01'])):
            held = h5b.changed(cx2(0), {25: 0.0, 26: 0.0, 51: 0.0, 52: income, 37: 200_000.0})
            found = m1.view(held)
            with self.subTest(income=income):
                self.assertEqual(found.ledger(m1.AGI, 2027), income)
                self.assertEqual(found.ledger(CREDIT, 2027) > 0, allowed == 'allowed')
                self.assertEqual(found.ledger(m1.DEDUCTION, 2027), 6_000)

    def test_cx3_a_required_withdrawal_across_the_start(self) -> None:
        """The withdrawal of 20,000 takes AGI from 65,000 to 85,000 and 600 of the deduction."""
        self.holds(m1.view(cx3()), 2028, {RMD: 20_000, m1.DRAW: 20_000, m1.AGI: HAND['cx3.agi'], m1.DEDUCTION: HAND['cx3.senior'],
                                          m1.TAX: HAND['cx3.federal'], m1.SHORT: 0})

    def test_cx4_the_last_year_and_the_next(self) -> None:
        """2028 has 12,000 for two people and 2029 nothing: 1,440 more tax on the same income. The Kansas tax does not notice."""
        found = m1.view(cx4())
        for year in (2028, 2029):
            self.holds(found, year, {m1.DEDUCTION: HAND[f'cx4.senior.{year}'], m1.TAX: HAND[f'cx4.federal.{year}'], m1.SHORT: 0})
        self.assertAlmostEqual(found.ledger(m1.STATE_TAX, 2028), found.ledger(m1.STATE_TAX, 2029), delta=0.01)

    def test_cx5_the_oregon_twin(self) -> None:
        """A draw of 732 pays the year and leaves 0.1352. With 731 the household is 0.5309 short."""
        found = m1.view(cx5())
        self.holds(found, 2027, {m1.DRAW: 732, m1.SHORT: 0})
        year = m1.quotes_of(c1.model(cx5()), 2027)[0]
        for draw in (731, 732):
            self.assertAlmostEqual(quote_cash(year, float(draw), False).margin, float(HAND[f'm1.oregon.twin_{draw}']), delta=5e-5)

    def test_cx6_work_and_two_claims(self) -> None:
        """Withholding, the split of the taxable benefit, the deduction of the person of 66 and both limits of the employer plan."""
        found = m1.view(cx6())
        received, split, saved, made = (tuple(map(float, HAND[name].replace(' / ', ' ').split()))
                                        for name in ('cx6.received', 'cx6.taxable_split', 'cx6.saved', 'cx6.match'))
        self.holds(found, 2027, {
            **dict(zip(h14.RECEIVED, received, strict=True)), 'projection.deferrals_401k': saved[0], 'projection.deferral_excess_primary': saved[1],
            'projection.employer_match': made[0], 'projection.employer_unmade_primary': made[1], h15.TAXABLE_BENEFIT: sum(split),
            m1.AGI: HAND['cx6.agi'], m1.DEDUCTION: HAND['cx6.senior'], m1.TAX: HAND['cx6.federal'], 'projection.payroll_tax': HAND['cx6.payroll'],
            m1.PEOPLE: 1})
        own = h15.parts(h12.years(cx6())[0], found.ledger(h15.TAXABLE_BENEFIT, 2027))
        for part, wanted in zip(own, split, strict=True):
            self.assertAlmostEqual(float(part), wanted, delta=CLOSE)
        year = c1.model(cx6()).periods[0]
        self.assertEqual(year.primary_wages - year.primary_deferral, float(HAND['cx6.missouri_wages']))


def piece_at(piece: tuple[float, float, float], distance: float) -> float:
    """Return the value of a piece of the margin at a distance from where it was asked for."""
    value, slope, bend = piece
    return value + slope * distance + bend * distance * distance


class EveryYear(unittest.TestCase):
    """What must hold in each year of each household."""

    def test_every_year_adds_up(self) -> None:
        """Cash, balances, basis and tax add up in every year."""
        report = engine_identities.Report()
        for name, held in households().items():
            model = c1.model(held)
            engine_identities.check_path(report, 'policy', name, lambda model=model: model.run(model.baseline_returns, audit=True))
        self.assertEqual((dict(report.failed), report.first), ({}, []))
        self.assertGreaterEqual(sum(report.years.values()), 6 * 4)

    def test_the_points_of_the_quote_are_where_the_tax_bends(self) -> None:
        """In the chosen year the quote names each point before it is reached, and between two of them its line is the margin itself.

        The points of the deduction are where the hand puts them. CX1 sells its 20,000 first. With its conversion and 3,000 of loss it is at 250,000
        after 133,000. CX2 sells first, so it is at 150,000 after 100,000 and at 250,000 after 200,000. CX3 is at 175,000 after 110,000. The
        account of CX5 ends before, CX4 draws from a Roth account only and CX6 has no account."""
        seen: dict[str, dict[str, float]] = {}
        for name, held in households().items():
            year = m1.quotes_of(c1.model(held), FIRST_YEAR[name])[0]
            convert, capacity = name in ('CX1', 'CX2'), year.allocation.capacity
            rules: dict[str, float] = {}
            pieces, draw = 0, 0.0
            while draw < capacity:
                here = local_quote(year, draw, convert, 1)
                if not here.changes:
                    break
                rules |= {change.rule: round(draw + change.distance, 2) for change in here.changes if change.rule.startswith('Senior')}
                gap = min(change.distance for change in here.changes)
                half = quote_cash(year, draw + gap / 2, convert).margin
                self.assertAlmostEqual(half, piece_at(here.piece, gap / 2), delta=CLOSE, msg=f'{name} at {draw}')
                pieces, draw = pieces + 1, draw + gap + 1e-6
            self.assertEqual((pieces > 0, capacity > 0), (name != 'CX6',) * 2, name)
            seen[name] = rules
        self.assertEqual(seen, {'CX1': {'SeniorDeductionGone': 133_000}, 'CX2': {'SeniorPhaseOut': 100_000, 'SeniorDeductionGone': 200_000},
                                'CX3': {'SeniorDeductionGone': 110_000}, 'CX4': {}, 'CX5': {}, 'CX6': {}})


class InCalc(written_rows.LedgerInCalc):
    """The six households in the VBA engine, in LibreOffice."""

    def test_vba_equals_python_on_every_case(self) -> None:
        """Every ledger value of every year is Python's by hex."""
        for name, held in {**households(), 'CX1-plain': cx1(0), 'CX2-plain': cx2(0)}.items():
            with self.subTest(name=name):
                found = self.compare(f'm1-{name.lower()}', held, (None,))
                places = {written_rows.FIELDS[key[3] - 1].name for key in found}
                self.assertLessEqual(m1.FILLED, places)


if __name__ == '__main__':
    unittest.main()
