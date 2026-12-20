"""Trace the H3 historical controls to an independent calendar-2027 calculation."""

from contextlib import contextmanager, nullcontext
from decimal import Decimal as D
from pathlib import Path
from typing import Iterator
from unittest import TestCase

import or1_undone
import or2_undone
import python_baseline
import python_baseline_model
import state_tax_table
import test_risk_h3_gate_controls as controls
from reference.edges import bridge
from reference.test_isolation import static_violations, tool_stems
from risk_engine.quote import Quote, quote, quote_facts

ROOT = Path(__file__).resolve().parents[1]


@contextmanager
def basis(stage: str) -> Iterator[None]:
    """Keep each repricing independent of amounts cached by another policy."""
    switch = {'frozen': or1_undone.undone, 'transition': or2_undone.undone, 'active': nullcontext}
    controls.frozen_year.cache_clear()
    try:
        with switch[stage]():
            yield
    finally:
        controls.frozen_year.cache_clear()


class BoundaryTests(TestCase):
    """Separate arithmetic, threshold ownership and the legal selection."""

    def test_standalone_reference(self) -> None:
        """Apply the reference import checks to this nested directory too."""
        self.assertEqual(static_violations(ROOT / 'tests/reference/edges', tool_stems(ROOT)), [])

    def test_payment_threshold_includes_the_exact_double(self) -> None:
        """The exact host cutoff pays, and a point just below it does not."""
        cutoff = D.from_float(-1e-9)
        margins = [cutoff, D(-1), D(-2)]
        self.assertEqual(bridge.select(margins, (1, 2)), (0, True))
        margins[0] = cutoff.next_minus()
        self.assertEqual(bridge.select(margins, (1, 2)), (0, False))

    def test_active_table_contract(self) -> None:
        """Check the generated Oregon table inputs independently of historical adapter labels."""
        rows = {row.name: row.value('OR') for row in state_tax_table.rows()}
        self.assertEqual((rows['Standard deduction, Joint'], rows['Exemption credit per exemption'],
                          rows[state_tax_table.GUARD], rows[state_tax_table.CHART_ROUNDED]), (5800, 260, 1e-9, 1))

    def test_fixed_and_derived_sweeps(self) -> None:
        """Two inflation settings, three state discontinuities, 501 points on both policy vintages."""
        self.assertEqual({key for key, *_ in controls.SWEEPS}, {'CA', 'OR', 'MO'})
        for key, name, ordinary, derived, first, *_ in controls.SWEEPS:
            for stage in ('frozen', 'active'):
                for fixed in (True, False):
                    with self.subTest(state=key, stage=stage, fixed=fixed), basis(stage):
                        spending, start, end = bridge.FIXED[key]
                        bills = spending if fixed else D(str(derived))
                        _, source, cash = controls.year(name, 'MFJ', (66, 66), ordinary, 0, float(bills), 5)
                        tables = python_baseline_model.model(python_baseline.read(name)).tables
                        tax = tables.for_year(2027, .025 if fixed else 0, 1, 'MFJ', 66, 66)
                        facts = quote_facts(tax, source, cash)
                        grid = []
                        for cent in range(501):
                            ref = bridge.sweep(key, cent, bills, fixed, stage)
                            actual = quote(facts, cent / 100, False)
                            self.assertAlmostEqual(actual.tax.federal_ordinary, float(ref.federal), delta=1e-9)
                            self.assertAlmostEqual(actual.tax.california_taxable, float(ref.taxable), delta=1e-9)
                            self.assertAlmostEqual(actual.tax.total_tax - actual.tax.federal_ordinary,
                                                   float(ref.state), delta=1e-9)
                            self.assertAlmostEqual(actual.cash.margin, float(ref.margin), delta=1e-9)
                            grid.append(ref.margin)
                        empty = key == 'OR' and stage == 'active'
                        paid = [c for c, margin in enumerate(grid) if margin >= bridge.PAYING]
                        self.assertEqual(paid, [] if empty else list(range(start if fixed else first, end + 1)))
                        # CA rounds $529061.50 up. OR and MO include the threshold itself.
                        edge = (299, 300) if key == 'CA' else (300, 301)
                        best, funded = bridge.select(grid, edge)
                        self.assertEqual((best, funded), (300, False) if empty else (200, True))
                        draw, lower, status = controls.walked(tax, source, cash)
                        self.assertEqual((draw, status), (best / 100, funded))
                        if status:
                            self.assertEqual(lower, 1.0)
                        if empty and fixed:
                            self.assertEqual(round(grid[300], 6), D('-6.713537'))

    def test_design_offsets(self) -> None:
        """Keep all five published margins. Attribute the discrepancy to chart rounding alone."""
        count = 0
        for name, filing, ages, ordinary, benefits, bills, examples in controls.DESIGN_ROWS:
            for draw, published in examples:
                count += 1
                prices = {}
                for stage in ('printed', 'frozen', 'transition', 'active'):
                    ref = bridge.oregon(filing, D(str(ordinary)), D(str(benefits)), D(str(bills)),
                                        D(str(draw)), stage)
                    prices[stage] = ref
                    if stage == 'printed':
                        self.assertEqual(ref.margin, D(str(published)))
                        continue
                    with self.subTest(filing=filing, income=ordinary, draw=draw, stage=stage), basis(stage):
                        facts = quote_facts(*controls.year(name, filing, ages, ordinary, benefits, bills, 100.))
                        self.check_components(quote(facts, draw, False), ref)
                delta = D('.50') if filing == 'Single' else D('-.25')
                self.assertEqual(prices['frozen'].margin - prices['printed'].margin, delta)
                self.assertEqual(prices['printed'].base - prices['frozen'].base, delta)
                self.assertEqual(prices['transition'].taxable, prices['active'].taxable)
                self.assertEqual(prices['active'].base, 678 if filing == 'Single' else 432)
        self.assertEqual(count, 5)

    def check_components(self, actual: Quote, ref: bridge.Price) -> None:
        """A correct margin cannot mask two countervailing errors."""
        for observed, expected in ((actual.tax.taxable_ss, ref.benefit), (actual.tax.federal_ordinary, ref.federal),
                                   (actual.state_income[0], ref.taxable), (actual.state_income[1], ref.state),
                                   (actual.premium_credit, ref.credit), (actual.cash.marketplace_magi, ref.magi),
                                   (actual.cash.margin, ref.margin)):
            self.assertAlmostEqual(observed, float(expected), delta=1e-9)

    def test_combined_credit_and_tax_subtraction(self) -> None:
        """All original and shifted bills share the same independently priced cash flows."""
        for stage in ('frozen', 'transition', 'active'):
            with basis(stage):
                original = D('65324.19')
                grid = [bridge.oregon('Single', D(33815), D(30000), original, D(c) / 100, stage, market=True)
                        for c in range(10001)]
                self.assertEqual([x.credit for x in grid[2499:2502]], [D('7475.553022'), D('7475.552'), 0])
                self.assertEqual([x.subtraction for x in grid[2499:2502]], [0, 0, D('3866.482220')])
                self.assertEqual(grid[2500].margin, {'frozen': D('.507'), 'transition': D('-3.368'),
                                                     'active': D('-2.868')}[stage])
                self.assertEqual([x.magi for x in grid[2499:2502]],
                                 [D('63839.99'), D('63840'), D('63840.01')])
                for extra in (0, 1, 50, 51):
                    offset = D(extra) / 100
                    with self.subTest(stage=stage, extra_cents=extra):
                        case = controls.year('or-single', 'Single', (64, 0), 33815., 30000., float(original + offset),
                                             100., (10000., 14000., 15960.))
                        facts = quote_facts(*case)
                        margins = [x.margin - offset for x in grid]
                        for c, ref in enumerate(grid):
                            actual = quote(facts, c / 100, False)
                            if extra == 0:
                                self.check_components(actual, ref)
                            else:
                                self.assertAlmostEqual(actual.cash.margin, float(margins[c]), delta=1e-9)
                        chosen, funded = bridge.select(margins, (2500, 2501))
                        self.assertEqual((chosen, funded), (2500, stage == 'frozen' and extra < 51))
                        draw, _, status = controls.walked(*case)
                        self.assertEqual((draw, status), (chosen / 100, funded))
