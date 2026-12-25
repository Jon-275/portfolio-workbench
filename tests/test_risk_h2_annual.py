"""Trace H2 from actual funding questions to the values prepared for the workbook.

Each sale is selected by the real annual solver. Dollar expectations use the
fictional 2027 Single, Texas case with 1.925% interest and 1.085% dividends.
"""
from __future__ import annotations

from unittest import TestCase

import input_order
import python_baseline
import python_baseline_model
from risk_engine import ledger, ledger_view
from risk_engine.annual import AnnualModel
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.quote import quote, quote_cash, quote_facts
from risk_engine.quote_local import local_quote

GROWTH = (.06, 0., 0., 0.)


def household(**changes: float) -> AnnualModel:
    """Retire at 36 with a pooled account and no other savings, health costs or inflation."""
    entries = {'D10': 36, 'D14': 0, 'D25': 1000000, 'D26': 0, 'D27': 0, 'D30': 0,
               'D37': 0, 'D42': 0, 'D44': 0, 'D51': 1000000, 'D53': 37}
    inputs = load_plan_inputs(python_baseline.WORKBOOK, overrides={
        'Plan Inputs': input_order.fixture_entries(entries | changes, input_order.V1_VERSION)})
    return AnnualModel.from_facts(inputs, plan_facts(inputs))


class RetainedIncome(TestCase):
    """Hold interest, dividends, sale basis, realized losses and cash to independent amounts."""

    def projection(self, view: ledger_view.View, position: int, **amounts: float) -> None:
        """Check the registered fields of an annual posting, with zero distinct from blank."""
        for name, expected in amounts.items():
            item = ledger.BY_NAME[f'projection.{name}']
            key = item.sheet, ledger.FIRST_ROW + position, item.column
            self.assertEqual(view.cells[key], expected, (position, name))

    def test_other_large_reprices_each_sale_and_posts_the_full_liquidation(self) -> None:
        """The old $265 charge belongs only to the no-sale quote, (19250 - 16600) times 10%."""
        model = python_baseline_model.model(python_baseline.read('audit-other-large'))
        path, period, income, cash, winner = model.asked_in(2027, model.baseline_returns)
        facts = quote_facts(period.year_tax, income, cash)
        self.assertEqual((cash.taxable_available, cash.opening_brokerage_basis), (1000000, 1000000))
        # Repeat the partial sale after liquidation to detect any dependence on the previous quote.
        for draw, interest, dividends, tax in ((0., 19250, 10850, 265), (400000., 11550, 6510, 0),
                                              (1000000., 0, 0, 0), (400000., 11550, 6510, 0)):
            with self.subTest(draw=draw):
                full = quote(facts, draw, False)
                self.assertEqual((full.taxable_draw, full.basis_sold, full.realized_gain), (draw, draw, 0))
                self.assertEqual((full.interest, full.dividends, full.tax.total_tax), (interest, dividends, tax))
                margin = draw - 1000000 - tax
                self.assertEqual(quote_cash(facts, draw, False), full.cash)
                self.assertEqual(full.cash.margin, margin)
                side = -1 if draw == 1000000 else 1
                self.assertEqual(local_quote(facts, draw, False, side).value, margin)
        self.assertEqual((winner.status, winner.requested_draw, winner.margin), ('Funded', 1000000, 0))
        self.assertEqual(path.first_failure_age, 37)
        self.projection(ledger_view.written_view(model, path.years), 1, taxable_withdrawal=1000000,
                        taxable_account_interest=0, qualified_dividends=0, current_year_tax=0,
                        essential_funding_shortfall=0, taxable_basis_removed=1000000,
                        taxable_balance=0, taxable_cost_basis=0)

    def test_edge_liquidation_clears_yield_even_with_no_tax_change(self) -> None:
        """Replay the smaller audit witness where a tax-only check cannot distinguish either rule."""
        model = python_baseline_model.model(python_baseline.read('audit-edge-liquidate'))
        path, period, income, cash, winner = model.asked_in(2027, model.baseline_returns)
        no_sale = quote(quote_facts(period.year_tax, income, cash), 0., False)
        self.assertEqual((no_sale.interest, no_sale.dividends, no_sale.tax.total_tax), (288.75, 162.75, 0))
        self.assertEqual((winner.status, winner.taxable_draw, path.first_failure_age), ('Unfunded', 15000, 36))
        self.projection(ledger_view.written_view(model, path.years), 1, taxable_withdrawal=15000,
                        taxable_account_interest=0, qualified_dividends=0, current_year_tax=0,
                        taxable_balance=0, taxable_cost_basis=0)

    def test_partial_sale_reinvests_yield_once(self) -> None:
        """The $600,000 retained earns 6% total return. Only basis gains the $18,060 yield."""
        model = household(D37=400000)
        path, _, _, following, _ = model.asked_in(2028, (GROWTH,) * 2)
        self.projection(ledger_view.written_view(model, path.years), 1, taxable_withdrawal=400000,
                        taxable_basis_removed=400000, taxable_account_interest=11550, qualified_dividends=6510,
                        realized_gain_or_loss=0, taxable_savings_deposited=0, basis_added_to_retained_investments=18060,
                        taxable_balance=636000, taxable_cost_basis=618060)
        self.assertEqual((following.taxable_available, following.opening_brokerage_basis), (636000, 618060))

    def test_sale_loss_carries_the_unabsorbed_amount(self) -> None:
        """At 150% basis a $40,000 sale removes $60,000. Income determines how much loss is used."""
        # $20,000 noncash income + $1,155 interest - $3,000 loss - $16,600 deduction
        # leaves $1,555 at 10%. Qualified dividends remain in the zero-rate band.
        for ordinary, spending, tax, carry in ((20000, 39844.5, 155.5, 17000), (0, 40000, 0, 20000)):
            with self.subTest(ordinary=ordinary):
                model = household(D25=100000, D51=150000, D37=spending, D52=ordinary, D86=0)
                path, _, income, cash, _ = model.asked_in(2028, (GROWTH,) * 2)
                self.projection(ledger_view.written_view(model, path.years), 1, taxable_withdrawal=40000,
                                taxable_account_interest=1155, qualified_dividends=651, taxable_basis_removed=60000,
                                realized_gain_or_loss=-20000, federal_capital_income_in_agi=-3000,
                                current_year_tax=tax, federal_capital_loss_carryforward=carry,
                                taxable_balance=63600, taxable_cost_basis=91806)
                self.assertEqual(income.opening_federal_loss, carry)
                self.assertEqual((cash.taxable_available, cash.opening_brokerage_basis), (63600, 91806))

    def test_deposit_grows_before_it_generates_yield(self) -> None:
        """D12. Liquidate for a one-off bill, then deposit a separate one-year $5,000 receipt."""
        model = household(D53=38, D58=36, D59=1000000, D60=1, D52=5000, D87=37, D88=37)
        path = model.run((GROWTH,) * 3, audit=True)
        shown = ledger_view.written_view(model, path.years)
        self.projection(shown, 1, taxable_withdrawal=1000000, taxable_balance=0, taxable_cost_basis=0)
        self.projection(shown, 2, taxable_withdrawal=0, taxable_account_interest=0, qualified_dividends=0,
                        taxable_savings_deposited=5000, taxable_balance=5300, taxable_cost_basis=5000)
        # 5300 times 1.925% and 1.085% add 159.53 to basis. Balance grows by 318 in total.
        self.projection(shown, 3, taxable_withdrawal=0, taxable_savings_deposited=0, taxable_account_interest=102.025,
                        qualified_dividends=57.505, taxable_balance=5618, taxable_cost_basis=5159.53)

    def test_wipeout_without_a_sale_and_clean_replay(self) -> None:
        """A total market loss discards basis without inventing a deductible sale or changing a rerun."""
        model = household(D25=100000, D51=150000)
        original = model.run((GROWTH,) * 2, audit=True)
        first_view = ledger_view.written_view(model, original.years)
        self.projection(first_view, 1,
                        taxable_withdrawal=0, taxable_balance=106000, taxable_cost_basis=153010)
        wiped = model.run(((-1., 0., 0., 0.), GROWTH), audit=True)
        shown = ledger_view.written_view(model, wiped.years)
        self.projection(shown, 1, taxable_withdrawal=0,
                        taxable_basis_removed=0, realized_gain_or_loss=0, federal_capital_loss_carryforward=0,
                        taxable_balance=0, taxable_cost_basis=0)
        self.projection(shown, 2, taxable_account_interest=0, qualified_dividends=0, taxable_cost_basis=0,
                        federal_capital_loss_carryforward=0)
        repeated = model.run((GROWTH,) * 2, audit=True)
        self.assertEqual(ledger_view.written_view(model, repeated.years), first_view)
