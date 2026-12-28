"""Python's own ledgers held to the posting identities the VBA kernel will check (design K-5, section 3.4; test 8).

Unit K-5d. The VBA kernel (unit K-5f) checks S1 to S9, S11 and S12 after every posting, as a fault, with a gap of at most
``E``: 4 units in the last place of the year's largest operand (the largest of the opening taxable, traditional and
Roth amounts, the capacity, the cash income, the required spending, the cash available and the tax due). ``E`` is
chosen, not derived, and Python has no such check, so these identities are held first on Python's own ledgers: a
failure here is a Python finding (CP2), never widened, and the worst ratio of gap to ``E`` per identity is printed.

Each identity reads a year's audited ledger (``YearResult.audit``) with the funding question and answer of that year
(the ``FundingInputs`` the engine asked and the ``FundingResult`` it posted):

- S1 one transaction: one funding answer a year.
- S2 draw split: each draw is at least 0 and at most its access; the three add to the posted request, or to the
  forced distribution when the request is posted as 0.
- S3 Roth layers: each layer paid is at least 0 and at most its access, and the layers add to the Roth draw.
- S4 tax cash: tax paid plus tax carried equals the opening payable plus the current tax; tax paid is at most the
  cash available; tax carried is at least 0.
- S5 spending cash: the spending obligation reconciliation (``cash_flow.spending_obligation_reconciliation``) is 0;
  spending paid plus unpaid equals the spending due.
- S6 cash closes: the cash available equals tax paid, spending paid, Roth saving, the deposit and the negative part
  of the residual; tax and spending paid are at least the negative part of what was due. Negative-cash years
  (residual below ``-E``) are counted and named.
- S7 brokerage: the basis sold lies in ``[0, opening basis + E]``; the realized gain lies between 0 and the gain held;
  with a closing value above 0 the closing basis is the basis kept plus the basis added, and the basis added is the
  deposit plus the dividends and interest, both by hex; with none, both are 0.
- S8 accounts close: the argument of the taxable, traditional and Roth balance clamps is at least ``-E`` (the
  traditional and Roth arguments without the employer deposits and workplace Roth saving, which only add; the HSA
  clamp is not checkable from the ledger, named; the Roth clamps from the second year, the first year's opening Roth
  not being on the ledger, counted).
- S9 finite: balance, basis, current tax and shortfall are finite.
- S11 status and shortfall: the shortfall equals tax carried plus unpaid spending by hex; a Funded year's shortfall is
  at most 1e-9 plus ``E``; an Unfunded year's shortfall is the negative of its posted margin within ``E``. Unfunded
  years short by less than a cent are counted and named.
- S12 the forced withdrawal ``M`` is counted once (task cp5-h7-b), with ``W`` the traditional draw and ``C`` the
  conversion: (a) ``W`` is at least ``M``; (b) a request posted as 0 draws ``M`` and nothing more; (c) ``C`` is at most
  the opening traditional balance less ``W``; (d) ordinary income before Social Security is the year's other ordinary
  income and interest plus ``W`` and ``C``; (e) the cash available is the cash income plus the three draws; (f) the room
  below the conversion target subtracts ``M`` once, and with the second account order ``C`` and the draw above ``M`` fit
  in it; (g) what is left of the cash income, ``M`` and the other draws after tax and spending is saved once.

    PYTHONPATH=tools:tests python tests/engine_identities.py
"""

from __future__ import annotations

import math
import sys
from collections import Counter, defaultdict
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass, field
from typing import Any, NamedTuple
from unittest.mock import patch

from ledger_fields import Field
from risk_engine import annual
from risk_engine.ledger import (
    CASH_FLOW_CASH_BEFORE_PAYMENTS,
    CASH_FLOW_CASH_INCOME,
    CASH_FLOW_CURRENT_TAX,
    CASH_FLOW_ENDING_TAX_PAYABLE,
    CASH_FLOW_HSA_PAID,
    CASH_FLOW_OPENING_TAX_PAYABLE,
    CASH_FLOW_REQUIRED_SPENDING,
    CASH_FLOW_ROTH_AVAILABLE,
    CASH_FLOW_ROTH_CONTRIBUTION,
    CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION,
    CASH_FLOW_SPENDING_PAID,
    CASH_FLOW_TAXABLE_AVAILABLE,
    CASH_FLOW_TAXABLE_DEPOSIT,
    CASH_FLOW_TAX_PAID,
    CASH_FLOW_TRADITIONAL_AVAILABLE,
    CASH_FLOW_UNPAID_SPENDING,
    PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS,
    PROJECTION_CURRENT_YEAR_TAX,
    PROJECTION_ESSENTIAL_FUNDING_SHORTFALL,
    PROJECTION_FORCED_DISTRIBUTIONS,
    PROJECTION_QUALIFIED_DIVIDENDS,
    PROJECTION_REALIZED_GAIN_OR_LOSS,
    PROJECTION_ROTH_CONVERSION,
    PROJECTION_ROTH_WITHDRAWAL,
    PROJECTION_TAXABLE_ACCOUNT_INTEREST,
    PROJECTION_TAXABLE_BALANCE,
    PROJECTION_TAXABLE_BASIS_REMOVED,
    PROJECTION_TAXABLE_COST_BASIS,
    PROJECTION_TAXABLE_SAVINGS_DEPOSITED,
    PROJECTION_TAXABLE_WITHDRAWAL,
    PROJECTION_TOTAL_PORTFOLIO,
    PROJECTION_TRADITIONAL_WITHDRAWAL,
    ROTH_ACCESS_PRIMARY_CONVERSION,
    ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING,
    ROTH_ACCESS_PRIMARY_SAVINGS,
    ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING,
    ROTH_ACCESS_SPOUSE_CONVERSION,
    ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING,
    ROTH_ACCESS_SPOUSE_SAVINGS,
    ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING,
)
from risk_engine.allocation import allocation_facts
from risk_engine.annual import roth_layer_draws

IDENTITIES = ('S1', 'S2', 'S3', 'S4', 'S5', 'S6', 'S7', 'S8', 'S9', 'S11', 'S12')
POPULATIONS = ('recorded', 'constructed', 'paths', 'stress')
SHORT = 0.01
# The counts every report names, zero or not.
NAMED = ('negative-cash years', 'Unfunded years short by less than a cent', 'HSA clamps not checkable from the ledger',
         'Roth clamps of a first year not checked')
PAYING = 1e-9


class Asked(NamedTuple):
    """One year's funding question and answer: the cash and income asked with, the conversion target in that year's
    dollars plus the deduction, and the income that takes up room under it before any withdrawal."""

    cash: Any
    result: Any
    income: Any
    ceiling: float
    counted_income: float


@dataclass
class Report:
    """What the identities found: the checks made and the failures, by identity; the worst gap as a ratio of ``E``;
    the years checked by population; and the named counts (negative-cash years, sub-cent Unfunded years, the clamps
    not checkable)."""

    checks: Counter[str] = field(default_factory=Counter)
    failed: Counter[str] = field(default_factory=Counter)
    worst: dict[str, float] = field(default_factory=dict)
    years: Counter[str] = field(default_factory=Counter)
    named: Counter[str] = field(default_factory=lambda: Counter(dict.fromkeys(NAMED, 0)))
    first: list[str] = field(default_factory=list)

    @property
    def failures(self) -> int:
        """Every failed check."""
        return sum(self.failed.values())

    def summary(self) -> str:
        """One line a population, then each identity's checks, failures and worst ratio, then the named counts."""
        lines = [f'years by population: {dict(self.years)}']
        lines += [f'{name}: {self.checks[name]} checks, {self.failed[name]} failed, worst gap '
                  f'{self.worst.get(name, 0.0):.3g} E' for name in IDENTITIES]
        lines.append(f'named: {dict(sorted(self.named.items()))}')
        lines += [f'first failure: {line}' for line in self.first]
        return '\n'.join(lines)


def ulp(x: float) -> float:
    """``math.ulp`` of a finite number; a non-finite one is its own (S9 names it)."""
    return math.ulp(x) if math.isfinite(x) else x


class _Year:
    """One year's checks: each identity holds to within ``E`` or by hex, counted in the report."""

    def __init__(self, report: Report, name: str, scale: float) -> None:
        """Start a year's checks with its name and its largest operand."""
        self.report, self.name = report, name
        self.tolerance = 4 * ulp(abs(scale))

    def check(self, identity: str, held: bool, gap: float = 0.0, what: str = '') -> None:
        """Count one check; a failure is kept with its name, and the gap is kept as a ratio of ``E``."""
        report = self.report
        report.checks[identity] += 1
        if self.tolerance > 0 and math.isfinite(gap):
            report.worst[identity] = max(report.worst.get(identity, 0.0), abs(gap) / self.tolerance)
        if not held:
            report.failed[identity] += 1
            if len(report.first) < 10:
                report.first.append(f'{identity} {self.name}: {what} (gap {gap!r}, E {self.tolerance!r})')

    def near(self, identity: str, left: float, right: float, what: str) -> None:
        """``left`` equals ``right`` within ``E``."""
        gap = left - right
        self.check(identity, abs(gap) <= self.tolerance, gap, what)

    def at_least(self, identity: str, value: float, bound: float, what: str) -> None:
        """``value`` is at least ``bound - E``."""
        self.check(identity, value >= bound - self.tolerance, min(0.0, value - bound), what)

    def exact(self, identity: str, left: float, right: float, what: str) -> None:
        """``left`` equals ``right`` by hex."""
        self.check(identity, float(left).hex() == float(right).hex(), left - right, what)


def cell(row: Any, field: Field) -> float:
    """The value of one ledger field in an audited year, which keys it by its v1.7.0 column."""
    return float(row.audit[field.sheet][field.v170_column])


def closing_roth(row: Any) -> tuple[float, float, float, float]:
    """The year's closing Roth balances, the next year's opening, in the order of the Roth access layers' owners."""
    return (cell(row, ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING), cell(row, ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING),
            cell(row, ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING), cell(row, ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING))


def check_year(report: Report, name: str, asked: Asked, row: Any, opening_roth: Sequence[float] | None) -> None:
    """Hold one year's identities S2 to S9, S11 and S12."""
    cash, result = asked.cash, asked.result
    opening_tax_payable = cell(row, CASH_FLOW_OPENING_TAX_PAYABLE)
    current_tax = cell(row, CASH_FLOW_CURRENT_TAX)
    cash_income = cell(row, CASH_FLOW_CASH_INCOME)
    required_spending = cell(row, CASH_FLOW_REQUIRED_SPENDING)
    cash_before_payments = cell(row, CASH_FLOW_CASH_BEFORE_PAYMENTS)
    taxable_withdrawal = cell(row, PROJECTION_TAXABLE_WITHDRAWAL)
    traditional_withdrawal = cell(row, PROJECTION_TRADITIONAL_WITHDRAWAL)
    roth_withdrawal = cell(row, PROJECTION_ROTH_WITHDRAWAL)
    taxable_available = cell(row, CASH_FLOW_TAXABLE_AVAILABLE)
    traditional_available = cell(row, CASH_FLOW_TRADITIONAL_AVAILABLE)
    roth_available = cell(row, CASH_FLOW_ROTH_AVAILABLE)
    forced_distributions = cell(row, PROJECTION_FORCED_DISTRIBUTIONS)
    tax_paid = cell(row, CASH_FLOW_TAX_PAID)
    ending_tax_payable = cell(row, CASH_FLOW_ENDING_TAX_PAYABLE)
    spending_obligation_reconciliation = cell(row, CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION)
    hsa_paid = cell(row, CASH_FLOW_HSA_PAID)
    spending_paid = cell(row, CASH_FLOW_SPENDING_PAID)
    unpaid_spending = cell(row, CASH_FLOW_UNPAID_SPENDING)
    roth_contribution = cell(row, CASH_FLOW_ROTH_CONTRIBUTION)
    taxable_deposit = cell(row, CASH_FLOW_TAXABLE_DEPOSIT)
    taxable_basis_removed = cell(row, PROJECTION_TAXABLE_BASIS_REMOVED)
    basis_added_to_retained_investments = cell(row, PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS)
    realized_gain_or_loss = cell(row, PROJECTION_REALIZED_GAIN_OR_LOSS)
    taxable_balance = cell(row, PROJECTION_TAXABLE_BALANCE)
    taxable_cost_basis = cell(row, PROJECTION_TAXABLE_COST_BASIS)
    taxable_savings_deposited = cell(row, PROJECTION_TAXABLE_SAVINGS_DEPOSITED)
    qualified_dividends = cell(row, PROJECTION_QUALIFIED_DIVIDENDS)
    taxable_account_interest = cell(row, PROJECTION_TAXABLE_ACCOUNT_INTEREST)
    roth_conversion = cell(row, PROJECTION_ROTH_CONVERSION)
    primary_savings = cell(row, ROTH_ACCESS_PRIMARY_SAVINGS)
    spouse_savings = cell(row, ROTH_ACCESS_SPOUSE_SAVINGS)
    primary_conversion = cell(row, ROTH_ACCESS_PRIMARY_CONVERSION)
    spouse_conversion = cell(row, ROTH_ACCESS_SPOUSE_CONVERSION)
    total_portfolio = cell(row, PROJECTION_TOTAL_PORTFOLIO)
    current_year_tax = cell(row, PROJECTION_CURRENT_YEAR_TAX)
    essential_funding_shortfall = cell(row, PROJECTION_ESSENTIAL_FUNDING_SHORTFALL)
    capacity = allocation_facts(cash).capacity
    tax_due = opening_tax_payable + current_tax
    scale = max(abs(cash.taxable_available), abs(cash.opening_traditional), abs(cash.roth_available), abs(capacity),
                abs(cash_income), abs(required_spending), abs(cash_before_payments), abs(tax_due))
    year = _Year(report, name, scale)
    taxable, traditional, roth_draw = taxable_withdrawal, traditional_withdrawal, roth_withdrawal
    # S2 the draw split.
    for draw, access, what in ((taxable, taxable_available, 'taxable'),
                               (traditional, traditional_available, 'traditional'),
                               (roth_draw, roth_available, 'Roth')):
        year.at_least('S2', draw, 0.0, f'the {what} draw is negative')
        year.at_least('S2', access, draw, f'the {what} draw passes its access')
    posted = max(float(result.requested_draw), forced_distributions)
    year.near('S2', taxable + traditional + roth_draw, posted, 'the draws do not add to the request')
    # S3 the Roth layers.
    access = tuple(cash.roth_access)
    paid = roth_layer_draws(roth_draw, access)
    for layer, (amount, limit) in enumerate(zip(paid, access, strict=True), 1):
        year.at_least('S3', amount, 0.0, f'Roth layer {layer} is paid below 0')
        year.at_least('S3', limit, amount, f'Roth layer {layer} is paid past its access')
    year.near('S3', math.fsum(paid), roth_draw, 'the Roth layers do not add to the Roth draw')
    # S4 tax cash.
    paid_tax, carried = tax_paid, ending_tax_payable
    year.near('S4', paid_tax + carried, tax_due, 'tax paid and carried is not the tax due')
    year.at_least('S4', cash_before_payments, paid_tax, 'tax paid passes the cash available')
    year.at_least('S4', carried, 0.0, 'tax carried is negative')
    # S5 spending cash.
    year.near('S5', spending_obligation_reconciliation, 0.0,
              'the spending obligation reconciliation is not 0')
    due_spending = required_spending - hsa_paid
    year.near('S5', spending_paid + unpaid_spending, due_spending, 'spending paid and unpaid is not the spending due')
    # S6 cash closes.
    residual = cash_before_payments - paid_tax - spending_paid
    year.near('S6', cash_before_payments,
              paid_tax + spending_paid + roth_contribution + taxable_deposit + min(0.0, residual),
              'the cash available does not close')
    year.at_least('S6', paid_tax, min(0.0, tax_due), 'tax paid is below the negative tax due')
    year.at_least('S6', spending_paid, min(0.0, due_spending), 'spending paid is below the negative spending due')
    if residual < -year.tolerance:
        report.named['negative-cash years'] += 1
    # S7 the pooled brokerage account.
    basis = cash.opening_brokerage_basis if cash.opening_brokerage_basis is not None else 0.0
    removal, added = taxable_basis_removed, basis_added_to_retained_investments
    year.at_least('S7', removal, 0.0, 'the basis sold is negative')
    year.at_least('S7', basis, removal, 'the basis sold passes the opening basis')
    held = taxable_available - basis
    gain = realized_gain_or_loss
    year.at_least('S7', gain, min(0.0, held), 'the realized gain is below the gain held')
    year.at_least('S7', max(0.0, held), gain, 'the realized gain passes the gain held')
    if taxable_balance > 0:
        year.exact('S7', taxable_cost_basis, max(0, basis - removal) + added, 'the closing basis')
        year.exact('S7', added, taxable_savings_deposited + (qualified_dividends + taxable_account_interest),
                   'the basis added')
    else:
        year.exact('S7', taxable_cost_basis, 0.0, 'the closing basis of an empty account')
        year.exact('S7', added, 0.0, 'the basis added to an empty account')
    # S8 the account clamps.
    year.at_least('S8', taxable_available - taxable, 0.0, 'the taxable account is overdrawn')
    year.at_least('S8', cash.opening_traditional - traditional - roth_conversion, 0.0,
                  'the traditional account is overdrawn')
    report.named['HSA clamps not checkable from the ledger'] += 1
    if opening_roth is None:
        report.named['Roth clamps of a first year not checked'] += 1
    else:
        saved = (primary_savings, spouse_savings, 0.0, 0.0)
        converted = (primary_conversion, spouse_conversion, 0.0, 0.0)
        for owner, (opening, saving, conversion, draw) in enumerate(zip(opening_roth, saved, converted, paid,
                                                                        strict=True), 1):
            year.at_least('S8', opening + saving + conversion - draw, 0.0, f'Roth account {owner} is overdrawn')
    # S9 finite.
    year.check('S9', all(math.isfinite(float(value)) for value in (total_portfolio, taxable_cost_basis,
                                                                     current_year_tax, essential_funding_shortfall)),
               what='a balance, basis, tax or shortfall is not finite')
    # S11 status and shortfall.
    shortfall = essential_funding_shortfall
    year.exact('S11', shortfall, carried + unpaid_spending, 'the shortfall is not tax carried plus unpaid spending')
    if result.status == 'Funded':
        year.at_least('S11', PAYING, shortfall, 'a Funded year is short')
    else:
        year.near('S11', shortfall, -float(result.margin), 'an Unfunded year\'s shortfall is not its margin')
        if 0 < shortfall < SHORT:
            report.named['Unfunded years short by less than a cent'] += 1
    # S12 the forced withdrawal is counted once.
    forced, income = forced_distributions, asked.income
    year.at_least('S12', traditional, forced, 'a: the traditional draw is below the forced withdrawal')
    if result.requested_draw == 0:
        year.near('S12', taxable + traditional + roth_draw, forced, 'b: a request of 0 draws more than the forced withdrawal')
    year.at_least('S12', cash.opening_traditional - traditional, roth_conversion, 'c: the conversion passes what the draw left')
    year.near('S12', result.tax.ordinary_before_ss,
              income.ordinary_income + traditional + roth_conversion + taxable_account_interest,
              'd: ordinary income does not hold the draw and the conversion once')
    year.near('S12', cash_before_payments, cash_income + taxable + traditional + roth_draw, 'e: cash does not hold the draws once')
    year.near('S12', cash.headroom, max(0.0, asked.ceiling - (forced + asked.counted_income)),
              'f: the conversion room does not subtract the forced withdrawal once')
    if cash.order == 2:
        year.at_least('S12', max(0.0, cash.headroom - (traditional - forced)), roth_conversion, 'f: the conversion passes the room')
    year.near('S12', taxable_deposit + roth_contribution,
              max(0.0, cash_income + forced + (taxable + (traditional - forced) + roth_draw) - paid_tax - spending_paid),
              'g: what is left is not saved once')


def _questions(run: Callable[[], Any]) -> list[Asked]:
    """Run plans with the engine's funding solver watched; return each year's question and answer, in order."""
    asked: list[Asked] = []
    room: list[float] = [0.0, 0.0]
    original, advance = annual.solve_funding_recorded, annual.AnnualModel._advance

    def opened(model: Any, state: Any, period: Any, *rest: Any) -> Any:
        """Keep the year's conversion target and the income that counts against it, from the plan's own facts."""
        interest = state.taxable * model.inputs[65 if period.working else 66]
        room[:] = (model.inputs[49] * period.cpi + period.year_tax.federal_deduction,
                   period.other_income + interest + 0.85 * period.social_security)
        return advance(model, state, period, *rest)

    def watched(year_tax: Any, income: Any, cash: Any, **options: Any) -> Any:
        """Keep the question and the answer."""
        found = original(year_tax, income, cash, **options)
        asked.append(Asked(cash, found[0], income, room[0], room[1]))
        return found

    with patch.object(annual, 'solve_funding_recorded', watched), patch.object(annual.AnnualModel, '_advance', opened):
        run()
    if not asked:
        raise ValueError('No funding calls recorded for this run.')
    return asked


def check_path(report: Report, population: str, name: str, run: Callable[[], Any]) -> None:
    """Run one plan path and hold every year's identities, S1 first."""
    found: list[Any] = []

    def ran() -> None:
        """Run the path and keep its years."""
        found.extend(run().years)

    asked = _questions(ran)
    report.years[population] += len(found)
    report.checks['S1'] += 1
    if len(asked) != len(found):
        report.failed['S1'] += 1
        report.first.append(f'S1 {name}: {len(asked)} funding answers for {len(found)} years')
        return
    opening: Sequence[float] | None = None
    for question, row in zip(asked, found, strict=True):
        check_year(report, f'{name} {row.year}', question, row, opening)
        opening = closing_roth(row)


def plans(population: str) -> Iterator[tuple[str, Callable[[], Any]]]:
    """Each plan path of a population, by name, as a function that runs it audited."""
    if population == 'recorded':
        import python_baseline
        import python_baseline_model
        for household in python_baseline.households():
            def run(name: str = household.name) -> Any:
                """Run a recorded household's base plan."""
                model = python_baseline_model.model(python_baseline.read(name))
                return model.run(model.baseline_returns, audit=True)
            yield household.name, run
    elif population == 'constructed':
        import engine_fixture
        from risk_engine.annual import AnnualModel
        from risk_engine.facts import plan_facts
        households = engine_fixture.fixture_households()
        for name in engine_fixture.CONSTRUCTED:
            def run(inputs: Any = households[name]) -> Any:
                """Run a constructed household's base plan on the entered price path."""
                model = AnnualModel.from_facts(inputs, plan_facts(inputs))
                return model.run(model.baseline_returns, audit=True)
            yield name, run
    elif population == 'paths':
        import precision_moves
        for name in precision_moves.market_names('price_paths'):
            paths = list(_paths_of(name))
            for label, path in paths:
                yield f'{name} {label}', lambda path=path: path
    elif population == 'stress':
        import precision_moves
        for code, path in precision_moves.stress_paths():
            yield f'stress {code}', lambda path=path: path
    else:
        raise ValueError(f'No population {population!r}.')


def _paths_of(name: str) -> Iterator[tuple[str, Any]]:
    """A household's six price paths, already run (the questions are kept by the caller's watch)."""
    import precision_moves
    for label, path, _, _ in precision_moves.household_paths(name):
        yield label, path


def check_all(populations: Sequence[str] = POPULATIONS) -> Report:
    """Hold the identities on every year of each population."""
    report = Report()
    for population in populations:
        if population in ('paths', 'stress'):
            _check_runs(report, population)
            continue
        for name, run in plans(population):
            check_path(report, population, name, run)
    return report


def _check_runs(report: Report, population: str) -> None:
    """The market populations run their paths inside one watch, since a path's years are known only after it runs."""
    import precision_moves
    groups: list[tuple[str, Callable[[], Iterator[tuple[str, Any]]]]]
    if population == 'paths':
        groups = [(name, lambda name=name: _paths_of(name)) for name in precision_moves.market_names('price_paths')]
    else:
        groups = [('stress', lambda: ((f'stress {code}', path) for code, path in precision_moves.stress_paths()))]
    original = annual.AnnualModel.run

    def audited(model: Any, returns: Any, **options: Any) -> Any:
        """Run a path audited: the stress codes run unaudited in the release run, and the audit moves no figure."""
        return original(model, returns, **{**options, 'audit': True})

    for group, run in groups:
        found: list[tuple[str, Any]] = []
        with patch.object(annual.AnnualModel, 'run', audited):
            asked = _questions(lambda: found.extend(run()))
        years = sum(len(path.years) for _, path in found)
        base = len(asked) - years
        report.years[population] += years
        report.checks['S1'] += len(found)
        if base < 0:
            report.failed['S1'] += 1
            report.first.append(f'S1 {group}: {len(asked)} funding answers for {years} path years')
            continue
        report.named[f'{population}: funding answers of planning runs not on a path'] += base
        at = base
        for label, path in found:
            opening: Sequence[float] | None = None
            for row in path.years:
                check_year(report, f'{label} {row.year}', asked[at], row, opening)
                at += 1
                opening = closing_roth(row)


def by_population() -> dict[str, Report]:
    """One report a population."""
    return {population: check_all((population,)) for population in POPULATIONS}


if __name__ == '__main__':
    found = check_all(sys.argv[1:] or POPULATIONS)
    print(found.summary())
    raise SystemExit(1 if found.failures else 0)
