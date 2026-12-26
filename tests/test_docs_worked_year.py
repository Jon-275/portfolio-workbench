"""Task cp6-d1: the worked year of ``docs/model-methods.md`` shows what the engine calculates.

``worked_year.json`` lists each figure of the section "One year, step by step": its value, the text as printed, the table row
it stands in (none for a figure in a sentence) and where the engine holds it. ``FromTheEngine`` holds each value to the Python
engine's own run of the example plan. ``InTheGuide`` holds each printed text to its value and to its place in the guide.
``ByHand`` does the steps again from the printed texts alone, as a reader with a calculator would.

A source is the name of a ledger field, or ``input.<row>`` (an entry of Plan Inputs, by its row of ``Inputs``), ``law.<cell>``
(a published amount on ``Tax_Tables``), ``mix.<name>`` (the retirement mix) or ``v170.<field>`` (the record of v1.7.0).
``less`` names a second source of the worked year, taken from the first, and ``plus`` one added to it. After a rule change, print the figures with
``PYTHONPATH=tools:tests python tests/test_docs_worked_year.py --print``.
"""
from __future__ import annotations

import json
import re
import sys
import unittest
from decimal import Decimal
from functools import cache
from typing import Any

import policy_moves
import python_baseline as baseline
from risk_engine import ledger
from test_docs_figures import METHODS, ROOT, WORKED_YEAR, section

EXAMPLE, HEADING = 'texas-example', 'One year, step by step'
Figure = dict[str, Any]
CENT = Decimal('0.01')


@cache
def worked() -> dict[str, Any]:
    """Read the fixture: the year and its figures."""
    held: dict[str, Any] = json.loads((ROOT / WORKED_YEAR).read_text(encoding='utf-8'))
    return held


def mix(name: str) -> float:
    """Return a yearly rate of the brokerage account in retirement: its two yields, its return, and the parts of its growth."""
    model = policy_moves.priced('households', EXAMPLE).model
    held = model.plan_inputs
    of = {'interest': held.allocation.ordinary_yields, 'dividends': held.allocation.qualified_yields, 'return': held.allocation.means}
    if name in of:
        return sum(weight * rate for weight, rate in zip(held.allocation.retirement[0], of[name], strict=True))
    parts = {'before_fee': 1 + mix('return'), 'after_fee': 1 - held.values[131],
             'growth': 1 + model.baseline_returns[worked()['year'] - model.opening_year - 1][0]}
    return float(parts[name])


def recorded(field: str, year: int) -> float:
    """Return what v1.7.0 calculated for a ledger field, from the stored record of the example."""
    held = ledger.BY_NAME[field]
    rows = baseline.read(EXAMPLE)['ledger']['years']
    value = next(row for row in rows if row['year'] == year)['audit'][held.sheet][held.v170_column]
    return baseline.unnumber(value)


def engine(source: str, year: int) -> float:
    """Return the figure a source names, from the engine's run of the example plan."""
    plan = policy_moves.priced('households', EXAMPLE)
    kind, _, name = source.partition('.')
    if kind == 'input':
        return float(plan.model.plan_inputs.values[int(name)])
    if kind == 'law':
        return float(plan.model.plan_inputs.law[name])
    if kind == 'mix':
        return mix(name)
    return float(recorded(name, year) if kind == 'v170' else plan.ledger(source, year))


def calculated(figure: Figure) -> float:
    """Return a figure of the fixture as the engine calculates it."""
    year = worked()['year']
    less, plus = figure.get('less'), figure.get('plus')
    return engine(figure['source'], figure.get('year', year)) - (engine(less, year) if less else 0.0) + (engine(plus, year) if plus else 0.0)


def shown(value: Decimal | float, like: str) -> str:
    """Write a value the way a text is written: with its dollar or percent sign and its number of decimals."""
    places = len(like.rstrip('%').partition('.')[2])
    if like.endswith('%'):
        return f'{Decimal(value) * 100:,.{places}f}%'
    return f'{"$" if like.startswith("$") else ""}{value:,.{places}f}'


def rows(text: str) -> dict[str, str]:
    """Return the table rows of a section by their first cell. Two rows of one name are refused."""
    found: dict[str, str] = {}
    for line in text.splitlines():
        if line.startswith('| ') and not line.startswith('| ---'):
            name, _, rest = line[2:].partition(' | ')
            if name in found and name != 'Figure':
                raise AssertionError(f'Two rows of the worked year are named {name!r}.')
            found[name] = rest
    return found


def results() -> dict[str, Figure]:
    """Return the figure in the second column of each table row, by the row."""
    table = rows(section(METHODS, HEADING))
    return {figure['row']: figure for figure in worked()['figures']
            if figure['row'] and table[figure['row']].partition(' | ')[0] == figure['text']}


class FromTheEngine(unittest.TestCase):
    """The fixture is what the engine calculates."""

    def test_each_value_is_the_engines(self) -> None:
        """Each value, to every digit the fixture holds."""
        for figure in worked()['figures']:
            with self.subTest(figure['source'], text=figure['text']):
                self.assertEqual(shown(calculated(figure), figure['value']).replace(',', ''), figure['value'])

    def test_the_year_is_the_first_of_retirement_and_is_paid_with_one_whole_dollar_request(self) -> None:
        """What the text says of the year: its first of retirement, one account sold, no income, no tax of any kind and no credit."""
        plan, year = policy_moves.priced('households', EXAMPLE), worked()['year']
        for field, wanted in {
                'projection.primary_age': 60, 'projection.filing_status': 'Single', 'cash_flow.funding_status': 'Funded',
                'funding_detail.legal_kind': 'whole', 'projection.traditional_withdrawal': 0, 'projection.roth_withdrawal': 0,
                'projection.gross_wages': 0, 'projection.social_security': 0, 'cash_flow.cash_income': 0, 'projection.niit': 0,
                'projection.federal_ordinary_tax': 0, 'projection.federal_ltcg_tax': 0, 'projection.additional_federal_amt': 0,
                'projection.payroll_tax': 0, 'projection.state_income_tax': 0, 'projection.state_payroll_tax': 0,
                'healthcare.marketplace_tax_credit': 0}.items():
            with self.subTest(field):
                self.assertEqual(plan.ledger(field, year) or 0, wanted)
        self.assertGreater(plan.ledger('projection.gross_wages', year - 1), 0)

    def test_the_sentences_give_the_ages_and_years_of_the_plan(self) -> None:
        """The words around the tables name the example's own ages, order and years."""
        plan, year = policy_moves.priced('households', EXAMPLE), worked()['year']
        entry, opening = plan.model.plan_inputs.values, plan.model.opening_year
        published = int(plan.ledger('year_policy.federal_deduction_base_year', year))
        self.assertEqual(int(plan.ledger('year_policy.gains_floors_base_year', year)), published)
        text = section(METHODS, HEADING)
        for words in (f'who is {entry[8]} in {opening} and retires at {entry[10]}.', f'The year is **{year}**',
                      f'Social Security starts at {entry[45]},', f'withdrawal order **{entry[48]}**', f'multiply by 1.025, {year - opening} times.',
                      f'federal amounts are for {published}, so the indexed ones rise for the {year - published} years to {year}.',
                      *(f'{amount} for a single person in {published}, multiplied by 1.025, {year - published} times'
                        for amount in ('$16,600', '$51,050'))):
            with self.subTest(words):
                self.assertIn(words, text)


class InTheGuide(unittest.TestCase):
    """The guide prints what the fixture holds, in the place the fixture names."""

    def test_each_text_is_its_value(self) -> None:
        """The printed text is the value, rounded."""
        for figure in worked()['figures']:
            with self.subTest(figure['source'], text=figure['text']):
                self.assertEqual(shown(Decimal(figure['value']), figure['text']), figure['text'])

    def test_each_text_stands_in_its_row(self) -> None:
        """A figure of a table stands in its own row, and one of a sentence in the text around the tables."""
        text = section(METHODS, HEADING)
        table = rows(text)
        prose = '\n'.join(line for line in text.splitlines() if not line.startswith('|'))
        self.assertIn(str(worked()['year']), prose)
        for figure in worked()['figures']:
            with self.subTest(figure['source'], text=figure['text']):
                place = table[figure['row']] if figure['row'] else prose
                self.assertRegex(place, rf'(?<![\d.,$]){re.escape(figure["text"])}(?![\d%]|[.,]\d)')

    def test_two_sentences_give_the_figure_they_name(self) -> None:
        """The line of the method note ends at the need and the withdrawal, and the 0% band is named with its own top."""
        text = {row: figure['text'] for row, figure in results().items()}
        self.assertIn(f'reaches the need at {text["Need"]}, and the next whole dollar is {text["Withdrawal"]}.',
                      section(METHODS, 'How a withdrawal is found'))
        self.assertIn(f'the top of the 0% band, {text["Top of the 0% band"]}.', section(METHODS, HEADING))

    def test_each_row_has_its_result_in_the_fixture(self) -> None:
        """No row of the tables is left out of the fixture."""
        self.assertEqual(set(results()), set(rows(section(METHODS, HEADING))) - {'Figure'})


class ByHand(unittest.TestCase):
    """The steps lead from one printed figure to the next."""

    def test_a_calculator_gives_each_result(self) -> None:
        """Each result is within a cent of the sum the guide describes, done with the printed texts."""
        at = {row: Decimal(figure['text'].strip('$').replace(',', '')) for row, figure in results().items()}
        prices, keeps, growth = Decimal('1.025'), Decimal('0.9975'), Decimal('1.0587215625')
        stays = at['Stays invested']
        for row, wanted in {
                'Price index': prices ** 25, 'Spending': 42_000 * at['Price index'], 'Healthcare': 12_000 * at['Price index'],
                'Need before tax': at['Spending'] + at['Healthcare'], 'Withdrawal': at['Need before tax'].to_integral_value('ROUND_CEILING'),
                'Stays invested': at['Brokerage account at the start'] - at['Withdrawal'],
                'Cost basis in each dollar sold': at['Cost basis at the start'] / at['Brokerage account at the start'],
                'Gain on the sale': at['Withdrawal'] * (1 - at['Cost basis in each dollar sold']),
                'Interest': stays * Decimal('0.01925'), 'Qualified dividends': stays * Decimal('0.01085'),
                'Adjusted gross income': at['Gain on the sale'] + at['Interest'] + at['Qualified dividends'],
                'Standard deduction': 16_600 * prices ** 24, 'Income after the deduction': at['Adjusted gross income'] - at['Standard deduction'],
                'Top of the 0% band': 51_050 * prices ** 24, 'Need': at['Need before tax'] + at['Federal and state tax'],
                'Left over': at['Withdrawal'] - at['Need'], 'Brokerage account at the end': (stays + at['Left over']) * growth,
                'Traditional savings at the end': Decimal('597362.57') * growth, 'Roth savings at the end': Decimal('326338.75') * growth}.items():
            with self.subTest(row):
                self.assertLessEqual(abs(at[row] - wanted), CENT if at[row] > 2 else Decimal('0.0001'))
        self.assertEqual(growth, Decimal('1.061375') * keeps)

    def test_the_three_rules_of_the_year_hold(self) -> None:
        """Need, withdrawal and what is left over, from the values of the fixture; a dollar less does not pay."""
        value = {row: Decimal(figure['value']) for row, figure in results().items()}
        self.assertLessEqual(abs(value['Need'] - value['Spending'] - value['Healthcare'] - value['Federal and state tax']), Decimal('0.000002'))
        self.assertEqual(value['Withdrawal'], value['Need'].to_integral_value('ROUND_CEILING'))
        self.assertEqual(value['Left over'], value['Withdrawal'] - value['Need'])
        self.assertLess(value['Withdrawal'] - 1, value['Need'])

    def test_the_tax_is_zero_for_the_reason_given(self) -> None:
        """Interest is under the deduction, the rest is inside the 0% band, and the income is under both other thresholds."""
        value = {figure['source']: Decimal(figure['value']) for figure in worked()['figures'] if 'less' not in figure}
        income, deduction = value['projection.federal_agi'], value['projection.federal_standard_deduction']
        self.assertLess(value['projection.taxable_account_interest'], deduction)
        self.assertLess(income - deduction, value['year_policy.gains_floor_2'])
        self.assertLess(income, value['year_policy.niit_threshold'])
        self.assertLess(income, value['year_policy.amt_exemption'])
        self.assertEqual(value['projection.current_year_tax'], 0)


if __name__ == '__main__':
    if '--print' in sys.argv:
        for entry in worked()['figures']:
            print(entry['row'] or '(text)', entry['source'], shown(calculated(entry), entry['value']), entry['text'], sep=' | ')
    else:
        unittest.main()
