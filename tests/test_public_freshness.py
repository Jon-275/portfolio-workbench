"""No old number looks current: one walk through the states of a packaged workbook (cp6-freshness).

States of the plan: none, current, stale, invalid, review. States of the market batch: missing, current, stale, invalid,
incomplete. A cancelled run is no state: it writes nothing, so the former batch keeps its own.

- F1. In any state but ``current``, each result figure on a report sheet is blank, and the banner and the first page of Summary
  name the state. A figure that comes back after a new calculation is the new one.
  The two market texts of a sheet with no banner, Risk Results!B3 and Risk_Settings!A43, show the banner's words themselves.
- F2. In ``review``, the banner and Summary name the review year and no report figure shows.
- F3. A changed entry makes the plan and the market batch stale, and calculating the plan alone does not renew the batch. A
  changed market setting makes the batch stale and leaves the plan current. The status of the last run then says so on
  Risk_Settings, and the message of that run is not shown.
- F4. A batch with a missing or altered part is ``incomplete``, says so and shows no figure.
- F5. A cancelled market run leaves the former batch: a stale one stays stale, and with its own setting back it is current again,
  with the figures and the time it was run with.
- F6. The cells of L07 follow F1: the result line, the two legal limits on Plan Inputs, and the sources of the Summary chart. Where
  the plan is not current a source is ``#N/A``, so that the chart draws nothing.

At every step the print area of Summary is B2:I192, so the result line prints, and every sheet is protected.

What other modules hold is not repeated. ``test_engine_product_state`` holds a stopped or restored plan, the grey ledgers and, by
``product_review``, every withheld cell and the years before a review that the engine itself reaches; here the walk types the
review year into a current plan. ``market_transaction`` holds each stored cell of a batch, ``test_engine_market_status`` each
reason for its state, and ``test_view_transaction`` the page of one path.

The walk needs LibreOffice and is skipped by name unless ``ENGINE_PARITY_REQUIRE_CALC=1``. It takes a plan of one projected year
and one pair of paths. Only Excel for Mac shows the drawn chart, a printed page and a click on Cancel.
"""
from __future__ import annotations

import os
from collections.abc import Mapping, Sequence
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import NamedTuple
from unittest import SkipTest, TestCase, main
from unittest.mock import patch

import calc_binary
import engine_candidate_workbook as candidate
import engine_parity as parity
import engine_state_calc as calc
import market_transaction as market
import test_summary_assumptions as summary
from engine_candidate import SHOWN_BANNERS
from engine_fixture import encode
from input_order import ROWS

# The same short list is read at each step. A chart source is told from a report cell by its sheet, Report_Data.
STATES = ('Engine_State!B2', 'Risk_Data!Z1')
BANNERS = tuple(f'{sheet}!B1' for sheet in SHOWN_BANNERS)
LINE = 'Summary!B4'
LIMITS = ('Plan Inputs!H32', 'Plan Inputs!H34')
BALANCE = 'Summary!B12'
PLAN_FIGURES = (BALANCE, 'Planning Metrics!B29', *(f'Annual Detail!{column}7' for column in 'BCDEFGHIJ'), 'Report_Data!AE3', *LIMITS)
MARKET_FIGURES = ('Risk Results!B7', 'Report_Data!AF3')
MARKET_TEXTS = ('Summary!F13', 'Risk Results!B3', 'Risk_Settings!A43', 'Risk_Settings!A44')
CELLS = (*STATES, *BANNERS, LINE, *PLAN_FIGURES, *MARKET_FIGURES, *MARKET_TEXTS)
SHEETS, PRINTED = 'protected', 'printed'
L07 = (LINE, *LIMITS, 'Report_Data!AE3', 'Report_Data!AF3')

REVIEW_YEAR = 2027
BANNER = {
    'none': 'Calculate the plan.',
    'current': '',
    'stale': 'Results are out of date. Calculate.',
    'invalid': summary.INVALID_BANNER,
    'review': f'The plan needs review from {REVIEW_YEAR} (StepBudget). Later years are not shown.',
}
# What the four market texts say of each batch while the plan is current. The last two are the status and the message of the last run.
SAID = {
    'missing': ('Run market risk', 'Market risk has not been run. Run market risk to include results.', 'No completed workbook run', ''),
    'stale': ('Refresh market risk', 'Risk results are out of date. Run market risk to update them.', 'Out of date. Choose Run market risk.', ''),
    'incomplete': ('Run incomplete', 'The risk run is incomplete. Run it again.', 'The risk run is incomplete. Run it again.', ''),
    'invalid': ('Review risk settings', *('Risk results are unavailable. Review the plan and risk assumptions.',) * 2, ''),
    'current': ('Paid all modeled costs on time (*', 'Scenario *', 'complete', 'Updated *'),
}
# A market setting that is not accepted is named in place of the message of the last run.
REFUSED = {'setting refused': 'Review risk assumptions'}
CANCELLED = 'cancelled|Cancelled after path 1.'
KEPT = 'No cells changed. Any previous batch remains in place.'


class Step(NamedTuple):
    """What a person does, the two states it must leave, the invariant it is for and an earlier step it must look like."""

    tag: str
    does: tuple[str, ...]
    plan: str
    batch: str
    rule: str = 'F1'
    same: str = ''


def brokerage(amount: float) -> str:
    """Return the command that types the taxable brokerage balance into Plan Inputs."""
    return f'plan 4 {ROWS[25]} n {encode(amount)}'


WALK = (
    Step('opened', (), 'none', 'missing'),
    Step('calculated', ('call CalculatePlan',), 'current', 'missing'),
    Step('first batch', ('call CalculateMarket',), 'current', 'current'),
    Step('entry changed', (brokerage(400000.0), 'save stale.xlsx'), 'stale', 'stale', 'F3'),
    Step('entry refused', (brokerage(1000000000001.0),), 'invalid', 'invalid'),
    Step('calculated again', (brokerage(400000.0), 'call CalculatePlan'), 'current', 'stale', 'F3'),
    Step('second batch', ('call CalculateMarket',), 'current', 'current'),
    Step('setting changed', (market.EDIT,), 'current', 'stale', 'F3'),
    Step('run cancelled', ('run 103 2',), 'current', 'stale', 'F5', 'setting changed'),
    Step('setting back', (market.UNDO,), 'current', 'current', 'F5', 'second batch'),
    Step('setting refused', (calc.command(('set', 'Risk_Settings', 'B30', -1)),), 'current', 'invalid', 'F3'),
    Step('trial altered', (market.UNDO, calc.command(('text', 'Risk_Trials', 'B9', 'another run')),), 'current', 'incomplete', 'F4'),
    Step('review', (calc.command(('text', 'Engine_State', 'B7', 'StepBudget')),
                    calc.command(('set', 'Engine_State', 'B6', REVIEW_YEAR))), 'review', 'stale', 'F2'),
    Step('stale copy opened', ('open stale.xlsx',), 'stale', 'stale', 'F1', 'entry changed'),
)
Look = dict[str, str]

DRIVER = '''
' Log what a person sees in each named cell, then the protection of the sheets and the print area of Summary.
Private Sub LookAt(ByRef words() As String)
    Dim place() As String
    Dim flags As String
    Dim area As Variant
    Dim k As Long
    For k = 2 To UBound(words)
        place = Split(Replace(words(k), "~", " "), "!")
        LogLine "look|" & words(1) & "|" & place(0) & "!" & place(1) & "|" & _
            Plain(mDocument.Sheets.getByName(place(0)).getCellRangeByName(place(1)).getCellByPosition(0, 0).getString())
    Next k
    For k = 0 To mDocument.Sheets.getCount() - 1
        flags = flags & Abs(mDocument.Sheets.getByIndex(k).isProtected())
    Next k
    LogLine "look|" & words(1) & "|protected|" & flags
    area = mDocument.Sheets.getByName("Summary").getPrintAreas()
    LogLine "look|" & words(1) & "|printed|" & (UBound(area) + 1) & " " & area(0).StartColumn & " " & area(0).StartRow & " " & _
        area(0).EndColumn & " " & area(0).EndRow
End Sub

' The log is ASCII, so any other character is a question mark.
Private Function Plain(ByVal text As String) As String
    Dim k As Long
    For k = 1 To Len(text)
        If Asc(Mid(text, k, 1)) > 127 Or Asc(Mid(text, k, 1)) < 32 Then Mid(text, k, 1) = "?"
    Next k
    Plain = text
End Function

' Close the workbook and open a saved copy, without its macros. Calculate it as Excel does on opening.
Private Sub OpenSaved(ByVal fileName As String)
    Dim options(0 To 1) As New com.sun.star.beans.PropertyValue
    options(0).Name = "Hidden"
    options(0).Value = True
    options(1).Name = "MacroExecutionMode"
    options(1).Value = 0
    mDocument.close(True)
    mDocument = StarDesktop.loadComponentFromURL(ConvertToURL(mFolder & "/" & fileName), "_blank", 0, options())
    mDocument.calculateAll()
End Sub
'''


def commands() -> list[str]:
    """Return the driver's commands: each step, then the short list."""
    cells = ' '.join(cell.replace(' ', '~') for cell in CELLS)
    return [row for step in WALK for row in (*step.does, f'look {step.tag.replace(" ", "~")} {cells}')]


def instrument(driver: str) -> str:
    """Add the two commands of this walk to the state driver."""
    mark = '        Case "run"'
    if driver.count(mark) != 1:
        raise ValueError('Unexpected state driver.')
    return driver.replace(mark, '        Case "look"\n            LookAt words\n        Case "open"\n            OpenSaved words(1)\n' + mark) + DRIVER


def walk(book: Path, folder: Path, driver: str) -> tuple[list[str], dict[str, Look], float]:
    """Walk a copy of the workbook through every step. Return how each run ended, what each step shows and the seconds taken."""
    market.plan_copy(book, folder / 'plan.xlsm')
    created = parity.create_profile(folder / 'profile')
    if created.status != 'done':
        raise ValueError(created)
    (folder / 'driver.bas').write_text(driver, encoding='ascii')
    with patch.object(calc, 'DRIVER', folder / 'driver.bas'):
        calc_binary.install(folder / 'profile', market=True)
    result = calc.run_commands(folder / 'profile', folder / 'plan.xlsm', folder / 'run', commands(), limit=1800)
    if result.outcome.status != 'done':
        raise ValueError(result)
    looks: dict[str, Look] = {}
    for row in result.results:
        if row.startswith('look|'):
            _, tag, cell, text = row.split('|', 3)
            looks.setdefault(tag.replace('~', ' '), {})[cell] = text
    return [row for row in result.results if row.startswith(('call ', 'run '))], looks, result.outcome.seconds


def expected(step: Step) -> Look:
    """Return what each cell must say at a step. ``*`` ends a text whose figures the workbook adds."""
    current, line = step.plan == 'current', summary.RESULT[step.plan].replace('2051', str(REVIEW_YEAR))
    look = {STATES[0]: step.plan, STATES[1]: step.batch, **dict.fromkeys(BANNERS, BANNER[step.plan]), LINE: line}
    for cell in PLAN_FIGURES:
        look[cell] = '*' if current else '#N/A' if cell.startswith('Report_Data') else ''
    for cell in MARKET_FIGURES:
        look[cell] = '*' if current and step.batch == 'current' else '#N/A' if cell.startswith('Report_Data') and not current else ''
    banner = BANNER[step.plan]
    look |= dict(zip(MARKET_TEXTS, SAID[step.batch] if current else ('', banner, banner, ''), strict=True))
    look[MARKET_TEXTS[-1]] = REFUSED.get(step.tag, look[MARKET_TEXTS[-1]])
    return look | {PRINTED: '1 1 1 8 191'}


def fits(want: str, found: str) -> bool:
    """Say whether a cell shows what it must. A figure is a text that is neither empty nor an error."""
    if not want.endswith('*'):
        return found == want
    return found.startswith(want[:-1]) and len(found) >= len(want) and '#' not in found and 'Err:' not in found


def findings(ends: Sequence[str], looks: Mapping[str, Look]) -> list[str]:
    """Return every way in which a walk breaks an invariant, each with the invariant, the step and the cell."""
    found = []
    runs = iter(ends)
    for step in WALK:
        for action in (row for row in step.does if row.startswith(('call ', 'run '))):
            end = next(runs, '').partition(' -> ')[2]
            if not (end.startswith(CANCELLED) and end.endswith(KEPT) if action.startswith('run') else end.startswith('done|')):
                found.append(f'{step.rule} {step.tag}: {action} ended with {end!r}')
        look = looks.get(step.tag, {})
        for cell, want in expected(step).items():
            if not fits(want, look.get(cell, 'not read')):
                rule = step.rule
                if cell not in STATES and rule in ('F1', 'F3'):
                    rule = 'F6' if cell in L07 else 'F1'
                found.append(f'{rule} {step.tag}: {cell} shows {look.get(cell, "not read")!r}, not {want!r}')
        if '1' not in look.get(SHEETS, '') or '0' in look[SHEETS]:
            found.append(f'F1 {step.tag}: a sheet is not protected ({look.get(SHEETS)})')
        for cell, text in look.items() if step.same else ():
            if text != looks[step.same].get(cell):
                found.append(f'{step.rule} {step.tag}: {cell} shows {text!r}, and at "{step.same}" {looks[step.same].get(cell)!r}')
    if looks['calculated'][BALANCE] == looks['calculated again'][BALANCE]:
        found.append(f'F1 calculated again: {BALANCE} still shows the figure of the former entry')
    return found


class Judge(TestCase):
    """The findings themselves, with no spreadsheet program."""

    def honest(self) -> tuple[list[str], dict[str, Look]]:
        """Return a walk that keeps every invariant."""
        ends = [f'{row} -> ' + (f'{CANCELLED} {KEPT}' if row.startswith('run') else 'done|')
                for step in WALK for row in step.does if row.startswith(('call ', 'run '))]
        looks = {step.tag: {cell: want.replace('*', '$1') for cell, want in expected(step).items()} | {SHEETS: '111'} for step in WALK}
        for tag in ('calculated again', 'second batch', 'setting changed', 'run cancelled', 'setting back', 'setting refused', 'trial altered'):
            looks[tag][BALANCE] = '$2'
        return ends, looks

    def test_each_fault_is_named(self) -> None:
        """An honest walk has no finding. One old or missing text gives a finding of its invariant at its step."""
        self.assertEqual(findings(*self.honest()), [])
        for rule, tag, cell, text in (
                ('F1', 'entry changed', BALANCE, '$1'), ('F1', 'entry refused', 'Annual Detail!J7', '$1'),
                ('F1', 'opened', 'Projection!B1', ''), ('F1', 'calculated again', BALANCE, '$1'),
                ('F1', 'stale copy opened', 'Planning Metrics!B29', '$1'), ('F1', 'entry refused', SHEETS, '101'),
                ('F2', 'review', LINE, summary.RESULT['current']), ('F2', 'review', 'Annual Detail!J7', '$1'),
                ('F1', 'stale copy opened', 'Risk Results!B3', ''), ('F1', 'entry changed', 'Risk_Settings!A43', 'complete'),
                ('F1', 'setting changed', 'Risk_Settings!A43', 'complete'), ('F1', 'calculated again', 'Risk_Settings!A44', 'Updated 1'),
                ('F1', 'setting refused', 'Risk_Settings!A43', 'complete'), ('F1', 'opened', 'Risk Results!B3', ''),
                ('F4', 'trial altered', 'Risk_Settings!A43', 'complete'), ('F5', 'run cancelled', 'Risk_Settings!A43', 'cancelled'),
                ('F3', 'setting changed', STATES[0], 'stale'), ('F3', 'calculated again', STATES[1], 'current'),
                ('F1', 'calculated again', 'Risk Results!B7', '100%'),
                ('F4', 'trial altered', 'Risk Results!B7', '100%'), ('F4', 'trial altered', 'Risk Results!B3', 'Scenario 1'),
                ('F5', 'run cancelled', STATES[1], 'missing'), ('F5', 'setting back', 'Risk Results!B3', 'Scenario 2'),
                ('F6', 'entry refused', LIMITS[0], '2027 limit'), ('F6', 'opened', 'Report_Data!AE3', '0'), ('F6', 'opened', LINE, '')):
            with self.subTest(rule=rule, tag=tag, cell=cell):
                ends, looks = self.honest()
                looks[tag][cell] = text
                said = findings(ends, looks)
                # A later step that must look like this one can add a finding of its own.
                self.assertTrue(said and said[0].startswith(f'{rule} {tag}: '), said)
        ends, looks = self.honest()
        ends[ends.index(next(row for row in ends if row.startswith('run')))] = 'run 103 2 -> done|'
        self.assertEqual(findings(ends, looks), ["F5 run cancelled: run 103 2 ended with 'done|'"])


class Freshness(TestCase):
    """F1 to F6 on one packaged build, in one session of LibreOffice."""

    def test_no_old_number_looks_current(self) -> None:
        if os.environ.get('ENGINE_PARITY_REQUIRE_CALC') != '1':
            raise SkipTest('The walk through the live states requires ENGINE_PARITY_REQUIRE_CALC=1')
        with TemporaryDirectory(prefix='fresh-') as scratch:
            ends, looks, seconds = walk(candidate.candidate(), Path(scratch).resolve(), instrument(calc.DRIVER.read_text('ascii')))
        print(f'\n{len(looks)} steps, {len(CELLS)} cells each, {seconds:.0f} s')
        self.assertEqual(findings(ends, looks), [])


if __name__ == '__main__':
    main()
