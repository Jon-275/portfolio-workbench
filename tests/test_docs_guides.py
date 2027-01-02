"""The user guides describe the workbook this tree builds (cp6-u4).

- D1. A bold text of a guide is a text of the built workbook, a message of its macros, or a line of ``OTHER``.
- D2. The guides give the states of a result, the four buttons, the tab colors and the sheets as the build has them.
- D3. The list of what is not included names what page 6 of Summary names, and no guide says what is no longer true. One section
  alone gives times of a run, ``RUN_TIME`` of the risk guide, and each is the time in the table of the decision record.
- D4. ``guide_figures.json`` holds each figure of the guides. ``words`` is where it stands, and ``value`` is what its source gives.

The sources of a figure are those of ``test_docs_worked_year``, and: ``workbook`` (the value is a text of the workbook), ``hand``
(a sum of ``HAND``), ``start.N`` (what row N of Plan Inputs starts at for a couple), ``lesson`` (the small plan with a shortfall), ``risk``, ``stress`` and ``medical`` (the settings of the market
run) and ``market`` (the example's 1,000 pairs, which the Python engine prices here in about 15 seconds). No spreadsheet program starts.
"""
from __future__ import annotations

import json
import re
import unittest
from decimal import ROUND_HALF_UP, Decimal
from functools import cache
from statistics import median
from typing import Any

import cp4_gate as gate
import engine_candidate
import engine_context
import fund_list
import policy_moves
import test_policy_h4_1 as savings
from input_validation import OLDEST_CLAIM, YOUNGEST_CLAIM
from risk_engine.market import FIXED_STRESSES, path_model, path_specs
from risk_engine.market_batch import assumptions, planned_openings
from risk_engine.paths import Guardrail
from risk_engine.report import _outcome, _representative_trials
from start_here import EDUCATIONAL
from test_docs_figures import FIGURE, GUIDE_FIGURES, GUIDES, METHODS, ROOT, section
from test_docs_worked_year import engine, example
from test_sheet_layers import GROUPS, HIDDEN, ORDER
from vba_modules import ENGINE, sources
from workbook_formulas import FormulaView

FIT, MOVE = 'docs/use-cases/check-fit.md', 'docs/use-cases/move-a-plan.md'
START, MODEL, INPUTS, BUTTONS, RISK, SCHEDULES = (
    f'docs/{name}.md' for name in ('getting-started', 'model-guide', 'input-reference', 'macro-runner', 'risk-analysis', 'workbook-schedules'))
# What each group of tabs is called in the guide, by the group's name in ``test_sheet_layers``.
COLORS = {'enter': 'Blue', 'results': 'Navy', 'law': 'Brown', 'year by year': 'Slate', 'supporting data': 'Gray'}
# Bold texts that no cell or macro holds as they stand, by where they come from.
OTHER = {
    'a menu, a setting or a dialog of Excel': {
        'Automatic', 'File → Print → Active Sheets', 'Review → Unprotect Sheet',
        # The button of the question Excel asks when it opens a workbook with macros.
        'Enable Macros',
        # Read in the settings of Excel for Mac 16.118.1.
        'Excel → Preferences → Security', 'Disable all macros without notification', 'Disable all macros with notification'},
    'worked out by a formula of the sheet': {'Example plan · TX · Single'},
    'the start of a list item or a paragraph': {
        'Goal:', 'A shortfall.', 'A review.', 'Survivor planning.', 'Federal taxes.', 'Accounts.', 'Early withdrawals.', 'RMD start age.',
        'First, compare one year.', 'Then test it over the whole plan.', 'The Marketplace credit needs three things:',
        'State taxes.', 'Shortfalls and the HSA.', 'Roth 401(k) saving.', 'Social Security.', '401(k) contributions.', 'Employer match.', 'Wages of the year before.',
        'HSA contributions.', 'Roth IRA savings.', "Today's dollars:", 'Future dollars:', 'Joint:', 'Single:'},
    'a warning of the guides': {'Replace every example value in the later sections.', 'The workbook does not check the payment rate.'},
    'a term of the guides': {'first shortfall'},
}
# What the dialogs of the product can say, as far as the buttons guide quotes it. A text that only the test fixture of the macros reaches,
# such as one of ``EngineRunner.RequireReady``, does not belong here: read the caller before you add one.
MESSAGES = (
    'Calculation stopped.', 'Calculate the plan before the market results.', 'Calculate the plan and market results before requesting a path.',
    'The inputs changed during the run. Calculate again.', 'The plan changed.', 'The market assumptions changed.', 'First review on path',
    'Failed on', 'The results could not be written', 'A calculation is already running. Use Cancel to stop it.', 'The plan needs review.',
    'This is a fault in the workbook, not in your entries.', 'Calculation cancelled. The prior results are unchanged.', 'Comparison cancelled.',
    'No cells changed. Any previous batch remains in place.', 'Comparison stopped.', 'The workbook cannot calculate this case.',
    'Choose a plan with at least one projected year through age 125.')
# What the workbook no longer does, or what cannot be said of it.
TIME = r'\b\d+(?:\.\d+)? (?:seconds?|minutes?|hours?)\b'
GONE = (r'at least one cent', r'[Ee]ven one cent', r'Not used yet', r'Risk_Settings!?\.? ?A44', r'Fields marked', r'(?<!Plan )Inputs rows',
        TIME, r'fraction of a cent')
# The time a person needs for the second lesson. It is not the time of a run.
LESSON_TIME = 'Allow 10 minutes.'
# The one section that gives times of a run, and the section of the decision record they come from.
RUN_TIME, RECORD, RECORD_TIMES = 'Measured runtime', 'docs/decisions/engine-architecture.md', 'Market run times in Excel for Mac'
TEN_FUNDS = 'Market run times with ten funds'
HAND = {
    'deposit': 1000, 'rate': .05, 'other_rate': .03, 'at_25': 1000 * 1.05 ** 40, 'at_35': 1000 * 1.05 ** 30, 'apart': 1000 * (1.05 ** 40 - 1.05 ** 30),
    'raised': 6000, 'above': 1 - .9, 'pay': 80_000, 'raised_pay': 80_000 * 1.05, 'outcomes_100': 2 * 100 + 33, 'outcomes_1000': 2 * 1000 + 33,
    'none': 0, 'whole': 1, 'fixed_pension': sum(1.025 ** -year for year in range(1, 26)) / 25, 'real': .04, 'inflation': .025, 'nominal': 1.04 * 1.025 - 1, 'conversion': 10_000, 'conversion_today': 10_000 / 1.025 ** 20}
PAIRS = 1000
# The cells of the workbook that hold the educational statement.
STATED = (('Start Here', 'B23'), ('Fund_List', 'A2'), ('Summary', 'B32'))
Figure = dict[str, Any]


def plain(text: str) -> str:
    """Write a text with straight quotes, no code marks and single spaces."""
    return re.sub(r'\s+', ' ', text.replace('’', "'").replace('`', ''))


def guide(name: str) -> str:
    """Return a guide without its code blocks and link targets."""
    text = re.sub(r'```.*?```', '', (ROOT / name).read_text(encoding='utf-8'), flags=re.S)
    return re.sub(r'\]\([^)]*\)', ']', text)


def table(text: str, first: str) -> list[list[str]]:
    """Return the rows of the table whose first header is ``first``, without bold and code marks."""
    lines = text.splitlines()
    start = next(place for place, line in enumerate(lines) if line.startswith(f'| {first} |')) + 2
    rows = []
    for line in lines[start:]:
        if not line.startswith('|'):
            break
        rows.append([plain(cell.replace('**', '')).strip() for cell in line.strip('| ').split(' | ')])
    return rows


@cache
def held() -> str:
    """Return every text a person can meet: the cells, the literals of formulas, the buttons, the sheets and the macros' messages."""
    texts = [*ORDER, *(row[1] for row in engine_candidate.ACTIONS)]
    with FormulaView(gate.authored()) as view:
        for sheet in view.sheetnames:
            for cell in view.sheet(sheet).values():
                texts.extend(re.findall(r'"((?:[^"]|"")*)"', cell.formula) if cell.formula else [cell.value] if isinstance(cell.value, str) else [])
    for source in sources(ENGINE).values():
        code = '\n'.join(line for line in source.replace('" & _\n', '" & ').splitlines() if not line.lstrip().startswith("'"))
        texts.extend(re.findall(r'"([^"\n]*)"', re.sub(r'"\s*&\s*"', '', code)))
    return plain('\n'.join(texts).replace('\n', ' ¦ '))


def says(text: str) -> bool:
    """Say whether the workbook holds a text, as whole words."""
    return re.search(rf'(?<!\w){re.escape(plain(text))}(?!\w)', held()) is not None


@cache
def market() -> dict[str, float]:
    """Price the example's pairs and return what the risk guide quotes of them."""
    model = example().model
    inputs = model.plan_inputs
    specs = tuple(path_specs(inputs, assumptions(inputs), pairs=PAIRS))
    rule = {'guardrail': Guardrail(*inputs.risk.guardrail), 'planned_openings': planned_openings(inputs, model)}
    fixed, cuts = [], []
    for place in range(PAIRS):
        priced = path_model(inputs, specs[place])
        fixed.append(priced.run(specs[place].returns, audit=True))
        cuts.append(sum(year.real_cut > 0 for year in priced.run(specs[PAIRS + place].returns, audit=True, **rule).years))
    middle = _representative_trials([_outcome(path, code) for code, path in enumerate(fixed, 1)])[1][2]
    return {'paid': sum(path.first_failure_age is None for path in fixed), 'cut': sum(count > 0 for count in cuts), 'cut_years': median(cuts),
            'median': median(path.ending_balance_real for path in fixed), 'middle': fixed[middle - 1].ending_balance_real}


def small_plan(**changes: Any) -> policy_moves.Priced:
    """Price a person of 55 with no money, no wages and no rise in prices, to 57."""
    return savings.plan(savings.earner(55, 0, 0, r10=55, r53=57, **changes))


@cache
def lesson() -> policy_moves.Priced:
    """Price the plan of the guide: $100 a year to pay, and $2,000 of income at 56 only."""
    return small_plan(r37=100, r52=2000, r87=56, r88=56)


def calculated(figure: Figure) -> float:
    """Return a figure of the fixture as its source gives it."""
    kind, _, name = figure['source'].partition('.')
    risk = example().model.plan_inputs.risk
    if kind == 'hand':
        return HAND[name]
    if kind == 'start':
        with FormulaView(gate.authored()) as view:
            return float(view.cell('Plan Inputs', f'E{name}').value)
    if kind == 'market':
        return market()[name]
    if kind == 'lesson':
        field, year = {'unpaid': ('cash_flow.unpaid_spending', 2027), 'income': ('cash_flow.cash_income', 2028),
                       'left': ('projection.total_portfolio', 2029)}[name]
        return float(lesson().ledger(field, year))
    if kind == 'risk':
        _, cut, share = risk.guardrail
        return {'cut': cut, 'share': share, 'overall': cut * share}[name]
    if kind in ('stress', 'medical'):
        found = next(stress for stress in FIXED_STRESSES if stress.code == int(name))
        return float(found.medical_floor if kind == 'medical' else found.inflation or 0)
    return engine(figure['source'], figure.get('year', 2027))


def fixture() -> list[Figure]:
    """Read the figures of the guides."""
    return list(json.loads((ROOT / GUIDE_FIGURES).read_text(encoding='utf-8'))['figures'])


class Words(unittest.TestCase):
    """D1 and D3."""

    def test_each_bold_text_is_one_of_the_workbook(self) -> None:
        """A label that was renamed, or a message that is gone, stands here by name."""
        other = {plain(text) for texts in OTHER.values() for text in texts}
        used = set()
        for name in GUIDES:
            for bold in re.findall(r'\*\*(.+?)\*\*', guide(name)):
                text = plain(bold)
                if re.fullmatch(r'[$\d.,%–\- ]+(?: to \d+)?|[A-Z]{1,2}\d*(?:–[A-Z]{1,2}\d*)?', text):
                    continue    # a number, a cell or a run of columns
                used.add(text)
                with self.subTest(guide=name, bold=bold):
                    self.assertTrue(text in other or says(text), 'the workbook does not hold this text')
        self.assertEqual(sorted(other - used), [], 'OTHER lists a text no guide has')

    def test_no_guide_says_what_is_no_longer_true(self) -> None:
        """The old rule of a cent, sheets and marks that are gone, and a time for a run outside the one section that has them."""
        timed = section(RISK, RUN_TIME)
        for name in GUIDES:
            for gone in GONE:
                with self.subTest(guide=name, gone=gone):
                    text = guide(name)
                    if name == RISK:
                        self.assertEqual(text.count(timed), 1)
                        text = text.replace(timed, re.sub(TIME, '', timed))
                    text = text.replace('**', '').replace(LESSON_TIME, '')
                    self.assertIsNone(re.search(gone, text))

    def test_what_is_not_included_is_the_list_of_summary(self) -> None:
        """Each thing page 6 of Summary leaves out stands in the guide's list, which the page points to."""
        with FormulaView(gate.authored()) as view:
            page = view.cell('Summary', 'D192').value
        sentences = page.split('. ')
        listed = re.split(r', | and ', sentences[0])
        self.assertEqual(listed, ['Local', 'property', 'sales taxes', 'moves between states', 'life insurance', 'changes in state law'])
        text = section(FIT, 'What the workbook leaves out')
        for thing in (*listed, sentences[1]):
            with self.subTest(thing):
                self.assertIn(thing.lower(), text.lower())

    def test_claim_ages_and_import(self) -> None:
        """Other claim ages stop the plan, and an earlier plan is typed again."""
        text = guide(INPUTS)
        self.assertIn(f'must be a whole number from **{YOUNGEST_CLAIM} to {OLDEST_CLAIM}**.', text)
        self.assertIn('There is no import.', guide(MOVE))

    def test_calculate_plan_is_a_step(self) -> None:
        """Each guide in which a person changes an entry tells them to calculate."""
        for name in (START, 'docs/investing-early.md', INPUTS, RISK, *(name for name in GUIDES if name.startswith('docs/use-cases/') and name != FIT)):
            with self.subTest(name):
                self.assertRegex(guide(name), r'[Cc]hoose \*\*Calculate plan\*\*')


class RunTimes(unittest.TestCase):
    """D3: the times of a run are those of the decision record."""

    def test_the_table_is_the_record_in_whole_seconds(self) -> None:
        """Six states, single and joint. Where the record has several runs of a case, the guide gives the first."""
        record = (ROOT / RECORD).read_text(encoding='utf-8').split(f'### {RECORD_TIMES}\n')[1].split('\n##')[0]
        measured: dict[str, dict[str, str]] = {}
        for case, _, seconds, *_ in table(record, 'Case'):
            state, filing = case.rsplit(' ', 1)
            first = Decimal(re.match(r'[\d.]+', seconds)[0]).quantize(Decimal(1), ROUND_HALF_UP)
            measured.setdefault(state, {})[filing] = f'{first} seconds'
        self.assertEqual({state: set(times) for state, times in measured.items()},
                         {state: {'Single', 'Joint'} for state in ('Texas', 'Florida', 'Kansas', 'California', 'Oregon', 'Missouri')})
        part = section(RISK, RUN_TIME)
        self.assertEqual({row[0]: row[1:] for row in table(part, 'State')},
                         {state: [times['Single'], times['Joint']] for state, times in measured.items()})
        words = plain('\n'.join(line for line in part.splitlines() if not line.startswith('|')))
        self.assertIn('Your Mac may differ', words)
        mac = re.search(r'an (Apple .+?) with (\d+ GB) of memory, in (Excel for Mac [\d.]+)', plain(record))
        self.assertEqual([text for text in mac.groups() if text not in words], [])

    def test_the_times_outside_the_table_are_the_longest_with_ten_funds(self) -> None:
        """The guide and the website give the longest time of each plan, in whole seconds."""
        record = (ROOT / RECORD).read_text(encoding='utf-8').split(f'### {TEN_FUNDS}\n')[1]
        longest = {plan: f"{max(map(Decimal, re.findall(r'[0-9.]+', times))).quantize(Decimal(1), ROUND_HALF_UP)} seconds"
                   for plan, times, *_ in table(record, 'Plan')}
        words = plain('\n'.join(line for line in section(RISK, RUN_TIME).splitlines() if not line.startswith('|')))
        self.assertEqual(re.findall(TIME, words), [longest['Texas Single'], longest['Missouri Joint']])
        site = (ROOT / 'site/index.html').read_text(encoding='utf-8')
        for plan, time in longest.items():
            self.assertIn(f'about {time} for a {plan} plan', site)


class Tables(unittest.TestCase):
    """D2."""

    def test_the_states_of_a_result(self) -> None:
        """The table of the workbook guide has the line Summary shows for each state. The state itself stands on a hidden sheet only."""
        line = {**engine_context.RESULT_LINES, 'review': 'Needs review from and a year', 'invalid': engine_context.BANNERS['invalid']}
        self.assertEqual(set(line), set(engine_context.STATES))
        self.assertEqual({row[0] for row in table(guide(MODEL), 'The line says')}, set(line.values()))

    def test_the_buttons(self) -> None:
        """The four buttons, in the order they have on Summary."""
        self.assertEqual([row[0] for row in table(guide(BUTTONS), 'Button')], [row[1] for row in engine_candidate.ACTIONS])

    def test_the_messages(self) -> None:
        """The tables of messages and of Cancel quote exactly the listed messages, and the macros hold each."""
        rows = [line for line in section(BUTTONS, 'What the messages mean').splitlines() if line.startswith('| **')]
        quoted = {bold for row in rows for bold in re.findall(r'\*\*(.+?)\*\*', row.split(' | ')[0])}
        quoted |= set(re.findall(r'The message says \*\*(.+?)\*\*', section(BUTTONS, 'What Cancel keeps')))
        self.assertEqual(quoted, set(MESSAGES))
        self.assertEqual([message for message in MESSAGES if not says(message)], [])

    def test_the_start_ages_of_required_withdrawals(self) -> None:
        """The birth years and ages are those of the law block on Tax_Tables."""
        with FormulaView(gate.authored()) as view:
            law = {cell: view.cell('Tax_Tables', cell).value for cell in ('C521', 'D521', 'B522', 'D522', 'B523', 'C523', 'D523', 'B524', 'D524')}
        self.assertEqual(law['D522'], law['D523'])
        self.assertIn('{D521} if born in {C521} or earlier, {D522} if born from {B522} to {C523}, and {D524} if born in {B524} or later. '
                      'The age for people born in {B523} is an estimate'.format(**law), guide(INPUTS))

    def test_the_tab_colors(self) -> None:
        """Each color has its sheets. The hidden sheet is not named."""
        found = {row[0]: row[2].split(', ') for row in table(guide(MODEL), 'Tab color')}
        self.assertEqual(found, {color: [sheet for sheet in GROUPS[group][1] if sheet not in HIDDEN] for group, color in COLORS.items()})

    def test_every_sheet_after_appendix_is_explained(self) -> None:
        """Each sheet after Appendix has one row in the schedules guide, a hidden one in the list of those. The last three to see are named."""
        rows = [row[0] for row in (line.strip('| ').split(' | ') for line in guide(SCHEDULES).splitlines() if line.startswith('| '))]
        after = ORDER[ORDER.index('Appendix') + 1:]
        self.assertEqual({sheet: rows.count(sheet) for sheet in after}, dict.fromkeys(after, 1))
        self.assertEqual([row[0] for row in table(section(SCHEDULES, 'Hidden sheets'), 'Tab')], list(HIDDEN))
        last = [sheet for sheet in after if sheet not in HIDDEN][-3:]
        self.assertIn(', '.join(f'**{sheet}**' for sheet in last[:-1]) + f' and **{last[-1]}** are the last three', guide(SCHEDULES))


class Entries(unittest.TestCase):
    """The input guide has each entry of Plan Inputs, and the methods guide shows one fund return and one real return."""

    def test_each_entry_stands_once_with_its_row_and_unit(self) -> None:
        """The rows of the tables are the rows of the sheet, from the opening year to the last entry before the one-time expenses. An entry has a note in column G."""
        shown = [(int(row), plain(name.replace('**', '')), plain(unit)) for row, name, unit in
                 re.findall(r'^\| (\d+) \| (\*\*.+?\*\*) \| (.*?) \| .+ \|$', (ROOT / INPUTS).read_text(encoding='utf-8'), flags=re.M)]
        with FormulaView(gate.authored()) as view:
            texts = {(column, row): plain(str(view.cell('Plan Inputs', f'{column}{row}').value or '')) for column in 'ACG' for row in range(8, 130)}
        self.assertEqual(shown, [(row, texts['A', row], texts['C', row]) for row in range(8, 130) if texts['G', row]])

    def test_the_two_examples_of_a_return(self) -> None:
        """A return of 7.5% less a fee of 0.03%, and the same return without inflation of 2.5%."""
        text = guide(METHODS)
        self.assertIn(f'a return of 7.5% and a fee of 0.03% returns {(1.075 * (1 - .0003) - 1) * 100:.5f}%', text)
        self.assertIn(f'With a return of 7.5% and inflation of 2.5% it is {(1.075 / 1.025 - 1) * 100:.1f}%', text)


class StartingReturns(unittest.TestCase):
    """The methods guide gives the starting returns of Fund_List."""

    def test_each_page_gives_the_number_of_listed_funds(self) -> None:
        """A page that counts the listed US funds gives the number on Fund_List."""
        counted = {path.relative_to(ROOT).as_posix(): found for path in
                   (ROOT / 'README.md', ROOT / 'site/index.html', *sorted((ROOT / 'docs').glob('*.md')), *sorted((ROOT / 'docs/use-cases').glob('*.md')))
                   if (found := re.findall(r'\b(\d+) (?:low-cost )?US funds\b', path.read_text(encoding='utf-8')))}
        self.assertIn('docs/use-cases/choose-funds.md', counted)
        self.assertEqual({name: set(found) for name, found in counted.items()}, dict.fromkeys(counted, {str(len(fund_list.FUNDS))}))

    def test_each_type_of_fund_has_its_return(self) -> None:
        """The table holds each return once, and its words name every type that starts with it."""
        # Intermediate-term Treasuries start with the bond funds, so they stand in that row.
        named = {'stocks': 'stocks', 'property': 'property', 'bonds': 'bonds', 'Intermediate-term': 'bonds', 'Treasur': 'Treasur',
                 'T-bills': 'Treasur'}
        wanted: dict[str, set[str]] = {}
        for kind, rate in fund_list.RETURNS.items():
            word = next(name for part, name in named.items() if part in kind.replace('Global bonds', 'bonds'))
            wanted.setdefault(word, set()).add(f'{rate * 100:g}%')
        shown = {next(name for name in named.values() if name in words): {rate}
                 for words, rate in table((ROOT / METHODS).read_text(encoding='utf-8'), 'Type of fund')}
        self.assertEqual(shown, wanted)
        listed = (ROOT / METHODS).read_text(encoding='utf-8').lower()
        row = next(line for line in listed.splitlines() if line.startswith('| us, developed-market'))
        for kind in fund_list.RETURNS:
            if kind.endswith(' stocks'):
                self.assertIn(kind.removesuffix(' stocks').lower(), row)
        bonds = next(line for line in listed.splitlines() if line.startswith('| us bonds'))
        self.assertEqual([words for words in ('hedged global', 'international bonds', 'intermediate-term treasuries', '4.75%') if words not in bonds], [])
        bills = next(line for line in listed.splitlines() if line.startswith('| treasury bills'))
        self.assertEqual([words for words in ('short-term treasuries', '3.5%') if words not in bills], [])


class Statement(unittest.TestCase):
    """The educational statement has the same words everywhere a person can start."""

    def test_the_words_match_in_the_workbook_the_guides_and_the_website(self) -> None:
        """Start Here, the top of Fund_List and the foot of page 1 in the workbook; the README, the first guide and the website outside it."""
        with FormulaView(gate.authored()) as view:
            shown = {(sheet, address): view.cell(sheet, address).value for sheet, address in STATED}
        self.assertEqual(shown, dict.fromkeys(STATED, EDUCATIONAL))
        for page in ('README.md', START, 'site/index.html'):
            with self.subTest(page):
                text = re.sub(r'\s+', ' ', (ROOT / page).read_text(encoding='utf-8'))
                self.assertEqual(text.count(EDUCATIONAL), 1)


class Figures(unittest.TestCase):
    """D4."""

    def test_each_figure_stands_where_the_fixture_says(self) -> None:
        """Each entry is in its guide once, and with all of them taken out no figure is left."""
        for name in GUIDES:
            text, known = guide(name), set()
            for figure in (each for each in fixture() if each['guide'] == name):
                words, printed = figure['words'], figure['text']
                places = [match.start() for match in re.finditer(rf'(?<![\d.,]){re.escape(words)}', text)]
                with self.subTest(guide=name, words=words):
                    self.assertIn(printed, words)
                    self.assertTrue(places if figure.get('everywhere') else len(places) == 1, f'{len(places)} places')
                known |= {place + words.index(printed) for place in places}
            with self.subTest(guide=name):
                self.assertEqual([match[0] for match in FIGURE.finditer(text) if match.start() not in known], [])

    def test_each_value_is_what_its_source_gives(self) -> None:
        """The value to every digit the fixture has, and the printed text from the value."""
        for figure in fixture():
            value, text = figure['value'], figure['text']
            with self.subTest(guide=figure['guide'], words=figure['words']):
                if figure['source'] == 'workbook':
                    self.assertTrue(says(value), 'the workbook does not hold this text')
                    self.assertIn(re.sub('[%$]', '', text), value)
                    continue
                places = len(value.partition('.')[2])
                self.assertEqual(f'{calculated(figure):.{places}f}', value)
                if text[0].isdigit() or text[0] == '$':
                    printed = float(text.strip('$%').replace(',', '')) / (100 if text.endswith('%') else 1)
                    self.assertAlmostEqual(printed, float(value), delta=.5 if text.startswith('$') else 1e-9)

    def test_any_amount_is_a_shortfall(self) -> None:
        """Less than half a cent unpaid is a first shortfall, and the lesson keeps its first one after income repays it."""
        found = small_plan(r37=.004)
        self.assertEqual((found.ledger('funding_detail.short', 2027), found.ledger('cash_flow.unpaid_spending', 2027)), (1, .004))
        self.assertEqual([(lesson().ledger('funding_detail.short', year), lesson().ledger('cash_flow.unpaid_spending', year))
                          for year in (2027, 2028, 2029)], [(1, 100), (0, 0), (0, 0)])
        self.assertEqual(lesson().ledger('projection.primary_age', 2027), 55)


if __name__ == '__main__':
    unittest.main()
