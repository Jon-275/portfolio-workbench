"""The years of the VBA funding harness's ``funding`` mode with ``count_years`` (unit K-5d), with Python's answers.

Design ``r3/design-k5.md`` sections 2.2, 3.1 to 3.3 and 5 (tests 1, 2, 4 and 9). A year is one funding question as
Python's engine asked it (``funding.solve_funding_counted``): its facts vector (K-4's transport), its Roth access
layers and its ``exact`` flag. VBA answers it with ``EngineFunding_Solve``: the input check, the passes, the
settlement and the posting. Python answers it here, on the same host in the same job, with each pass's walk traced
(``engine_funding_export.ran_walk``). No expected value is committed (parity rule 3).

``years.txt`` holds a ``count n`` line, a ``constants`` line (the closeness of the Roth layers' sum), then for each
year a ``year`` line (its ``exact`` flag, then its Roth access layers) and a ``quote`` line (the facts vector).
``expected.txt`` and ``actual.txt`` hold ledger lines ``pass item year field value`` of ``YEAR_FIELDS``: each pass's
walk under its pass number (1 or 2) as the walk modes write it, and the year's own answer under pass 0 (how it
ended, its passes, and when posted its status, request, lower request, convert flag and the posted quote's 40
fields). Year 0 holds the constants checked first. ``receipt_expected.txt`` holds the counts the receipt must give.

The populations (design 5): the 10,000 seeds of generator v4 (``seeded``), the regression cases (``regression``:
the kept seeds, the seeds each walk fix was found on and the end-state households), every recorded year
(``recorded``), the constructed years (``constructed``: the facts fixture's constructed households on the entered
price path, and ``schedule_cases.constructed``), the 312 price paths of the recorded households (``paths``) and the
Example's 33 stress codes (``stress``); and the year controls of ``reference/k5_controls.json``.
"""

from __future__ import annotations

import json
from collections import Counter
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass, replace
from functools import cache
from pathlib import Path
from typing import Any
from unittest.mock import patch

import engine_funding_export as export
import schedule_cases
from engine_fixture import Key, Manifest, encode, fixture_folder, write_ledger, write_manifest
from parity_fields import QUOTE_PLAIN_FIELDS, WALK_FIELDS, YEAR_FIELDS, fields_digest
from risk_engine import annual, funding, funding_direct
from risk_engine.funding_direct import DrawAboveCentLimit, WalkNeedsReview

# How a year ends (EngineFunding_Solve): posted, or the end of the pass that ended it.
YEAR_END = {'posted': 0, 'review': 1, 'refused': 2, 'fault': 3}
# EngineFunding's own faults: the input check (funding._check_inputs), a settlement that does not equal the walk's
# selection (R6), an exhaustion point the pass did not list and a selected request that is not legal (R2).
FUNDING_FAULTS = {'inputs': 20729, 'settlement': 20730, 'not listed': 20731, 'not legal': 20732}
INPUTS_MESSAGE = 'Funding requires finite cash and valid account and tax facts.'
# The receipt a year run writes, in order.
YEAR_RECEIPT = ('years', 'posted', 'funded', 'unfunded', 'review', 'refused', 'fault', 'second_passes', 'allowance',
                'not_ported', 'signed_zero', 'cent_limit')
POPULATIONS = ('seeded', 'regression', 'recorded', 'constructed', 'paths', 'stress', 'controls')
CONTROLS = Path(__file__).resolve().parent / 'reference' / 'k5_controls.json'
# The one household whose compared values may be subnormal (lead ruling 2026-12-18).
SIGNED_ZERO = 'constructed-signed-zero'


@dataclass(frozen=True)
class Year:
    """One funding question as Python's engine asked it, and Python's answer as the ledger values VBA must write.

    ``rows`` are ((pass, item, field number), value); ``end`` how the year ended; ``passes`` how many passes ran;
    ``status`` Funded or Unfunded when posted; ``allowance`` 1 when the posting paid inside the allowance;
    ``code`` the review rule, refusal or fault code."""

    name: str
    population: str
    exact: bool
    access: tuple[float, ...]
    vector: tuple[float, ...]
    rows: tuple[tuple[tuple[int, int, int], float], ...]
    end: str
    passes: int
    status: str = ''
    code: int = 0
    allowance: int = 0
    draw: float = 0.0
    lower: float = 0.0


class _VbaStops(Exception):
    """A pass VBA ends where Python goes on: a root VBA refuses (SignedZero), or owned brokerage or a state quote K-4
    does not port (NotPorted)."""

    def __init__(self, code: int) -> None:
        """Keep the refusal code."""
        super().__init__(code)
        self.code = code


def _field(name: str) -> int:
    """The 1-based place of a field of ``YEAR_FIELDS``."""
    return YEAR_FIELDS.index(name) + 1


def _flag(value: bool) -> float:
    """1.0 for True and 0.0 for False."""
    return 1.0 if value else 0.0


def solved(name: str, population: str, tax: Any, income: Any, cash: Any, exact: bool) -> Year:
    """Answer one funding question as Python's engine does, with each pass traced, as the rows VBA must write.

    A pass VBA refuses (owned brokerage or a state quote K-4 does not port as NotPorted, a root of its own as
    SignedZero) ends the year there, refused, whatever Python goes on to do: the refusal is counted and named, never
    compared as an answer. Owned brokerage is refused before anything else; a state VBA does not port (the Kansas
    candidate, the dated California credit) at the walk's first quote, after the capacity past 2^53 cents."""
    facts = funding.quote_facts(tax, income, cash)
    import engine_quote_fixture
    vector = tuple(engine_quote_fixture.flatten(facts))
    access = tuple(cash.roth_access)
    passes: list[tuple[Any, Exception | None, bool]] = []
    original = funding.walk

    def recording(facts_: Any, convert: bool, access_: tuple[float, ...] = (), *, keep_trace: bool = False) -> Any:
        """Walk one pass traced, keep it, and stop where VBA stops."""
        if facts_.ownership is not None:
            passes.append((None, None, convert))
            raise _VbaStops(export.WALK_REFUSALS['NotPorted'])
        ran, error, _ = export.ran_walk(original, facts_, convert, access_)
        if engine_quote_fixture.state_kind(facts_) == engine_quote_fixture.STATE_NOT_PORTED and \
                not isinstance(error, DrawAboveCentLimit):
            passes.append((None, None, convert))
            raise _VbaStops(export.WALK_REFUSALS['NotPorted'])
        passes.append((ran, error, convert))
        if ran.signed_zero:
            raise _VbaStops(export.WALK_REFUSALS['SignedZero'])
        if error is not None:
            raise error
        return ran.selection

    rows: list[tuple[tuple[int, int, int], float]] = []

    def put(name_: str, value: float) -> None:
        """Add one value of the year's own answer (pass 0, item 0)."""
        rows.append(((0, 0, _field(f'Solve!{name_}')), float(value)))

    result = None
    end, code = 'posted', 0
    with patch.object(funding, 'walk', recording):
        try:
            result, _ = funding.solve_funding_counted(tax, income, cash, exact=exact)
        except _VbaStops as stopped:
            end, code = 'refused', stopped.code
        except WalkNeedsReview as review:
            end, code = 'review', export.WALK_RULES[review.rule]
        except DrawAboveCentLimit:
            end, code = 'refused', export.WALK_REFUSALS['DrawAboveCentLimit']
        except ValueError as error:
            if not passes and str(error) == INPUTS_MESSAGE:
                end, code = 'fault', FUNDING_FAULTS['inputs']
            elif passes and passes[-1][1] is error:
                end, code = 'fault', export._fault_code(error)
            else:
                raise
    for number, (ran, error, convert) in enumerate(passes, 1):
        if ran is None:
            outcome = ((((0, _field('Walk!end')), float(export.WALK_END['refused'])),
                        ((0, _field('Walk!code')), float(export.WALK_REFUSALS['NotPorted'])),
                        ((0, _field('Walk!convert')), _flag(convert))))
        else:
            outcome = export.outcome_rows(ran, error, convert)
        rows += [((number, item, place), value) for (item, place), value in outcome]
    put('end', YEAR_END[end])
    put('code', code)
    put('passes', len(passes))
    if result is None:
        return Year(name, population, exact, access, vector, tuple(rows), end, len(passes), code=code)
    convert = passes[-1][2]
    status, answer, _ = engine_quote_fixture.expected_answer(facts, engine_quote_fixture.OP_PLAIN, convert, 0,
                                                              float(result.requested_draw))
    if status or answer[0] != float(result.margin):
        raise ValueError(f'{name}: the posted quote is not the quote at the posted request.')
    put('status', _flag(result.status == 'Funded'))
    put('requested', float(result.requested_draw))
    put('lower', float(result.lower_draw))
    put('convert', _flag(convert))
    for field_name, value in zip(QUOTE_PLAIN_FIELDS, answer, strict=True):
        put(field_name, value)
    allowance = passes[-1][0].walked.counters.paid_inside_the_allowance
    return Year(name, population, exact, access, vector, tuple(rows), end, len(passes), result.status, 0, allowance,
                float(result.requested_draw), float(result.lower_draw))


def _asked(run: Callable[[], Any]) -> list[tuple[Any, Any, Any, bool]]:
    """Run plans with the engine's funding solver watched; return each question it was asked, in order."""
    asked: list[tuple[Any, Any, Any, bool]] = []
    original = annual.solve_funding_recorded

    def watched(year_tax: Any, income: Any, cash: Any, **options: Any) -> Any:
        """Keep the question, then answer as the engine does."""
        asked.append((year_tax, income, cash, bool(options.get('exact', False))))
        return original(year_tax, income, cash, **options)

    with patch.object(annual, 'solve_funding_recorded', watched):
        run()
    if not asked:
        raise ValueError('No funding calls recorded for this run.')
    return asked


def seeded(first: int, count: int) -> tuple[list[Year], Counter[str]]:
    """The seeded cases of generator v4 from seed ``first``: each built case's year, and the unbuilt by reason."""
    import seeded_cases as seeds
    years: list[Year] = []
    unbuilt: Counter[str] = Counter()
    for seed in range(first, first + count):
        found = seeds.attempt(seed)
        if found.case is None:
            unbuilt[found.reason] += 1
            continue
        year = found.case.year
        years.append(solved(f'v4-{seed}', 'seeded', year.tax, year.income, year.cash, year.exact))
    return years, unbuilt


def regression() -> list[Year]:
    """The regression cases of design 5, test 2, by name: the kept seeds of ``walk_seeds.json``, the seeds each walk
    fix was found on (one, seed 5914, builds no case: counted by ``regression_names``), and every year of the five
    end-state households."""
    import seeded_cases as seeds
    kept = json.loads(export.SEEDS.read_text(encoding='utf-8'))
    years: list[Year] = []
    for entry in kept['seeds']:
        year = seeds.build(seeds.Recipe.from_json(entry['recipe'])).year
        years.append(solved(entry['name'], 'regression', year.tax, year.income, year.cash, year.exact))
    for seed in export.REGRESSION_SEEDS:
        case = seeds.generate(seed)
        if case is not None:
            years.append(solved(f'v4-{seed}', 'regression', case.year.tax, case.year.income, case.year.cash,
                                case.year.exact))
    for household in kept['controls']:
        for year in schedule_cases.years(household):
            years.append(solved(f'{household} {year.year}', 'regression', year.tax, year.income, year.cash, year.exact))
    return years


def regression_names() -> tuple[str, ...]:
    """The regression cases by name, in order: the kept seeds, the regression seeds that build, the end-state
    households."""
    import seeded_cases as seeds
    kept = json.loads(export.SEEDS.read_text(encoding='utf-8'))
    built = tuple(f'v4-{seed}' for seed in export.REGRESSION_SEEDS if seeds.generate(seed) is not None)
    return (*(entry['name'] for entry in kept['seeds']), *built, *kept['controls'])


def recorded() -> list[Year]:
    """Every recorded year, in recording order."""
    return [solved(f'{year.household} {year.year}', 'recorded', year.tax, year.income, year.cash, year.exact)
            for year in schedule_cases.all_years()]


@cache
def _constructed_questions() -> tuple[tuple[str, tuple[Any, Any, Any, bool]], ...]:
    """The funding questions of the facts fixture's constructed households on the entered price path, by name."""
    import engine_fixture
    from risk_engine.annual import AnnualModel
    from risk_engine.facts import plan_facts
    households = engine_fixture.fixture_households()
    found: list[tuple[str, tuple[Any, Any, Any, bool]]] = []
    for name in engine_fixture.CONSTRUCTED:
        inputs = households[name]

        count = 0

        def run(inputs: Any = inputs) -> None:
            """Run the plan's base path and record the actual number of posted years."""
            nonlocal count
            model = AnnualModel.from_facts(inputs, plan_facts(inputs))
            count = len(model.run(model.baseline_returns, audit=True).years)

        questions = _asked(run)
        if len(questions) != count:
            raise ValueError(f'{name}: {len(questions)} funding questions for {count} constructed years.')
        for question in questions:
            found.append((f'{name} {question[0].tax_year}', question))
    return tuple(found)


def constructed() -> list[Year]:
    """The constructed years: the facts fixture's constructed households on the entered price path, then the years of
    ``schedule_cases.constructed``."""
    years = [solved(name, 'constructed', *question) for name, question in _constructed_questions()]
    years += [solved(f'{year.household} {year.year}', 'constructed', year.tax, year.income, year.cash, year.exact)
              for year in schedule_cases.constructed()]
    return years


def paths() -> list[Year]:
    """Every year of the 312 price paths of the recorded households, by household, path and year."""
    import precision_moves
    years: list[Year] = []
    for name in precision_moves.market_names('price_paths'):
        labels: list[str] = []

        def run(name: str = name, labels: list[str] = labels) -> None:
            """Run the household's six price paths, keeping each path's label once a year."""
            for label, path, _, _ in precision_moves.household_paths(name):
                labels.extend(f'{name} {label}' for _ in path.years)

        questions = _asked(run)
        if len(questions) != len(labels):
            raise ValueError(f'{name}: {len(questions)} funding questions for {len(labels)} path years.')
        for label, question in zip(labels, questions, strict=True):
            years.append(solved(f'{label} {question[0].tax_year}', 'paths', *question))
    return years


def stress() -> list[Year]:
    """Every year of the Example's 33 stress codes (and the base path they are planned from, which runs first)."""
    import precision_moves
    codes: list[str] = []

    def run() -> None:
        """Run the stress codes, keeping each year's code."""
        for code, path in precision_moves.stress_paths():
            codes.extend(str(code) for _ in path.years)

    questions = _asked(run)
    base = len(questions) - len(codes)
    names = [f'stress base {question[0].tax_year}' for question in questions[:base]]
    names += [f'stress {code} {question[0].tax_year}' for code, question in zip(codes, questions[base:], strict=True)]
    return [solved(name, 'stress', *question) for name, question in zip(names, questions, strict=True)]


def controls() -> list[Year]:
    """The year controls of ``reference/k5_controls.json``, in its order, each built as its entry says."""
    entries = json.loads(CONTROLS.read_text(encoding='utf-8'))['years']
    return [solved(entry['name'], 'controls', *control_question(entry)) for entry in entries]


def number(value: float | str) -> float:
    """A number of the controls file: a JSON number, or a hex string for a double no decimal names briefly."""
    return float.fromhex(value) if isinstance(value, str) else float(value)


def control_walks() -> tuple[export.Walk, ...]:
    """The walk controls of ``reference/k5_controls.json``, in its order: each synthetic margin walked by Python and
    exported as a replay for the table mode, named as the entry names it."""
    import importlib
    import walk_synthetic as synthetic
    direct = importlib.import_module('test_risk_funding_direct')
    walks = []
    for entry in json.loads(CONTROLS.read_text(encoding='utf-8'))['walks']:
        if entry['margin'] == 'custom':
            cash = synthetic.with_capacity(number(entry['capacity']), mandatory=number(entry.get('mandatory', 0.0)))
            if 'required_spending' in entry:
                cash = replace(cash, required_spending=number(entry['required_spending']))
            margin = synthetic.Margin(knots=tuple(number(knot) for knot in entry['knots']),
                                      pieces=tuple(tuple(piece) for piece in entry['pieces']),
                                      owners=tuple(entry['owners']), jumps=tuple(entry['jumps']), cash=cash)
        else:
            build = getattr(direct, entry['margin'])
            margin = build(float(entry['shift'])) if 'shift' in entry else build()
        with synthetic.patched():
            facts = synthetic.facts(margin)
            ran, error, table = export.ran_walk(funding_direct.walk, facts, False, margin.access)
        walks.append(export.walk_of(entry['name'], ran, error, False,
                                    export.table_header(facts, False, margin.access), table))
    return tuple(walks)


def control_question(entry: dict[str, Any]) -> tuple[Any, Any, Any, bool]:
    """Build one year control's funding question from its entry: a recorded year with some cash facts set, and its
    required spending moved so the year is short by ``gap`` at the draw ``at`` (when the entry names them)."""
    source = next(year for year in schedule_cases.years(entry['household']) if year.year == entry['year'])
    cash = replace(source.cash, **{name: tuple(value) if isinstance(value, list) else value
                                   for name, value in entry.get('cash', {}).items()})
    income = replace(source.income, **entry.get('income', {}))
    if 'capacity' in entry:
        capacity = float(entry['capacity'])
        cash = replace(cash, traditional_available=capacity,
                       opening_traditional=max(source.cash.opening_traditional, capacity))
    if 'gap' in entry:
        at = float(entry['at'])
        margin = float(funding.quote_cash(funding.quote_facts(source.tax, income, cash), at, False).margin)
        cash = replace(cash, required_spending=float(cash.required_spending) + margin - float(entry['gap']))
    return source.tax, income, cash, bool(entry.get('exact', False))


def year_ledger(years: Sequence[Year]) -> dict[Key, float]:
    """Python's answers as ledger values ``pass item year field``; year 0 holds the constants checked first."""
    constant = _field('Walk!constant')
    rows: dict[Key, float] = {(0, item, 0, constant): value for item, value in enumerate(export.walk_constants(), 1)}
    for case, found in enumerate(years, 1):
        for (number, item, place), value in found.rows:
            rows[(number, item, case, place)] = value
    return rows


def year_receipt(years: Sequence[Year]) -> dict[str, int]:
    """The counts a year run's receipt gives, in ``YEAR_RECEIPT``'s order."""
    ends = Counter(found.end for found in years)
    codes = Counter(found.code for found in years if found.end == 'refused')
    return {'years': len(years), 'posted': ends['posted'],
            'funded': sum(found.status == 'Funded' for found in years),
            'unfunded': sum(found.status == 'Unfunded' for found in years), 'review': ends['review'],
            'refused': ends['refused'], 'fault': ends['fault'],
            'second_passes': sum(found.passes == 2 for found in years),
            'allowance': sum(found.allowance for found in years),
            'not_ported': codes[export.WALK_REFUSALS['NotPorted']],
            'signed_zero': codes[export.WALK_REFUSALS['SignedZero']],
            'cent_limit': codes[export.WALK_REFUSALS['DrawAboveCentLimit']]}


def stratum_of(year: Year) -> tuple[str, str, bool]:
    """The stratum (state quote, target, yielding) of a seeded year, from its seed (``seeded_cases.derive``)."""
    import seeded_cases as seeds
    spec = seeds.derive(int(year.name.split('-', 1)[1]))
    return spec.state, spec.target, spec.yielding


@dataclass(frozen=True)
class SeededSummary:
    """The seeded receipt's parts design 5, test 1 names beyond the year receipt: the years by stratum and outcome
    (funded, unfunded, refused, review, fault), and the walk totals over every pass Python walks for VBA."""

    by_stratum: tuple[tuple[tuple[str, str, bool, str], int], ...]
    near_ties: int
    moves_down: int
    largest_trace: int
    largest_priced_map: int

    def strata(self) -> set[tuple[str, str, bool]]:
        """The strata that hold a built year."""
        return {(state, target, yielding) for (state, target, yielding, _), _ in self.by_stratum}

    def refused_strata(self) -> dict[tuple[str, str, bool], int]:
        """The refused years by stratum."""
        return {(state, target, yielding): count for (state, target, yielding, outcome), count in self.by_stratum
                if outcome == 'refused'}

    def posted_in(self, stratum: tuple[str, str, bool]) -> int:
        """The posted years of one stratum."""
        return sum(count for (*key, outcome), count in self.by_stratum
                   if tuple(key) == stratum and outcome in ('funded', 'unfunded'))

    def walks(self) -> dict[str, int]:
        """The walk totals: near ties, moves down, the largest trace and the largest priced map."""
        return {'near_ties': self.near_ties, 'moves_down': self.moves_down, 'largest_trace': self.largest_trace,
                'largest_priced_map': self.largest_priced_map}

    def text(self) -> str:
        """The summary as printed lines: the tree, the walk totals, then each stratum's outcomes."""
        lines = [f'tree {tree_hash()}', f'walks {self.walks()}', f'strata {len(self.strata())}']
        by: dict[tuple[str, str, bool], dict[str, int]] = {}
        for (state, target, yielding, outcome), count in self.by_stratum:
            by.setdefault((state, target, yielding), {})[outcome] = count
        lines += [f'  {state} / {target} / {"yielding" if yielding else "not yielding"}: {outcomes}'
                  for (state, target, yielding), outcomes in sorted(by.items())]
        return '\n'.join(lines)


def seeded_summary(years: Sequence[Year]) -> SeededSummary:
    """Count seeded years by stratum and outcome, and total the walk counters of every pass Python walked for VBA.

    A pass walks each plain draw once (``_Pass.margin_at``), so its priced map holds ``plain_quotes`` draws."""
    counted: Counter[tuple[str, str, bool, str]] = Counter()
    fields = {name: _field(f'Walk!{name}') for name in ('near_ties', 'moves_down', 'trace', 'plain_quotes')}
    totals = {'near_ties': 0, 'moves_down': 0}
    largest = {'trace': 0, 'plain_quotes': 0}
    for year in years:
        outcome = year.status.lower() if year.end == 'posted' else year.end
        counted[(*stratum_of(year), outcome)] += 1
        rows = dict(year.rows)
        for number in range(1, year.passes + 1):
            for name in totals:
                totals[name] += int(rows.get((number, 0, fields[name]), 0.0))
            for name in largest:
                largest[name] = max(largest[name], int(rows.get((number, 0, fields[name]), 0.0)))
    return SeededSummary(tuple(sorted(counted.items())), totals['near_ties'], totals['moves_down'], largest['trace'],
                         largest['plain_quotes'])


def python_status_of_refused(years: Sequence[Year]) -> Counter[str]:
    """Python's own status of each seeded year VBA refuses: the year is built again and solved by Python whole."""
    import seeded_cases as seeds
    found: Counter[str] = Counter()
    for year in years:
        if year.end != 'refused':
            continue
        case = seeds.generate(int(year.name.split('-', 1)[1]))
        if case is None:
            raise ValueError(f'{year.name} builds no case again.')
        result, _ = funding.solve_funding_counted(case.year.tax, case.year.income, case.year.cash,
                                                  exact=case.year.exact)
        found[result.status] += 1
    return found


def tree_hash() -> str:
    """The git tree of the checkout the run reads, with '+changes' when its tools or tests differ from it."""
    import subprocess
    root = Path(__file__).resolve().parents[1]
    try:
        tree = subprocess.run(['git', 'rev-parse', 'HEAD^{tree}'], cwd=root, capture_output=True, text=True,
                              check=True).stdout.strip()
        dirty = subprocess.run(['git', 'status', '--porcelain', '--', 'tools', 'tests'], cwd=root,
                               capture_output=True, text=True, check=True).stdout.strip()
    except (OSError, subprocess.CalledProcessError):
        return 'unknown (no git checkout)'
    return tree + ('+changes' if dirty else '')


def _line(tag: str, values: Sequence[float]) -> str:
    """One line of ``years.txt``: its tag, its count of numbers, then each in the exact transport."""
    return f'{tag} {len(values)}' + ''.join(f' {encode(value)}' for value in values) + '\n'


def write_years(out: Path, years: Sequence[Year]) -> Manifest:
    """Write the manifest, ``years.txt``, ``expected.txt``, ``receipt_expected.txt`` and ``names.txt`` of a year run."""
    folder = fixture_folder(out)
    manifest = Manifest('funding', fields_digest(YEAR_FIELDS), {'years': len(years)})
    write_manifest(folder, manifest)
    lines = [f'count {len(years)}\n', _line('constants', (export.CLOSENESS,))]
    for found in years:
        lines.append(_line('year', (_flag(found.exact), *found.access)))
        lines.append(_line('quote', found.vector))
    (folder / 'years.txt').write_text(''.join(lines), encoding='ascii')
    write_ledger(folder / 'expected.txt', year_ledger(years))
    (folder / 'receipt_expected.txt').write_text(''.join(f'{name} {value}\n' for name, value in
                                                         year_receipt(years).items()), encoding='ascii')
    (folder / 'names.txt').write_text(''.join(f'{found.name}\n' for found in years), encoding='utf-8')
    return manifest


def subnormal_values(years: Sequence[Year]) -> Counter[tuple[str, str]]:
    """Python's subnormal values by household and field: the household is the year's name up to its last word."""
    from cell_numbers import is_subnormal
    found: Counter[tuple[str, str]] = Counter()
    for year in years:
        for (_, _, place), value in year.rows:
            if is_subnormal(value):
                found[(year.name.rsplit(' ', 1)[0], YEAR_FIELDS[place - 1])] += 1
    return found


def shard(years: Sequence[Year], text: str | None) -> list[Year]:
    """The years of shard ``k/n`` (every year whose place in the list is k - 1 modulo n); all of them for None."""
    if not text:
        return list(years)
    k, n = (int(part) for part in text.split('/'))
    if not 1 <= k <= n:
        raise ValueError(f'A shard is k/n with 1 <= k <= n, not {text!r}.')
    return [found for place, found in enumerate(years) if place % n == k - 1]


def walk_fields_kept() -> bool:
    """True when ``YEAR_FIELDS`` starts with the walk field list, so a pass's rows keep the walk modes' numbers."""
    return YEAR_FIELDS[:len(WALK_FIELDS)] == WALK_FIELDS


def by_population(name: str) -> Iterator[Year]:
    """The years of one population, built afresh."""
    builders: dict[str, Callable[[], list[Year]]] = {
        'regression': regression, 'recorded': recorded, 'constructed': constructed, 'paths': paths,
        'stress': stress, 'controls': controls}
    yield from builders[name]()
