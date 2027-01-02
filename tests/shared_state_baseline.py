"""The recorded annual figures of all six states, and how they are compared.

The records are the v1.7.0 release build recalculated in LibreOffice for scenario slot 3. They are
a regression oracle: they show that later changes leave these figures unchanged, not that the
figures are right. No build can record a case again: the formula model that produced them is gone
(cutover unit K9-5). An existing file is never overwritten.
"""

from __future__ import annotations

import gzip
import json
import math
import os
from collections.abc import Mapping
from dataclasses import dataclass
from hashlib import sha256
from pathlib import Path
from shutil import which
from subprocess import run
from sys import executable
from typing import Any

import fund_overlay
import input_order
from irmaa_history import HISTORY
from workbook_recalc import recalculate
from xlsx_acceptance import prepare_xlsx


ROOT = Path(__file__).resolve().parents[1]
BASELINE = ROOT / 'tests' / 'golden' / 'shared_state_v170'
SPEC = ROOT / 'docs' / 'development' / 'six-state-mac-release-spec.json'
OPTION = '--test-ordered-state-catalog-runtime'
SHEETS = ('Projection', 'Cash_Flow', 'Healthcare', 'Roth_Access')
SOFFICE = os.environ.get('SOFFICE_BIN') or which('soffice')
ABSOLUTE = 1e-7
ULPS = 8

Value = float | str
Sheets = dict[str, dict[str, Value]]


def zero_returns(column: str, *, joint: bool, opening: int) -> dict[str, object]:
    """Return a confirmed income of 0 on both past returns, by the ``Inputs`` address of a scenario's column.

    v1.7.0 asked a plan with yearly budgets for no past return and tested an income of 0. Since task cp5-h5b such a plan enters
    the returns when someone has Medicare in its first two years, and with this 0 it keeps the figures recorded for it.
    """
    status = 'MFJ' if joint else 'Single'
    return {f'{column}{row}': value for entry in HISTORY
            for row, value in ((entry.magi, 0), (entry.status, status), (entry.year, opening + entry.year_offset))}


def zero_return_rows(*, joint: bool, opening: int) -> dict[int, Any]:
    """Return ``zero_returns`` by row of the active scenario, for a plan already read."""
    return {int(address[1:]): value for address, value in zero_returns('B', joint=joint, opening=opening).items()}


@dataclass(frozen=True)
class Case:
    """One released state and filing profile in scenario slot 3."""

    state: str
    profile: str

    @property
    def name(self) -> str:
        """Return the case file stem, for example ``ca-single``."""
        return f'{self.state.lower()}-{self.profile.lower()}'

    def overrides(self, version: str = input_order.NATIVE_VERSION, *, confirmed: bool = False) -> dict[str, dict[str, object]]:
        """Return the release matrix inputs for this case, routed to the ordered editor of a layout version.

        ``confirmed`` is for a workbook of this release: the Kansas households, retired and past 65, then enter their two past
        returns (``zero_returns``). A new build holds the recorded asset classes as five funds (``fund_overlay``).
        """
        cases = json.loads(SPEC.read_text())['cases']
        recorded = cases[self.name].get('overrides')
        logical = dict(recorded) if recorded else {}
        # The release has no state sheet: the old preview's State Details answers (Kansas residence
        # and pension, Oregon dated Marketplace) have no cell in it and are not applied.
        logical.pop('State Details', None)
        inputs = dict(logical.get('Inputs', {}))
        # Slot 3 is the recorded case; the release opens on slot 1, so select it explicitly.
        inputs.update({'B4': 3, 'F136': self.state, 'F137': self.profile})
        if confirmed and self.state == 'KS':
            inputs.update(zero_returns('F', joint=self.profile == 'Joint', opening=2026))
        logical['Inputs'] = inputs
        entered = input_order.route_entries(logical, ordered=True, held=input_order.EXAMPLE_ENTRIES, version=version)
        return fund_overlay.with_classes(entered) if version == input_order.NATIVE_VERSION else entered


CASES = tuple(Case(state, profile) for state in ('CA', 'FL', 'TX', 'KS', 'OR', 'MO') for profile in ('Single', 'Joint'))


def build_source(directory: Path, option: str | None = None) -> Path:
    """Compile and package the draft the build starts from, for a check that recalculates its inputs in Calc."""
    directory.mkdir()
    template = ROOT / 'workbook' / 'build-template.xlsx'
    plan, draft, output = (directory / name for name in ('plan.json', 'draft.xlsx', 'ready.xlsx'))
    for tool, arguments in (
        ('model_plan', (option or OPTION, template, plan)), ('author_model', (plan, draft)),
        ('package_model', (template, plan, draft, output)),
    ):
        run([executable, str(ROOT / 'tools' / f'{tool}.py'), *map(str, arguments)],
            check=True, capture_output=True, text=True)
    return output


def recalculate_case(source: Path, case: Case, directory: Path) -> Path:
    """Recalculate one case in its own LibreOffice profile and return the saved workbook."""
    if SOFFICE is None:
        raise RuntimeError('LibreOffice Calc is required: install it or set SOFFICE_BIN.')
    work = directory / case.name
    work.mkdir()
    fixture = work / 'input.xlsx'
    prepare_xlsx(source, fixture, case.overrides(confirmed=True), compact=True)
    saved = work / 'saved'
    saved.mkdir()
    return recalculate(fixture, saved, work / 'profile', SOFFICE, 600)


WORKERS_VARIABLE = 'SHARED_STATE_BASELINE_WORKERS'


def worker_count(environ: Mapping[str, str] = os.environ) -> int:
    """Return how many Calc recalculations run at once: one unless the environment asks for more.

    Several Calc processes on this workbook exhaust a hosted CI runner's memory, which
    loses the runner; a local machine with more memory can set the variable.
    """
    workers = int(environ.get(WORKERS_VARIABLE, '1'))
    if workers < 1:
        raise ValueError(f'{WORKERS_VARIABLE} must be at least 1.')
    return workers


def path(case: Case) -> Path:
    """Return the stored baseline file for a case."""
    return BASELINE / f'{case.name}.json.gz'


def read(case: Case) -> Sheets:
    """Load a stored baseline case."""
    with gzip.open(path(case), 'rt', encoding='utf-8') as stream:
        return json.load(stream)['sheets']


def write(case: Case, sheets: Sheets, *, commit: str) -> Path:
    """Store a new baseline case; refuse to replace one that exists."""
    target = path(case)
    if target.exists():
        raise FileExistsError(f'{target.name} exists. Delete it in a reviewed change before recording again.')
    target.parent.mkdir(parents=True, exist_ok=True)
    record = {'case': case.name, 'source_commit': commit, 'build_option': OPTION, 'sheets': sheets}
    payload = json.dumps(record, sort_keys=True, separators=(',', ':')).encode()
    with target.open('xb') as raw, gzip.GzipFile(fileobj=raw, mode='wb', mtime=0) as stream:
        stream.write(payload)
    return target


def manifest() -> str:
    """Hash every stored baseline file so a change to any of them shows in review."""
    digest = sha256()
    for case in CASES:
        digest.update(case.name.encode())
        digest.update(sha256(path(case).read_bytes()).digest())
    return digest.hexdigest()


def _number(value: Value) -> float | None:
    """Return the float a stored hex value encodes, or None for text."""
    if isinstance(value, str) and value.lstrip('-').startswith('0x'):
        return float.fromhex(value)
    return None


def _close(expected: float, actual: float) -> bool:
    """Accept the greater of 1e-7 dollars and 8 units in the last place."""
    if math.isnan(expected) or math.isnan(actual):
        return False
    return abs(expected - actual) <= max(ABSOLUTE, ULPS * math.ulp(max(abs(expected), abs(actual))))


def differences(expected: Mapping[str, Mapping[str, Value]],
                actual: Mapping[str, Mapping[str, Value]]) -> list[str]:
    """Name every cell that was added, removed or changed beyond the tolerance."""
    found: list[str] = []
    for sheet in SHEETS:
        if sheet not in expected or sheet not in actual:
            found.append(f'{sheet}: missing from the {"recorded" if sheet not in expected else "recalculated"} figures')
            continue
        before, after = expected[sheet], actual[sheet]
        for address in sorted(before.keys() | after.keys()):
            old, new = before.get(address), after.get(address)
            if old == new:
                continue
            numbers = (_number(old), _number(new)) if old is not None and new is not None else (None, None)
            if numbers[0] is not None and numbers[1] is not None and _close(*numbers):
                continue
            shown = [_number(v) if v is not None and _number(v) is not None else v for v in (old, new)]
            found.append(f'{sheet}!{address}: {shown[0]!r} -> {shown[1]!r}')
    return found
