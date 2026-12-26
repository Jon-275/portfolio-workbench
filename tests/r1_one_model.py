"""Owner rule R1: every state runs the same model, from any supported opening age through 105.

The structural checks: the draft has no state- or year-specific sheet, the engine calls no
state-specific routine, and each case of the ordinary Single and Joint household selects the
scenario slot it edits. The engines price the cases (``test_engine_base_plan_parity``).
"""

from __future__ import annotations

import json
import re
from dataclasses import dataclass
from pathlib import Path
from subprocess import run
from sys import executable
from tempfile import TemporaryDirectory

import input_order
from irmaa_history import MEDICARE_AGE
from shared_state_baseline import OPTION, ROOT, zero_returns
from six_state_release_matrix import _ordinary_controls


STATES = ('CA', 'FL', 'TX', 'KS', 'OR', 'MO')
OPENING_AGES = (40, 62, 70)
LAST_AGE = 105
# Sheet names that tie the workbook to one state or one year, which R1 removes.
STATE_SHEET = re.compile(r'^(Oregon|Kansas|Missouri|MS \d|MJ \d)|\b20\d\d\b')
# A runner routine named for one state is a state-specific path, which R1 removes.
STATE_ROUTINE = re.compile(r'^\s*(?:(?:Public|Private)\s+)?(?:Sub|Function)\s+(\w*(?:Oregon|Kansas|Missouri)\w*)',
                           re.IGNORECASE | re.MULTILINE)
SLOT = 'F'


@dataclass(frozen=True)
class Case:
    """One state, filing profile and opening age of the ordinary household in scenario slot 3."""

    state: str
    profile: str
    age: int

    @property
    def name(self) -> str:
        """Return a readable case name, for example ``ks-joint-40``."""
        return f'{self.state.lower()}-{self.profile.lower()}-{self.age}'

    def overrides(self) -> dict[str, dict[str, object]]:
        """The ordinary controls with this state, profile and opening age, planned through 105."""
        retire = max(67, self.age + 1)
        ages = {8: self.age, 10: retire, 45: min(70, max(68, self.age + 1)), 53: LAST_AGE}
        if self.profile == 'Joint':
            ages[9] = self.age - 2
        returns = zero_returns(SLOT, joint=self.profile == 'Joint', opening=2026) if self.age >= MEDICARE_AGE else {}
        merged = {sheet: dict(cells) for sheet, cells in _ordinary_controls(self.profile, SLOT).items()}
        for sheet, cells in (
            # The release opens on scenario 1; select the slot these cases edit.
            *input_order.route_entries({'Inputs': {'B4': 3, 'F136': self.state, 'F137': self.profile}},
                                       ordered=True, held=input_order.EXAMPLE_ENTRIES).items(),
            ('Plan Inputs', input_order.fixture_entries({**{f'{SLOT}{row}': value for row, value in ages.items()}, **returns})),
        ):
            merged.setdefault(sheet, {}).update(cells)
        return merged


CASES = tuple(Case(state, profile, age) for state in STATES for profile in ('Single', 'Joint')
              for age in OPENING_AGES)


def release_sheets() -> list[str]:
    """Compile the release source plan and return its sheet order."""
    with TemporaryDirectory(prefix='r1-plan-') as folder:
        plan = Path(folder) / 'plan.json'
        run([executable, str(ROOT / 'tools' / 'model_plan.py'), OPTION, str(ROOT / 'workbook' / 'build-template.xlsx'),
             str(plan)], check=True, capture_output=True, text=True)
        return list(json.loads(plan.read_text())['order'])


def state_sheets(names: list[str]) -> list[str]:
    """Return the sheets tied to one state or one year."""
    return [name for name in names if STATE_SHEET.search(name)]


def runner_routines(source: str) -> list[str]:
    """Return every routine the runner's VBA source declares with a state in its name."""
    return sorted(set(STATE_ROUTINE.findall(source)))
