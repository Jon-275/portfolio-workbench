"""Load the policy references for tests outside tests/reference.

The modules there import each other by short names (law, cash, rmd). This binds those names only
while they load, so a test that also imports the engine never sees them. Use:

    from policy_reference import LAW, rmd
    rmd.required(LAW, owner_age, start_age, opening_balance)
"""
from __future__ import annotations

import importlib
import sys
from pathlib import Path
from types import ModuleType

FOLDER = Path(__file__).resolve().parent / 'reference'
NAMES = ('law', 'cash', 'rmd', 'hsa', 'medicare', 'contributions', 'social_security', 'combined_households', 'worked_cases',
         'brokerage', 'annual')


def _load() -> dict[str, ModuleType]:
    """Import the modules together, then put the import path and any module of the same name back."""
    held = {name: sys.modules.pop(name) for name in NAMES if name in sys.modules}
    sys.path.insert(0, str(FOLDER))
    try:
        return {name: importlib.import_module(name) for name in NAMES}
    finally:
        sys.path.remove(str(FOLDER))
        for name in NAMES:
            sys.modules.pop(name, None)
        sys.modules.update(held)


MODULES = _load()
law, cash, rmd, hsa = (MODULES[name] for name in ('law', 'cash', 'rmd', 'hsa'))
medicare, contributions, social_security = (MODULES[name] for name in ('medicare', 'contributions', 'social_security'))
worked_cases, annual = MODULES['worked_cases'], MODULES['annual']
LAW = law.load()
