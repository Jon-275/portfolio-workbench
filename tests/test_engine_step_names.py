"""Hold the step register, contracts/engine_steps.json, to the VBA headers and to Python (port rule 21).

The register maps each step, as ``Module.Procedure``, to the Python function or method it ports. This
module imports every Python name. ``test_vba_declarations`` checks the other header lines.
"""
from __future__ import annotations

from importlib import import_module
import inspect
import json
from pathlib import Path
import sys
from types import BuiltinFunctionType, FunctionType
import unittest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

from cutover.generator_headers import resolve_header, resolve_market_header
from vba_declarations import QUALNAME, header_findings
import vba_modules

REGISTER = ROOT / 'contracts' / 'engine_steps.json'
# Two deleted modules that 31 headers still name, and the lookup of the functions that replaced theirs.
KEPT_NAMES = {'native_random': resolve_header, 'native_bootstrap': resolve_market_header}


def registered_steps() -> dict[str, str]:
    """Return the step register: the Python name of each step."""
    steps: dict[str, str] = json.loads(REGISTER.read_text(encoding='ascii'))
    return steps


def names_a_function(dotted: str) -> bool:
    """Say whether ``module:qualname`` is a function or method that can be imported. A class or a field is not one."""
    module, _, qualname = dotted.partition(':')
    if module in KEPT_NAMES:
        try:
            KEPT_NAMES[module](dotted)
        except ValueError:
            return False
        return True
    try:
        found: object = import_module(module)
    except ModuleNotFoundError:
        return False
    for part in qualname.split('.'):
        found = inspect.getattr_static(found, part, None)
    if isinstance(found, property):
        found = found.fget
    # A static or cached method wraps the function that was written.
    while hasattr(found, '__wrapped__'):
        found = found.__wrapped__
    return isinstance(found, (FunctionType, BuiltinFunctionType))


class StepNameTests(unittest.TestCase):
    """The step register against the VBA headers and Python."""

    def test_every_step_names_a_python_function_that_exists(self) -> None:
        steps = registered_steps()
        self.assertTrue(steps)
        self.assertEqual({step: name for step, name in steps.items() if not names_a_function(name)}, {})

    def test_every_step_is_a_procedure_whose_header_gives_the_same_name(self) -> None:
        steps = registered_steps()
        sources = vba_modules.sources((*vba_modules.ENGINE, *vba_modules.HARNESS))
        findings = header_findings(sources, steps, lambda item: True)
        self.assertEqual({step: findings[step] for step in steps if step in findings}, {})

    def test_the_register_is_sorted_and_each_name_has_the_form(self) -> None:
        steps = registered_steps()
        # A key given twice is lost on reading, so the text is compared too.
        self.assertEqual(REGISTER.read_text(encoding='ascii'), json.dumps(steps, indent=2, sort_keys=True) + '\n')
        self.assertEqual([name for name in steps.values() if not QUALNAME.fullmatch(name)], [])

    def test_only_a_function_or_a_method_counts(self) -> None:
        for name in ('risk_engine.facts:plan_facts', 'risk_engine.tax:TaxTables.for_year', 'math:fsum',
                     'risk_engine.facts:OwnerSaving.status', 'risk_engine.funding_direct:_Pass.rising',
                     'risk_engine.paths:ReturnModel._log_parameters', 'native_random:next_word',
                     'native_bootstrap:build_captures'):
            self.assertTrue(names_a_function(name), name)
        for name in ('no_such_module:run', 'risk_engine.facts:no_such_function', 'risk_engine.tax:TaxTables.for_years',
                     'risk_engine.facts:SurchargeTable', 'risk_engine.quote:QuoteFacts.conversion', 'risk_engine.tax:',
                     'native_random:last_word', 'native_bootstrap:bootstrap'):
            self.assertFalse(names_a_function(name), name)


if __name__ == '__main__':
    unittest.main()
