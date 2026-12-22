"""Attribute K9 written fields to one-ulp changes on the example's base-plan path.

Run in a fresh interpreter. Nothing is written into the workbook. This diagnostic
never supplies tolerances or exclusions to an acceptance check.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.abc
import importlib.machinery
import importlib.util
import json
import math
import platform
import sys
from collections import Counter
from collections.abc import Callable, Sequence
from pathlib import Path
from types import CodeType, ModuleType
from typing import Any

ROOT = Path(__file__).resolve().parents[2]
TOOLS = ROOT / 'tools'


class Probe:
    """Count actual executions and move only eligible results at a single call site."""

    def __init__(self, target: str | None = None) -> None:
        """Select one site, or collect the baseline call inventory."""
        self.target = target
        self.operations: dict[str, str] = {}
        self.calls: Counter[str] = Counter()
        self.eligible: Counter[str] = Counter()
        self.moved = 0

    def __call__(self, site: str, operation: str, func: Callable, /, *args: Any, **kwargs: Any) -> Any:
        """Retain discrete values, correctly rounded sqrt and nonfinite sentinels."""
        result = func(*args, **kwargs)
        self.operations[site] = operation
        self.calls[site] += 1
        if type(result) is float and operation != 'math.sqrt' and math.isfinite(result):
            self.eligible[site] += 1
            if site == self.target:
                self.moved += 1
                return math.nextafter(result, -math.inf if result == sys.float_info.max else math.inf)
        return result


def experiment(price: Callable[[Probe], dict], compare: Callable[[dict, dict], dict],
               plain: dict | None = None) -> dict:
    """Reject instrumentation drift, then associate changes with individual sites."""
    observed = Probe()
    baseline = price(observed)
    identity = compare(baseline if plain is None else plain, baseline)
    if identity['changed'] or not observed.calls:
        raise ValueError(f'Invalid unperturbed observation: {identity}')
    fields: set[str] = set()
    sites = []
    for site in sorted(observed.calls):
        probe = Probe(site)
        difference = identity
        if observed.eligible[site]:
            try:
                difference = compare(baseline, price(probe))
            except Exception as error:
                raise ValueError(f'Unable to measure {site} ({observed.operations[site]})') from error
            if not probe.moved:
                raise ValueError(f'No movement at {site}')
            fields.update(difference['fields'])
        sites.append(dict(site=site, operation=observed.operations[site], calls=observed.calls[site],
                          eligible=observed.eligible[site], moved=probe.moved, **difference))
    return dict(positions=identity['positions'], count=len(fields), fields=sorted(fields), sites=sites)


class Sources(importlib.abc.MetaPathFinder, importlib.abc.Loader):
    """Recreate project modules for each run, including constants and cached functions."""

    def __init__(self) -> None:
        """Cache compiled sources across runs without reusing model state."""
        self.code: dict[Path, CodeType] = {}
        self.hashes: dict[str, str] = {}
        self.probe = Probe()

    def find_spec(self, fullname: str, path: Sequence[str] | None = None,
                  target: ModuleType | None = None) -> Any:
        """Leave the standard library and third-party packages alone."""
        spec = importlib.machinery.PathFinder.find_spec(fullname, path)
        if spec and spec.origin and Path(spec.origin).is_relative_to(TOOLS) and spec.origin.endswith('.py'):
            spec.loader = self
            return spec
        return None

    def exec_module(self, module: ModuleType) -> None:
        """Compile each project source once, preserving the original source coordinates."""
        from cutover.math_calls import transform

        path = Path(module.__file__)
        if path not in self.code:
            name = str(path.relative_to(ROOT))
            source = path.read_bytes()
            self.code[path] = transform(source.decode(), name)
            self.hashes[name] = hashlib.sha256(source).hexdigest()
        module.__fm_probe__ = self.probe
        exec(self.code[path], vars(module))


def price(book: Any) -> dict:
    """Re-read the entered inputs, then apply the example writer's base-plan route."""
    from risk_engine import annual, ledger_view
    from risk_engine.facts import plan_facts
    from risk_engine.plan_inputs import read_plan_inputs

    inputs = read_plan_inputs(book)
    model = annual.AnnualModel.from_facts(inputs, plan_facts(inputs))
    result = model.run(model.baseline_returns, audit=True)
    if len(result.years) != len(model.periods):
        raise ValueError('Incomplete base run.')
    return ledger_view.written_view(model, result.years).cells


def measure(book: Any) -> dict:
    """Use a normal calculation as the reference for the observed, unmodified run."""
    from cutover.host_fields import compare
    from cutover.math_calls import KNOWN

    sources = Sources()

    def run(probe: Probe) -> dict:
        """Initialize the numerical modules under the selected probe."""
        sources.probe = probe
        for name, module in list(sys.modules.items()):
            if Path(getattr(module, '__file__', '') or '').is_relative_to(TOOLS):
                del sys.modules[name]
        return price(book)

    plain = price(book)
    sys.meta_path.insert(0, sources)
    try:
        return dict(experiment(run, compare, plain), sources=sources.hashes, known=sorted(KNOWN))
    finally:
        sys.meta_path.remove(sources)


def main() -> None:
    """Write the complete report only after every individual comparison succeeds."""
    import openpyxl

    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('workbook', type=Path)
    parser.add_argument('output', type=Path)
    args = parser.parse_args()
    sys.path[:0] = [str(TOOLS), str(ROOT / 'tests')]
    book = openpyxl.load_workbook(args.workbook, keep_links=False)
    try:
        report = measure(book)
    finally:
        book.close()
    report.update(schema=1, workbook=hashlib.sha256(args.workbook.read_bytes()).hexdigest(),
                  system=platform.system(), machine=platform.machine(), python=platform.python_version())
    with args.output.open('x') as output:
        json.dump(report, output, indent=2, sort_keys=True, allow_nan=False)
        output.write('\n')
    print(f"{report['count']} fields, {len(report['sites'])} observed sites, {report['positions']} cells")


if __name__ == '__main__':
    main()
