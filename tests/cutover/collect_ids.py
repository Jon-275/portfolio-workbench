"""Enumerate current check IDs without running the tests.

PYTHONPATH=tools:tests python tests/cutover/collect_ids.py

The offline workflow reader currently needs PyYAML in the local environment.
Its dependency must be pinned before the container gate is enabled.
"""
from collections import Counter
from pathlib import Path
import os
import re
from unittest.mock import patch
import unittest

ROOT = Path(__file__).resolve().parents[2]
WORKFLOW = '.github/workflows/workbook-checks.yml'
HOOK = '.githooks/pre-commit'
COMMAND = re.compile(r'(?:^|\s)(?:python3?|"(?:\$python)"|node|bash|sh)\s+(?:-[\w-]+\s+)*'
                     r'((?:\.?[\w.-]+/)+[\w.-]+\.(?:py|sh|mjs)\b.*)')


def scripts(text: str) -> set[str]:
    """Collect project scripts and arguments including the interpreter selected by the hook."""
    result = set()
    for line in text.replace('\\\n', ' ').splitlines():
        if not line.strip().startswith('#') and (match := COMMAND.search(line)):
            result.add('script:' + re.sub(r'\s+', ' ', match[1].strip()))
    return result


def checks(workflow: dict, hook: str, nightly: list[str], modes: list[str]) -> dict:
    """Preserve every step, including action-only steps, expanded YAML aliases and matrix definitions."""
    rows = {'hook:pre-commit': {'run': hook}}
    for job, body in workflow['jobs'].items():
        for number, step in enumerate(body['steps'], 1):
            if ('uses' in step) == ('run' in step):
                raise ValueError(f'Unrecognized step in {job} at {number}')
            rows[f'step:{job}:{number}'] = dict(step)
    rows.update({f'nightly:{name}': {} for name in nightly})
    rows.update({f'mode:{mode}': {} for mode in modes})
    return rows


def discover(folder: Path) -> set[str]:
    """Refuse partial discovery, missing tests or ambiguous IDs."""
    loader = unittest.TestLoader()
    # test_risk_scenario resolves a fixture at import time. Discovery only needs the
    # path, never its data. Refuse subprocesses even if another module adds a build.
    tracked = str(ROOT / 'workbook/portfolioworkbench-model.xlsm')
    env = {'RISK_FRESH_WORKBOOK': tracked, 'RISK_FRESH_FORMULA_WORKBOOK': tracked}
    with patch.dict(os.environ, env), patch('subprocess.Popen', side_effect=RuntimeError(
            'Unexpected process launch during discovery')):
        pending = [loader.discover(str(folder))]
    if loader.errors:
        raise ValueError('\n'.join(loader.errors))
    counts = Counter()
    while pending:
        item = pending.pop()
        if isinstance(item, unittest.TestSuite):
            pending.extend(item)
        else:
            counts[item.id()] += 1
    duplicates = sorted(key for key, count in counts.items() if count != 1)
    if duplicates or not counts:
        raise ValueError(f'Empty or duplicate test population: {duplicates}')
    return set(counts)


def catalog() -> tuple[dict, set[str], dict, dict]:
    """Use the reviewed full workflow and its conditional cases, never invoking a test or a host."""
    import ci_job_local
    import preview_crosswalk

    workflow = ci_job_local.read()
    owners = preview_crosswalk.inventory()
    if workflow != ci_job_local.read():
        raise ValueError('Workflow changed during inventory.')
    modes = sorted(set(re.findall(r'--test-[a-z-]+', '\n'.join((ROOT / path).read_text() for path in
                                                                ('tools/model_plan.py', 'tools/build_model.sh')))))
    from cutover.dispositions import build_modes
    modes.extend(build_modes((ROOT / 'tools/build_model.sh').read_text()))
    entries = checks(workflow, (ROOT / HOOK).read_text(), owners['nightly'], modes)
    ids = set(owners['ids'])
    for step in entries.values():
        ids.update(scripts(step.get('run', '')))
    return entries, ids, workflow['jobs'], owners


def inventory() -> tuple[dict, set[str], dict]:
    """Expose the stable three-part inventory for callers that only need the identifiers."""
    return catalog()[:3]


if __name__ == '__main__':
    print(*sorted(inventory()[1]), sep='\n')
