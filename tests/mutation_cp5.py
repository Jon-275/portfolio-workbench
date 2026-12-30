"""Apply the registered policy mutants in throwaway copies: each one must turn its test red.

    PYTHONPATH=tools:tests python tests/mutation_cp5.py [--task cp5-h7-a] [--close]

tests/mutants_cp5.json lists the mutants. A 'ready' one names a file, the text to replace (it
must occur once), the new text and a unittest id. The runner copies the tree, checks that the
test passes there, plants the mistake and runs the test again. The working tree is never
changed. --close also fails while an entry is pending; audit-close uses it.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

from fresh_risk_fixture import published_workbook

ROOT = Path(__file__).resolve().parents[1]
REGISTER = ROOT / 'tests' / 'mutants_cp5.json'
WORKED = ROOT / 'tests' / 'reference' / 'worked_cases.json'
READY = ('file', 'old', 'new', 'test')
FIELDS = {'id', 'task', 'engine', 'mistake', 'case', 'status'}
LEFT_OUT = shutil.ignore_patterns('.git', '.venv', '__pycache__', 'scratch', 'private', 'node_modules')
Mutant = dict[str, Any]


def load(path: Path = REGISTER) -> list[Mutant]:
    """Read the registered mutants."""
    return list(json.loads(path.read_text(encoding='utf-8'))['mutants'])


def problems(mutants: list[Mutant], cases: set[str]) -> list[str]:
    """List every malformed entry; an empty list means that the register is complete."""
    found = [f'{name}: registered twice' for name in {item['id'] for item in mutants if sum(item['id'] == other['id'] for other in mutants) > 1}]
    for item in mutants:
        name, status = item.get('id'), str(item.get('status'))
        ready = status == 'ready'
        wanted = FIELDS | (set(READY) if ready else set()) | ({'no_case'} if item.get('case') is None else set())
        if not wanted <= set(item) <= wanted | {'note'} or not all(str(item[key]).strip() for key in wanted):
            found.append(f'{name}: fields must be {sorted(wanted)}')
            continue
        if item['case'] is not None and item['case'] not in cases:
            found.append(f'{name}: {item["case"]} is not a worked case')
        if item['engine'] not in ('python', 'vba'):
            found.append(f'{name}: engine must be python or vba')
        if not (ready or status == f'pending: {item["task"]}' or re.fullmatch(r'unreachable: \S.*', status)):
            found.append(f'{name}: status must be ready, "pending: {item["task"]}" or "unreachable: <reason>"')
    return sorted(found)


def pending(mutants: list[Mutant]) -> list[str]:
    """Name the mutants still waiting for their unit."""
    return [item['id'] for item in mutants if item['status'].startswith('pending')]


def run_test(tree: Path, test: str) -> tuple[bool, str]:
    """Run one unittest id inside a copy and return whether it passed, with the output. A skipped or empty run is an error."""
    done = subprocess.run([sys.executable, '-B', '-m', 'unittest', test], cwd=tree, capture_output=True, text=True, check=False,
                          env={**os.environ, 'PYTHONPATH': os.pathsep.join((str(tree / 'tools'), str(tree / 'tests')))})
    output = done.stdout + done.stderr
    ran = re.search(r'^Ran (\d+) tests? in', output, re.MULTILINE)
    if not ran or ran[1] == '0' or 'skipped=' in output or '_FailedTest' in output:
        raise ValueError(f'{test} did not run:\n{output[-2000:]}')
    return done.returncode == 0, output


def copy_tree(root: Path, tree: Path) -> None:
    """Copy the files without the Git history. A workbook becomes the published v1.7.0 one, which the history would supply."""
    shutil.copytree(root, tree, ignore=LEFT_OUT)
    book = tree / 'workbook' / 'portfolioworkbench-model.xlsm'
    if book.exists():
        shutil.copyfile(published_workbook(), book)


def survives(item: Mutant, root: Path = ROOT) -> bool:
    """Plant one ready mutant in a copy of the tree and return whether its test still passes."""
    with TemporaryDirectory() as folder:
        tree = Path(folder) / 'tree'
        copy_tree(root, tree)
        target = tree / item['file']
        text = target.read_text(encoding='utf-8')
        if text.count(item['old']) != 1:
            raise ValueError(f'{item["id"]}: the old text occurs {text.count(item["old"])} times in {item["file"]}')
        passed, output = run_test(tree, item['test'])
        if not passed:
            raise ValueError(f'{item["id"]}: {item["test"]} fails without the mutant:\n{output[-2000:]}')
        changed = text.replace(item['old'], item['new'])
        if target.suffix == '.py':
            compile(changed, item['file'], 'exec')
        target.write_text(changed, encoding='utf-8')
        return run_test(tree, item['test'])[0]


def main(arguments: list[str] | None = None) -> int:
    """Run the ready mutants of one task or of all, and print every entry that was not run."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0] if __doc__ else None)
    parser.add_argument('--task')
    parser.add_argument('--close', action='store_true')
    options = parser.parse_args(arguments)
    mutants = load()
    found = problems(mutants, set(json.loads(WORKED.read_text(encoding='utf-8'))))
    chosen = [item for item in mutants if options.task in (None, item['task'])]
    if not chosen:
        found.append(f'no mutant is registered for {options.task}')
    for item in chosen:
        if item['status'] == 'ready':
            alive = survives(item)
            print(f'{item["id"]}: {"NOT SEEN" if alive else "seen"} by {item["test"]}')
            found += [f'{item["id"]}: {item["test"]} still passes'] if alive else []
        else:
            print(f'{item["id"]}: not run, {item["status"]}')
    waiting = pending(chosen)
    print(f'{len(chosen)} mutants, {len(waiting)} pending')
    found += [f'{name}: still pending' for name in waiting] if options.close else []
    print(*found, sep='\n')
    return 1 if found else 0


if __name__ == '__main__':
    sys.exit(main())
