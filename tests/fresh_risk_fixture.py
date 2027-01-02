"""Build the current workbook once for tests that read a calculated workbook."""

import atexit
from functools import cache
from hashlib import sha256
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import time


ROOT = Path(__file__).resolve().parents[1]
FORMULA_PUBLICATION = ROOT / 'workbook' / 'portfolioworkbench-model.xlsm'
# v1.7.0, the formula model's last publication. Pinned by itself: a later release replaces the tracked file.
FORMULA_COMMIT = 'daa3c5618e70bf5820f2cc2790839da5d31c2545'
FORMULA_SHA256 = '046192e0e7a4588b45033f08ae8094f4ab03b68bd5fdc6f761c8df63b9842495'
ENVIRONMENT = 'RISK_FRESH_WORKBOOK'
FORMULA_ENVIRONMENT = 'RISK_FRESH_FORMULA_WORKBOOK'
RUN_ENVIRONMENT = 'RISK_FRESH_RUN'


@cache
def fresh_risk_workbook() -> Path:
    """Use the workbook CI built for this commit, or build one with LibreOffice.

    There is one build: the engine workbook, with the Plan Inputs editor, the base plan
    calculated and both optional analyses unrun.
    """
    if workbook := os.environ.get(ENVIRONMENT):
        return Path(workbook)
    directory = TemporaryDirectory(prefix='fresh-risk-fixture-')
    atexit.register(directory.cleanup)
    workbook_path = Path(directory.name) / 'portfolioworkbench-model.xlsm'
    subprocess.run(
        ('bash', 'tools/build_model.sh', 'workbook/build-template.xlsx', str(workbook_path)),
        cwd=ROOT, env={'PYTHON_BIN': sys.executable, **os.environ},
        check=True, stdout=subprocess.DEVNULL,
    )
    return workbook_path


@cache
def published_workbook() -> Path:
    """Read the published v1.7.0 test record without keeping another workbook in the checkout."""
    if sha256(FORMULA_PUBLICATION.read_bytes()).hexdigest() == FORMULA_SHA256:
        return FORMULA_PUBLICATION
    # After the switch only historical comparisons need the publication. Git must already
    # have the recorded commit. Never fetch during a test or rely on a movable tag.
    source = f'{FORMULA_COMMIT}:workbook/retirement-model.xlsm'
    result = subprocess.run(['git', 'cat-file', 'blob', source], cwd=ROOT, capture_output=True,
                            env={**os.environ, 'GIT_NO_LAZY_FETCH': '1'})
    if result.returncode:
        raise ValueError(f'The published v1.7.0 record is unavailable. Use a checkout containing {FORMULA_COMMIT}.')
    if sha256(result.stdout).hexdigest() != FORMULA_SHA256:
        raise ValueError('The historical workbook is not the v1.7.0 publication.')
    folder = TemporaryDirectory(prefix='published-v170-')
    atexit.register(folder.cleanup)
    path = Path(folder.name) / 'retirement-model.xlsm'
    path.write_bytes(result.stdout)
    return path


@cache
def fresh_formula_workbook() -> Path:
    """Use the pinned historical publication for the remaining formula-layout checks."""
    if workbook := os.environ.get(FORMULA_ENVIRONMENT):
        path = Path(workbook)
        if sha256(path.read_bytes()).hexdigest() != FORMULA_SHA256:
            raise ValueError('The formula fixture is not the v1.7.0 publication.')
        return path
    return published_workbook()


# Seconds one Calc call of the release run may take: the slowest call's measured time times 2.55, rounded up
# to ten and never under 60 (the guide's rule for a Calc limit). The slowest call recalculates and saves the
# completed run, and MEASURED_RUN_SECONDS is that call alone on a Mac, 23 December 2026: 4.8 s and 4.6 s in
# two runs, and the whole run 21.8 s and 21.0 s. The same call took 971 s that day on the build of before,
# and the whole run 988 s: Calc on a Mac lays out the text of each cell to choose the height of a row that
# has none set (ScDocShell::UpdateAllRowHeights), and the run stores its 15,285-character assumption record
# 4,066 times in 2,033 rows of Risk_Trials. Those rows keep a set height since the closeout of the cutover
# (tools/native_layout.py), so the limit is under the script's own 600 s again.
MEASURED_RUN_SECONDS = 5
# The paths with the example's 10th percentile, middle and 90th percentile ending balance: 1,000 pairs, seed 2026.
EXAMPLE_RANKS = (634, 291, 394)
RUN_TIMEOUT = 60
# How long the run took when this process made one, for a test to print.
RUN_SECONDS: list[float] = []


@cache
def fresh_risk_run() -> Path:
    """Use CI's run of the fresh release build, or run market risk on it with the independent runner.

    The release ships with empty market results (R1), so tests that read a completed run use this copy.
    """
    if workbook := os.environ.get(RUN_ENVIRONMENT):
        return Path(workbook)
    from release_example_run import run_release_example

    directory = TemporaryDirectory(prefix='fresh-risk-run-')
    atexit.register(directory.cleanup)
    run = Path(directory.name) / 'release-run.xlsx'
    build, started = fresh_risk_workbook(), time.monotonic()
    run_release_example(build, run, os.environ.get('SOFFICE_BIN', 'soffice'), timeout=RUN_TIMEOUT)
    RUN_SECONDS.append(time.monotonic() - started)
    return run


FRESH_COMMIT = 'f' * 40


def git_with_fresh_workbook(*args: str) -> bytes:
    """Stand in for Git so desktop fixtures can pin the fresh build as a tracked workbook."""
    if args[0] == 'rev-parse':
        return f'{FRESH_COMMIT}\n'.encode()
    if args == ('show', f'{FRESH_COMMIT}:workbook/portfolioworkbench-model.xlsm'):
        return fresh_risk_workbook().read_bytes()
    raise AssertionError(f'Unexpected Git call in the fresh workbook fixture: {args}')
