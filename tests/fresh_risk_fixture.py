"""Build the current workbook once for tests that read a calculated workbook."""

import atexit
from functools import cache
import os
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import time


ROOT = Path(__file__).resolve().parents[1]
FORMULA_PUBLICATION = ROOT / 'workbook' / 'retirement-model.xlsm'
# v1.7.0, the formula model's last publication. Pinned by itself: a later release replaces the tracked file.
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
    workbook_path = Path(directory.name) / 'retirement-model.xlsm'
    subprocess.run(
        ('bash', 'tools/build_model.sh', 'workbook/build-template.xlsx', str(workbook_path)),
        cwd=ROOT, env={'PYTHON_BIN': sys.executable, **os.environ},
        check=True, stdout=subprocess.DEVNULL,
    )
    return workbook_path


@cache
def fresh_formula_workbook() -> Path:
    """Return the published v1.7.0 workbook, the published record, for a test that reads it; nothing is built.

    TRANSITIONAL: the tracked workbook is the formula model's last publication and the only
    formula workbook left. No source builds another since unit K9-5. It is read as it stands
    once its SHA-256 is v1.7.0's own (``FORMULA_SHA256``), by the tests that hold the reader to
    the published layout and the engines to the published figures. The callers and this
    function go when the release replaces the tracked workbook.
    """
    if workbook := os.environ.get(FORMULA_ENVIRONMENT):
        return Path(workbook)
    from hashlib import sha256

    if sha256(FORMULA_PUBLICATION.read_bytes()).hexdigest() != FORMULA_SHA256:
        raise ValueError('The tracked workbook is not the v1.7.0 publication; the formula-model tests cannot read it.')
    return FORMULA_PUBLICATION


# Seconds one Calc call of the release run may take: the slowest call's measured time times 2.55, rounded up
# to ten (the guide's rule for a Calc limit). The slowest call recalculates and saves the completed run, and
# MEASURED_RUN_SECONDS is that call alone on an idle Mac, 22 December 2026, after cutover unit K9-4 removed
# the trial model. The whole run took 1,099 s, and 1,071 s with the trial model, so its formulas were not the
# cost. Nearly all of the time is spent opening the file: Calc on a Mac lays out the text of each cell to
# choose row heights (ScDocShell::UpdateAllRowHeights), and the run stores its 15,285-character assumption
# record 4,066 times in 2,033 rows of Risk_Trials that have no set height. The hosted Linux runner makes
# the same two calls inside the script's own 600 s. The limit returns to 600 when the call takes 235 s or
# less here.
MEASURED_RUN_SECONDS = 996
RUN_TIMEOUT = 2540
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
    if args == ('show', f'{FRESH_COMMIT}:workbook/retirement-model.xlsm'):
        return fresh_risk_workbook().read_bytes()
    raise AssertionError(f'Unexpected Git call in the fresh workbook fixture: {args}')
