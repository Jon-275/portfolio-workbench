"""Offline K7 evidence for one measured checkout. Never start or retry a spreadsheet job.

A final name belongs to a unique case, setting and strategy. The Python inputs are
regenerated before the answers are repriced. Attempts are reported but cannot fill slots.
The historical f747e4d2 cohort uses the verifier checkout 1ce5c38f. This verifier
accepts only the new candidate, even when replaying identical financial results.
"""
from __future__ import annotations

from collections import Counter
import fcntl
from hashlib import sha256
import json
import math
from pathlib import Path
import platform
import subprocess
import sys
from tempfile import TemporaryDirectory
from typing import Any

import market_full
import market_matrix as matrix
import market_thousand as runs

# The only accepted producer checkout. Never infer these from HEAD, a receipt or an environment setting.
COMMIT = '9ea09f8705f933f14727cde54ccea8fe9ef22cc6'
TREE = '4bf7322e05f9f3e36e546f72ef7bf668256a0468'
# The two source sets of this checkout, moved with task cp4-l2a (EngineLedger, EngineLedgerFields and ParityFunding)
# and with cp4-l1b (EngineFactFields and EnginePlan). Task cp6-d2b changed their comments only: the headers of the procedures.
# Task cp6-speed changed how the modules read stored values, not the values. Task cp7-r1 made EngineMarket pass every argument.
# The tab cleanup took ten columns out of the ledger (EngineLedger, EngineLedgerFields and ParityFunding).
# The tab cleanup took the older surcharge sums out of the facts, and hidden sheets out of two messages.
# The fund width change let the market take ten assets (EnginePlan, EngineKernel, EngineMath, EnginePaths, EngineMarket and
# ParityMarket). A plan of five assets gives the same results.
# The fund list then put the names, the flags and up to ten funds in the Mix block (EngineFunds, EngineSheetRead, EngineBlocks,
# EngineContext and the parity loader). The figures of a plan with the five recorded assets stay the same.
# The Treasury answers then added a row to that block and took the interest of marked funds out of state tax. With none marked, no figure moves.
# VXF, BNDX and VGIT then made the list 35 funds long: EngineFunds and EngineSheetRead read three rows more, and no rule changed.
# The measurement of COMMIT stands for COMMIT alone: ``require_source`` refuses it for any later source.
LOADER = '0b45d06a1eed0deb7bc3e4d027087caf2323fb0718a0fd224778bc701355532a'
OBSERVER = 'ce834b896d508e2e3c92714f16d7d8c09b11af2ae4d70b3d423a3632cafa5325'
HOST = 'LibreOffice 26.8.3.1 082986e0cae7a351ff1aec9515dba3c453aec5c0'
NAMES = ('texas-example', *(s + '-' + f for s in ('ca', 'fl', 'ks', 'mo', 'or', 'tx') for f in ('single', 'joint')))
MODES = ('normal', 'no-reuse', 'no-facts-reuse')
FULL = dict(cells=595823, numbers=281604, texts=4075, blanks=310144, negative_zeros=0, pairs=1000, stresses=33,
            paths=2033, audits=3, skipped=0, reviews=0, refusals=0)
# Test modules reachable from the two pinned drivers, including function-local imports
# and importlib's funding controls. Changes outside these modules do not invalidate a run.
HARNESS = """
audit_cases brokerage_movement dashboard_acceptance engine_fixture engine_funding_export
engine_funding_years engine_market_export engine_parity engine_policy_fixture engine_quote_fixture
engine_year_opening example_reference fresh_risk_fixture fund_overlay funding_s3 funding_seam funding_selection_witness funding_stages h2_undone
jump_inventory ls_undone market_batch_probes market_full market_matrix market_order_probes
market_outcome_probes market_pair_probes market_rank_probes market_rerun_probes market_thousand
model_acceptance native_capture_acceptance older_layout_baseline or1_undone or2_undone parity_fields
precision_moves price_routes python_baseline python_baseline_model release_example_run report_tables review_seam saved_ledger
schedule_cases seeded_cases shared_state_baseline state_gap state_plain test_engine_market_parity
test_market_path_run test_market_rows test_risk_cent_selector_sweep test_risk_funding_direct
test_risk_h3_jump_inventory test_risk_quote_pure test_risk_state_schedules test_risk_tax_funding
test_written_rows v170_precision v170_price_path v170_surcharge walk_synthetic workbook_cent_requests xlsx_acceptance
xlsx_read
""".split()
SOURCES = ('tools', 'workbook', 'contracts', 'tests/audit', 'tests/reference', 'tests/golden',
           'docs/development/six-state-mac-release-spec.json', *(f'tests/{name}.py' for name in HARNESS))
Record = dict[str, Any]


def git(*args: str) -> str:
    """Read checkout state without changing index or working files."""
    return subprocess.check_output(['git', *args], cwd=matrix.ROOT, text=True).strip()


def require_loaders() -> None:
    """Rebuild the exact unmodified and instrumented Basic source sets without starting Calc."""
    def digest(modules: dict[str, str]) -> str:
        """Bind module names to their full contents regardless of dictionary ordering."""
        return sha256(json.dumps(modules, sort_keys=True, separators=(',', ':')).encode('ascii')).hexdigest()

    if digest(market_full.sources()) != LOADER:
        raise ValueError('Changed market loader or modules.')
    for mode in MODES:
        if digest(matrix.instrument(mode)) != OBSERVER:
            raise ValueError(f'Changed market observer for {mode}.')


def require_source() -> tuple[str, str]:
    """Require the approved source or a clean descendant with the same complete producer closure."""
    if git('rev-parse', COMMIT + '^{tree}') != TREE:
        raise ValueError('Wrong evidence source tree.')
    changed = git('diff', '--name-only', COMMIT, 'HEAD', '--', *SOURCES)
    if changed:
        raise ValueError(f'Source drift since market measurement: {changed}')
    git('merge-base', '--is-ancestor', COMMIT, 'HEAD')
    tree = matrix.tree_id()  # clean, including untracked sources
    root = Path(__file__).resolve().parents[1]
    if matrix.ROOT != root or runs.ROOT != root:
        raise ValueError('The verifier and market runners belong to different checkouts.')
    for name in HARNESS:
        module = sys.modules.get(name)
        if module is not None and Path(module.__file__).resolve() != root / 'tests' / f'{name}.py':
            raise ValueError(f'Foreign market harness module: {name}.')
    for name, module in tuple(sys.modules.items()):
        if name == 'risk_engine' or name.startswith('risk_engine.'):
            if not Path(module.__file__).resolve().is_relative_to(root / 'tools/risk_engine'):
                raise ValueError(f'Foreign market pricing module: {name}.')
    require_loaders()
    return git('rev-parse', 'HEAD'), tree


def read(path: Path, stamps: dict[Path, str] | None = None) -> Record:
    """Reject duplicate JSON fields and non-finite names before inspecting any record."""
    def unique(pairs: list[tuple[str, Any]]) -> Record:
        """Reject ambiguous maps, even for nested counts and file hashes."""
        if len(dict(pairs)) != len(pairs):
            raise ValueError(f'Duplicate receipt field in {path}.')
        return dict(pairs)

    def invalid(token: str) -> None:
        """Python's default decoder otherwise permits non-JSON numbers."""
        raise ValueError(f'Invalid receipt number {token}.')

    raw = path.read_bytes()
    if stamps is not None:
        stamps[path] = sha256(raw).hexdigest()
    data = json.loads(raw.decode('ascii'), object_pairs_hook=unique, parse_constant=invalid)
    if not isinstance(data, dict):
        raise ValueError(f'Expected an object in {path}.')
    return data


def seconds(value: Any) -> float:
    """A measured time must be a positive, finite number, never a logical flag."""
    if type(value) not in (int, float) or not math.isfinite(value) or value <= 0:
        raise ValueError(f'Invalid elapsed time: {value!r}.')
    return value


def same(actual: Any, expected: Any, label: str) -> None:
    """Preserve distinctions such as 0 versus false when comparing JSON records."""
    if json.dumps(actual, sort_keys=True, allow_nan=False) != json.dumps(expected, sort_keys=True, allow_nan=False):
        raise ValueError(f'Wrong {label}.')


def settings() -> dict[str, tuple[str, str]]:
    """Build the acceptance population independently from the market runner."""
    return {f'{name}-seed-{seed}-vary-{vary}-{mode}': (f'{name} seed {seed} vary {vary}', mode)
            for name in NAMES for seed in (2026, 4294967295) for vary in ('on', 'off') for mode in MODES}


def expected_names() -> set[str]:
    """Return all 156 final directory names."""
    return set(settings())


def inventory(folder: Path, names: set[str]) -> list[str]:
    """Require every final directory. Retain stopped attempts, never two successes for one setting."""
    if not folder.is_dir():
        raise ValueError(f"Missing market directory: {folder}.")
    entries = set()
    stopped = []
    for path in folder.iterdir():
        if path.is_symlink() or not path.is_dir():
            raise ValueError(f'Unexpected entry: {path}')
        if path.name in names:
            entries.add(path.name)
            continue
        prefix, _, suffix = path.name.partition('.attempt-')
        if prefix not in names or not suffix or (path / 'receipt.json').exists():
            raise ValueError(f'Unexpected market capture: {path}')
        stopped.append(path.name)
    if missing := sorted(names - entries):
        raise ValueError(f'Missing {len(missing)} sessions in {folder}, including {missing[:3]}.')
    return sorted(stopped)


def observed(path: Path, setting: matrix.export.DrawSetting, mode: str, household: Any,
             tapes: dict, meta: Record) -> Record:
    """Compare an observed batch to fresh Python rows, tapes and strategy-specific counters."""
    receipt = read(path / 'receipt.json')
    seconds(receipt['seconds'])
    runs.marker_check(path, 5)
    files = runs.files(path)
    with TemporaryDirectory(prefix='fresh-matrix-') as tmp:
        request = Path(tmp)
        market_full.write_request(request, household, mode)
        inputs = runs.files(request)
    outputs = {*matrix.OUTPUTS, *matrix.PROBES, 'started.txt', 'receipt.json'}
    if set(files) != set(inputs) | outputs or inputs.items() - files.items():
        raise ValueError(f'Matrix request or inventory changed: {path}.')
    identity = matrix.identity(path, TREE, mode, setting.name)
    same(receipt['identity'], identity, f'matrix identity at {path}')
    measured = matrix.check(path, mode, tapes, meta, setting.inputs, False)
    same(receipt, dict(identity=identity, measured=measured, seconds=receipt['seconds']), f'result at {path}')
    if runs.files(path) != files:
        raise ValueError(f'Changed while comparing: {path}.')
    return receipt


def binding(block: int | None) -> Record:
    """Full and record jobs must all identify this same source, platform and Texas cohort."""
    return dict(commit=COMMIT, tree=TREE, python=platform.python_version(), platform=platform.platform(),
                household='texas-example', block=block, ranks=[675, 171, 299], schema=1)


def session(folder: Path, plan: Any, block: int | None) -> Record:
    """Validate each attempt, reusing the original offline comparison only for the final successful capture."""
    with (folder / '.lock').open('rb') as lock:
        fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        attempts = sorted(p for p in folder.iterdir() if p.name != '.lock')
        if not attempts:
            raise ValueError(f'Missing session at {folder}.')
        for i, path in enumerate(attempts, 1):
            record = read(path / 'receipt.json')
            same(record['binding'], binding(block), f'binding for {path}')
            budget = seconds(record['limit_s'])
            if (path.name != f'attempt-{i:04}' or type(record['attempt']) is not int or record['attempt'] != i
                    or record['host'] != HOST or budget > (21600 if block is None else 1500)):
                raise ValueError(f'Invalid attempt or budget at {path}.')
            if i < len(attempts):
                if record['status'] not in ('failed', 'running'):
                    raise ValueError(f'Unexpected prior completion at {path}.')
                continue
            if record['status'] != 'passed' or seconds(record['macro_s']) > min(budget, seconds(record['total_s'])):
                raise ValueError(f'Incomplete or over budget: {path}.')
            data = path / 'capture'
            same(runs.files(data), record['files'], f'files at {path}')
            if block is not None:
                starts = {f'start-{job.start}-{len(job.codes)}' for job in runs.jobs(block)}
                if {p.name for p in data.iterdir()} != starts:
                    raise ValueError(f'Wrong path block at {path}.')
            counts, _ = runs.capture(data, plan, block, budget, replay=True)
            same(counts, FULL if block is None else runs.block_counts(block), f'population at {path}')
            same(counts, record['counts'], f'counts at {path}')
            same(runs.files(data), record['files'], f'final files at {path}')
            same(read(path / 'receipt.json'), record, f'final receipt at {path}')
        return record


def small_batches(root: Path) -> Record:
    """Account for all three controls over 52 real plans, with independent population totals."""
    totals = Counter()
    elapsed = 0.
    seen = set()
    for setting in matrix.settings():
        tapes, meta = matrix.oracle(setting.inputs)
        household = market_full.opening.run_household(setting.name.split()[0], setting.inputs)
        for mode in MODES:
            name = f'{setting.name.replace(" ", "-")}-{mode}'
            if name in seen:
                raise ValueError(f'Duplicate setting: {name}')
            result = observed(root / name, setting, mode, household, tapes, meta)
            seen.add(name)
            elapsed += result['seconds']
            measured = result['measured']
            totals.update({key: measured[key] for key in ('numbers', 'texts', 'blanks', 'negative_zeros', 'reused',
                                                          'paths', 'audits', 'skipped', 'reviews', 'refusals')})
            totals['tape'] += measured['compared']['matrix_tape.txt']
        print(f'Repriced {len(seen)}/156 market batches.', flush=True)
    if seen != expected_names():
        raise ValueError('Incomplete five-pair market settings.')
    same(dict(totals), dict(numbers=544214 * 3, texts=4940 * 3, blanks=30433642 * 3, negative_zeros=0, reused=129,
                            tape=695736 * 3, paths=43 * 156, audits=3 * 156, skipped=0, reviews=0, refusals=0),
         'aggregate market results')
    return dict(batches=len(seen), seconds=elapsed, counts=dict(totals))


def cohort(folder: Path) -> tuple[list[str], dict[Path, str]]:
    """Bind every receipt and all successful inputs and outputs across the entire repricing run."""
    matrix_root, texas = folder / 'observed', folder / 'thousand'
    if folder.is_symlink() or any(root.is_symlink() or any(p.is_symlink() for p in root.rglob('*'))
                                  for root in (matrix_root, texas)):
        raise ValueError('Market evidence contains symbolic links.')
    stopped = inventory(matrix_root, expected_names())
    blocks = {f'block-{i:02}': i for i in range(1, 21)}
    if not texas.is_dir() or {p.name for p in texas.iterdir()} != set(blocks) | {'full'}:
        raise ValueError('Expected exactly 20 record blocks and one full Texas session.')
    stamps: dict[Path, str] = {}
    for name, (setting, mode) in settings().items():
        path = matrix_root / name / 'receipt.json'
        identity = read(path, stamps)['identity']
        # The small-batch producer records a tree and runtime, but no commit or Calc version.
        files = runs.files(path.parent)
        stamps.update({path.parent / name: digest for name, digest in files.items() if name != 'receipt.json'})
        outputs = {name: files[name] for name in matrix.OUTPUTS + matrix.PROBES}
        same(identity, dict(control=False, tree=TREE, platform=platform.platform(), python=platform.python_version(),
                            mode=mode, setting=setting, outputs=outputs), f'matrix identity at {path}')
    for name, block in {**blocks, 'full': None}.items():
        attempts = sorted(p for p in (texas / name).iterdir() if p.name != '.lock')
        if not attempts:
            raise ValueError(f'Missing attempts in {name}.')
        for i, attempt in enumerate(attempts, 1):
            path = attempt / 'receipt.json'
            record = read(path, stamps)
            same(record['binding'], binding(block), f'binding for {path}')
            if attempt.name != f'attempt-{i:04}' or record['host'] != HOST:
                raise ValueError(f'Unexpected attempt or host at {path}.')
            if i == len(attempts):
                data = attempt / 'capture'
                stamps.update({data / name: digest for name, digest in runs.files(data).items()})
    return stopped, stamps


def verify(folder: Path) -> Record:
    """Only credit raw answers under one checked-out source and an unchanged receipt set."""
    checkout = require_source()
    stopped, stamps = cohort(folder)
    matrix_root, texas = folder / 'observed', folder / 'thousand'
    plan = runs.texas()
    records = []
    for i in range(1, 21):
        records.append(session(texas / f'block-{i:02}', plan, i))
        print(f'Repriced Texas block {i}/20.', flush=True)
    total = runs.aggregate(records)
    full = session(texas / 'full', plan, None)
    observed_total = small_batches(matrix_root)
    retries = {str(item['binding']['block'] or 'full'): item['attempt'] - 1 for item in [*records, full]
               if item['attempt'] > 1}
    if (stopped, stamps) != cohort(folder) or checkout != require_source():
        raise ValueError('Market evidence or verifier checkout changed while repricing.')
    return dict(commit=COMMIT, tree=TREE, texas_host=HOST, matrix=observed_total, matrix_attempts=stopped,
                texas_blocks=total, texas_full=full['counts'], full_macro_s=full['macro_s'], prior_attempts=retries)
