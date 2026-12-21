"""Run or recheck independent, resumable K7c five-pair batches outside the repository.

PYTHONPATH=tools:tests python -m market_matrix /external/evidence --slots 4 --slot 0
Repeat with slots 1..3. With no slot flags a single worker covers the entire matrix.
Use --verify-only to compare retained answers again without a spreadsheet host.
"""

from __future__ import annotations

import argparse
from collections.abc import Sequence
from hashlib import sha256
import json
from pathlib import Path
import platform
import subprocess
from tempfile import TemporaryDirectory
import time
from typing import Any

import engine_fixture as fixture
import engine_market_export as export
import engine_parity as parity
import market_batch_probes as batch
import market_full
from market_order_probes import order
from test_engine_market_parity import ENTRY, matrix

MODES = {'normal': (True, True), 'no-reuse': (True, False), 'no-facts-reuse': (False, False)}
OUTPUTS = ('numbers.txt', 'texts.txt', 'manifest.txt', 'answered.txt', 'done.txt')
PROBES = ('matrix_tape.txt', 'matrix_counts.txt')
TAPE_FIELDS = ('year', 'cpi', 'brokerage', 'traditional', 'roth', 'hsa')
ROOT = Path(__file__).resolve().parents[1]
Ledger = dict[fixture.Key, float]


def settings() -> list[export.DrawSetting]:
    """Pin the population shared with the generator proof and its two seeds."""
    households = matrix()
    names = {f'{state}-{filing}' for state in ('ca', 'fl', 'ks', 'mo', 'or', 'tx') for filing in ('single', 'joint')}
    if set(households) != names | {'texas-example'}:
        raise ValueError('Changed matrix membership.')
    return export.matrix_settings(households, pairs=5, seeds=(2026, 4294967295))


class Tape(batch.bootstrap.MarketTapeReceipt):
    """Keep raw signed zeros as well as the release fingerprints of priced paths."""

    def __init__(self) -> None:
        super().__init__()
        self.rows: dict[int, list[tuple[float, ...]]] = {}

    def record(self, index: int, code: int, price_tape: Sequence[tuple[int, float]],
               market: Sequence[tuple[float, ...]]) -> None:
        super().record(index, code, price_tape, market)
        if code != export.run_codes(5)[index]:
            raise ValueError('Wrong capture code.')
        self.rows[code] = [(float(year), price, *rates)
                           for (year, price), rates in zip(price_tape, market, strict=True)]

    def ledger(self, ranks: tuple[int, ...]) -> Ledger:
        """Bind all issued paths to Python order and the three fresh fixed replays."""
        if len(ranks) != 3 or not all(1 <= code <= 5 for code in ranks):
            raise ValueError('Expected three ranked fixed paths.')
        codes = [code for _, code, _ in order(5)] + list(ranks)
        return {(step, code, k, j): value for step, code in enumerate(codes, 1)
                for k, row in enumerate(self.rows[code], 1) for j, value in enumerate(row, 1)}


def counters(mode: str, eligible: int) -> list[int]:
    """Include one initial build and all three audit replays, each with fresh facts."""
    paired, reuse = MODES[mode]
    # Ranked audits call Scenario even with pairing. It builds the base before pricing.
    # Without pairing all 43 paths also take this route.
    prices = 41 if paired else 46
    saved = eligible if reuse else 0
    return [1 if paired else 18, 8 if paired else 13, prices, 1 + prices + (3 if paired else 46), 46 - saved, saved]


OBSERVER = """
Option Explicit
Public MatrixFacts As Long
Public MatrixPlans As Long
Public MatrixDraws As Long
Public MatrixPricing As Long
Public MatrixMarket As Long
Public MatrixReused As Long
Public MatrixCode As Long
Public MatrixStep As Long
Private tapeFile As Integer

Public Sub MatrixBegin(ByVal folderName As String)
    MatrixFacts = 0
    tapeFile = FreeFile
    Open folderName & "/matrix_tape.txt" For Output As #tapeFile
End Sub

Public Sub MatrixTape(ByRef rates() As Double)
    Dim k As Long
    Dim j As Long
    For k = 1 To EngineFacts_YearTotal()
        Print #tapeFile, ParityCodec_LedgerLine(MatrixStep, MatrixCode, k, 1, EngineFacts_Year(k, FACT_YEAR))
        Print #tapeFile, ParityCodec_LedgerLine(MatrixStep, MatrixCode, k, 2, EngineFacts_Year(k, FACT_CPI))
        For j = 1 To 4
            Print #tapeFile, ParityCodec_LedgerLine(MatrixStep, MatrixCode, k, j + 2, rates(k, j))
        Next j
    Next k
End Sub

Public Sub MatrixFinish(ByVal folderName As String)
    Dim f As Integer
    Close #tapeFile
    f = FreeFile
    Open folderName & "/matrix_counts.txt" For Output As #f
    Print #f, CStr(MatrixPlans)
    Print #f, CStr(MatrixDraws)
    Print #f, CStr(MatrixPricing)
    Print #f, CStr(MatrixFacts)
    Print #f, CStr(MatrixMarket)
    Print #f, CStr(MatrixReused)
    Close #f
End Sub
"""


def instrument(mode: str) -> dict[str, str]:
    """Observe real projected and copied legs. Never change the engine's decisions."""
    if tuple(MODES) != market_full.MODES or mode not in MODES:
        raise ValueError('Unexpected strategy.')
    sources = market_full.sources()
    sources['ParityMatrix'] = OBSERVER
    for module, mark, observe in (
        ('EnginePaths', '        MarketPath code\n', 'MatrixDraws = MatrixDraws + 1'),
        ('EngineFacts', '    Calendar onSamples, customPath, lastAge, prices', 'MatrixFacts = MatrixFacts + 1'),
        ('EngineKernel', '    EngineFacts_PricePath EnginePaths_EndAge(), prices', 'MatrixPricing = MatrixPricing + 1'),
        ('EngineKernel', '    EngineKernel_Planned = EngineKernel_Project(', 'MatrixPlans = MatrixPlans + 1'),
        ('EngineKernel', '    EngineKernel_Market = ProjectRows(', 'MatrixMarket = MatrixMarket + 1\n    MatrixTape rates'),
        ('EngineMarket', '    ReuseFixed = True', 'MatrixReused = MatrixReused + 1\n    MatrixTape mRates'),
        ('EngineMarket', '    If code = 0 Or mExecuting Then', 'MatrixCode = code\n    MatrixStep = MatrixStep + 1'),
    ):
        if sources[module].count(mark) != 1:
            raise ValueError(f'Changed probe site in {module}: {mark}')
        sources[module] = sources[module].replace(mark, '    ' + observe + '\n' + mark)
    for marker, hook in (('    EngineMarket_Start 2033, (strategy', 'MatrixBegin'),
                         ('    EngineMarket_Snapshot report, note', 'MatrixFinish')):
        if sources['ParityMarket'].count(marker) != 1:
            raise ValueError('Changed full batch probe site: ' + marker)
        sources['ParityMarket'] = sources['ParityMarket'].replace(marker, f'    {hook} folderName\n' + marker)
    return sources


def compare(path: Path, expected: Ledger, fields: Sequence[str]) -> int:
    """Compare every key by binary64, including signed zero and exact absence."""
    actual, repeated = fixture.read_ledger(path, fields)
    report = parity.compare_values(expected, actual, fields, repeated=len(repeated))
    if not report.exact or report.compared != len(expected):
        raise AssertionError(f'{path}: {report.summary()} {report.first} {report.first_missing} {report.first_extra}')
    return report.compared


def identity(folder: Path, tree: str, mode: str, setting: str, control: bool = False) -> dict[str, Any]:
    """A completed run is reusable only with the same inputs, checkout and observed bytes."""
    outputs = OUTPUTS if control else OUTPUTS + PROBES
    return dict(control=control, tree=tree, platform=platform.platform(), python=platform.python_version(), mode=mode, setting=setting,
                outputs={name: sha256((folder / name).read_bytes()).hexdigest() for name in outputs})


def oracle(plan: Any) -> tuple[dict[str, tuple[Ledger, Sequence[str]]], dict[str, Any]]:
    """Build independent release captures once, along with both replay and tape expectations."""
    tape = Tape()
    trials, audits = batch.expected(plan, tape=tape)
    ranks = tuple(code for rank, code, year, field in audits if year == 0 and field == 1)
    tapes = tape.ledger(ranks)
    facts = batch.plan_facts(plan)
    if not all(plan.risk.guardrail[1:]) or any(y.core_spending == 0 or y.flexible_base == 0 for y in facts.years):
        raise ValueError('Matrix assumptions no longer rule out ambiguous zero cuts.')
    eligible = sum(trials[i, 0, 0, 9] == 0 for i in range(6, 11))
    answers = {'matrix_tape.txt': (tapes, TAPE_FIELDS)}
    return answers, dict(eligible=eligible, ranks=list(ranks), **tape.fingerprints(43))


def tree_id() -> str:
    """Refuse mixed or modified trees, even during a long run."""
    if subprocess.check_output(['git', 'status', '--porcelain'], cwd=ROOT):
        raise ValueError('Run from a clean checkout.')
    return subprocess.check_output(['git', 'rev-parse', 'HEAD^{tree}'], cwd=ROOT, text=True).strip()


def run_host(folder: Path, setting: export.DrawSetting, mode: str, limit: int, control: bool) -> None:
    """Use one new profile and one fresh fixture per execution. No skip path."""
    household = market_full.opening.run_household(setting.name.split()[0], setting.inputs)
    market_full.write_request(folder, household, mode)
    with TemporaryDirectory(prefix='matrix-') as temp:
        profile = Path(temp).resolve() / 'profile'
        created = parity.create_profile(profile)
        if created.status != 'done':
            raise RuntimeError(created)
        parity.install_profile(profile, market_full.sources() if control else instrument(mode))
        done = parity.run_macro(profile, ENTRY, {parity.FOLDER_VARIABLE: str(folder)},
                                done=folder / 'done.txt', limit=limit, started=folder / 'started.txt')
        if done.status != 'done' or done.detail:
            raise RuntimeError(f'{folder}: {done}')


def check(folder: Path, mode: str, answers: dict[str, tuple[Ledger, Sequence[str]]],
          expected: dict[str, Any], plan: Any, control: bool) -> dict[str, Any]:
    """Verify the mode and all seven outputs, plus actual paths when instrumented."""
    manifest = fixture.read_manifest(folder, market_full.FULL_FIELDS)
    if manifest.counts['strategy'] != market_full.MODES.index(mode):
        raise ValueError(f'{folder}: wrong execution strategy.')
    cells = market_full.read_answer(folder, plan)
    numbers, _ = fixture.read_ledger(folder / 'numbers.txt', market_full.COLUMNS)
    labels = len((folder / 'texts.txt').read_text().splitlines())
    measured = dict(cells=cells, numbers=len(numbers), texts=labels, blanks=cells-len(numbers)-labels,
                    negative_zeros=sum(v == 0 and fixture.bits(v) != 0 for v in numbers.values()),
                    paths=43, audits=3, skipped=0, excluded=0, reviews=0, refusals=0)
    if control:
        return measured
    counts = list(map(int, (folder / 'matrix_counts.txt').read_text().splitlines()))
    want = counters(mode, expected['eligible'])
    if counts != want:
        raise AssertionError(f'{folder}: observed {counts}, expected {want}')
    observed = dict(zip(('plans', 'draws', 'prices', 'facts', 'posts', 'reused'), counts, strict=True))
    compared = {file: compare(folder / file, rows, fields) for file, (rows, fields) in answers.items()}
    return dict(**measured, **expected, **observed, compared=compared)


def execute(args: argparse.Namespace) -> None:
    """Use only fully verified receipts, keyed per setting and mode. Preserve incomplete attempts."""
    from tempfile import mkdtemp
    tree = tree_id()
    root = fixture.fixture_folder(args.directory)
    completed = 0
    for setting in settings()[args.slot::args.slots]:
        if args.case and setting.name.split()[0] != args.case:
            continue
        if args.seed is not None and setting.inputs.risk.seed != args.seed:
            continue
        if args.vary and setting.name.split()[-1] != args.vary:
            continue
        started = time.monotonic()
        answers, expected = oracle(setting.inputs)
        print(f'{setting.name} oracle {time.monotonic() - started:.2f}s', flush=True)
        for mode in ([args.mode] if args.mode else MODES):
            target = root / (setting.name.replace(' ', '-') + '-' + mode + ('-control' if args.control else ''))
            held = target.exists()
            if held:
                folder = target
                receipt = json.loads((folder / 'receipt.json').read_text())
                if receipt['identity'] != identity(folder, tree, mode, setting.name, args.control):
                    raise AssertionError(f'{folder}: retained identity mismatch')
            else:
                if args.verify_only:
                    raise ValueError(f'Missing verified output: {target}')
                folder = Path(mkdtemp(prefix=target.name + '.attempt-', dir=root))
                print(f'Running {folder}', flush=True)
                started = time.monotonic()
                run_host(folder, setting, mode, args.limit, args.control)
                receipt = dict(seconds=round(time.monotonic() - started, 3),
                               identity=identity(folder, tree, mode, setting.name, args.control))
            measured = check(folder, mode, answers, expected, setting.inputs, args.control)
            if tree_id() != tree:
                raise ValueError('Changed checkout.')
            if held:
                if measured != receipt['measured']:
                    raise AssertionError(f'{folder}: retained counts mismatch')
            else:
                receipt['measured'] = measured
                (folder / 'receipt.json').write_text(json.dumps(receipt, indent=2) + '\n')
                folder.rename(target)
            completed += 1
            print(json.dumps(dict(rechecked=held, **receipt)), flush=True)
    if not completed:
        raise ValueError('No matching settings.')
    print(f'Verified {completed} batches, {43 * completed} paths, {3 * completed} ranked replays, zero skips.')


def main() -> None:
    """Partition by setting so all three modes reuse the same independent expectations."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('directory', type=Path)
    parser.add_argument('--case')
    parser.add_argument('--seed', type=int, choices=(2026, 4294967295))
    parser.add_argument('--vary', choices=('on', 'off'))
    parser.add_argument('--mode', choices=MODES)
    parser.add_argument('--slot', type=int, default=0)
    parser.add_argument('--slots', type=int, default=1)
    parser.add_argument('--limit', type=int, default=1200)
    parser.add_argument('--control', action='store_true', help='Run the full harness without observer hooks.')
    parser.add_argument('--verify-only', action='store_true')
    args = parser.parse_args()
    if not 0 <= args.slot < args.slots <= 52 or args.limit <= 0:
        parser.error('Expected 0 <= slot < slots <= 52 and a positive time limit.')
    execute(args)


if __name__ == '__main__':
    main()
