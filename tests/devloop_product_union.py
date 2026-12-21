"""Prove the focused and remaining K8b executions on the same candidate.

From the clean checkout use the main venv, ENGINE_PARITY_REQUIRE_CALC=1,
ENGINE_CANDIDATE and ENGINE_STATE_RECEIPTS (both absolute). Keep the four
reader groups in reader/ and the complete Excel evidence in native-base/.
Start with base/, comparison/ and union/ absent. Leave the driver-specific
output variables unset. Retain each printed hash independently of this folder.

    python -I -B tests/devloop_product_union.py init
    # Export the printed ENGINE_UNION_SESSION_SHA256. Execute cp3-k8b once.
    python -I -B tests/devloop_product_union.py run ROLE
    # Repeat for faults, context, review, native, reader and offline.
    python -I -B tests/devloop_product_union.py seal focus=HASH faults=HASH \
        context=HASH review=HASH native=HASH reader=HASH offline=HASH
    # Export ENGINE_UNION_SHA256 as well. Execute cp3-state-matrix.

Failed or partial runs require a new round. No receipt replaces the matrix.
"""
from __future__ import annotations

from contextlib import contextmanager
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import subprocess
import sys
import time
from typing import Iterator
import unittest
import uuid

ROOT = Path(__file__).resolve().parents[1]
if __name__ == '__main__':
    sys.path[:0] = [str(ROOT / name) for name in ('tools', 'tests')]

import devloop_partition as dp
from devloop_partition_gate import budget
from devloop_partition import Record, digest, encode, require
import devloop_selection as selection
from devloop_union_replay import replay
import engine_candidate_workbook as candidate
import package_macro

TASK = 'cp3-k8b'
ROLES = ('focus', 'faults', 'context', 'review', 'native', 'reader', 'offline')
PRODUCT = {
    'faults': 'input_changes_during_run ledger_negative_zero_written_as_zero subnormal_ledger_value_is_refused '
              'written_result_must_show_current',
    'context': 'calculate_count_per_run derived_17_digit_cell_calculates entry_literal_replaced_by_equal_formula '
               'formula_in_a_result_range_is_refused input_above_cap_is_refused input_cell_error_is_named '
               'input_negative_zero_context over_long_text_makes_context_invalid',
    'review': 'review_state_withholds_later_years review_year stale_state_shows_no_ungreyed_ledger_figure',
    'shown': 'shown_verdict_and_age_from_engine',
    'native': 'logical_value_replaced_by_its_text_turns_stale pasted_17_digit_input_is_invalid '
              'save_and_reopen_stays_current second_workbook_open_and_active seventeen_digit_entry_makes_context_error',
    'reader': 'reader_refusal_parity',
    'package': 'candidate_never_reaches_release packager_refuses_both_runners review_seam_absent_from_product',
}
# Independently pinned ordered IDs. The prior 13 are a subsequence, with the nine
# new consumers in the same base fixture, immediately before the live conversion.
PINS = {
    'full': (53, '0b125a60e503cd184770b6f63666317f148858c415d611bfb2064b2cf0f2ce11'),
    'original': (13, 'af547344342665ace86a3ca98757933d50a4e167554e991ff5648a1c9f942115'),
    'prior_complement': (40, '0abc283c86d78b5bbc5a13030cd56ce3f56f2b05769ab4902f44875c4ca638dc'),
    'added': (9, 'bd4abc4d199b571d788f1f29abc7be648c174f0cfe2fd29d046bc1afcbb9d700'),
    'focus': (22, 'c61dbe5513f232b934955765eda9174b9e339f3cc8ff43265c82a1fa53fd3f92'),
    'complement': (31, 'baba82124155585a6a51d69fe72cee1cd33d45934b6b6beff49a9ed4bdb7fdbc'),
    'base': (21, '8b5809f8783d712e8520a9c8b9019a84105928ab9192f412c31b29e29c17ec00'),
    'live': (1, '058634f8c130242085f2ec96e9e67166af28042d5a4dc2718ff4e4a898bb1120'),
    'faults': (4, 'b8a57a98a987dcb03a2ee663ec9246e0979cf1ae4924aac61763c37d573e9775'),
    'context': (8, 'ad2de0eb69bda08daa140d97b9fa5e4805f0ba254cc391a049033f263f827080'),
    'review': (3, '610b6fb8fceb675622975288650cc9920bddcddbb5b57680dc5193dc17c87245'),
    'shown': (1, '63d791c43aebc031c44963cde4deda6bf39ebbf397f2f9a9c5c0fe8e1dd2a35b'),
    'native': (5, '91355ce96ab459e697b074e76262828b3a67e8544560975f6812f786b9e5489e'),
    'reader': (1, '0fa44078ae35fec3700869f45c131ae58264b175d7fd896ac6d31989cdf02f2c'),
    'package': (3, 'a9dd212ba5a503fa3861cae988fc9cfb99c20642b40e0f65aaef8938d7c5260f'),
    'controls': (6, 'aff2cbfa414aff050b14bf5782b52a85ecd18c1f023391961478b44a32e7898f'),
}
OUTPUTS = {role: () for role in ROLES}
OUTPUTS.update(focus=('base', 'comparison'), faults=('union/faults/product/faults',),
               context=('union/context/product/context',),
               review=('union/review/product/review', 'union/review/product/shown'))
INPUTS = {'native': ('native-base',), 'reader': ('reader',)}


def stamp(ids: tuple[str, ...]) -> str:
    """Use LF after each fully qualified method ID, including the last."""
    return sha256(''.join(name + '\n' for name in ids).encode()).hexdigest()


def inventory() -> list[unittest.TestCase]:
    """The product module alone conditionally hides five real Excel checks."""
    loader = unittest.TestLoader()
    modules = ('test_engine_conversion_workbook', 'test_engine_product_state.ProductState', 'test_conversion_transaction')
    cases = list(selection.cases(loader.loadTestsFromNames(modules)))
    require(not loader.errors, str(loader.errors))
    return cases


def plan() -> dict[str, tuple[str, ...]]:
    """Check both partitions and each fixture owner before any session can run."""
    full = tuple(case.id() for case in inventory())
    focus = full[:9] + selection.FOCUS[TASK]
    original = focus[:12] + focus[-1:]
    owners = {key: tuple('test_engine_product_state.ProductState.test_' + name for name in names.split())
              for key, names in PRODUCT.items()}
    controls = tuple(name for name in full if name.startswith('test_conversion_transaction.ConversionControls.'))
    check = dict(full=full, original=original, prior_complement=tuple(n for n in full if n not in original),
                 added=focus[12:-1], focus=focus, complement=tuple(n for n in full if n not in focus),
                 base=focus[:-1], live=focus[-1:], controls=controls, **owners)
    require({k: (len(ids), stamp(ids)) for k, ids in check.items()} == PINS, 'Changed K8b method inventory.')
    groups = dict(focus=focus, faults=owners['faults'], context=owners['context'],
                  review=owners['review'] + owners['shown'], native=owners['native'],
                  reader=owners['reader'], offline=owners['package'] + controls)
    require(tuple(groups) == ROLES and sorted(sum(groups.values(), ())) == sorted(set(full)),
            'Missing or duplicated methods.')
    return groups


def suite(role: str) -> selection.RequiredSuite:
    """Use the real focused loader and the exact complementary TestCase instances."""
    ids = plan()[role]
    if role == 'focus':
        result = selection.load(unittest.TestLoader(), TASK)
    else:
        selected, _ = selection.choose(inventory(), ids)
        result = selection.RequiredSuite(selected)
    require(tuple(t.id() for t in selection.cases(result)) == ids, 'Different live selection.')
    return result


def token(value: Record) -> str:
    """Pin the canonical record, including exact types and key set."""
    return sha256(encode(value)).hexdigest()


def identity() -> Record:
    """Require one clean worktree, runtime, installed binaries and actual candidate."""
    source = dp.identity()
    book = candidate.candidate(build=False)
    require(str(book) == os.environ.get('ENGINE_CANDIDATE') and book == book.resolve(strict=True)
            and book.name == candidate.NAME, 'Supply an absolute, unlinked ENGINE_CANDIDATE.')
    package_macro.verify_engine_candidate(book)
    groups = plan()
    files = ('devloop_partition_gate', 'devloop_product_union', 'devloop_union_replay', 'test_devloop_comparison',
             'test_product_state_receipts', 'product_state_receipts', 'test_engine_product_state',
             'test_engine_conversion_workbook', 'test_conversion_transaction', 'devloop_partition',
             'devloop_selection', 'product_cases', 'product_faults', 'product_context', 'product_review',
             'shown_verdict', 'native_product_receipts', 'reader_refusal_census', 'conversion_transaction')
    source['union'] = {name: digest(ROOT / 'tests' / (name + '.py')) for name in files}
    for name, checksum in source['union'].items():
        raw = subprocess.check_output(['git', 'show', f'HEAD:tests/{name}.py'], cwd=ROOT)
        require(sha256(raw).hexdigest() == checksum, f'Unexpected worker source: {name}.')
    require(all(Path(sys.modules[name].__file__).resolve() == ROOT / 'tests' / (name + '.py')
                for name in files if name in sys.modules), 'Foreign product module.')
    return dict(source=source, cwd=str(ROOT), candidate=digest(book), inputs=candidate.tree_hash(),
                book=str(book), timezone=list(time.tzname), groups=groups)


def root() -> Path:
    """Use a single canonical external directory, never a staging area in the checkout."""
    path = Path(os.environ['ENGINE_STATE_RECEIPTS'])
    require(path == path.resolve(strict=True) and path.is_dir() and not path.is_relative_to(ROOT),
            'Expected canonical external ENGINE_STATE_RECEIPTS.')
    return path


def initialize() -> str:
    """Reserve a fresh namespace; existing non-overlapping state receipts remain untouched."""
    folder = root() / 'union'
    info = dict(identity=identity(), root=str(root()), nonce=uuid.uuid4().hex)
    folder.mkdir()
    for name in OUTPUTS['focus']:
        require(not os.path.lexists(root() / name), f'Pre-existing {name} capture.')
    with (folder / 'session.json').open('xb') as out:
        out.write(encode(info))
    return token(info)


def session() -> str:
    """Check the externally retained start hash before and after the run."""
    folder = root() / 'union'
    path = folder / 'session.json'
    require(not folder.is_symlink() and not path.is_symlink(), 'Linked session.')
    data = path.read_bytes()
    info = json.loads(data)
    pin = sha256(data).hexdigest()
    require(pin == os.environ.get('ENGINE_UNION_SESSION_SHA256')
            and re.fullmatch('[0-9a-f]{32}', info['nonce']) is not None
            and data == encode(dict(identity=identity(), root=str(root()), nonce=info['nonce'])),
            'Wrong union session, source or candidate.')
    return pin


def assets(names: tuple[str, ...]) -> Record:
    """Bind every regular file and mtime, including raw markers, installed profiles and inputs."""
    result = {}
    for name in names:
        folder = root() / name
        require(folder.is_dir() and folder.resolve() == folder, f'Missing or linked {folder}.')
        found = {}
        for path in folder.rglob('*'):
            require(not path.is_symlink(), f'Linked artifact {path}.')
            if not path.is_dir():
                stat = path.stat()
                require(path.is_file() and stat.st_nlink == 1, f'Nonregular or shared artifact {path}.')
                found[path.relative_to(folder).as_posix()] = [digest(path), stat.st_mtime_ns]
        require(bool(found), f'Empty {folder}.')
        result[name] = found
    return result


def environment(role: str) -> dict[str, str]:
    """Suppress temporary evidence fallbacks, conflicting destinations and reader mapping only."""
    values = {'ENGINE_PRODUCT_EVIDENCE': str(root() / 'union' / role / 'product'),
              'ENGINE_PRODUCT_BASE_DIR': str(root() / 'base'),
              'CONVERSION_TRANSACTION_DIR': str(root() / 'comparison'),
              'ENGINE_NATIVE_EVIDENCE': str(root() / 'native-base'),
              'ENGINE_READER_EVIDENCE': str(root() / 'reader')}
    for key, value in values.items():
        require(os.environ.get(key, value) == value, f'Unexpected {key}.')
    return {**values, 'ENGINE_PARITY_REQUIRE_CALC': '1', 'FM_FOCUSED': str(int(role == 'focus'))}


def request(role: str) -> Record:
    """The same request must be reproducible by the parent, isolated child and aggregate."""
    return dict(session=os.environ['ENGINE_UNION_SESSION_SHA256'], role=role, ids=plan()[role],
                environment=environment(role), inputs=assets(INPUTS.get(role, ())))


def execute(tests: unittest.TestSuite, stamp: str, ids: tuple[str, ...]) -> None:
    """Track genuine callbacks and wait for module/class cleanup even after the last success."""
    require(tuple(case.id() for case in selection.cases(tests)) == ids, 'Wrong suite.')
    print('@case run', stamp, flush=True)
    result = unittest.TextTestRunner(stream=sys.stdout, verbosity=0, resultclass=dp.Tracked).run(tests)
    require(result.wasSuccessful() and not result.skipped and not result.expectedFailures
            and result.testsRun == len(ids), 'Incomplete or failed product suite.')
    print('@case complete', result.testsRun, flush=True)


def launch(raw: Path, data: Record) -> int:
    """The worker can emit successes but cannot certify its own process exit."""
    with raw.open('xb') as output:
        return subprocess.run([dp.PYTHON, '-I', '-B', '-u', __file__, '_worker', data['role']],
                              env={**os.environ, **data['environment']}, input=encode(data),
                              stdout=output, stderr=subprocess.STDOUT, cwd=ROOT).returncode


def check_log(raw: bytes, data: Record) -> None:
    """A single complete ordered callback and teardown transcript, including one summary."""
    ids = data['ids']
    lines = raw.decode('utf8').splitlines()
    events = [line for line in lines if line.startswith('@case ')]
    transitions = [f'@case {event} {name}' for name in ids for event in ('start', 'success', 'stop')]
    trailer = f'@case complete {len(ids)}'
    noun = 'test' if len(ids) == 1 else 'tests'
    summary = [line for line in lines if line.startswith(('Ran ', 'OK', 'FAILED', 'ERROR:', 'FAIL:'))]
    require(events == ['@case run ' + token(data), *transitions, trailer] and len(summary) == 2 and
            re.fullmatch(rf'Ran {len(ids)} {noun} in [0-9]+\.[0-9]{{3}}s', summary[0]) is not None
            and summary[-1] == 'OK' and lines[-4:] == [summary[0], '', 'OK', trailer],
            'Missing, reordered or failed product results.')


def focus_budget(elapsed_ns: int) -> int:
    """Keep the registered headroom rule, with no automatic split or partial passes."""
    tasks = json.loads((ROOT / '.devloop/tasks.json').read_bytes())['tasks']
    task, = (item for item in tasks if item['id'] == TASK)
    return budget(elapsed_ns, task['timeout'])


def record(data: Record, elapsed_ns: int) -> Record:
    """Reconstruct a success from raw callbacks and the exact current artifacts."""
    require(type(elapsed_ns) is int and elapsed_ns > 0, 'Invalid worker time.')
    role = data['role']
    if role == 'focus':
        focus_budget(elapsed_ns)
    folder = root() / 'union' / role
    sent, log = folder / 'request.json', folder / 'raw.log'
    require(sent.read_bytes() == encode(data), 'Different worker request.')
    raw = log.read_bytes()
    trailer = f'@case exit 0 elapsed_ns {elapsed_ns}\n'.encode()
    require(raw.endswith(trailer), 'Wrong process status or duration.')
    check_log(raw[:-len(trailer)], data)
    outputs = assets(OUTPUTS[role])
    before, after = sent.stat().st_mtime_ns, log.stat().st_mtime_ns
    for name, files in outputs.items():
        prefix = 'capture' if name.endswith('/review') else 'captured'
        markers = [files[f'{prefix}/{edge}.txt'][1] for edge in ('started', 'done')]
        require(before <= markers[0] <= markers[1] <= after, 'Stale or overlapping product captures.')
        before = markers[1]
    return dict(request=data, raw=sha256(raw).hexdigest(), elapsed_ns=elapsed_ns, exit=0,
                submitted=sent.stat().st_mtime_ns, finished=after, outputs=outputs)


def full_clock(worker_ns: int, wrapper_ns: int) -> Record:
    """Do not publish an otherwise successful worker after the wrapper exhausted its budget."""
    require(type(wrapper_ns) is int and 0 < worker_ns <= wrapper_ns, 'Bad wrapper duration.')
    return dict(wrapper_ns=wrapper_ns, required_s=focus_budget(wrapper_ns))


def run(role: str, *, wrapper_start: int | None = None) -> str:
    """Claim a fresh slot, run its single cold process, then persist one externally pinnable result."""
    require(role in ROLES and os.environ.get('ENGINE_PARITY_REQUIRE_CALC') == '1'
            and os.environ.get('FM_FOCUSED', '0') == str(int(role == 'focus')), 'Wrong product flags.')
    require((role == 'focus') == (wrapper_start is not None), 'Wrong product clock.')
    start = session()
    data = request(role)
    folder = root() / 'union' / role
    folder.mkdir()
    for name in OUTPUTS[role]:
        require(not os.path.lexists(root() / name), f'Pre-existing {name}.')
    with (folder / 'request.json').open('xb') as out:
        out.write(encode(data))
    raw = folder / 'raw.log'
    started = time.monotonic_ns()
    code = launch(raw, data)
    elapsed = time.monotonic_ns() - started
    if raw.is_file():
        with raw.open('ab') as out:
            out.write(f'@case exit {code} elapsed_ns {elapsed}\n'.encode())
        print(raw.read_text(), flush=True)
    require(code == 0, f'Worker failed ({code}).')
    require(start == session() and data == request(role), 'Worker inputs changed.')
    receipt = record(data, elapsed)
    if wrapper_start is not None:
        receipt.update(full_clock(elapsed, time.monotonic_ns() - wrapper_start))
        print(f"cp3-k8b elapsed_ns={receipt['wrapper_ns']} required_s={receipt['required_s']}", flush=True)
    with (folder / 'receipt.json').open('xb') as out:
        out.write(encode(receipt))
    return token(receipt)


def aggregate(pins: dict[str, str], sealed: bool) -> Record:
    """Check every role against both external pins and independently reconstructed raw evidence."""
    folder = root() / 'union'
    require(tuple(pins) == ROLES, 'Missing, duplicated or reordered workers.')
    dp.inventory(folder, {'session.json', *ROLES} | ({'summary.json'} if sealed else set()))
    start = session()
    passed = []
    for role in ROLES:
        part = folder / role
        dp.inventory(part, {'request.json', 'receipt.json', 'raw.log', 'product'})
        dp.inventory(part / 'product', {Path(name).name for name in OUTPUTS[role] if name.startswith('union/')})
        data = (part / 'receipt.json').read_bytes()
        require(sha256(data).hexdigest() == pins[role], f'Wrong {role} hash.')
        saved = json.loads(data)
        receipt = record(request(role), saved['elapsed_ns'])
        if role == 'focus':
            receipt.update(full_clock(receipt['elapsed_ns'], saved['wrapper_ns']))
        require(encode(receipt) == data, f'Different worker, request or raw evidence for {role}.')
        passed.extend(receipt['request']['ids'])
    ordered = [case.id() for case in inventory()]
    require(len(passed) == len(set(passed)) == 53 and sorted(passed) == sorted(ordered), 'Incomplete method union.')
    return dict(session=start, pins=pins, passed=ordered)


def seal(pins: dict[str, str]) -> str:
    """Never infer a successful worker hash from a mutable directory."""
    summary = aggregate(pins, False)
    with (root() / 'union/summary.json').open('xb') as out:
        out.write(encode(summary))
    return token(summary)


def verify() -> str:
    """Rebuild the externally pinned summary without running any producer."""
    path = root() / 'union/summary.json'
    raw = path.read_bytes()
    pin = sha256(raw).hexdigest()
    require(pin == os.environ.get('ENGINE_UNION_SHA256'), 'Wrong or missing union pin.')
    pins = json.loads(raw)['pins']
    expected = aggregate({role: pins[role] for role in ROLES}, True)
    require(raw == encode(expected), 'Wrong product union.')
    return pin


@contextmanager
def verified(folder: Path, book: Path) -> Iterator[None]:
    """Bracket independent financial replay and all original matrix checks with immutable receipts."""
    require(folder == root() and os.environ.get('FM_FOCUSED', '0') == '0', 'Wrong state matrix route.')
    before = verify()
    replay(book, folder / 'union')
    yield
    require(before == verify(), 'State evidence changed during replay.')


def main(args: list[str]) -> None:
    """No test ID, subset, resume or candidate override on this CLI."""
    if args == ['init']:
        print('ENGINE_UNION_SESSION_SHA256=' + initialize())
    elif len(args) == 2 and args[0] == 'run' and args[1] in ROLES[1:]:
        print(args[1] + '=' + run(args[1]))
    elif args and args[0] == 'seal':
        pairs = [item.split('=', 1) for item in args[1:]]
        require(tuple(row[0] for row in pairs) == ROLES, 'Provide each external role=hash once, in order.')
        print('ENGINE_UNION_SHA256=' + seal(dict(pairs)))
    elif len(args) == 2 and args[0] == '_worker' and args[1] in ROLES:
        role = args[1]
        request_bytes = sys.stdin.buffer.read()
        session()
        data = request(role)
        require(encode(data) == request_bytes and all(os.environ[k] == v for k, v in data['environment'].items()),
                'Wrong worker inputs.')
        execute(suite(role), token(data), data['ids'])
    else:
        raise ValueError(__doc__)


if __name__ == '__main__':
    main(sys.argv[1:])
