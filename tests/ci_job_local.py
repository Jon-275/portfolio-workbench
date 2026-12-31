"""Rehearse the named cutover jobs from their committed YAML inside ci_container_local only.

The event is a pull request against the specified local route. This previews job steps,
never classifies a change or publishes artifacts. Unrecognized workflow constructs stop it.
"""
from __future__ import annotations

import argparse
from dataclasses import asdict, dataclass
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
from tempfile import TemporaryDirectory
import time
from typing import Any

import ci_artifacts_local
import ci_container_local
from ci_results_local import EARLY_NODE, check_results
from prepare_history import prepare as verify_history

ROOT = Path(__file__).resolve().parents[1]
WORKFLOW = ROOT / '.github/workflows/workbook-checks.yml'
PARTS = ('package', 'base', 'ledgers', 'conversion', 'market', 'market-kernel', 'market-paths',
         'recovery',
         'reader-0', 'reader-1', 'reader-2', 'reader-3', 'grid-0', 'grid-1', 'grid-2', 'grid-3', 'cutover')
# Pin the reviewed shell dispatcher including selectors and failure handling.
# A case label and a unittest substring alone do not prove that its tests run.
ENGINE_DISPATCH = '1659f737dc6d2c79a7ffe1de54665d479be677df0dc678c2400198ca80a81b34'
FRESH = 'fresh_workbooks'
ENGINE = 'engine_base_calc'
JOBS = {FRESH: (), 'release_workbook': (FRESH,), 'published_workbook_calc': (FRESH,),
        'structure_and_reports': (FRESH,), ENGINE: (FRESH,)}
# The release job checks the tracked workbook before it downloads the builds: that step needs no producer.
EARLY_RELEASE = ('release_workbook', 'Check the tracked workbook and its release receipt')
CHECKOUT = 'actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1'
PYTHON = 'actions/setup-python@5fda3b95a4ea91299a34e894583c3862153e4b97'
UPLOAD = 'actions/upload-artifact@cf430e030ddbb5b0abf93d22962f4752f3646cd9'
DOWNLOAD = 'actions/download-artifact@9000827ccba6bdab643e8b6fd33ac0654aef8333'
ROUTES = """${{ contains(fromJSON('["full", "integration"]'), needs.scope.outputs.route) }}"""
FULL = "${{ needs.scope.outputs.route == 'full' }}"
EVENT = "${{ github.event_name == 'workflow_dispatch' && '1' || '' }}"
ARTIFACTS = {'engine-candidate': 'scratch/engine-candidate', 'fresh-workbooks': '${{ runner.temp }}/fresh-workbooks'}
HISTORY = 'python tests/prepare_history.py'
SETUP = {HISTORY, 'bash .github/scripts/install-calc.sh',
         'python -m pip install --require-hashes -r tools/requirements.txt',
         'python -m pip install --require-hashes -r tools/requirements-test.txt'}
Step = dict[str, Any]
# Reviewed job definitions include their setup actions, lock selection, producers,
# test selectors and ordering. Re-review changed jobs before updating their pins.
JOB_PINS = {
    FRESH: '10b83fc678af117a35ad4589bc2954d1a1306211e030dfd6adc1cf77370e23df',
    'release_workbook': '8ebaaf066ddc9e2d27cd3787eb13af7f2bfb9b11dc35633eb0353d38d0b76ced',
    'published_workbook_calc': '7d1bdcdc82e569c9d75c04fd9d5a6d5043914e648e77bcb831a61f6aee49801a',
    'structure_and_reports': 'b1a8146dafe533530c38d478d77a615dd74c81591f31a0cc093ff1ee4a49cb51',
    ENGINE: '492f6f80c961a607742ec8545c09b0ad14b5a415f73fcf656bcc205751dbd966',
}
# Digest of the two reviewed --step plans after removing exactly one identical
# producer. Bind setup, shell bodies, selected matrix arm, flags and exclusions.
PAIR_PIN = '3976a0c106c80d43fa65c1e24fb2260910ffb84f8b4a690f87240b90a9174c18'
CALC_INSTALL = 'bash .github/scripts/install-calc.sh'
CALC_SCRIPT = '05e5087910bb22b769e132d9277d00240fe08623e35541124443be1768132e90'


@dataclass(frozen=True)
class Scope:
    sha: str
    tree: str
    route: str

    def __post_init__(self) -> None:
        """Reject labels and abbreviations even for a dry run."""
        if self.route not in ('full', 'integration') or not all(
                re.fullmatch('[0-9a-f]{40}', x) for x in (self.sha, self.tree)):
            raise ValueError('A full local SHA, tree and supported route are required.')


@dataclass
class Instance:
    job: str
    part: str
    timeout: int
    environment: dict[str, str]
    steps: list[Step]
    excluded: list[str]


def parse(text: str) -> dict[str, Any]:
    """Parse workflow text with the safe loader. PyYAML is imported here only: the jobs' locked packages hold none."""
    import yaml

    class UniqueLoader(yaml.SafeLoader):
        """Never select one of two conflicting job or step definitions."""

        def construct_mapping(self, node: Any, deep: bool = False) -> dict[Any, Any]:
            """Detect duplicate keys before accepting the mapping."""
            result = super().construct_mapping(node, deep=deep)
            if len(result) != len(node.value):
                raise ValueError(f'Duplicate workflow key near {node.start_mark}')
            return result

    return yaml.load(text, Loader=UniqueLoader)


def read() -> dict[str, Any]:
    """Parse the tracked workflow. Its event declarations are outside these job requests."""
    return parse(WORKFLOW.read_text('utf-8'))


def allowed(condition: str, scope: Scope) -> bool:
    """Recognize exactly the two current scope expressions."""
    if condition == ROUTES:
        return scope.route in ('full', 'integration')
    if condition == FULL:
        return scope.route == 'full'
    raise ValueError(f'Unsupported job or step guard {condition!r}')


def environment(raw: dict[str, str], part: str) -> dict[str, str]:
    """Substitute the two supported environment expressions with no shell evaluation."""
    env = {}
    for key, value in raw.items():
        if value == EVENT:
            value = ''
        elif value == '${{ matrix.part }}' and part:
            value = part
        if not isinstance(value, str) or '${{' in value or not re.fullmatch(r'[A-Za-z_]\w*', key):
            raise ValueError(f'Unsupported environment entry {key}={value!r}')
        env[key] = value
    return env


def title(step: Step) -> str:
    """Identify both named steps and setup actions in the record."""
    return step.get('name') or step.get('uses') or step['run'].splitlines()[0]


def validate(step: Step) -> None:
    """Reject changed action inputs or unsupported runtime options before executing a child."""
    if 'run' in step:
        if (step.keys() - {'name', 'run', 'env', 'shell', 'if'} or not step['run'].strip()
                or '${{' in step['run'] or step.get('shell', 'bash') != 'bash'):
            raise ValueError(f'Unsupported step {title(step)}')
        if title(step).startswith('Install ') and step['run'] not in SETUP:
            raise ValueError(f'Unrecognized setup step {title(step)}')
        return
    if step.keys() - {'name', 'uses', 'with', 'if'}:
        raise ValueError(f'Unsupported action options {step}')
    action, args = step.get('uses'), step.get('with', {})
    if action == CHECKOUT:
        expected = {'ref': '${{ needs.scope.outputs.tested_sha }}', 'persist-credentials': False}
    elif action == PYTHON:
        expected = {'python-version': '3.12'}
    elif action in (UPLOAD, DOWNLOAD) and args.get('name') in ARTIFACTS:
        expected = {'name': args['name'], 'path': ARTIFACTS[args['name']]}
        if action == UPLOAD:
            expected.update({'if-no-files-found': 'error', 'retention-days': 1})
    else:
        raise ValueError(f'Unsupported action {action}')
    if args != expected:
        raise ValueError(f'Unsupported action inputs for {action}')


def prerequisites(job: str, steps: list[Step], index: int) -> set[int]:
    """Retain earlier setup and the actual producers of the selected check's inputs."""
    run = steps[index].get('run', '')
    if not run or run in SETUP or (job in ('structure_and_reports', 'published_workbook_calc')
                                   and 'GITHUB_ENV' in run):
        raise ValueError('Select an executable check or workbook build.')
    keep = {index}
    for position, step in enumerate(steps[:index]):
        command = step.get('run', '')
        if step.get('uses') in (CHECKOUT, PYTHON, DOWNLOAD) or command in SETUP:
            keep.add(position)
        elif job == FRESH and 'tests/release_example_run.py' in run and 'tools/build_model.sh' in command:
            keep.add(position)
        elif 'GITHUB_ENV' in command and (job != 'release_workbook' or 'RELEASE_RUN' not in command
                                         or '$RELEASE_RUN' in run):
            # The release job's second run is read by one step: keep it only for that step. It takes about half
            # a minute on a Mac, and took 18 minutes before the result rows of Risk_Trials kept a set height.
            keep.add(position)
    return keep


def select(job: str, obj: Step, scope: Scope, part: str, target: str | None) -> tuple[list[Step], list[str]]:
    """Choose a named command with its prerequisites or one complete matrix instance."""
    steps = obj['steps']
    labels = [title(s) for s in steps]
    if (len(set(labels)) != len(labels) or [s.get('uses') for s in steps[:2]] != [CHECKOUT, PYTHON]
            or not any(s.get('run') in SETUP for s in steps)):
        raise ValueError(f'{job} has ambiguous steps or incomplete setup.')
    if target and (labels.count(target) != 1 or 'run' not in steps[labels.index(target)]):
        raise ValueError(f'Expected one executable step called {target} in {job}.')
    keep = prerequisites(job, steps, labels.index(target)) if target else set(range(len(steps)))
    selected, excluded = [], []
    for n, step in enumerate(steps):
        validate(step)
        label = labels[n]
        if 'if' in step and not allowed(step['if'], scope):
            excluded.append(f'guard: {label}')
            continue
        if n not in keep:
            excluded.append(f'outside selection: {label}')
            continue
        selected.append(dict(step, env=environment(step.get('env', {}), part)))
    if (target and target not in map(title, selected)) or not any(
            'run' in s and s['run'] not in SETUP for s in selected):
        raise ValueError(f'Empty selection for {job} {target}')
    if job in ('published_workbook_calc', 'structure_and_reports') and (job, target) != EARLY_NODE:
        providers = [s for s in selected if 'GITHUB_ENV' in s.get('run', '')]
        if len(providers) != 1 or any(k + '=' not in providers[0]['run'] for k in
                                      ('RISK_FRESH_WORKBOOK', 'RISK_FRESH_RUN')):
            raise ValueError('Missing fresh workbook environment provider.')
    if job == ENGINE:
        body = selected[-1]['run']
        required = {'PART': part, 'ENGINE_PARITY_REQUIRE_CALC': '1', 'ENGINE_MARKET_MUTANTS': '1'}
        if selected[-1]['env'] != required or sha256(body.encode()).hexdigest() != ENGINE_DISPATCH:
            raise ValueError(f'Unexpected candidate dispatcher or parity settings for {part}.')
        branch = part.split('-')[0] + '-*' if part.startswith(('reader-', 'grid-')) else part
        blocks = re.findall(r'^ +([a-z-]+[*]?)\)\n(.*?)^ +;;', body, re.M | re.S)
        actions = [body for key, body in blocks if key == branch]
        if len(actions) != 1 or 'python -m unittest ' not in actions[0]:
            raise ValueError(f'Missing candidate commands for {part}.')
    return selected, excluded


def plan(workflow: Step, scope: Scope, names: list[str],
         target: ci_container_local.Selection = None) -> list[Instance]:
    """Resolve the dependency graph, route, matrix and artifact transfers before execution."""
    if target is not None and not isinstance(target, str):
        pair = ci_container_local.TWO_ROUTES
        if scope.route != 'full' or target != pair or names != [job for job, _ in pair]:
            raise ValueError('Expected the complete reviewed pair of full-route selectors.')
        # Resolve each ordinary request independently, including its prerequisite.
        (first, structure), (second, package) = [plan(workflow, scope, [job], step) for job, step in pair]
        selected = [first, structure, package]
        body = json.dumps([asdict(item) for item in selected], sort_keys=True, separators=(',', ':'))
        if first != second or sha256(body.encode()).hexdigest() != PAIR_PIN:
            raise ValueError('Changed paired commands or inconsistent fresh_workbooks prerequisites.')
        return selected
    if not names or len(set(names)) != len(names) or set(names) - JOBS.keys() or (target and len(names) != 1):
        raise ValueError('Expected distinct supported jobs, or one job with --step.')
    if 'defaults' in workflow:
        raise ValueError('Unsupported workflow defaults.')
    if workflow['env'] != {'PYTHONDONTWRITEBYTECODE': '1', 'PYTHONPATH': 'tools', 'RISK_ALL_STAGES': EVENT}:
        raise ValueError('Unreviewed workflow environment.')
    order = list(dict.fromkeys(x for job in names
                               for x in (*(() if (job, target) == EARLY_RELEASE else JOBS[job]), job)))
    result = []
    for name in order:
        obj = workflow['jobs'][name]
        digest = sha256(json.dumps(obj, sort_keys=True, separators=(',', ':')).encode()).hexdigest()
        if digest != JOB_PINS[name]:
            raise ValueError(f'Unreviewed job or setup in {name}.')
        if any(step.get('run') == CALC_INSTALL for step in obj['steps']):
            if sha256((ROOT / '.github/scripts/install-calc.sh').read_bytes()).hexdigest() != CALC_SCRIPT:
                raise ValueError('Unreviewed Calc setup script.')
        needs = obj['needs'] if isinstance(obj['needs'], list) else [obj['needs']]
        if (obj.keys() - {'name', 'needs', 'if', 'runs-on', 'timeout-minutes', 'steps', 'env', 'strategy'}
                or needs != ['scope', *JOBS[name]] or obj['runs-on'] != 'ubuntu-24.04'
                or not allowed(obj['if'], scope) or obj['if'] != (FULL if name == ENGINE else ROUTES)):
            raise ValueError(f'Invalid or inactive job {name}')
        pick = target if name in names else None
        parts = ('',)
        if name == ENGINE:
            if obj.get('strategy') != {'fail-fast': False, 'matrix': {'part': list(PARTS)}}:
                raise ValueError('Incomplete or unsupported candidate matrix.')
            parts = (pick,) if pick in PARTS else PARTS
            if pick and pick not in PARTS:
                raise ValueError(f'Unknown matrix part {pick}')
            pick = None
        elif 'strategy' in obj:
            raise ValueError(f'Unexpected matrix on {name}')
        for part in parts:
            steps, excluded = select(name, obj, scope, part, pick)
            env = environment({**workflow['env'], **obj.get('env', {})}, part)
            result.append(Instance(name, part, obj['timeout-minutes'] * 60, env, steps, excluded))
    for item in result:
        transfers = [(s['uses'], s['with']['name']) for s in item.steps if s.get('uses') in (UPLOAD, DOWNLOAD)]
        expected = []
        if item.job == FRESH and not (target and item.job in names):
            expected = [(UPLOAD, 'fresh-workbooks')]
            if scope.route == 'full':
                expected.append((UPLOAD, 'engine-candidate'))
        elif FRESH in JOBS[item.job] and (item.job, target) not in (EARLY_NODE, EARLY_RELEASE):
            expected = [(DOWNLOAD, 'engine-candidate' if item.job == ENGINE else 'fresh-workbooks')]
        if transfers != expected:
            raise ValueError(f'Unexpected artifacts for {item.job}: {transfers}')
    return result


class ChildError(RuntimeError):
    """A selected workflow step failed and its transcript is retained."""


def shell(step: Step, cwd: Path, env: dict[str, str], logfile: Path, timeout: float) -> None:
    """Default GitHub bash uses -e. Explicit bash also enables pipefail."""
    cmd = ['bash', '--noprofile', '--norc', '-e']
    if 'shell' in step:
        cmd += ['-o', 'pipefail']
    with logfile.open('wb') as out:
        result = subprocess.run([*cmd, '-c', step['run']], cwd=cwd, env=env,
                                stdout=out, stderr=subprocess.STDOUT, timeout=timeout)
    if result.returncode:
        raise ChildError(f'{title(step)} failed ({result.returncode}), see {logfile}')


def additions(path: Path) -> dict[str, str]:
    """Carry the current workflow's single-line exports, with no interpretation."""
    values = {}
    for line in path.read_text('utf-8').splitlines():
        key, sep, val = line.partition('=')
        if (not sep or not re.fullmatch(r'(RISK_FRESH_\w+|RELEASE_RUN(?:_H2_UNDONE)?)', key)
                or key in values):
            raise ValueError(f'Unsupported GITHUB_ENV line for {key}')
        values[key] = val
    return values


def manifest(folder: Path) -> dict[str, str]:
    """Require ordinary files with unambiguous relative paths."""
    hashes = {}
    if not folder.is_dir() or folder.is_symlink():
        raise ValueError(f'Missing or linked artifact {folder}')
    for path in sorted(folder.rglob('*')):
        if path.is_symlink() or path.name.startswith('.') or not (path.is_dir() or path.is_file()):
            raise ValueError(f'Invalid artifact entry {path}')
        if path.is_file():
            hashes[str(path.relative_to(folder))] = sha256(path.read_bytes()).hexdigest()
    if not hashes:
        raise ValueError(f'Empty artifact {folder}')
    return hashes


def transfer(src: Path, dest: Path, expected: dict[str, str] | None = None) -> dict[str, str]:
    """Check the upload and download against the same file manifest."""
    hashes = manifest(src)
    if expected is not None and hashes != expected:
        raise ValueError(f'Changed artifact {src}')
    shutil.copytree(src, dest)
    if hashes != manifest(dest):
        raise ValueError(f'Artifact copy failed for {dest}')
    return hashes


def checkout(destination: Path, scope: Scope) -> None:
    """Clone the entire local history without shared objects or a shared index."""
    subprocess.run(['git', 'clone', '--no-local', '--no-checkout', '--quiet', str(ROOT), str(destination)],
                   check=True)
    subprocess.run(['git', 'checkout', '--detach', '--quiet', scope.sha], cwd=destination, check=True)
    actual = subprocess.check_output(['git', 'rev-parse', 'HEAD', 'HEAD^{tree}'], cwd=destination, text=True)
    if actual.splitlines() != [scope.sha, scope.tree] or subprocess.check_output(
            ['git', 'status', '--porcelain'], cwd=destination):
        raise ValueError('The job checkout is not clean at the supplied SHA and tree.')


def evidence(file: Path, data: Any) -> None:
    """Write local JSON evidence even if the next child fails."""
    file.write_text(json.dumps(data, indent=2, sort_keys=True) + '\n', encoding='utf-8')


def require_runtime(jobs: list[Instance], host: dict[str, object]) -> None:
    """Check for a required Node runtime before starting any prerequisite build."""
    if host.get('node') is not None and host['node'] != ci_container_local.NODE_PIN:
        raise ValueError('Unrecognized Node runtime evidence.')
    for job in jobs:
        for step in job.steps:
            if re.search(r'(?m)^\s*node\s', step.get('run', '')) and host.get('node') is None:
                raise ValueError(f'Node is required for {title(step)}. Supply --node-binary to the launcher.')


def without_calc(folder: Path, path: str) -> str:
    """Match PATH lookup in jobs without a Calc install. Keep the virtualenv intact."""
    hidden = {'soffice', 'libreoffice'}
    pieces = []
    for index, part in enumerate(path.split(os.pathsep)):
        directory = Path(part)
        if not any((directory / name).exists() for name in hidden):
            pieces.append(part)
            continue
        target = folder / str(index)
        target.mkdir(parents=True)
        for source in directory.iterdir():
            if source.name not in hidden and source.is_file() and os.access(source, os.X_OK):
                (target / source.name).symlink_to(source)
        pieces.append(str(target))
    return os.pathsep.join(pieces)


def run_job(instance: Instance, scope: Scope, out: Path, artifacts: dict[str, dict[str, str]]) -> None:
    """Use a new workspace, home and runner temp, sharing only verified artifacts."""
    name = instance.job + ('-' + instance.part if instance.part else '')
    folder = out / name
    folder.mkdir()
    records: list[Step] = []
    start = time.monotonic()
    with TemporaryDirectory(prefix='job-') as scratch:
        root = Path(scratch)
        repo, temp, home = root / 'work', root / 'runner', root / 'home'
        home.mkdir()
        temp.mkdir()
        checkout(repo, scope)
        env = {'PATH': '/venv/bin:' + os.environ['PATH'], 'HOME': str(home), 'LANG': 'C.UTF-8',
               'GITHUB_WORKSPACE': str(repo), 'GITHUB_SHA': scope.sha, 'GITHUB_EVENT_NAME': 'pull_request',
               'RUNNER_TEMP': str(temp), 'TMPDIR': str(temp), 'PIP_NO_INDEX': '1', **instance.environment}
        if instance.job == 'structure_and_reports':
            env['PATH'] = without_calc(root / 'commands', env['PATH'])
        for index, step in enumerate(instance.steps):
            before = time.monotonic()
            row: Step = {'step': title(step), 'index': index, 'status': 'failed'}
            records.append(row)
            envfile = temp / f'env-{index}'
            envfile.touch(exist_ok=False)
            current = {**env, **step['env'], 'GITHUB_ENV': str(envfile)}
            action = step.get('uses')
            try:
                if action in (UPLOAD, DOWNLOAD):
                    key = step['with']['name']
                    local = repo / step['with']['path'].replace('${{ runner.temp }}', str(temp))
                    saved = out / 'artifacts' / key
                    src, dest = (local, saved) if action == UPLOAD else (saved, local)
                    ci_artifacts_local.required(key, src, repo)
                    hashes = transfer(src, dest, None if action == UPLOAD else artifacts[key])
                    ci_artifacts_local.required(key, dest, repo)
                    if action == UPLOAD:
                        artifacts[key] = hashes
                    row.update(status='transferred', manifest=artifacts[key])
                elif action or step.get('run') in SETUP:
                    # Local clones already contain the published commit. Verify it offline.
                    if step.get('run') == HISTORY:
                        verify_history(repo)
                    # The wrapper checked each action substitute and both dependency locks.
                    row.update(status='supplied by container', substitute=action or step['run'])
                else:
                    if re.search(r'(?m)^\s*node\s', step['run']):
                        node = shutil.which('node', path=current['PATH'])
                        if not node or str(Path(node).resolve()) != ci_container_local.NODE_PIN['path']:
                            raise ChildError(f'Pinned Node unavailable for {title(step)}')
                    remaining = instance.timeout - (time.monotonic() - start)
                    log = folder / f'{index:02}.log'
                    shell(step, repo, current, log, remaining)
                    results = check_results(instance.job, instance.part, step, log)
                    updates = additions(envfile)
                    env.update(updates)
                    row.update(status='passed', exports=sorted(updates),
                               log_sha256=sha256(log.read_bytes()).hexdigest(), results=results)
            except Exception as exc:
                row['error'] = str(exc)
                raise
            finally:
                row['seconds'] = round(time.monotonic() - before, 3)
                evidence(folder / 'steps.json', records)


def main() -> None:
    """Only the offline wrapper can run children. Record the explicit scope and complete step plan."""
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument('--out', type=Path, required=True)
    for name in ('sha', 'tree', 'route'):
        parser.add_argument('--' + name, required=True)
    parser.add_argument('--step')
    parser.add_argument('--two-routes', action='count', default=0)
    parser.add_argument('jobs', nargs='*')
    args = parser.parse_args()
    if args.two_routes:
        ci_container_local.paired_request(parser, args)
    elif not args.jobs:
        parser.error('choose named jobs or --two-routes')
    host = ci_container_local.require_preflight(args.out, args.sha, args.tree, args.route)
    scope = Scope(args.sha, args.tree, args.route)
    jobs = plan(read(), scope, args.jobs, args.step)
    require_runtime(jobs, host)
    out = args.out / 'local-jobs'
    out.mkdir()
    evidence(out / 'plan.json', dict(scope=asdict(scope), requested=args.jobs, target=args.step,
                                     jobs=[asdict(x) for x in jobs],
                                     workflow=sha256(WORKFLOW.read_bytes()).hexdigest()))
    artifacts: dict[str, dict[str, str]] = {}
    for job in jobs:
        run_job(job, scope, out, artifacts)
    evidence(out / 'finished.json', dict(scope=asdict(scope), jobs=len(jobs), artifacts=artifacts,
                                        cutover_accepted=False))


if __name__ == '__main__':
    main()
