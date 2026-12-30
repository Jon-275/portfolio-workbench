"""Preview the offline B4 route. Supply independent full commit and tree IDs and a fresh output path.

    python tests/ci_container_local.py --repo /path/to/main --out /path/to/new-output \
        --sha FULL_SHA --tree FULL_TREE --route full --step 'Exact name' structure_and_reports

For a selected Node step, add --node-binary /external/path/to/node (v24.23.0 Linux arm64).
Use --route full --two-routes instead of jobs for the structure engine step and package arm together.
Use --probe instead of jobs to check only the isolated environment and clone.
No image downloads, installs, pushes or hosted dispatches. A probe is never a job receipt.
"""
from __future__ import annotations

import argparse
from collections.abc import Mapping, Sequence
from dataclasses import asdict
from hashlib import file_digest, sha256
import importlib.metadata as metadata
import json
import math
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
from typing import TYPE_CHECKING

if TYPE_CHECKING:
    from ci_job_local import Instance

IMAGE = 'sha256:7ca22c68f5860a5a396dea07be6f05f1100f9e6a588305c4ae60b69ff1becdd9'
KEY = {'glibc': '2.39', 'machine': 'aarch64', 'python': '3.12.3', 'fp': True, 'asimd': True}
YAML_VERSION = '6.0.4'
YAML_DIGEST = '8eaa09ea804566aa7db23ecc93d929f94b2ac1d322821fe5c2fa437ed8cd41fd'
PACKAGES = {
    'cffi': '2.1.1', 'charset-normalizer': '3.5.3', 'cryptography': '51.0.1', 'et-xmlfile': '2.0.0',
    'lxml': '6.1.1', 'openpyxl': '3.1.5', 'pdfminer-six': '20251230', 'pdfplumber': '0.11.9',
    'pillow': '13.0.0', 'pip': '24.0', 'pyopenvba': '6.6.0', 'pycparser': '3.12',
    'pypdf': '6.21.4', 'pypdfium2': '5.15.2',
}
LOCKS = {
    'tools/requirements.txt': 'a0bdca1c6d92e33d9ca3d8e64fc44696ed1975081a09e3b1f05d60fdc087dfd7',
    'tools/requirements-test.txt': '6cae86a2ded209b54c351fb6eeb3af2bff85cf1b7461e21a9a1ecab1cdd74286',
}
SOURCE, WORK, YAML, OUT = map(Path, ('/src', '/work', '/yaml', '/out'))
SCRIPT = 'ci_container_local.py'
RUNNER = 'tests/ci_job_local.py'
PYTHON = '/venv/bin/python'
HOST = 'container-host.json'
LOADER = '/lib/ld-linux-aarch64.so.1'
TOOLCHAIN = {
    '/lib/aarch64-linux-gnu/libc.so.6': '2544e7902ec1bd3a68b526b6af427c34d2a98e56b9dbf8395b4b498dd2112cd6',
    '/lib/aarch64-linux-gnu/libm.so.6': '1bd8c762a2d70a2f6520469f5e014f3ac993bc0e924c7c6eb4cfdfd5e6acfc3b',
    '/lib/ld-linux-aarch64.so.1': '124e3f166bdc0be365eaa6dc59e415b876b0841a40463edd1b0e084b518bb7cd',
    '/usr/lib/libreoffice/program/soffice.bin': 'b21eaa509cba8becc51d0cd883fbfc4d923381364744c9fa367fd26393b9fc1f',
    '/venv/bin/python': '77832184a9edb53ff4ad1610b22239791a593307586fce3594daaf748f74ad66',
}
CPU = ['dl_hwcap=0xefb3ffff', 'dl_hwcap2=0x7e13fb26181', 'dl_platform="aarch64"', 'uname.machine="aarch64"']
ARM = dict(image=IMAGE, host_key=KEY, cpu=CPU, hwcaps=['fp', 'asimd'], os='Ubuntu 24.04.5 LTS',
           kernel='6.18.60-0-virt', python='3.12.3 (main, Dec 15 2026, 18:28:39) [GCC 13.3.0]',
           glibc_package='2.39-0ubuntu8.12', calc_package='4:24.2.7-0ubuntu0.24.04.7', uno_package='4:24.2.7-0ubuntu0.24.04.7',
           git='git version 2.43.0')
TWO_ROUTES = (
    ('structure_and_reports', 'Lint the VBA port rules and test the engine packaging, skeleton and parity harness'),
    ('engine_base_calc', 'package'),
)
Selection = str | tuple[tuple[str, str], ...] | None
# Extracted executable, distinct from the published node-v24.23.0-linux-arm64.tar.xz archive digest.
NODE_PIN = {
    'path': '/usr/local/bin/node', 'version': 'v24.23.0', 'platform': 'linux', 'arch': 'arm64',
    'sha256': 'ebaf02f4cae1bc12b64920702fb2eb6691d96345438f4732505d6c0105c52580',
}


def digest(path: Path) -> str:
    """Stream package, log and executable digests without buffering whole files."""
    with path.open('rb') as source:
        return file_digest(source, 'sha256').hexdigest()


def validate(sha: str, tree: str, route: str) -> None:
    """Never derive one of the two expected object IDs from the other."""
    if any(not re.fullmatch('[0-9a-f]{40}', value) for value in (sha, tree)) or route not in ('full', 'integration'):
        raise ValueError('Supply full lowercase commit and tree hashes, and an explicit full or integration route.')


def paths(repo: Path, out: Path) -> tuple[Path, Path]:
    """Only independent, unambiguous local bind mounts. Never reuse or clean a receipt directory."""
    if repo.is_symlink() or out.is_symlink():
        raise ValueError('Use real container input and output paths.')
    repo, out = repo.resolve(), out.resolve()
    if (not (repo / '.git').is_dir() or (repo / '.git').is_symlink() or out.exists()
            or out.is_relative_to(repo) or not out.parent.is_dir()
            or any(char in str(p) for p in (repo, out) for char in ',"\r\n')):
        raise ValueError('Use a main checkout and a fresh output directory outside the checkout.')
    return repo, out


def _git_env(repo: Path) -> dict[str, str]:
    """Do not inherit a parent worktree's index, object overrides, aliases or replacement history."""
    env = {k: v for k, v in os.environ.items() if not k.startswith('GIT_')}
    env.update(GIT_CONFIG_NOSYSTEM='1', GIT_CONFIG_GLOBAL=os.devnull, GIT_NO_REPLACE_OBJECTS='1',
               GIT_ALLOW_PROTOCOL='file', GIT_TERMINAL_PROMPT='0', GIT_OPTIONAL_LOCKS='0', GIT_NO_LAZY_FETCH='1',
               GIT_CONFIG_COUNT='1', GIT_CONFIG_KEY_0='safe.directory', GIT_CONFIG_VALUE_0=str(repo))
    return env


def git(repo: Path, *args: str, input_text: str | None = None) -> str:
    """Read Git output without trailing newlines."""
    return subprocess.check_output(['git', '-C', str(repo), *args], text=True,
                                   env=_git_env(repo), input=input_text).rstrip('\n')


def workflow_digest(repo: Path, sha: str, tree: str) -> str:
    """Read the exact selected workflow blob, independent of the host's checked-out files."""
    if git(repo, 'cat-file', '-t', sha) != 'commit' or git(repo, 'rev-parse', sha + '^{tree}') != tree:
        raise ValueError('Wrong source commit or tree for the retained workflow.')
    raw = subprocess.check_output(['git', '-C', str(repo), 'cat-file', 'blob',
                                   tree + ':.github/workflows/workbook-checks.yml'], env=_git_env(repo))
    return sha256(raw).hexdigest()


def clean(repo: Path, sha: str, tree: str) -> None:
    """Verify the actual checkout, including ignored files that could shadow the tracked runner."""
    if git(repo, 'rev-parse', 'HEAD') != sha:
        raise ValueError('HEAD does not match the supplied commit.')
    if git(repo, 'rev-parse', '--abbrev-ref', 'HEAD') != 'HEAD':
        raise ValueError('Expected a detached checkout.')
    if git(repo, 'rev-parse', 'HEAD^{tree}') != tree:
        raise ValueError('Checkout tree does not match the independent tree.')
    if (git(repo, 'rev-parse', '--is-shallow-repository') != 'false'
            or (repo / '.git/objects/info/alternates').exists()
            or git(repo, 'status', '--porcelain', '--ignored', '--untracked-files=all')):
        raise ValueError('Expected a clean, independent, full history checkout.')


def clone(repo: Path, work: Path, sha: str, tree: str) -> None:
    """Transfer all local branches and tags by Git's file transport. Keep them available to nested clones."""
    validate(sha, tree, 'full')
    if (git(repo, 'rev-parse', '--is-shallow-repository') != 'false'
            or (repo / '.git/objects/info/alternates').exists()):
        raise ValueError('Cannot use a shallow checkout or borrowed object store.')
    if not git(repo, 'for-each-ref', f'--contains={sha}', '--format=%(refname)', 'refs/heads'):
        raise ValueError('The supplied commit is not reachable from a local branch.')
    git(repo, 'clone', '--quiet', '--no-local', '--no-hardlinks', '--no-checkout', str(repo), str(work))
    git(work, 'checkout', '--quiet', '--detach', sha)
    # A normal clone maps heads to remote-tracking refs. A second clone cannot see those.
    refs = git(work, 'for-each-ref', '--format=%(objectname) %(refname:strip=3)', 'refs/remotes/origin/')
    updates = []
    for line in refs.splitlines():
        oid, name = line.split(' ', 1)
        if name != 'HEAD':
            updates.append(f'update refs/heads/{name} {oid}\n')
    git(work, 'update-ref', '--stdin', input_text=''.join(updates))
    if not git(work, 'for-each-ref', f'--contains={sha}', '--format=%(refname)', 'refs/heads'):
        raise ValueError('Source changed, selected commit is no longer reachable.')
    git(work, 'fsck', '--connectivity-only', '--no-dangling')
    clean(work, sha, tree)


def check_yaml(files: Mapping[str, bytes]) -> None:
    """Pin the pure modules by both filename and exact bytes. Never load a host binary in Linux."""
    manifest = {name: sha256(body).hexdigest() for name, body in files.items()}
    if sha256(json.dumps(manifest, sort_keys=True).encode()).hexdigest() != YAML_DIGEST:
        raise ValueError('PyYAML module digest mismatch.')


def stage(folder: Path) -> None:
    """Copy only the pinned reader and this bootstrap, without installing dependencies."""
    dist = metadata.distribution('PyYAML')
    if dist.version != YAML_VERSION:
        raise ValueError(f'The host needs the pinned pure PyYAML {YAML_VERSION} sources.')
    files = {p.name: p.read_bytes() for p in Path(dist.locate_file('yaml')).glob('*.py')}
    check_yaml(files)
    package = folder / 'yaml'
    package.mkdir()
    for name, data in files.items():
        (package / name).write_bytes(data)
    shutil.copyfile(__file__, folder / SCRIPT)


def arm_elf(path: Path) -> None:
    """Reject anything except a little-endian 64-bit AArch64 executable or shared object."""
    with path.open('rb') as file:
        header = file.read(20)
    if (header[:7] != b'\x7fELF\x02\x01\x01' or header[16:18] not in (b'\x02\x00', b'\x03\x00')
            or header[18:20] != b'\xb7\x00'):
        raise ValueError(f'Expected an ARM64 ELF binary at {path}.')


def stage_node(repo: Path, folder: Path, binary: Path) -> None:
    """Copy the reviewed executable from outside both checkouts. Never execute it on the host."""
    source = binary.resolve()
    if (binary.is_symlink() or not source.is_file() or source.is_relative_to(repo)
            or source.is_relative_to(Path(__file__).resolve().parents[1])):
        raise ValueError('Supply a regular Node binary outside the repository.')
    if digest(source) != NODE_PIN['sha256']:
        raise ValueError('Node source digest mismatch.')
    arm_elf(source)
    staged = folder / 'node'
    shutil.copyfile(source, staged)
    if digest(staged) != NODE_PIN['sha256']:
        raise ValueError('Staged Node digest mismatch.')
    staged.chmod(0o555)


def node_runtime() -> dict[str, str] | None:
    """Authenticate the guest executable before measuring its runtime identity."""
    expected = os.environ.get('B4_NODE_SHA256')
    path = shutil.which('node')
    if expected is None and path is None:
        return None
    if expected != NODE_PIN['sha256'] or path != NODE_PIN['path']:
        raise ValueError('Expected only the staged Node runtime on PATH.')
    actual = digest(Path(path))
    if actual != expected:
        raise ValueError('Guest Node digest mismatch.')
    arm_elf(Path(path))
    query = 'console.log(process.version, process.platform, process.arch)'
    info = subprocess.check_output([path, '-e', query], text=True).strip()
    if info != ' '.join(NODE_PIN[key] for key in ('version', 'platform', 'arch')):
        raise ValueError(f'Unexpected guest Node runtime {info!r}.')
    return NODE_PIN.copy()


def dependencies(repo: Path, packages: Mapping[str, str]) -> dict[str, str]:
    """Both lockfiles and the actual virtual environment must match this image."""
    pins = {name: digest(repo / name) for name in LOCKS}
    if pins != LOCKS or packages != PACKAGES:
        raise ValueError('Local image package set or hashed requirement files changed.')
    return pins


def isa(diagnostics: str) -> tuple[bool, bool]:
    """Identify the reviewed ARM machine and FP/Advanced SIMD capabilities from glibc."""
    lines = diagnostics.splitlines()
    if lines != CPU:
        raise ValueError('Unexpected ARM64 glibc hardware capabilities or machine.')
    hwcap = int(lines[0].split('=')[1], 16)
    return bool(hwcap & 1), bool(hwcap & 2)


def check_key(key: dict[str, object]) -> None:
    """Patch mismatches require separate evidence, including future hosted Python patches."""
    if json.dumps(key, sort_keys=True) != json.dumps(KEY, sort_keys=True):
        raise ValueError(f'No matching container host key for {key}.')


def command(repo: Path, out: Path, folder: Path, target: Sequence[str], *, node: bool = False) -> list[str]:
    """No shell interpolation. The source and dependency binds are read-only."""
    runtime = (['--mount', f"type=bind,src={folder}/node,dst={NODE_PIN['path']},readonly",
                '--env', 'B4_NODE_SHA256=' + NODE_PIN['sha256']] if node else [])
    return ['docker', 'run', '--rm', '--pull=never', '--platform=linux/arm64', '--network=none',
            '--mount', f'type=bind,src={repo},dst=/src,readonly',
            '--mount', f'type=bind,src={folder},dst=/yaml,readonly',
            '--mount', f'type=bind,src={out},dst=/out', *runtime,
            '--env', 'PATH=/venv/bin:/usr/local/bin:/usr/bin:/bin',
            '--env', 'PYTHONDONTWRITEBYTECODE=1', '--env', 'PYTHONPATH=/yaml:tools:tests',
            '--env', 'ENGINE_PARITY_REQUIRE_CALC=1', '--env', 'PIP_NO_INDEX=1',
            '--env', 'PIP_DISABLE_PIP_VERSION_CHECK=1', '--env', 'GIT_ALLOW_PROTOCOL=file',
            '--env', 'GIT_NO_REPLACE_OBJECTS=1', '--entrypoint', PYTHON, IMAGE, '-I', '-B',
            str(YAML / SCRIPT), '--inside', *target]


def isolation() -> None:
    """Fail closed on direct host use and on mutable source or networked mounts."""
    if sys.platform != 'linux' or not Path('/.dockerenv').is_file() or sys.executable != PYTHON:
        raise ValueError('Use the pinned Linux container through ci_container_local.py.')
    mounts = {}
    for line in Path('/proc/self/mountinfo').read_text().splitlines():
        fields = line.split()
        mounts[fields[4]] = fields[5].split(',')
    modes = {'/src': 'ro', '/out': 'rw', '/yaml': 'ro'}
    if 'B4_NODE_SHA256' in os.environ:
        modes[NODE_PIN['path']] = 'ro'
    if (any(mode not in mounts.get(path, ()) for path, mode in modes.items())
            or {p.name for p in Path('/sys/class/net').iterdir()} != {'lo'}):
        raise ValueError('Expected isolated container mounts and no network.')


def check_arm(record: Mapping[str, object]) -> None:
    """Validate the native guest identity on observation and replay, including boolean types."""
    if render({name: record.get(name) for name in ARM}) != render(ARM):
        raise ValueError('Unexpected local ARM64 toolchain or platform.')


def arm_host() -> dict[str, object]:
    """Authenticate the installed guest binaries before measuring their native runtime."""
    def read(*args: str) -> str:
        """Read a single pinned guest property."""
        return subprocess.check_output(args, text=True).strip()

    if not Path('/proc/self/exe').samefile(PYTHON):
        raise ValueError('Expected the pinned guest interpreter.')
    for path, pin in TOOLCHAIN.items():
        arm_elf(Path(path))
        if digest(Path(path)) != pin:
            raise ValueError(f'Changed guest executable or library at {path}.')
    system = platform.freedesktop_os_release()
    libc, version = platform.libc_ver()
    if (libc != 'glibc' or (system['ID'], system['VERSION_ID']) != ('ubuntu', '24.04')
            or read('dpkg', '--print-architecture') != 'arm64' or not shutil.which('soffice')):
        raise ValueError('Unexpected guest OS, C library, architecture or Calc installation.')
    info = read(LOADER, '--list-diagnostics', '/bin/true')
    cpu = [s for s in info.splitlines() if re.match(r'^(?:dl_hwcap2?|dl_platform|uname[.]machine)\b', s)]
    fp, asimd = isa('\n'.join(cpu))
    key = dict(glibc=version, machine=platform.machine(), python=platform.python_version(), fp=fp, asimd=asimd)
    check_key(key)
    record = dict(image=IMAGE, host_key=key, os=system['PRETTY_NAME'], kernel=platform.release(),
                  python=sys.version, glibc_package=read('dpkg-query', '-W', '-f=${Version}', 'libc6'),
                  calc_package=read('dpkg-query', '-W', '-f=${Version}', 'libreoffice-calc'),
                  uno_package=read('dpkg-query', '-W', '-f=${Version}', 'python3-uno'),
                  cpu=cpu, hwcaps=[name for name in ('fp', 'asimd') if key[name]], git=read('git', '--version'))
    check_arm(record)
    return record


def environment() -> dict[str, object]:
    """Measure the guest, installed packages and the active floating-point dispatch features."""
    host = arm_host()
    versions = [(re.sub('[-_.]+', '-', d.name.lower()), d.version) for d in metadata.distributions()]
    if len(versions) != len(dict(versions)):
        raise ValueError('Ambiguous installed package versions.')
    pins = dependencies(WORK, dict(versions))
    files = {p.name: p.read_bytes() for p in (YAML / 'yaml').iterdir()}
    check_yaml(files)
    import yaml
    if (Path(yaml.__file__) != YAML / 'yaml/__init__.py' or yaml.__version__ != YAML_VERSION
            or yaml.__with_libyaml__):
        raise ValueError('Unexpected YAML reader or binary extension.')
    return dict(**host, node=node_runtime(), locks=pins, installed=dict(versions),
                yaml_version=YAML_VERSION, yaml_sha256=YAML_DIGEST, wrapper=digest(YAML / SCRIPT))


def preflight(sha: str, tree: str, route: str, probe: bool) -> dict[str, object]:
    """The bootstrap and runner must see the same checked-out code, pins and host."""
    validate(sha, tree, route)
    if Path.cwd() != WORK or digest(WORK / 'tests' / SCRIPT) != digest(YAML / SCRIPT):
        raise ValueError('The checked-out wrapper must match the launcher.')
    clean(WORK, sha, tree)
    return dict(sha=sha, tree=tree, route=route, probe=probe, **environment())


def require_preflight(out: Path, sha: str, tree: str, route: str) -> dict[str, object]:
    """Called by ci_job_local.py before any workflow command or output creation."""
    isolation()
    if Path(out) != OUT or set(OUT.iterdir()) != {OUT / HOST} or (OUT / HOST).is_symlink():
        raise ValueError('Expected one fresh container preflight record.')
    expected = preflight(sha, tree, route, False)
    if (OUT / HOST).read_text() != render(expected):
        raise ValueError('Changed container preflight record.')
    return expected


def render(record: Mapping[str, object]) -> str:
    return json.dumps(record, sort_keys=True, indent=2) + '\n'


def _inventory(folder: Path, names: set[str]) -> None:
    """Require the exact immediate children and reject links before following any path."""
    if (folder.is_symlink() or not folder.is_dir() or {p.name for p in folder.iterdir()} != names
            or any((folder / name).is_symlink() for name in names)):
        raise ValueError(f'Missing, extra or linked local evidence in {folder}.')


def _matches(path: Path, expected: object) -> None:
    """Compare the writer's exact encoding, including JSON types, order of rows and duplicate keys."""
    text = json.dumps(expected, indent=2, sort_keys=True, allow_nan=False) + '\n'
    if path.is_symlink() or not path.is_file() or path.stat().st_nlink != 1 or path.read_bytes() != text.encode('utf-8'):
        raise ValueError(f'Inconsistent local evidence in {path}.')


def _record(path: Path) -> dict:
    """Read only a canonical, unaliased object. Re-encoding also rejects duplicate fields."""
    if path.is_symlink() or not path.is_file() or path.stat().st_nlink != 1:
        raise ValueError(f'Expected a regular local record at {path}.')
    row = json.loads(path.read_bytes())
    if not isinstance(row, dict):
        raise ValueError(f'Expected an object at {path}.')
    _matches(path, row)
    return row


def _host(out: Path, scope: Mapping[str, str], *, probe: bool, node: bool) -> None:
    """Require every field observed by preflight, including both locks and the mounted wrapper."""
    _matches(out / HOST, dict(scope, **ARM, probe=probe, node=NODE_PIN if node else None,
                              installed=PACKAGES, locks=LOCKS, yaml_version=YAML_VERSION,
                              yaml_sha256=YAML_DIGEST, wrapper=digest(Path(__file__))))


def _job_steps(folder: Path, instance: Instance, artifacts: dict[str, dict[str, str]]) -> None:
    """Verify the ordered action ledger, retained child transcripts and their parsed results."""
    import ci_job_local as runner
    from ci_results_local import check_results

    path = folder / 'steps.json'
    if not folder.is_dir() or path.is_symlink() or not path.is_file():
        raise ValueError(f'Missing step evidence in {folder}.')
    rows = json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(rows, list) or len(rows) != len(instance.steps):
        raise ValueError(f'Expected one row per selected step in {folder}.')
    files = {path.name}
    checked = []
    # Each step is rounded to milliseconds. Count only the provable lower bound in half-ms units.
    minimum = 0
    for index, (step, row) in enumerate(zip(instance.steps, rows, strict=True)):
        seconds = row.get('seconds') if isinstance(row, dict) else None
        if (type(seconds) is not float or not math.isfinite(seconds)
                or math.copysign(1., seconds) < 0 or round(seconds, 3) != seconds):
            raise ValueError(f'Invalid timing for {folder} step {index}.')
        result = dict(step=runner.title(step), index=index, seconds=seconds)
        action = step.get('uses')
        if action in (runner.UPLOAD, runner.DOWNLOAD):
            key = step['with']['name']
            result.update(status='transferred', manifest=artifacts[key])
        elif action or step['run'] in runner.SETUP:
            result.update(status='supplied by container', substitute=action or step['run'])
        else:
            # Only a shell dispatch checks the remaining job budget. This row also includes
            # post-command parsing, so neither its duration nor a final transfer proves an overrun.
            if minimum > 2000 * instance.timeout:
                raise ValueError(f'No time left to run {folder} step {index}.')
            log = folder / f'{index:02}.log'
            if log.is_symlink() or not log.is_file():
                raise ValueError(f'Missing or linked command transcript {log}.')
            files.add(log.name)
            exports = []
            if 'GITHUB_ENV' in step['run']:
                exports = sorted(re.findall(r'(RISK_FRESH_\w+|RELEASE_RUN(?:_H2_UNDONE)?)=', step['run']))
            result.update(status='passed', exports=exports, log_sha256=digest(log),
                          results=check_results(instance.job, instance.part, step, log))
        minimum += max(0, 2 * round(1000 * min(seconds, instance.timeout + 1)) - 1)
        checked.append(result)
    _inventory(folder, files)
    _matches(path, checked)


def completed(out: Path, scope: Mapping[str, str], requested: list[str], target: Selection) -> None:
    """Reconstruct this invocation from the clean source, without trusting the child's selected jobs."""
    clean(WORK, scope['sha'], scope['tree'])
    import ci_job_local as runner
    from ci_artifacts_local import required

    if runner.ROOT != WORK:
        raise ValueError('The workflow planner must come from the detached checkout.')
    selected = runner.plan(runner.read(), runner.Scope(**scope), requested, target)
    host = _record(out / HOST)
    _host(out, scope, probe=False, node=host.get('node') is not None)
    runner.require_runtime(selected, host)
    jobs = out / 'local-jobs'
    names = [item.job + ('-' + item.part if item.part else '') for item in selected]
    keys = {step['with']['name'] for item in selected for step in item.steps if step.get('uses') == runner.UPLOAD}
    entries = {'plan.json', 'finished.json', *names}
    if keys:
        entries.add('artifacts')
    _inventory(jobs, entries)
    _matches(jobs / 'plan.json', dict(scope=scope, requested=requested, target=target,
                                     workflow=digest(runner.WORKFLOW), jobs=[asdict(x) for x in selected]))
    manifests = {}
    if keys:
        _inventory(jobs / 'artifacts', keys)
        for key in sorted(keys):
            folder = jobs / 'artifacts' / key
            required(key, folder, WORK)
            manifests[key] = runner.manifest(folder)
    _matches(jobs / 'finished.json', dict(scope=scope, jobs=len(selected), artifacts=manifests,
                                         cutover_accepted=False))
    for name, item in zip(names, selected, strict=True):
        _job_steps(jobs / name, item, manifests)


def inside(args: argparse.Namespace, target: list[str]) -> int:
    """Start a clean clone before invoking the YAML runner. Never upgrade a host probe to a job."""
    isolation()
    if any(OUT.iterdir()) or WORK.exists():
        raise ValueError('Expected fresh container work and output folders.')
    sys.path.insert(0, str(YAML))
    clone(SOURCE, WORK, args.sha, args.tree)
    os.chdir(WORK)
    record = preflight(args.sha, args.tree, args.route, args.probe)
    with (OUT / HOST).open('x') as output:
        output.write(render(record))
    if args.probe:
        print('Container and clone probe only. No jobs executed.', flush=True)
        return 0
    result = subprocess.run([PYTHON, RUNNER, '--out', str(OUT), *target])
    if result.returncode == 0:
        # Python -I isolates the wrapper. Import only the checked-out verifier modules after the probe.
        sys.path.insert(1, str(WORK / 'tests'))
        completed(OUT, dict(sha=args.sha, tree=args.tree, route=args.route), args.jobs, args.step)
        _matches(OUT / HOST, record)
        if node_runtime() != record['node']:
            raise ValueError('Host preflight changed during the run.')
        clean(WORK, args.sha, args.tree)
    return result.returncode


def launch(repo: Path, out: Path, target: list[str], node_binary: Path | None = None) -> int:
    """Use a local Unix daemon and a cached, immutable Linux image only."""
    repo, out = paths(repo, out)
    if os.environ.get('DOCKER_CONTEXT') and os.environ.get('DOCKER_HOST'):
        raise ValueError('Ambiguous Docker endpoint.')
    endpoint = os.environ.get('DOCKER_HOST') or subprocess.check_output(
        ['docker', 'context', 'inspect', '--format', '{{.Endpoints.docker.Host}}'], text=True).strip()
    if not endpoint.startswith('unix:///'):
        raise ValueError('Expected a local Docker socket.')
    if subprocess.check_output(['docker', 'info', '--format', '{{.Architecture}}'], text=True).strip() != 'aarch64':
        raise ValueError('Expected a native ARM64 Docker daemon.')
    image = subprocess.check_output(['docker', 'image', 'inspect', IMAGE, '--format',
                                     '{{.Id}} {{.Os}} {{.Architecture}}'], text=True).strip()
    if image != IMAGE + ' linux arm64':
        raise ValueError('Local Docker image ID or platform mismatch.')
    with TemporaryDirectory(dir=out.parent, prefix='b4-reader-') as temp:
        if node_binary is not None:
            stage_node(repo, Path(temp), node_binary)
        stage(Path(temp))
        out.mkdir()
        proc = subprocess.run(command(repo, out, Path(temp), target, node=node_binary is not None))
    with (out / 'container-result.json').open('x') as result:
        result.write(render(dict(image=IMAGE, arguments=target, returncode=proc.returncode)))
    if proc.returncode == 0:
        check_exit(out, target, repo=repo, node=node_binary is not None)
    return proc.returncode


def paired_request(parser: argparse.ArgumentParser, args: argparse.Namespace) -> None:
    """Bind both sides of the wrapper and the checked-out runner to one ordered request."""
    if args.two_routes != 1 or args.route != 'full' or args.step is not None or args.jobs or getattr(args, 'probe', False):
        parser.error('use --two-routes once with --route full and no other selection')
    args.jobs = [job for job, _ in TWO_ROUTES]
    args.step = TWO_ROUTES


def _request(argv: Sequence[str] | None) -> tuple[argparse.Namespace, list[str]]:
    """Normalize the selection once for launch, inner execution and post-exit checking."""
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument('--repo', type=Path)
    parser.add_argument('--out', type=Path)
    parser.add_argument('--node-binary', type=Path)
    parser.add_argument('--inside', action='store_true', help=argparse.SUPPRESS)
    parser.add_argument('--sha', required=True)
    parser.add_argument('--tree', required=True)
    parser.add_argument('--route', required=True, choices=['full', 'integration'])
    parser.add_argument('--step')
    parser.add_argument('--two-routes', action='count', default=0)
    parser.add_argument('--probe', action='store_true')
    parser.add_argument('jobs', nargs='*')
    args = parser.parse_args(argv)
    validate(args.sha, args.tree, args.route)
    if args.inside != (args.repo is None and args.out is None) or (args.repo is None) != (args.out is None):
        parser.error('supply --repo and --out to the local wrapper only')
    if args.inside and args.node_binary is not None:
        parser.error('--node-binary is a launcher option only')
    if len(set(args.jobs)) != len(args.jobs) or any(not re.fullmatch('[A-Za-z_][A-Za-z0-9_-]*', job) for job in args.jobs):
        parser.error('use distinct job names')
    if not args.two_routes and (args.probe == bool(args.jobs) or args.step is not None
                                and (not args.step.strip() or len(args.jobs) != 1)):
        parser.error('choose --probe or named jobs, with --step only for one job')
    target = ['--sha', args.sha, '--tree', args.tree, '--route', args.route]
    if args.two_routes:
        paired_request(parser, args)
        target.append('--two-routes')
    else:
        if args.step:
            target.extend(['--step', args.step])
        target.extend(['--probe'] if args.probe else args.jobs)
    return args, target


def check_exit(out: Path, target: list[str], *, repo: Path, node: bool) -> None:
    """Check the outer report against the original invocation after a successful guest exit.

    The detached guest has already replayed the actual commands, logs and artifacts in completed().
    Checking these summaries later cannot establish that replay independently.
    """
    args, normalized = _request(['--inside', *target])
    if normalized != target or type(node) is not bool:
        raise ValueError('Expected the original normalized invocation and runtime choice.')
    scope = dict(sha=args.sha, tree=args.tree, route=args.route)
    _inventory(out, {HOST, 'container-result.json'} | (set() if args.probe else {'local-jobs'}))
    _matches(out / 'container-result.json', dict(image=IMAGE, arguments=target, returncode=0))
    _host(out, scope, probe=args.probe, node=node)
    if args.probe:
        return
    jobs = out / 'local-jobs'
    plan = _record(jobs / 'plan.json')
    workflow = workflow_digest(repo, args.sha, args.tree)
    selected = plan.get('jobs')
    if not isinstance(selected, list) or not selected:
        raise ValueError('Missing job plan.')
    names = set()
    for item in selected:
        if not isinstance(item, dict) or not all(isinstance(item.get(k), str) for k in ('job', 'part')):
            raise ValueError('Missing job identity.')
        name = item['job'] + ('-' + item['part'] if item['part'] else '')
        if not re.fullmatch('[A-Za-z_][A-Za-z0-9_-]*', name) or name in names or not (jobs / name).is_dir():
            raise ValueError('Invalid, duplicate or absent job.')
        names.add(name)
    if not set(args.jobs) <= {item['job'] for item in selected}:
        raise ValueError('Requested job absent from plan.')
    _matches(jobs / 'plan.json', dict(scope=scope, requested=args.jobs, target=args.step,
                                      workflow=workflow, jobs=selected))
    finished = _record(jobs / 'finished.json')
    artifacts = finished.get('artifacts')
    if not isinstance(artifacts, dict):
        raise ValueError('Missing artifact inventory.')
    _inventory(jobs, names | {'plan.json', 'finished.json'} | ({'artifacts'} if artifacts else set()))
    _matches(jobs / 'finished.json', dict(scope=scope, jobs=len(selected), artifacts=artifacts,
                                          cutover_accepted=False))


def main(argv: Sequence[str] | None = None) -> int:
    """Enter the isolated guest or launch it with an independently checked request."""
    args, target = _request(argv)
    return inside(args, target) if args.inside else launch(args.repo, args.out, target, args.node_binary)


if __name__ == '__main__':
    raise SystemExit(main())
