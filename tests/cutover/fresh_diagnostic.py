"""Opt-in B4 first-build resource trace. No release evidence, retries, or timeout changes.

Run from this checkout with -I -B. Use --execute, --repo (main checkout), --out
(new external directory), --sha and --tree (independent, full object IDs).
"""
from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import shutil
import sys
from threading import Event
import time
from typing import Any

HERE = Path(__file__).resolve()
sys.path.insert(0, str(HERE.parent if HERE.parent == Path('/yaml') else HERE.parents[1]))
import ci_container_local as ci  # noqa: E402

STEP = 'Build the plain and ordered workbooks from this commit'
CG, PROC, TRACE = map(Path, ('/sys/fs/cgroup', '/proc', '/trace'))
base_command = ci.command
ROLES = {'soffice': 'calc', 'soffice.bin': 'calc', 'oosplash': 'calc',
         'model_plan.py': 'plan', 'author_model.py': 'author', 'package_model.py': 'package',
         'package_macro.py': 'macro', 'model_acceptance.py': 'acceptance'}


def target(sha: str, tree: str) -> list[str]:
    """Keep setup, both original builds and all their original clocks."""
    ci.validate(sha, tree, 'full')
    return ['--sha', sha, '--tree', tree, '--route', 'full', '--step', STEP, 'fresh_workbooks']


def numeric_fields(file: Path) -> dict[str, int]:
    """Select integer counters only, including colon-delimited proc values with units."""
    try:
        lines = file.read_text().splitlines()
    except OSError:
        return {}
    return {row[0].rstrip(':'): int(row[1]) for line in lines
            if len(row := line.split()) > 1 and row[1].isdigit()}


def processes(proc: Path) -> list[dict[str, Any]]:
    """Collect only allow-listed phase labels and resource values. PIDs can vanish mid-read."""
    rows = []
    for folder in proc.glob('[0-9]*'):
        try:
            args = (folder / 'cmdline').read_bytes().split(b'\0')
            tokens = [os.fsdecode(arg.rsplit(b'/', 1)[-1]) for arg in args[:5]]
            role = next((ROLES[word] for word in tokens if word in ROLES), None)
            if not role and b'--soffice' in args:
                role = 'bootstrap'
            if not role:
                continue
            stat = (folder / 'stat').read_text().rsplit(') ', 1)[1].split()
            rows.append(dict(pid=int(folder.name), role=role, state=stat[0], start_ticks=int(stat[19]),
                             cpu_ticks=int(stat[11]) + int(stat[12]),
                             rss_kib=numeric_fields(folder / 'status').get('VmRSS')))
        except (OSError, IndexError, ValueError):
            continue
    return rows


def snapshot(cg: Path, proc: Path) -> dict[str, Any]:
    """Separate the cgroup cap from guest memory. Unavailable counters remain unknown."""
    data: dict[str, Any] = {}
    for name in ('memory.current', 'memory.peak', 'memory.max', 'memory.swap.current', 'cpu.max'):
        try:
            raw = (cg / name).read_text().strip()
            data[name] = int(raw) if raw.isdigit() else raw
        except OSError:
            data[name] = None
    for name in ('memory.events', 'cpu.stat'):
        data[name] = numeric_fields(cg / name)
    for name in ('memory.pressure', 'cpu.pressure'):
        try:
            rows = (cg / name).read_text().splitlines()
        except OSError:
            rows = []
        data[name + '_usec'] = {line.split()[0]: int(token[6:]) for line in rows for token in line.split()
                                if token.startswith('total=') and token[6:].isdigit()}
    data['memory.stat'] = {k: v for k, v in numeric_fields(cg / 'memory.stat').items()
                           if k in {'anon', 'file', 'pgmajfault', 'pgscan', 'pgsteal'}}
    data.update({k + '_kib': v for k, v in numeric_fields(proc / 'meminfo').items()
                 if k in {'MemAvailable', 'MemTotal', 'SwapFree', 'SwapTotal'}})
    data['processes'] = processes(proc)
    return data


def oom_delta(trace: Path) -> int | None:
    """Return only observed kills between samples. Neither rc 137 nor a timeout proves OOM."""
    try:
        rows = [json.loads(row) for row in (trace / 'samples.jsonl').read_text().splitlines()]
        if len(rows) < 2 or rows[0]['event'] != 'start' or rows[-1]['event'] != 'end':
            return None
        counts = [row['memory.events']['oom_kill'] for row in rows]
    except (OSError, ValueError, TypeError, KeyError):
        return None
    if any(type(x) is not int or x < 0 for x in counts) or counts != sorted(counts):
        return None
    return counts[-1] - counts[0]


def guest(args: list[str]) -> int:
    """Observe from the existing wrapper process, outside the selected job and its output."""
    if len(args) != 9 or args != target(args[1], args[3]):
        raise ValueError('Expected exactly the first fresh build step.')
    ci.isolation()
    started = time.monotonic()
    stop = Event()
    with (TRACE / 'samples.jsonl').open('x', buffering=1) as output:
        def record(event: str) -> None:
            stamp = dict(event=event, seconds=round(time.monotonic() - started, 3),
                         ticks_per_second=os.sysconf('SC_CLK_TCK'))
            output.write(json.dumps({**stamp, **snapshot(CG, PROC)}, sort_keys=True) + '\n')

        def sample() -> None:
            while not stop.wait(5):
                record('sample')

        record('start')
        with ThreadPoolExecutor(max_workers=1) as worker:
            task = worker.submit(sample)
            try:
                return ci.main(['--inside', *args])
            finally:
                stop.set()
                task.result()
                record('end')


def observed_command(repo: Path, out: Path, folder: Path, args: list[str], *, node: bool) -> list[str]:
    """Add a sibling trace bind and start the observer before delegating to the intact bootstrap."""
    cmd = base_command(repo, out, folder, args, node=node)
    tail = [ci.IMAGE, '-I', '-B', str(ci.YAML / ci.SCRIPT), '--inside', *args]
    if cmd[-len(tail):] != tail or cmd.count('--entrypoint') != 1:
        raise ValueError('Review the changed B4 launcher before tracing.')
    shutil.copyfile(HERE, folder / HERE.name)
    cmd[cmd.index(str(ci.YAML / ci.SCRIPT))] = str(ci.YAML / HERE.name)
    index = cmd.index('--entrypoint')
    cmd[index:index] = ['--mount', f'type=bind,src={out.parent}/trace,dst=/trace']
    return cmd


def launch(repo: Path, out: Path, sha: str, tree: str, node: Path | None = None) -> int:
    """Reuse all B4 local endpoint, environment, checkout, replay and result checks."""
    from unittest.mock import patch

    args = target(sha, tree)
    repo, out = ci.paths(repo, out)
    if out.is_relative_to(HERE.parents[2]):
        raise ValueError('Keep traces outside the diagnostic checkout.')
    out.mkdir()
    trace = out / 'trace'
    trace.mkdir()
    metadata = dict(acceptance=False, target=args, image=ci.IMAGE, observer=ci.digest(HERE),
                    wrapper=ci.digest(Path(ci.__file__)), node_requested=node is not None)
    (out / 'request.json').write_text(ci.render(metadata))
    begin = time.monotonic()
    # Scope the additional bind to this host invocation only. No guest function is patched.
    with patch.object(ci, 'command', observed_command):
        status = ci.launch(repo, out / 'run', args, node)
    result = dict(**metadata, returncode=status, seconds=round(time.monotonic() - begin, 3),
                  oom_kills=oom_delta(trace))
    (out / 'diagnostic.json').write_text(ci.render(result))
    print(ci.render(result))
    return status


def main(argv: list[str]) -> int:
    """Require explicit local execution. The guest accepts only the fixed step and host pins."""
    if argv[:1] == ['--inside']:
        return guest(argv[1:])
    parser = argparse.ArgumentParser(description=__doc__, allow_abbrev=False)
    parser.add_argument('--execute', action='store_true', required=True)
    parser.add_argument('--repo', type=Path, required=True)
    parser.add_argument('--out', type=Path, required=True)
    parser.add_argument('--node-binary', type=Path, help='Use the pinned Node bind from the two earlier runs.')
    parser.add_argument('--sha', required=True)
    parser.add_argument('--tree', required=True)
    opts = parser.parse_args(argv)
    return launch(opts.repo, opts.out, opts.sha, opts.tree, opts.node_binary)


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))
