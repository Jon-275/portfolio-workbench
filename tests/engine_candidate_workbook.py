"""Build the engine candidate once per tree hash, and find it for the tests that read it.

Design K-6, 2.4 and end-state 8. The candidate is built by ``tools/build_model.sh
--engine-candidate`` from the inputs this module hashes (``INPUTS``). It is cached under the
ignored ``scratch/engine-candidate/<hash>/`` and never written anywhere else in the
repository. In CI, ``fresh_workbooks`` builds it once and uploads that folder as the
``engine-candidate`` artifact; the job that reads it sets ``ENGINE_CANDIDATE`` to the
downloaded file, and this module checks the artifact's tree hash against the checkout's.

A test that reads the candidate calls ``candidate()``. A missing or mismatched candidate
fails the test; it is never skipped. The harness copy (the candidate plus the harness test
modules, for end-states 1, 3, 6 and 9) is added by K-6d, beside this product candidate.
"""

from __future__ import annotations

import argparse
from collections.abc import Iterable, Sequence
from hashlib import sha256
import os
from pathlib import Path
import shutil
import subprocess
import sys

ROOT = Path(__file__).resolve().parents[1]
CACHE = ROOT / 'scratch' / 'engine-candidate'
NAME = 'retirement-model.xlsm'
HASH_FILE = 'tree-hash.txt'
INPUTS = ('tools', 'contracts', 'workbook/build-template.xlsx')
SKIPPED_PARTS = ('__pycache__', '.DS_Store')
ENVIRONMENT = 'ENGINE_CANDIDATE'


class CandidateMissing(AssertionError):
    """The engine candidate is not built, or was built from a different tree."""


def input_files(root: Path = ROOT) -> list[Path]:
    """Every file the candidate build reads, in a fixed order."""
    found: list[Path] = []
    for item in INPUTS:
        path = root / item
        files: Iterable[Path] = [path] if path.is_file() else path.rglob('*')
        found.extend(file for file in files if file.is_file() and not set(file.parts) & set(SKIPPED_PARTS)
                     and file.suffix != '.pyc')
    return sorted(found, key=lambda file: file.relative_to(root).as_posix())


def tree_hash(root: Path = ROOT) -> str:
    """The SHA-256 of each input file's path and content, in order."""
    digest = sha256()
    for file in input_files(root):
        digest.update(file.relative_to(root).as_posix().encode('utf-8') + b'\0')
        digest.update(sha256(file.read_bytes()).digest())
    return digest.hexdigest()


def cached(root: Path = ROOT) -> Path:
    """Where the candidate for this tree lives in the cache."""
    return root / 'scratch' / 'engine-candidate' / tree_hash(root) / NAME


def candidate(*, build: bool = True) -> Path:
    """The engine candidate for this tree: from ``ENGINE_CANDIDATE``, the cache, or a new build.

    ``ENGINE_CANDIDATE`` must name a file whose folder holds the tree hash of this checkout.
    Without it, a cached candidate is used, or one is built when ``build`` is true.
    """
    expected = tree_hash()
    given = os.environ.get(ENVIRONMENT)
    if given:
        path = Path(given)
        recorded = path.with_name(HASH_FILE)
        if not path.is_file() or not recorded.is_file():
            raise CandidateMissing(f'{ENVIRONMENT} names no built candidate with its {HASH_FILE}: {path}')
        if recorded.read_text(encoding='ascii').strip() != expected:
            raise CandidateMissing(f'The candidate at {path} was built from another tree.')
        return path
    path = cached()
    if path.is_file():
        return path
    if not build:
        raise CandidateMissing(f'No engine candidate is built for this tree; run {Path(__file__).name} --build.')
    return build_candidate(expected)


def build_candidate(expected: str | None = None) -> Path:
    """Build the candidate into the cache with ``build_model.sh --engine-candidate`` and record its tree hash."""
    expected = expected or tree_hash()
    folder = CACHE / expected
    if (folder / NAME).is_file():
        return folder / NAME
    staging = CACHE / f'.{expected}.building'
    shutil.rmtree(staging, ignore_errors=True)
    staging.mkdir(parents=True)
    environment = {**os.environ, 'PYTHON_BIN': os.environ.get('PYTHON_BIN', sys.executable)}
    result = subprocess.run(['bash', str(ROOT / 'tools' / 'build_model.sh'), '--engine-candidate',
                             str(ROOT / 'workbook' / 'build-template.xlsx'), str(staging / NAME)],
                            cwd=ROOT, env=environment, check=False)
    if result.returncode:
        shutil.rmtree(staging, ignore_errors=True)
        raise CandidateMissing(f'The engine candidate build failed with exit code {result.returncode}.')
    if tree_hash() != expected:
        shutil.rmtree(staging, ignore_errors=True)
        raise CandidateMissing('The tree changed during the candidate build.')
    (staging / HASH_FILE).write_text(expected + '\n', encoding='ascii')
    staging.rename(folder)
    return folder / NAME


def main(arguments: Sequence[str] | None = None) -> int:
    """Print the tree hash, or build the candidate and print its path."""
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    action = parser.add_mutually_exclusive_group(required=True)
    action.add_argument('--hash', action='store_true', help='Print the tree hash of the candidate inputs.')
    action.add_argument('--build', action='store_true', help='Build the candidate for this tree if needed.')
    options = parser.parse_args(arguments)
    if options.hash:
        print(tree_hash())
        return 0
    path = candidate(build=True)
    print(f'ENGINE_CANDIDATE {path}')
    print(f'ENGINE_CANDIDATE_SHA256 {sha256(path.read_bytes()).hexdigest()}')
    return 0


if __name__ == '__main__':
    sys.exit(main())
