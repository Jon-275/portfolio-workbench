"""Build the engine candidate once per tree hash, and find it for the tests that read it.

Design K-6, 2.4 and end-state 8. The candidate is the engine workbook before any plan is priced:
the base ledgers are empty and both optional analyses are unrun. ``build_candidate`` authors the
draft from the inputs this module hashes (``INPUTS``), recalculates it once in Calc, builds the
engine workbook from it, packages the engine modules and audits the package. The calculated
draft is kept beside the candidate as ``release-example.xlsx``: it is what the candidate is
compared with, cell by cell (B15). It holds no trial model (cutover unit K9-4) and no formula model
(unit K9-5), so the comparison of recalculated report values (B13) retired. The candidate is cached
under the ignored ``scratch/engine-candidate/<hash>/`` and never written anywhere else in the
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
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]
CACHE = ROOT / 'scratch' / 'engine-candidate'
NAME = 'portfolioworkbench-model.xlsm'
# The calculated draft the candidate is built from, kept beside it.
EXAMPLE = 'release-example.xlsx'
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


def author(folder: Path) -> Path:
    """Author the draft the engine workbook is built from, and return it."""
    plan, authored, draft = (folder / name for name in ('plan.json', 'authored.xlsx', 'draft.xlsx'))
    template = ROOT / 'workbook' / 'build-template.xlsx'
    for tool, *arguments in (('model_plan.py', '--test-ordered-state-catalog-runtime', template, plan),
                             ('author_model.py', plan, authored),
                             ('package_model.py', template, plan, authored, draft)):
        subprocess.run([sys.executable, ROOT / 'tools' / tool, *arguments], cwd=ROOT, check=True,
                       stdout=subprocess.DEVNULL)
    return draft


def build_into(folder: Path, *, timeout: int = 600) -> None:
    """Build the candidate and the calculated draft it is compared with into an empty folder."""
    sys.path.insert(0, str(ROOT / 'tools'))
    from check_workbook_commit import audit_engine_candidate
    from engine_candidate import build
    from package_macro import package_engine_candidate
    from workbook_recalc import clear_formula_results, recalculate

    with TemporaryDirectory(dir=folder) as scratch:
        work = Path(scratch)
        draft = author(work)
        clean, engine = work / 'clean' / 'retirement-model.xlsx', work / 'engine.xlsx'
        clean.parent.mkdir()
        clear_formula_results(draft, clean)
        calculated = recalculate(clean, work / 'calculated', work / 'profile',
                                 os.environ.get('SOFFICE_BIN', 'soffice'), timeout)
        example = work / EXAMPLE
        subprocess.run([sys.executable, ROOT / 'tools' / 'cache_model.py', draft, calculated, example],
                       cwd=ROOT, check=True, stdout=subprocess.DEVNULL)
        build(example, engine)
        package_engine_candidate(engine, work / NAME)
        if audit_engine_candidate(work / NAME):
            raise ValueError('The engine candidate failed its audit.')
        os.link(example, folder / EXAMPLE)
        os.link(work / NAME, folder / NAME)


def build_candidate(expected: str | None = None) -> Path:
    """Build the candidate into the cache and record its tree hash."""
    expected = expected or tree_hash()
    folder = CACHE / expected
    if (folder / NAME).is_file():
        return folder / NAME
    sys.path.insert(0, str(ROOT / 'tools'))
    from workbook_recalc import RecalculationError

    staging = CACHE / f'.{expected}.building'
    shutil.rmtree(staging, ignore_errors=True)
    staging.mkdir(parents=True)
    try:
        build_into(staging)
    except (OSError, ValueError, subprocess.SubprocessError, RecalculationError) as error:
        shutil.rmtree(staging, ignore_errors=True)
        raise CandidateMissing(f'The engine candidate build failed: {error}') from error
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
