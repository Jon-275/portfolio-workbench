"""Give a shallow hosted job the published test record without checking out another workbook."""
from __future__ import annotations

from hashlib import sha256
import os
from pathlib import Path
import subprocess

from fresh_risk_fixture import FORMULA_COMMIT, FORMULA_SHA256, ROOT


def prepare(root: Path, *, hosted: bool = False) -> None:
    """Verify the historical object locally. Only shallow Actions jobs can fetch its fixed commit."""
    source = f'{FORMULA_COMMIT}:workbook/retirement-model.xlsm'
    env = {**os.environ, 'GIT_NO_LAZY_FETCH': '1'}

    def read() -> subprocess.CompletedProcess[bytes]:
        """Read the object without writing it to the workspace."""
        return subprocess.run(['git', 'cat-file', 'blob', source], cwd=root, env=env, capture_output=True)

    record = read()
    if record.returncode and hosted:
        shallow = subprocess.check_output(['git', 'rev-parse', '--is-shallow-repository'], cwd=root, env=env)
        if shallow.strip() == b'true':
            subprocess.run(['git', 'fetch', '--no-tags', '--no-write-fetch-head', '--depth=1', 'origin', FORMULA_COMMIT],
                           cwd=root, env=env, check=True)
            record = read()
    if record.returncode or sha256(record.stdout).hexdigest() != FORMULA_SHA256:
        raise ValueError(f'Missing or incorrect published test record at {source}.')
    print(f'Published test record verified at {FORMULA_COMMIT}.')


if __name__ == '__main__':
    prepare(ROOT, hosted=os.environ.get('GITHUB_ACTIONS') == 'true')
