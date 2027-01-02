# Set up a working copy

**Goal:** a computer that can build the workbook and run its checks.

[Maintainer tasks](../../tests/README.md)

## Before you start

- Python 3.12, which the hosted checks use. The tools accept 3.11 or later.
- Git, and [uv](https://docs.astral.sh/uv/) for dev-loop.
- LibreOffice for builds and Calc checks. Tests that need it are skipped by name when it is absent.
- Excel for Mac for the checks that only Excel can show.

## Steps

1. Clone the repository. Use one worktree for each task.
2. From the repository root, create the environment and install the locked packages.

   ```sh
   python3.12 -m venv .venv
   source .venv/bin/activate
   python -m pip install --require-hashes -r tools/requirements-test.txt
   ```

3. Turn on the privacy hook. It checks each workbook before a commit.

   ```sh
   git config --local core.hooksPath .githooks
   ```

4. If `soffice` is not on your path, add it. Some checks read only the path, so `SOFFICE_BIN` alone is not enough.

   ```sh
   export PATH="$PATH:/Applications/LibreOffice.app/Contents/MacOS"
   ```

5. Install the pinned dev-loop.

   ```sh
   uv tool install --force --python 3.12 'git+https://github.com/Jon-275/dev-loop@48e3ed7581be038dc700e461b5082390190a6666' # v0.15.0
   ```

6. Check the result.

   ```sh
   python tools/preflight.py
   devloop doctor --check
   ```

The other maintainer pages assume an active environment, the repository root as the working folder and this setting:

```sh
export PYTHONPATH=tools:tests
```

## What you should see

`preflight.py` prints the Python version, the LibreOffice build and the SHA-256 of the template and the tracked workbook. It ends without a finding. `devloop doctor` reports a healthy setup.

## If it differs

| Message | What to do |
| --- | --- |
| A package differs from the lock | Install from the lock again in a new environment |
| LibreOffice is missing | Install it or add it to your path, as in step 4. Without it, name the skipped tests in the pull request |
| The hook reports a workbook | Keep the file out of the commit. A personal workbook belongs outside the repository |

## Next

[Build the workbook](build.md) or [check a change](check-a-change.md).

## Change a package version

`tools/requirements.txt` builds the workbook. `tools/requirements-test.txt` adds the PDF checks. Edit the matching `.in` file, then compile both locks.

```sh
for name in requirements requirements-test; do
  uv pip compile "tools/$name.in" --generate-hashes --universal --python-version 3.11 -o "tools/$name.txt"
done
```

Three modules in `tests/cutover/` read the workflow with PyYAML 6.0.4: `check_documents`, `check_fresh_diagnostic` and `check_registered_modes`. The locks leave it out, so their tests are skipped until you install it.

## Work in Linux

Use the [ARM64 container](../../dev/arm64/README.md) for Linux checks on Apple silicon.
