# Build the workbook

**Goal:** a workbook from this source, with the fictional example calculated and the optional analyses not run.

[Maintainer tasks](../../tests/README.md)

## Before you start

- [Set up a working copy](set-up.md), with LibreOffice.
- Close other LibreOffice jobs.
- Rebuild after any change under `tools/` or `contracts/`, or to `workbook/build-template.xlsx`.

## Steps

1. Build into a new folder.

   ```sh
   mkdir -p scratch
   build_dir=$(mktemp -d scratch/build.XXXXXXXX)
   export RISK_FRESH_WORKBOOK="$PWD/$build_dir/portfolioworkbench-model.xlsm"
   bash tools/build_model.sh workbook/build-template.xlsx "$RISK_FRESH_WORKBOOK"
   ```

2. Compare the seven ledgers with Python, and check that the optional results are empty.

   ```sh
   python -m unittest test_engine_cutover.Cutover.test_shipped_values_equal_python \
     test_release_empty_results.EmptyResultsWidthTests.test_release_ships_empty
   ```

3. Check the entry sheet and its limits in Calc.

   ```sh
   python tests/ordered_inputs_acceptance.py "$RISK_FRESH_WORKBOOK"
   ```

4. Check the size and formula limits.

   ```sh
   python tools/workbook_budget.py "$RISK_FRESH_WORKBOOK"
   python -m unittest test_workbook_budget
   ```

5. To check a completed market run, make one with the independent Python runner.

   ```sh
   python tests/release_example_run.py "$RISK_FRESH_WORKBOOK" "$build_dir/run.xlsx"
   python tests/native_capture_acceptance.py "$build_dir/run.xlsx" --codes pairs
   ```

Keep `RISK_FRESH_WORKBOOK` set. Later checks read the same build.

## What you should see

The build holds the Texas Single example with every ledger filled. **Summary** shows the plan and prompts for the market run. Each command ends without an error.

## If it differs

| Finding | What to do |
| --- | --- |
| The output already exists | Choose a new folder. The build never writes over a file |
| A ledger value differs from Python | Find which engine changed. See [check a change](check-a-change.md) |
| A figure is over its limit | Shorten the formula or reduce the cells. Raise a limit only with a reason in the pull request |
| A figure is more than 2% under its limit | Lower the limit in `tests/workbook_budget.json` in the same change |
| LibreOffice is not found | Add `soffice` to your path, as in [set up](set-up.md). On a Mac the build runs its Calc step inside LibreOffice. On Linux, also install the system package `python3-uno` |

## Next

[Check a change](check-a-change.md), then [check in Excel for Mac](check-in-excel.md).

## Size and formula limits

`tests/workbook_budget.json` has one block for each kind of workbook: `tracked`, `v1.8.0`, `build` and `engine_candidate`. Each block limits the worksheet XML, formula cells, longest formula, volatile formulas and sheets. `tracked` also limits the file size. Four limits hold for every build:

| Measure | Limit |
| --- | ---: |
| Longest formula, characters | 800 |
| Formula cells | 150,000 |
| Sheets | 27 |
| File size, bytes | 3,000,000 |

A formula over 800 characters is cut at build time. `tools/formula_split.py` moves whole arguments to hidden helper cells on the same sheet. To read such a formula in full, use `engine_candidate.whole_formula`.

## The engine candidate

The engine checks read a second build, in which no plan is calculated. It is stored under the ignored `scratch/engine-candidate/` folder by the hash of its source.

```sh
python tests/engine_candidate_workbook.py --build
```

A test that needs the candidate fails when it is missing or belongs to another tree. Set `ENGINE_CANDIDATE` to use a downloaded one.
