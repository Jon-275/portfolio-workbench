# Hosted checks

**Goal:** know what runs on a pull request, what its result covers and how to rerun it.

[Maintainer tasks](../../tests/README.md)

## Before you start

- Open the pull request from a branch of this repository.
- Run the tests of [your change](check-a-change.md) on your computer first. A full hosted run takes hours.

## Steps

1. Find the route of the pull request in this table.

   | Pull request | Route | Required result |
   | --- | --- | --- |
   | Guides, notes, decision records and changelog notes only | Documentation tests | **Workbook checks** or **Integration workbook checks** |
   | Any other change into `integration/<version>` | Six core jobs | **Integration workbook checks** |
   | Any other change into `main` | All ten jobs | **Workbook checks** |
   | Started by hand from `main` for a release | All ten jobs, with every stage test | **Release workbook qualification** |

2. Wait for the required checks on the latest commit. Both branches also require **drift / Repository drift check**. `main` requires **Greptile Review** and **Gemini Review** as well.
3. Keep the branch up to date with its base. Each update starts the checks again, so push once for each review round.
4. To report the minutes a run used, pass its number.

   ```sh
   python tools/workbook_ci_receipt.py "$run_id"
   ```

## What you should see

The required result passes, and its summary shows the commit and tree that were tested.

## If it differs

| Finding | What to do |
| --- | --- |
| A test fails | Reproduce it with the command in the log, fix it and push |
| The runner failed, not a test | Rerun the failed jobs with `gh run rerun "$run_id" --failed` |
| The checkout does not match the pull request | Update the branch. The workflow refuses a stale test merge |
| A documentation change runs the core jobs | It deletes, renames or edits a file outside the documentation route |
| A job ends at its time limit | Compare its time with the limit in the workflow. Raise it with the measured time in the pull request |

## Next

[Check in Excel for Mac](check-in-excel.md), or [publish a release](../publishing.md).

## The jobs

The workflow has ten workbook jobs: `fresh_workbooks`, `structure_and_reports`, `risk_tests`, `published_workbook_calc`, `engine_facts_calc`, `release_workbook`, `input_validation`, `inputs_and_healthcare`, `engine_funding` and `engine_base_calc`. The full route runs all ten. The integration route runs the first six, the core jobs. Two more jobs run on every route: `scope` chooses the route and `workbook` reports the result.

| Job | What it covers |
| --- | --- |
| `fresh_workbooks` | Builds the workbook, a completed market run and, on the full route, the engine candidate |
| `structure_and_reports` | Structure, report and lint checks that need no LibreOffice |
| `risk_tests` | The Python engine and its market tests |
| `published_workbook_calc` | The tracked workbook, run states and the transport between VBA and Python |
| `engine_facts_calc` | Facts, payroll, tax quotes and state policies: VBA against Python |
| `release_workbook` | The fresh build, the example PDF, policy rules and the six-state baseline |
| `input_validation` | The entry rules in Calc |
| `inputs_and_healthcare` | Input cases and healthcare in Calc |
| `engine_funding` | Withdrawals in VBA against Python, in seven parts |
| `engine_base_calc` | The engine candidate: plan, ledgers, conversions, market, recovery and entry refusals, in seventeen parts |

```mermaid
flowchart TD
  A["Pull request"] --> B["scope: compare the files with the base"]
  B --> C{"Which files changed?"}
  C -- "Guides only" --> D["Documentation tests"]
  C -- "Other, into integration" --> E["Six core jobs"]
  C -- "Other, into main" --> F["Ten jobs"]
  D --> G["workbook: one required result"]
  E --> G
  F --> G
```

## How the route is chosen

- `scope` checks out the test merge of the pull request. It confirms that the two parents are the base and the head in the event. If they differ, the run stops.
- The base branch's copy of `tools/workbook_ci_scope.py` decides. A pull request cannot choose its own route by editing that file.
- The documentation route accepts only added or edited Markdown files: the guides, and the pages directly inside `docs/development/`, `docs/decisions/`, `docs/use-cases/`, `docs/maintain/` and `changes/`.
- These use the full suite: a deletion, a rename, a link, a changed file mode, release notes, images, configuration and any other file. On an integration branch the same change uses the six core jobs.
- `docs/development/filing-policy-evidence.md` is never on the documentation route. The law fixtures cite it by line number, and a workbook job reads those lines.
- On an integration branch, a classifier that is missing or fails gives the six core jobs.

The `workbook` job always runs. It reports success only when the jobs of the route succeed and all others were skipped.

- **Documentation route:** it requires all ten workbook jobs to be skipped.
- **Integration route:** it requires the other four workbook jobs to be skipped.
- **Full route:** every job must succeed.

## Nightly parity

`tests/nightly_parity.py` compares VBA with Python on cases that are too slow for a pull request. [The workflow](../../.github/workflows/nightly-parity.yml) runs it every day at 09:41 UTC on the highest `integration/<version>` branch, or by hand on a branch you name.

| Suites | What they compare |
| --- | --- |
| `codec`, `words` | Exact numbers and random words |
| `facts`, `quote`, `ledger`, `kernel` | Yearly facts, tax quotes and complete ledgers |
| `seeded-python`, `seeded-vba` | 10,000 generated cases each |
| `run-states`, `base-plan`, `product-states`, `shown-verdict` | The workbook's run states and what a person sees |
| `full`, `pairs`, `conversion` | Market runs of 13 plans, the 1,000-pair Texas run, and Roth conversions |

To run it on your computer, use a clean commit and a new folder outside the repository.

```sh
python tests/nightly_parity.py --list-shards
export ENGINE_PARITY_REQUIRE_CALC=1 NIGHTLY_REQUIRE=1
python tests/nightly_parity.py --all --out ../nightly-receipts
python tests/nightly_parity.py --verify ../nightly-receipts
```

| Verdict | Meaning |
| --- | --- |
| `green` | Every job passed for one commit and one tree |
| `red` | A value, count or refusal differs, or a job stopped or found no LibreOffice |
| `incomplete` | A receipt is missing or belongs to another tree |

Each receipt names the first 20 differences, the most serious first. A failed seed is in the receipt of its seeded suite. Add it to the kept cases by hand, because the workflow writes nothing to the repository. GitHub turns a schedule off after 60 days without activity. Turn it on with `gh workflow enable nightly-parity.yml`.

## Run a hosted job on your computer

[The Linux container](../../dev/arm64/README.md) can run whole jobs from a clean clone, with no network.

```sh
python tests/ci_container_local.py --repo "$clone" --out "$output" \
  --sha "$commit" --tree "$tree" --route full release_workbook
```

`structure_and_reports` also needs `--node-binary` with the path of Node v24.23.0 for Linux arm64.
`--probe` checks the image and the clone only. It is not a job result.
