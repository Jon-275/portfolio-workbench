# Workbook checks for maintainers

Use this guide to build, test and release the workbook. For household inputs, follow the [first-use guide](../docs/getting-started.md).

## Set up a working copy

Run commands from the repository root with **Python 3.11 or later**. Install the dependencies and enable the privacy hook once per clone.

Use your GitHub noreply address for commits and merges. Keep personal workbooks outside the repo or in its ignored `private/` folder.

```sh
python3 -m pip install --require-hashes -r tools/requirements-test.txt
git config --local core.hooksPath .githooks
python3 tools/preflight.py
```

Both dependency files are locks with hashes. `tools/requirements.txt` builds the workbook and
`tools/requirements-test.txt` adds the PDF checks. To change a version, edit the matching
`.in` file and compile both locks again:

```sh
for name in requirements requirements-test; do
  uv pip compile "tools/$name.in" --generate-hashes --universal --python-version 3.11 -o "tools/$name.txt"
done
```

`tools/preflight.py` reports the Python, any package that differs from the lock, the
LibreOffice Calc build, and the SHA-256 of the tracked template and workbook. It fails on a
Python or package mismatch. Without Calc it passes and says the Calc checks will be skipped.

## Check documentation changes

A pull request that only adds or edits the tested Markdown guides,
development notes, decision records in `docs/decisions/` and changelog
fragments in `changes/` runs the documentation tests under the required
result, on `main` and on `integration/<version>` branches. Local links, glossary terms, and the workbook
example are checked. The two development notes that law fixtures cite by line number
are the exception: a change to either runs the workbook jobs. The base
branch's copy of `tools/workbook_ci_scope.py` decides the route, so on an
integration branch the documentation route starts once that branch holds
this rule. Until then every pull request into it runs the six core jobs.
Workbook code, tests, workflows, release files, and
other changes run all 10 workbook jobs on the verified test merge. The
workflow has two more jobs, which run on every route: `scope` chooses the
route and `workbook` reports the required result.
Any other pull request into an `integration/<version>` branch runs only the six
core jobs: the current workbook builds (`fresh_workbooks`), workbook structure
and reports (`structure_and_reports`), the market risk tests on the current
builds (`risk_tests`), the published workbook calculations
(`published_workbook_calc`), the VBA facts against Python in Calc
(`engine_facts_calc`), and the active six-state workbook
(`release_workbook`). Their result is named
`Integration workbook checks`, so a pull request retargeted to `main` has
no passing `Workbook checks` until a new run. `release_workbook` has a 300-minute
limit: at 150 minutes it had finished 31 of the 39 test modules of its longest step
(run 52573515056), with the six-state baseline still to come. The pull request that
merges the integration branch into `main` runs all 10: the six core jobs,
`input_validation`, `inputs_and_healthcare`, `engine_funding` and `engine_base_calc`.
`engine_base_calc` (K-6c) reads the engine candidate that `fresh_workbooks` builds on that route only
(`tests/engine_candidate_workbook.py --build`, 56 seconds on a Mac, kept as the `engine-candidate`
artifact with its tree hash). Each part of the full-route job has a 150-minute limit. It checks
context, transaction recovery, ledger parity, publication and retired-sheet readers. LedgerParity
includes the WrittenInCalc checks.

The full route also has a `cutover` part. It compares the downloaded candidate’s Kansas single
inputs to the tracked fixture and runs five pairs through both the original and instrumented
Calc loaders. It checks 43 outcomes, three ranked replays, 595,823 output positions per run and
the observed tape in execution order. The structure job runs 22 offline pilot checks and five
controls for this comparison. Full 1,000-pair comparisons, cross-version checks, native Excel
verification and private receipt checks remain separate.

The `market-kernel` part runs 18 Calc methods for the generator, rank selection and batch execution,
plus the Mac driver route in Calc. The `market-paths` part runs 16 path methods and one physical
row check. The existing `market` part covers workbook transactions and path views. The corresponding
23 Python-only checks for the kernel, paths, rows, transaction rules and driver run in
`structure_and_reports`. The class selectors keep all four draw assertions on one Calc run.
The full route requires both `ENGINE_PARITY_REQUIRE_CALC=1` and `ENGINE_MARKET_MUTANTS=1`
so the planted defects also run. Actual Excel evidence and the separate market matrix receipts are still required.

Run `devloop tasks verify --task cp3-k6` for publication alone. Set `ENGINE_BASE_EVIDENCE`
to a new directory outside the checkout to retain the full run. Each household gets a fresh candidate.
The 13 reports cover 620 annual postings and 766,584 report positions including blank trailing cells.
The check compares five input blocks to both the staged and recorded plans. It also verifies each
published amount, shortfall reason, implied return, status and stored context, and detects unrelated
edits between saves. Partial runs cannot satisfy this check. `engine_funding`, the VBA funding
walk and year against Python in Calc (K-5), is not a core job: it runs on that pull request, in the
nightly run and locally before each merge, as a matrix of seven parts (`walks`, `years`, `paths` and
four shards of the seeds). The `years` part also runs isolated openings and continuous posting. The timings below predate that addition. On a Mac with up to three other LibreOffice runs going (K-5d's council review, commit 919dcfca),
`walks` took about 1,536 seconds (the funding math 584; the Python checks, year controls, regression
cases, 17 mutants and manifest 952, the mutants 851 of it), `years` 273, `paths` 869 and the seed
shards 912, 1,363, 1,073 and 1,326; at 1.7 times that on the hosted runner the longest part,
`walks`, needs about 44 of its 180 minutes. Each Calc test's own limit is its measured time times
2.55 (1.7 hosted, plus half), never under 60 seconds, from the K-5d build's measurements.
On a pull request `risk_tests` takes an estimated 24.2 minutes on a Mac
(the all-stages run less the stage-flag modules) and took 40m41s on
the hosted runner (run 50440617524), about 1.68 times as long. Release
qualification (`workflow_dispatch`) sets `RISK_ALL_STAGES=1`, which took
48.2 minutes on the same Mac, about 81 hosted minutes, so the job's limit
is 150 minutes then and 90 minutes on a pull request.
A checkout that fails to match the GitHub event fails the required
result before any of the full workbook jobs start.

The shared-state baseline test compares the released California, Florida,
Texas, Kansas, Oregon and Missouri annual figures with the baseline in
`tests/golden/shared_state_v170/`. It rebuilds the release source (the plain
six-state engine),
recalculates scenario slot 3 for each state and filing profile in Calc,
and names every cell that moved by more than the greater of $0.0000001
and 8 units in the last place. The baseline is a regression check, not
proof that the figures are right. To record a case again, delete its file
and update `MANIFEST` in `tests/test_shared_state_baseline.py` in the same
reviewed change, then run
`PYTHONPATH=tools:tests python3 tests/shared_state_baseline.py --write --commit <sha>`;
an existing file is never overwritten. The cases recalculate one at a time,
since several Calc processes exhaust a hosted runner's memory; set
`SHARED_STATE_BASELINE_WORKERS` to run more at once on a larger machine.
The same test then reads the recalculated Kansas, Oregon and Missouri
cases with the Python annual model, which must match every audited field
of every year, state taxable income, tax, AGI and credit included.

```sh
PYTHONPATH=tools:tests python3 -m unittest test_docs_and_glossary test_workbook_ci_scope
```

The worked year in `docs/model-methods.md` has its own tests. `tests/worked_year.json` holds each figure of it, and
the tests compare them with the Python engine and with the guide. They take about a second and need no Calc:

```sh
PYTHONPATH=tools:tests python3 -m unittest test_docs_worked_year test_docs_figures
```

The user guides have a test too. It compares their labels, messages and sheets with the workbook this tree builds, and
each figure in `tests/guide_figures.json` with its source. It prices 1,000 pairs and takes about 20 seconds, without Calc:

```sh
PYTHONPATH=tools:tests python3 -m unittest test_docs_guides
```

After a rule change, print what the engine now gives beside the printed texts, then correct the fixture and the guide:

```sh
PYTHONPATH=tools:tests python3 tests/test_docs_worked_year.py --print
```

## Check the shared editor before desktop qualification

```sh
PYTHONPATH=tools:tests python3 tests/shared_state_editable_layout.py path/to/candidate.xlsm
```

The check verifies the state and filing dropdowns in all three slots and traces both calculations to the same active scenario. It rejects the prepared Missouri worksheet banks. The v1.6.0 workbook is the negative control. Use the [shared calculation design](../docs/development/shared-state-calculation-design.md#verification-criteria) for the remaining financial and native checks.

## Check the workbook budget

`test_workbook_budget` uses the approved receipt for `workbook/portfolioworkbench-model.xlsm`
to select the matching ceilings in `tests/workbook_budget.json`. An unapproved file fails.

- `tracked` records the ceilings for the v1.7.0 workbook.
- `v1.8.0` holds that release, which has no fund list.
- `build` covers a fresh build and every later release.
- `engine_candidate` is the candidate the `engine_base_calc` job builds and checks.

The figures are file size, worksheet XML, formula cells, the longest formula, formulas over 500
characters, total formula characters, array and data-table formulas, formulas that call a
function Excel recalculates on every change, and the sheet count. `tools/workbook_budget.py` reads
them from the package and starts no spreadsheet program.

A workbook over a ceiling is a finding, and the test names its longest formulas. A figure more than
2% under its ceiling is a finding too: lower the ceiling in the same change, so the gain cannot be
lost. A build is not held to the file size of its block, because its compressed size depends on the
machine that built it; the worksheet XML ceiling of `build` sits a few thousand bytes above a Mac
build for the same reason (a hosted build stores a few bytes more).

The v1.8.0 plan sets four ceilings of its own, and they are literal numbers in the test, not in the
file: no formula over 800 characters, no more than 150,000 formula cells, 27 sheets (26 until the fund list), and a file of
no more than 3,000,000 bytes. `test_the_plan_ceilings_hold_on_a_fresh_build` measures a fresh build
against them and prints the figures, and `test_no_budget_block_exceeds_a_plan_ceiling` keeps the
`v1.8.0`, `build` and `engine_candidate` ceilings in the file from being raised past them. The engine release
must also meet the 3,000,000-byte file limit, regardless of compressor. There is no separate
limit for the VBA project.

The two tests of a fresh build read the workbook `RISK_FRESH_WORKBOOK` names, as in the
`structure_and_reports` job. With `ENGINE_PARITY_REQUIRE_CALC=1` and no such variable they build one
through `fresh_risk_fixture`, which needs LibreOffice, so they run under the acceptance of the
cutover below. With neither they are skipped by name.

To move a ceiling, measure the workbook, change the number in the same pull request and say why in
it. A ceiling goes up only with a stated reason. The figures of each earlier unit, from the Oregon
units to the cutover, are in `CHANGELOG.md`, the notes under `changes/` and the history of this
file.

```sh
python3 tools/workbook_budget.py workbook/portfolioworkbench-model.xlsm
PYTHONPATH=tools:tests python3 -m unittest test_workbook_budget
ENGINE_PARITY_REQUIRE_CALC=1 PYTHONPATH=tools:tests python3 -m unittest test_workbook_budget test_engine_cutover
```

The first command prints each sheet's size and formula counts. A formula cell is any cell with
a formula, including each cell that repeats a shared formula. A formula's length is its stored
text, counted once. Only cell formulas are counted: names, conditional formats and validations
show up in the byte figures alone. The measure stops with an error on a worksheet it cannot
read in full, because a missed formula would lower the figures and pass. The budget limits
size, not calculation time; the Mac stage profile measures that.

## Build the workbook

Rebuild after changing the source or template. The builder uses the fictional `workbook/build-template.xlsx` and LibreOffice Calc. Put `soffice` on your path or set `SOFFICE_BIN` to its executable.

```sh
mkdir -p scratch
build_dir=$(mktemp -d scratch/build.XXXXXXXX)
bash tools/build_model.sh workbook/build-template.xlsx "$build_dir/portfolioworkbench-model.xlsm"
```

The build produces an audited Texas Single plan with empty market results (owner rule R1). The other two scenarios are California Joint. To check a completed 1,000-pair run, run the market analysis on the build with the independent runner: `python3 tests/release_example_run.py "$build_dir/portfolioworkbench-model.xlsm" "$build_dir/run.xlsx"`. The script has one route and takes no option: the options that built formula variants went with the trial model in cutover unit K9-4.

## Check owner brokerage calculations

Run `PYTHONPATH=tools:tests python3 -m unittest test_risk_owned_brokerage_annual` to exercise the next shared calculation step. A fictional federal-only, zero-liability Joint plan compares an exact account exhaustion point with the adjacent cents. It traces each owner's sale, cost basis, closing balance, and the household federal loss carry through the regular annual path and the same path with changed market returns. Missouri tax, owner-level Traditional withdrawals, and the workbook runner require separate verification.

The same check compares an 87-year ordinary and seeded market path to an independent exact balance calculation. It also checks both sides of an owner's final spendable cent after 43 years, including small signed returns. Repeating proportional cost basis and its effect on taxable gains still require separate proof before expanding coverage.

Run `PYTHONPATH=tools:tests python3 -m unittest test_risk_shared_missouri_owned_quote` for the private 2027 Missouri Single and Joint quote. It applies the forecast chart to confirmed ordinary income. Each brokerage sale recovers its cost basis, so the quoted tax stays fixed over the entire withdrawal range. The Joint case checks both adjacent cash cents and the second owner's sale. Both workbook views remain gated until the shared calculation also covers the required owner, gain and retirement cases.

The scripts that compared a Texas annual preview, a state filing preview and a California v2 candidate with the Python engine read the trial sheets, and retired with them in cutover unit K9-4. `test_native_texas_annual_preview` and `test_native_state_filing_authoring` still hold what those previews author.

To build a Florida v4 candidate, follow the [state-policy build and comparison](../docs/development/model-contracts.md#florida-native-qualification). Use the full Florida fictional inputs for the release example.

## Check a change against v1.7.0

Seven records freeze what v1.7.0 does, so a later change can show exactly what it moved.

- `tests/audit/v170_cases.json` holds the 23 audit cases: inputs, the v1.7.0 value of each checked cell, and what became of
  each of the 190 checks. `fixed`: v1.7.0 was wrong, `correct` has the value with its basis, and a move file names the check.
  `control`: the v1.7.0 value stands. `refused`: this release refuses the plan (a claim age of 45). None is open.
  `tests/test_audit_closure.py` holds every value, and every year of every case to its end and to age 125, to
  `tests/reference/annual.py`, a price worked out without the engine: 25 amounts a year of the 468 registered fields.
  To age 125, `other/oregon` and `control/smaller` first fall short at 73, beyond their plan end of 70.
  `tests/test_audit_record_figures.py` prices each Oregon figure the record quotes and finds it in
  the record's text. The replay reads the published v1.7.0 workbook, where every check must show its v1.7.0 value, and
  refuses any other file. A v1.8.0 workbook cannot be replayed this way: a recalculation in LibreOffice does not start the
  VBA engine, which writes the yearly amounts. The engine
  leg reconciles each case only up to its first brokerage sale with a yield (see
  reconcile-to-first-sale below): `audit_cases.H2_PREFIX` pins each case's sale year and the
  years compared and not compared, and `test_audit_cases` derives the pins from the v1.7.0
  records. 15 cases sell with a yield: 10 compare 179 years before the sale and 5 (age/all, age/excess, edge/pay, edge/liquidate and other/large)
  compare none, as they sell in their first plan year, leaving 695 years uncompared; 8 compare
  all 101 of theirs (printed by `EngineLegTests`). Each case also runs with H2 undone
  (`tests/h2_undone.py`) and must reconcile in every year with 0 values beyond a cent, so its
  later years differ by H2 alone. VBA parity does not hold those years: it compares VBA with
  Python. `tests/test_audit_closure.py` does. The six H2 checks with a correct value still show the old value in the
  v1.7.0 workbook and must show the correct one in the engine. Each case's output names the
  years its engine leg compared.
  `PYTHONPATH=tools python tests/audit_cases.py` replays the cases in LibreOffice
  Calc (about 15 minutes) and prints `reproduced / failed / skipped`. Each Calc process
  needs about 5 GB of memory, so CI runs two at a time.
- `tests/golden/shared_state_v170/` holds twelve state cases and `confirmation.json`, the
  receipt that they match the v1.7.0 tag. `tests/golden/texas_example_v170.json` records the
  Example plan's market result. `tests/baseline_diff.py` lists every figure that moved by case,
  path, year and field. A move must be listed in `tests/golden/expected_moves/<unit>.json`, and a
  listed move must happen.
- `tests/golden/python_v170/` holds what the v1.7.0 Python engine computes for 52 fictional
  households: the twelve state cases, the Example plan, the 23 audit cases and sixteen
  constructed cases. Seven add the second withdrawal order, capped conversions and the
  Marketplace credit. Three add survivor years with detailed healthcare and Medicare
  surcharge tiers; an opening year after 2026 with a mortgage payoff, a one-time expense and
  tax-exempt income; and a 72(t) plan to age 105 whose spouse owns the health savings
  account. Six add brokerage and healthcare shapes: a sale with no cost basis beside
  tax-exempt interest; a basis above the account's value with a carried federal loss and an
  opening year of 2030; the same in California with a carried California loss; saving years
  followed by sale years, with COBRA cover; sales in survivor years; and a health savings
  account whose owner works past the Medicare age, with Marketplace cover for the spouse
  alone. The v1.7.0 generator writes one wage-growth label, one benefit-index header and
  one basis header, so no v1.7.0 workbook holds another value of the three `Conventions`
  flags; no household has one. Each file keeps the calculated cells the engine read, the audited
  ledger and every number of every year's funding result, as hex floats. `MANIFEST.json`
  names the engine commit, the engine's `tools` tree, each file's hash and the counts.
  `tests/test_python_baseline.py` holds the record and its writer. The engine computes its facts at
  full precision, and a v1.7.0 workbook saved 15 digits: `tests/golden/precision_moves/` counts what
  that moved, and the records of the later stages carry the figures from one to the next, by hex. The
  [policy movement chain](#check-the-policy-movement-chain) holds today's engine to the last of them. It
  needs no LibreOffice. The Example plan's 2,000 market endings are recorded on
  the v1.7.0 release route (every path priced by `price_path`, the entered rate included) and
  compared only on the kind of machine that recorded them; the test says so when it skips them.
  `tests/golden/precision_moves/` holds one section per stage of the precision work, each
  measured against the stage before: `S1a` is the removal of the saved rounding, and `S1b`
  is one rule for each operation of the facts (`facts.compound(base, n)` multiplies n times
  from 1.0 in place of the exact power, and a total is added left to right in place of
  Python's compensated `sum`). From `S1b` the facts interface is frozen for the VBA engine;
  `test_risk_cp2_interfaces` holds its names, fields and signatures. `S1c` deletes
  `price_path`: each market path is priced from facts computed at its own prices
  (`market.priced_model`), and a run's inflation tape holds the price factor its ledger
  ran on, so both come from `compound`. The v1.7.0 route survives only in the test-side
  copy `tests/v170_price_path.py`, which the oracle puts back for the earlier stages and
  which nothing under `tools/` imports. A stage
  file names every moved amount of the 52 households and the three older-layout plans and
  how many doubles it moved by. Every stage also names every moved number of the market:
  the Example's 2,000 release-route endings and 33 stress codes, and the 52 households on
  the six price paths of `tests/price_routes.py` (312 paths, every audited amount). `S1c`
  files these in its stage file; `S1a` and `S1b`, whose stage files were frozen first, in
  `S1a.market.json.gz` and `S1b.market.json.gz`. From `S1a` a price path's returns start
  from account returns computed at full precision, so a path's return digest may move in its
  last digits: each moved digest is named in `path_returns_moved`, as an input, not an
  outcome. A market population's earlier stage is the engine with the later changes put back, so it is
  measured only on the machine that recorded the market; `MOVES.json` holds the counts: amounts moved, the largest
  move, every displayed cent and dollar that flips, every amount that crosses zero or
  changes sign, and each move's share of the bound 5e-15 x (plan year + 1) x the plan's
  largest amount to date. A moved status, first shortfall age, failing trial or outcome
  digest is a defect in a precision stage and the writer refuses it. `tests/test_risk_precision_moves.py`
  recounts every figure from the files, and each market section's moved numbers and plans from its
  file. The engine is compared with the [policy movement chain](#check-the-policy-movement-chain), which
  starts at the last of these stages, and no longer with the record of any stage.
  `python tests/precision_moves.py` prints the counts, `--write STAGE` writes a stage once
  and never over an existing one, and `--write-market STAGE` writes the market file of
  `S1a` or `S1b` once in the same way.
  `tests/golden/python_s1b/` is the frozen record of the engine after stage `S1b`: the
  ledger and funding numbers of the 52 households and the three older-layout plans, as hex.
  Its market part is not recorded there, and its manifest says so: market paths were still
  priced by `price_path`. The record is
  committed after the code it records, so it names that code commit and the commit's `tools`
  tree, and `tests/precision_record.py --write` compares trees: it refuses unless the
  `tools` folder of `HEAD` and of the named commit are that tree, the working tree is
  clean and the record's folder is empty. `tests/test_risk_precision_record.py` pins the
  manifest's hash, and requires the v1.7.0 records with the movement sections applied to equal
  the record by hex.
  `tests/golden/python_s1c/` extends that record with the market part, after stage `S1c`
  priced every path from facts at its own prices: the Example's 2,000 release-run endings and
  33 stress codes by hex, the 52 households on the six price paths of `tests/price_routes.py`
  (312 paths, each with its first shortfall age, ending, and the count and digest of its
  audited amounts) and the release run's return and inflation tape fingerprints. Its base
  plans are those of `python_s1b`, because stage `S1c` moves none. `tests/market_record.py
  --write` follows the same rule and also refuses on a machine other than the one the market
  was recorded on. `tests/test_risk_market_record.py` pins the manifest, requires the engine
  at stage `S1b` with the `S1c` movement applied to equal the record by hex, and holds the
  engine to it (by hex on the recording machine, endings to the cent elsewhere).
  `S2` is the first rule stage: H2, brokerage interest and dividends taxed on what a sale
  leaves invested (docs/decisions/engine-architecture.md). It is measured against `S1c` with
  the same counting code, and the test-side oracle `tests/h2_undone.py` puts the earlier rule
  back for the stages before it. A rule stage has no bound. Statuses, first shortfall ages,
  failing trials and digests may move, but every one that moves is named. Every amount H2 adds
  (the funding fields `brokerage_basis_sold`, `dividends` and `interest`) is counted as an
  addition, not a move. Two things are refused: any move in a year before a path's first
  brokerage sale with a yield, and any first shortfall that comes earlier. The section also
  records each household's plan tax as lower, same or higher, and names the cause of each
  higher one. A named list over 100 entries keeps its count only;
  `python tests/precision_moves.py --name S2` prints it in full.
  `tests/golden/python_s2/` is the record of the engine after stage `S2`: the base plans and
  the market, as hex, under the recorder rule above (`tests/s2_record.py --write`).
  `tests/test_risk_s2_record.py` requires the `S1c` record with the `S2` movement applied to
  equal it.
  `S3` is one state form: every state is priced through the state schedules, and the plain
  state arithmetic lives on only as the test-side oracle `tests/state_plain.py`
  (`state_plain.undone()` puts it back for the stages before). `tests/test_risk_state_gap.py`
  holds every priced request of all five populations, at S3 and at S2 (the requests the
  engine makes with the oracle put back), to U1 (the schedule's tax equals `state_value` by
  hex) and U2 (`|plain - schedule|` at most 4 units in the last place of the year's largest
  request operand), and proves nothing under `tools/` imports the oracle or a state law's own
  pricing function by any name; `python tests/state_gap.py` prints the measure. The `S3`
  section names every cent and dollar flip, status, first shortfall age, failing trial,
  outcome digest, moved funding request (with its size) and selection flip (a request that
  moved by half a cent or more), holds every move before its path's first selection flip to
  the U3 bound (4 units in the last place of the largest amount to date, times the years since
  the first move plus one), and refuses a move above it or any move in a plan with no state
  income tax. `tests/test_risk_state_reconcile_calc.py` names the three audit cases S3 moves.
  `tests/golden/python_s3/` is the record of the engine after stage `S3`, written under the
  recorder rule (`tests/s3_record.py --write`); `tests/test_risk_s3_record.py` requires the
  `S2` record with the `S3` movement applied to equal it.
  `S4` is the funding walk (P-5): `tools/risk_engine/funding_direct.py` walks the pieces of a
  year's cash margin and takes the first legal request that pays (the forced distribution at
  its exact amount, whole dollars of the total draw, both cents beside each jump it meets and
  every exhaustion point, paying at a margin of at least -1e-9), or the earliest best failed
  one; nothing bisects or searches cents. A year the walk cannot prove stops the run at that
  year (`annual.YearNeedsReview`, holding the years before it, which the workbook's engine shows
  with the review year named); a year past 2**53 cents is
  refused with `DrawAboveCentLimit`; an `Unfunded` year short by less than a cent now sets the
  shortfall age. The released grid search and the certified cent search live on only as a
  test-side oracle, `tests/workbook_cent_requests.py` (moved out of `tools` by unit K-5g;
  nothing under `tools` imports it); `tests/funding_s3.py` re-exports it (`funding_s3.undone()`
  puts the search back, with the released shortfall age, for every stage before). The movement has three sections, each against the
  one before: `S4a` the cent oracle against S3, `S4b` the whole-dollar enumerator against
  `S4a` (with the new shortfall age), `S4c` the walk against `S4b`, which must move nothing
  (`tests/funding_stages.py`). `tests/test_risk_funding_direct.py` holds the walk to its
  invariants by hand, on synthetic margins against the test-side legal set, on every recorded
  and constructed year against the enumerator, on five end-state households with their quote
  counts pinned, and against planted defects. `tests/golden/python_s4/` is the record of the
  engine after stage `S4` (`tests/s4_record.py --write`); `tests/test_risk_s4_record.py`
  requires the `S3` record with `S4a`, `S4b` and `S4c` applied in order to equal it.
  Stage `OR1` (unit OR-1) prices Oregon from the Department of Revenue's estimated 2026
  figures, indexed by the plan's tax index with a guard of 1e-9 before each rounding
  (`oregon_shared_quote.amounts`); `tests/or1_undone.py` puts the v1.7.0 Legislative Revenue
  Office amounts back for every earlier stage's engine. Only the nine Oregon households may
  move, and a move anywhere else refuses the stage (`moved_outside_oregon`). The tracked
  v1.7.0 workbook keeps the old amounts until the release rebuild, so the audit replay runs the
  engine on them for a workbook whose tax table has no guard row
  (`audit_cases.workbook_oregon_amounts`).
  `tests/golden/python_or1/` is the record after it (`tests/or1_record.py --write`);
  `tests/test_risk_or1_record.py` requires the `S4` record with `OR1` applied to equal it.
  `tests/test_oregon_dor_basis.py` holds the basis without LibreOffice: the 2026 anchors, the
  rounding order, the credit's half-up tie, the guard against the exact decimal amount for
  every typed rate from 0.00% to 10.00% and year to 2105, and the Department of Revenue
  reference at index 1.
  Stage `OR2` (unit OR-2) prints the Oregon chart's bases as whole dollars, each band's tax
  on the year's floors rounded to the dollar (`oregon_shared_quote.chart_bases`, table row
  407); `tests/or2_undone.py` puts OR-1's exact bases back, and stage `OR1`'s engine is the
  current one with it applied. `tests/test_oregon_dor_chart.py` holds the chart without
  LibreOffice: the rule against every chart the Department printed for 2024 to 2026 (20 of 26
  figures; the 2025 estimate's six, printed to tens, are the named misfit), the exact DoR
  reference (`OregonDorIndexedForecast`) for every typed rate and year to 2105, the formulas
  as text, and the steps at the floors pinned per year. `tests/oregon_chart_v0.py` reruns step
  V0 on the saved documents, read as text.
  `tests/golden/python_or2/` is the record after it (`tests/or2_record.py --write`);
  `tests/test_risk_or2_record.py` requires the `OR1` record with `OR2` applied to equal it.
  Stage `LS` (CP2, lead ruling 2026-12-17) gives the path generator forms VBA computes the
  same way: `paths.log_one_plus` in place of `log1p` and `sqrt(1 - p*p)` in place of the power
  one half. It is a precision stage; `tests/ls_undone.py` puts the old forms back for every
  earlier stage's engine, and `tests/test_risk_shared_forms.py` holds the forms and scans
  `tools/` for either old one. No base plan may move.
  `tests/golden/python_ls/` is the record after it (`tests/ls_record.py --write`);
  `tests/test_risk_ls_record.py` requires the `OR2` record with `LS` applied to equal it.
  Reconcile-to-first-sale (owner ruling of 2026-12-16): the workbook's formulas still tax
  brokerage income on the whole opening value, so `annual.reconcile` proves the engine equals
  the saved rows in every year before the first brokerage sale with a yield, read from the
  workbook's own sale column (`Projection!V` with `AC` or `AF`). It reports the later years as
  known H2 differences, with their years, values and how many differ by more than a cent, and
  it never refuses them or skips them silently. A plan with no yielding sale reconciles every year.
  The engine's first yielding sale is read from its own rows by the same test
  (`first_yielding_sale`); when it falls in another year the years are compared up to the
  earlier one and both are reported only when the two taxable withdrawals agree within a cent
  there (`annual.compared_prefix`); any other disagreement is refused, naming both years. With H2 undone the shipped example
  reconciles all 60 years, 0 of 5,760 values beyond a cent (printed by the same test), which
  backs the label "known H2 differences". The historical comparison
  and the filing receipt carry the counts. On the shipped example, 24 of 60 years (2,304 values)
  reconcile and 36 years (3,456 values) from 2051 are reported, 551 of them beyond a cent
  (printed by `test_risk_reconcile_first_sale`).
  18 of 52 recorded base plans and 5 of the 23 audit cases sell with a yield in their first
  plan year, so they reconcile no year; their line says that no year was compared, not that the
  reconciliation passed (printed by `test_risk_reconcile_first_sale`).
  The risk report prices the base plan directly in Python. Its `engine_run` records the engine,
  active input digest and statement shown in command output and Overview row 22. The renderer
  checks the digest against the report's assumptions. Release comparisons are recorded separately.
  Held to the run shown (unit K-5g): `annual.reconcile` holds the saved rows to the one run it
  is given, by the same first-sale rule. The engine workbook saves the engine's own rows, so
  they reconcile with no difference. The v1.7 formula workbook chose draws to the cent, and the
  engine walks whole dollars; a test that still holds formula rows therefore runs the plan and
  reconciles it inside one `with cent_run():` block (`tests/workbook_cent_requests.py`), which
  puts the old request rule into the engine for the length of the block. `cent_run()` refuses
  to start over another rule and refuses a cent rule that cannot finish a year, naming the
  year. The receipt no longer carries `held_to` or the six counts of what the walk moves.
  `tests/test_risk_reconcile_shown_run.py` pins this for the 52 recorded households: all
  reconcile inside `cent_run()`, rows written by the walk reconcile with no difference, formula
  rows held to the walk with no cent rule are refused for six households, and the walk moves
  20,895 of 210,164 values in 44 households, counted test-side. It also holds the refusals,
  the isolation of `tools` from the moved module, and the census of every script that holds
  workbook cells to an engine run, with an AST check that each holder of formula rows wraps
  its run and its `reconcile` call in one block. No script holds a worksheet trial any more:
  the trial-sheet checks (the mode of `native_capture_acceptance` that entered a trial number,
  `native_model_acceptance.validate_trial`, `single_native_profile_acceptance`) and
  the script that built the formula candidates went with the trial model in
  cutover unit K9-4. `native_capture_acceptance` keeps one mode, `--codes pairs`, which checks
  the saved pairs and cut decisions of a completed run.
  Money-input cap (owner ruling of 2026-12-16, round 3): the Python engine refuses any money
  input above 1e12 dollars in size, or not a number, with the status `InputAboveCap`, which
  names the cell or field, the value and the cap; exactly 1e12 is admitted
  (`tools/risk_engine/money_cap.py`). Seven sites check it: `read_plan_inputs`, the four scenario
  readers (before any other check) and the `PlanInputs` and `Scenario` constructors.
  `tests/test_risk_input_cap.py` classifies every field of both shapes from their annotations
  (6 money fields of 31, 40 money rows) and tests each site. The cap adds no record: the
  [policy movement chain](#check-the-policy-movement-chain) runs every recorded population, and a
  refusal in one stops it. The workbook's macro shows the
  status once K-4 ports the cap.
  H3-1 (CP2 part 3, tests only; no engine output changes) prepares the direct funding search.
  `tests/jump_inventory.py` lists, for each of the six state quotes (no tax, California dated
  or forecast, Kansas, Kansas shared, Oregon, Missouri) and the Marketplace credit, every knot
  of every jump rule with its owner, whether it sits on a whole cent, whether the value steps
  there, and the law it comes from. `test_risk_h3_jump_inventory` holds it to the schedules by
  hex, to the schedule probe both ways (a declared jump is on an inventory knot; no knot is
  crossed inside a piece) and to the quote at adjacent cents both ways. No recorded year is on
  the dated California steps, so a widened California dated year (a $600,000 traditional
  account) crosses all 82 of its dated knots, and a widened Kansas year shows none. The 1,820
  declared jumps with no step that `test_risk_schedule_probe` prints are the 1,811 that
  `test_risk_h3_jump_inventory` pins by rule and household (and by a digest of the full list)
  plus 9 owner-share ends where the return's AGI is within a dollar of zero, each named (1,812
  and 8 at stage S2, 1,813 and 7 at stage S3, which moves three Missouri owner-share ends
  between the two lists; stage S4's whole-dollar draws move mo-joint ends again). The
  council design's 1,771 is not reproduced: the probe prints 1,820 both at the stage S2 engine
  (commit 2d4086fc) and at the merged H2 engine (commit 44f5857d), so the printed figure replaces it.
  Each stepped end's oracle cutoff fences the cent where the quote jumps; dropping the state
  cutoffs, flipping an owner or misreading a measure is caught.
  `tests/reference/legal_requests.py` builds the legal set of the round-3 rulings (the forced
  distribution at its exact amount, whole dollars of the total draw, both edge cents at each
  jump, every exhaustion point including each Roth access layer, capacity) from the account
  facts with its own code, and `is_legal` judges a request from the quote alone. A jump is on a
  cent only at the double `k / 100` itself, and its pair of edge cents takes the owner on the
  draw's side (a rule's measure-side owner is turned round where the measure falls as the draw
  rises).
  `tests/reference/cent_oracle.py` is the cent search restated for the tests, held equal to the
  engine's by `test_risk_h3_cent_oracle` with the engine's module out of reach; fed the
  inventory's jumps it searches whole cents plus the year's exhaustion points (each Roth access
  layer included) and answers every recorded year without the released grid search. Like the
  engine's search it pays at a margin of at least 0, while the legal set pays at least -1e-9;
  the sweeps count and name every margin they price in [-1e-9, 0) (none on the recorded years).
  With `RISK_ALL_STAGES=1` the test also sweeps every whole dollar and exhaustion point before each
  answer, and over each pass searched and found unpaid, naming the years it skips as too large.
  The cent oracle's moves against the stage S3 engine are movement `S4a` (the H3-1 record
  `s3a_moves` that came before it is retired).
  Only the v1.7.0 engine may write the v1.7.0 record. The recorder refuses `--write` unless the
  `tools` folder of the checkout is the tree the manifest names, so record in a scratch
  checkout of the manifest's `engine_commit`: `git worktree add --detach <folder> <engine_commit>`,
  copy `tests/python_baseline.py` and `tests/golden/python_v170/` into it, delete the file
  of the household to record again (a file is never overwritten), run
  `PYTHONPATH=tools:tests python3 tests/python_baseline.py --write` there with LibreOffice
  Calc (one process at a time), copy the files back and update `MANIFEST` in the test in the
  same reviewed change. Never change this checkout's `tools` to make the recorder run.
  The gate does not execute `quote_local`, `schedule`, `schedule_rules`, `state_schedules`
  or `market`: no production code calls the first four yet, and their own tests
  (`test_risk_quote_pure`, `test_risk_schedule_*`, `test_risk_state_schedules`,
  `test_risk_market`) are all that holds them. Shapes the 52 households still do not cover:
  Marketplace coverage at age 65 or later (0 years), coverage of the "Other" kind (0 years),
  more than one one-time expense in a plan (0 plans), and a funding year that selects
  through the cent search (0 years under the v1.7.0 arithmetic; `test_risk_funding_quote_count` counts them).
- `tests/golden/older_layout_v170/` holds what the v1.7.0 engine computes for three fictional
  plans with detailed healthcare on workbook layouts older than the dated Medicare return
  history: a couple with survivor years, a couple both living, and a one-person plan on the
  `--test-single-filing-profile` layout. The v1.7.0 engine read the filing status of each
  lookback return from a saved cell (ledger field `healthcare.irmaa_lookback_filing_status`); the
  engine now computes it from entered inputs (`irmaa_history.older_return_status`). `tests/test_risk_older_layout.py` requires
  every ledger and funding number by hex, the computed status of all 26 years to equal the
  saved cell, and each year's status to decide a recorded figure. It needs no LibreOffice.
  `tests/older_layout_baseline.py` records under the rule above: copy it and
  `tests/python_baseline.py` into a scratch checkout of the v1.7.0 engine and run it with
  `--write` there.
- `tests/golden/price_routes_v170.json` holds what the v1.7.0 price route gives the same 52
  households on six price paths each (the entered rate, 4%, 5%, two medical reserves and one
  drawn inflation path): 312 paths, each with its first shortfall age, its real ending
  balance and a digest of every audited yearly amount. `tests/test_risk_price_routes.py`
  requires the engine, with the v1.7.0 arithmetic and route put back
  (`v170_precision.reapplied`), to reproduce each one with no difference, by hex on the
  recording machine and to half a cent on the ending balance elsewhere. The engine as it is
  moves these paths in their last digits; each stage section of
  `tests/golden/precision_moves/` counts and names those moves. The record's hash is pinned
  in the test, and `tests/price_routes.py --write` follows the same rule as the recorder above.
- `tests/golden/market_draws_v170.json` holds the market draws of v1.7.0: integer words for
  seven seeds, a digest of the Example plan's whole stream, and normal shocks.
  `tests/test_risk_market_draws.py` requires the integer words exactly and reports how many
  normal shocks match on the machine it runs on.
- `tests/golden/facts_reconciliation.json` pins the comparison of every fact computed from
  entered inputs with the cell a recalculated v1.7.0 workbook saved, by field, for the 52
  households. `tests/test_risk_facts.py` requires no mismatch and the pinned counts, and
  names the validation results it does not compute.

Three checks keep the engine on entered inputs and named fields.

- `contracts/ledger_fields.json` is the registry of the annual sheets' columns. Its `retired` list keeps each
  v1.7.0 column that is gone, with the field that holds the same value now, so a saved v1.7.0 cell is still compared.
  `PYTHONPATH=tools python3 tools/ledger_fields.py` writes `tools/risk_engine/ledger.py`
  from it, `--check` fails when that file is stale, `--names` and `--vba` print the names,
  and `--census` prints the coordinate census and fails when it is broken. It writes nothing.
  After a change, also run `PYTHONPATH=tools:tests python3 tests/report_tables.py`, which writes
  the sheet areas of `EngineWriter.bas`.
- Its `staged` map names the fields no rule writes yet, each with the task that will write it. Both
  engines leave a staged field blank in every row, and the build shows "Not used yet" above its
  header. The map is empty since task cp5-m1. `tests/test_new_fields_inactive.py` holds this. The task that writes a field takes it out
  of the map in the same change and writes the files again; the column, its header and its format
  stay as they are. A field on a release sheet that v1.7.0 did not have is authored by
  `tools/engine_candidate.py`, not by the sheet's own author.
- `tests/ledger_coordinate_census.json` is the census of hand-written sheet-and-column
  coordinates under `tools` and `tests`. It is a ratchet: a file's count may fall; a rise or
  a new file fails unless the file is listed under `raised` with a count and a reason. Lower
  a count in the file by hand when you remove coordinates. `tests/test_risk_ledger_fields.py`
  holds it.
- `tests/test_risk_no_calculated_reads.py` is the guard on saved-workbook reads. Its source
  check walks every Python file under `tools` and allows a saved yearly cell to be read in
  seven functions (the loader's five, `reconcile` and its comparison `held_to_workbook`); five more
  entries are listed because they read computed amounts by column letter or the years of the
  engine's own runs. It is a lint on names and says what it cannot see. Its
  run check is the real guard: it poisons every calculated cell of a loaded plan and
  requires the base plan of five households, one priced market path and a whole run's
  capture to be unchanged.

A value that passes through the host's power function, exponential, logarithm, sine or
cosine is compared by hex only on the kind of machine that recorded it (`darwin-arm64`).
On another machine those tests skip, name what they skipped with its count, and the
cent-level comparison still runs.
- The policy references price the v1.8.0 rule changes from the law, for one person and one year at a
  time: `rmd.py`, `hsa.py`, `medicare.py`, `contributions.py`, `social_security.py` and the senior
  deduction in `cash.py`, all in `tests/reference/`. Whoever writes them does not read the
  engine for the rule. `worked_cases.py` prices every worked case and `worked_cases.json` holds the
  figure worked by hand; `combined_households.py` prices the first year of households where several rules meet.
  A test outside the folder imports them through `tests/policy_reference.py`:
  `from policy_reference import LAW, rmd`. `tests/test_policy_h6_2.py` checks all of it.
  Pass every amount as a `Fraction`; `f` is the year's prices over those of 2027, while `price_index` takes the prices
  from the opening year on. `limits` and `exempt` never fall only if they are given last year's result as `previous`.
  `tests/law_block_check.py` compares the source blocks of `Tax_Tables` with `law.json`, so two people have read each
  figure; its `LAYOUT` names the rows and columns of each block.
  `tests/test_social_security.py` holds the Social Security functions of both engines to the reference. Plans call
  the benefit and the survivor's benefit since cp5-h1-2, the claim factor since cp5-h1-3 and the earnings test since cp5-h1-4. `annual` and `EngineYear` take the split of a couple's benefits since cp5-h1-5. `tests/social_security_calc.bas` is its LibreOffice driver.
- `tests/mutants_cp5.json` registers the mistakes each policy unit must catch, and
  `python tests/mutation_cp5.py --task cp5-h7-a` plants the ready ones in throwaway copies. The unit that
  adds a mutant registers it. An entry waits as `pending: <task>` until its unit gives the file, the text
  to replace and the test; `--close` fails while one is pending. VBA mutants are only for code
  with no Python twin.
- `tests/reference/` prices law fixtures and cash equations by hand and enumerates funding
  requests, using only the standard library. It never imports `tools/`. The owner decided on
  December 15, 2026 that law fixtures are confirmed from their documentation links, so no person
  signs each one. Each of the 89 fixtures in `law.json` names its document, section, link, file
  hash and a short quote: 80 are `verified` (read in the source for the stated year), 6 are
  `confirmed_indirectly` and say how, 2 are `verified_other_basis` (the Oregon Legislative
  Revenue Office figures, kept only to reproduce v1.7.0), 1 is `provisional` (the RMD start age
  for people born in 1959) with a `review_by` date to look again, and none is `repo_asserted`. Seven
  quantities are named as not yet fixtured, each with what rests on it: the Social Security
  benefit amounts for 2027, the Oregon 2027 amounts, the Oregon Single chart's base tax, the
  Oregon Single standard deduction, whether two California bills became law, the final 2026
  Schedule D loss worksheet, and the California, Kansas and Missouri income tax amounts.
  `law_verification.json` is the committed record of
  the check, 116 rows, and the authority for the file hashes. Rows 29 to 34 were added from a
  second reading of the saved files, and rows 39 to 116 on December 24, 2026 for the policy
  references; `origin` says so. The test compares each fixture's hash with
  that record. It does not hash the source files: the saved downloads are not in the
  repository, so a test run cannot show that a hash matches its document. `tests/test_reference_tables.py` lists each
  difference between the fixtures and the published v1.7.0 `Tax_Tables`. Four of seven
  reconcile through the table rules. The three historical differences concern Oregon’s
  deduction, exemption credit and joint chart base tax. On the engine release, a separate
  comparison requires all three to close. The Department of Revenue amounts replace the
  two alternative Legislative Revenue Office figures and row 407 selects rounded chart
  amounts. The test lists the two alternative figures and the bracket limits that reconcile
  through the joint filing rule.

The `release_workbook` job checks all six pages of `docs/examples/retirement-plan-example.pdf`.
It passes a fresh build and two independent runs to `tests/example_pdf_acceptance.py`.
The approved receipt for the tracked workbook selects the comparison. The v1.7.0 PDF uses
`--run-h2-undone`. The engine release PDF uses `--run`. Both runs must match the build’s
assumption record, pair count and seed. An unapproved tracked file stops the check.

```sh
PYTHONPATH=tools:tests python3 -m unittest test_audit_cases test_audit_record_figures test_baseline_diff test_python_baseline test_reference_tables
PYTHONPATH=tools:tests python3 -m unittest test_risk_price_routes test_risk_market_draws test_risk_facts test_risk_ledger_fields test_risk_no_calculated_reads
env -u PYTHONPATH python3 -I -m unittest discover -s tests/reference -p 'test_*.py'
```

Without Calc the audit replay is skipped; set `AUDIT_REQUIRE_CALC=1` to make that a failure. The workflow
no longer replays the cases in Calc on the v1.7.0 workbook, so the Python engine's receipt for each of the
22 recalculated cases is no longer produced. `tests/test_cutover_phase_3.py` maps the 23 households in full
on the recorded v1.7.0 ledgers and replays 167 of the 190 checks: each has a frozen ledger value, and the
recorded value equals it exactly. The other 23 are Summary cells, which the recorded ledgers do not hold:
they have no frozen value and are not replayed. `structure_and_reports` runs the tests of
`test_audit_cases` that need no Calc.

The `release_workbook` job checks sheet protection on the current build
(`tests/workbook_protection_acceptance.py`): every sheet, the four the engine build adds included, allows
selecting, filtering and resizing rows and columns without a password, and `Path_Ledger!B3` is the one
entry cell those four add. Two checks that recalculated the v1.7.0 workbook in Calc are now held by
`tests/test_engine_release_laws.py`, which prices the same entries with the Python engine on the current
build and recalculates nothing: the survivor's share of healthcare costs and of Social Security
(20 figures of the engine's output, compared exactly), and the Marketplace guideline that follows each
path's prices to the end of the year before (149 figures, within 0.0000001). The scripts compared 40 and
181 figures: the rest were cells that only the formula model has, or a second reading of the same figure,
and `RETIRED` in `tests/cutover/dispositions.py` names each. That module also lists what became of every
command taken out of the workflow. Some of that coverage is retired with a recorded reason, and several
replacement tests run in Calc only in the `full` route (`engine_funding`, `engine_base_calc`), where the
retired steps ran on integration pull requests too. Thirteen cases of the retired payroll and Texas checks
are kept as `LAW_CASES`: nine name the test that prices them and four say that none does. They are kept
beside their rows and carry no source citation, because neither retired check had one. The 29 workbook commands
that read a release or its record inside a script or test include seven history setup steps.
`INSIDE` counts them, with the seven test modules that still name `fresh_formula_workbook()`.

For the historical audit and Python baseline, use a checkout containing the published
commit `daa3c5618e70bf5820f2cc2790839da5d31c2545`. After the switch, `published_workbook()`
reads that record from local Git on first use, checks its digest and removes the temporary
file on process exit. In shallow hosted checkouts, `tests/prepare_history.py` fetches just
the pinned commit from the repository if it is missing. The local ARM Linux runner uses
its existing Git objects and fails if the record is missing. Neither setup changes the
checked-out workbook or adds a second workbook to the release.

`OPEN` is empty: cutover unit K9-4 closed the ordered build and unit K9-5 the last command that authored a
formula draft, and their rows are in `RETIRED`. The same module records
what K9-4 retired with the trial model: `TRIAL_MODEL_TESTS` names 159 tests in 17 rows, each with the
reason and the tests of the engine that assert the same behaviour. 98 are held by none: 34 that read the
text of the old runner, its fragments or its packager options, 9 of the worksheet trial comparison, and the
55 of the Mac harnesses that measured the old runner. `TRIAL_MODEL_MOVES` names the 12 tests that kept
their subject under a new name, `TRIAL_MODEL_CHECKS` what left each file that stays, and `RETIRED_HELPERS`
the 16 deleted test helpers with what each did. `test_cutover_phase_4` holds those lists to the tests that
exist, and holds the count of tests to the count before the unit less the retired tests plus the added ones.

It records what K9-5 retired with the formula model in the same way. `FORMULA_MODEL_TESTS` names 113 tests in
26 rows. 23 are held, each by tests of the Python or VBA engine that assert the same rule with their own
expected values; two of them, a Marketplace start age entered for the spouse, are held by three tests of the
Python facts added for them (`test_risk_facts.SpouseMarketplaceStartTests`, which `FORMULA_MODEL_ADDED` names).
90 are held by none, and each row says which part of its rule still has a test and where:
the Calc recalculations of the Kansas, Missouri and Oregon formula quotes (16), the comparisons of one set
of formulas with another (11), the text of the formula quotes (12), the credit formula compared with the
Python function at the spouse's start age (1), the formula draft recalculated for each of the six states (7),
its input gate recalculated for an unknown state and an early opening year (2), the build options that made
formula variants (8), the Python runner of the formula workbook and its helpers (12), helpers of the two calculation sheets
(3), the comparison of the build's report values with the formula draft's on 13 plans (1) and that
comparison's own controls (17). The two gate tests are counted as not held although the pull request checks
recalculate the gate of the built workbook in `tests/ordered_inputs_acceptance.py` (a state outside the
table, a lower-case code, and Missouri opening in 2025 with its message): that holder is a script, not a
test the record can name, and it does not read the market status or admit Kansas in 2025.

With the comparison of report values gone, two things are unheld. No test evaluates the saved report values
of Annual Detail, Report_Data, Planning Metrics, Asset_Allocation, Income_Targeting and Summary on the 12
state plans. And no test shows, on any plan but the example, that a report formula reads a cell the engine
writes as a value the way it read a formula result (a blank against `""`, text against a number, `-0`).
What still evaluates report values: `tests/model_acceptance.py --release` with `dashboard_acceptance`
(identities, on the built example only), `tests/example_pdf_acceptance.py` (324 Summary cells and 244 chart
values of that one plan), `test_engine_shown_verdict` (four cells on four plans, against Python) and
`tests/report_formula_acceptance.py` (28 amounts on synthetic workbooks). The text of each report formula is
compared with the draft's by `test_retired_sheet_readers`
(`test_candidate_equals_release_except_where_listed`, which asserts the count of each listed kind). The same
source authors that draft and the build, so this is a text check and is no longer anchored to an independent
formula model.

`FORMULA_MODEL_MOVES` names the 3 tests that kept their subject under a new name,
`FORMULA_MODEL_CHECKS` what left each of 13 files that stay, and `FORMULA_MODEL_HELPERS` the 4 deleted test
scripts. Two retired workflow commands are held by nothing and `NOT_HELD` names them. `test_cutover_phase_5`
holds those lists to the tests that exist and the built workbook to its 27 sheets.

Cutover unit K9-6 brings every formula within 800 characters. Seventeen were longer; the last pass of the
build (`tools/formula_split.py`) moves whole arguments of each to helper cells in one hidden, locked column
of the same sheet, and changes nothing else: putting each helper's text back gives the formula of before,
character for character. `test_cutover_phase_6` holds the 17 texts to the SHA-256 values of the K9-5 build
(the four that name cells of `Plan Inputs` to those of its present layout),
the cut rules, the helpers' privacy (each is read by one cell, and by no name, print area, conditional
format or validation), the saved values and the market identity, and that the Python reader takes the
build and refuses an edited helper. The reader puts a helper back only where the build could have cut it:
a cell of the sheet's helper column, read once, as a whole argument that the cut rules let move. A helper
that is part of an argument, read twice or outside the column is refused, and so is a text that cannot be
read; a workbook whose checks are not split is read as before. With `ENGINE_PARITY_REQUIRE_CALC=1` the
module recalculates 54 states in one Calc session with the old text in a twin cell beside each of the 27
formulas that are split today (1,458 comparisons), and a completed 1,000-pair run the same way. Twelve of
the states enter a fund that is not in the list, or is entered twice, in the fund rows of `Asset_Allocation`.

A helper is calculated in every state, so a hidden helper cell can hold an error value where the cell that
reads it shows none: the visible cell reads the helper only where it read the argument, and shows what it
showed before. In Calc, 166 helper cells do in 6 of the 54 states. While the current age is text, 24 do, 14 on
`Inputs` and 10 on `Engine_State`. While the first Roth year or the healthcare coverage is text, 2 do on
`Inputs`. While the scenario selector is 4, blank or text, 46 do, 33 on `Inputs`, 3 on `Summary` and 10 on
`Engine_State`, because each of those checks reads the selected scenario. The test holds these counts and
requires none in the shipped example. Of the 217 helpers, 74 are arguments that their formula calculated only
in some states (`formula_split` calls them guarded). They are in ten of the 27 formulas: seven cannot be
brought within 800 characters without one, and three would need more helpers. Read a split formula with
`engine_candidate.whole_formula`, which puts the helpers back.

Cutover unit K9-7 holds every `IFERROR` and `IFNA` of the build to one rule, so that none shows an error as a
result. `tests/iferror_audit.py` reads the saved workbook without calculating it and gives each call a class
by the form of its fallback, by where the call stands in its formula and by what reads its cell, not by a
list of addresses. A call stays in one of four ways:

- as a `guard`: `FALSE()` or `TRUE()` where a logical value is tested, which is an argument of `AND`, `OR` or
  `NOT`, the condition of an `IF`, or the whole of a conditional format or a validation. A call that is the
  whole value of its cell is a guard while every formula that reads the cell tests it, compares it with
  `TRUE` or `FALSE`, or counts it with `COUNTIF(range,TRUE)`;
- as a `text` that is not `OK`, `current`, empty, a logical word or a number, in a cell that no formula adds
  up or computes with;
- as a `blank` in a cell that no formula, defined name, conditional format, validation or chart reads;
- as one of three named zeros that mean "not ready": `Engine_State!B4`, which the base status needs above
  0; `Path_Ledger!K4`, which only the path selector's validation reads; and `Income_Targeting!B6`, every
  reference to which lies in an `IF` that tests it for 0, in the test or in the branch for a chosen year.

A number, a cell, an expression, a logical value used as a number, or a blank that something reads, is
refused with the reason. The build has 95 such calls in cells (62 guards, 23 texts, 7 blanks, 3 zeros) and
one each in a conditional format and a validation. Ten calls failed the rule and are rewritten:
`Asset_Allocation!C71:C75`, `B90`, `B103`, `C103` and `Planning Metrics!B39` test their divisor for zero where
they caught every error, and `Inputs!B136` lost its call.

The rule has limits, and the test holds what it can of each:

- It does not decide which way a guard fails. The test holds, by sheet, how many guards fall to `FALSE()`
  (60) and to `TRUE()` (4), and whether each stands in a check or is the whole value of its cell, so one
  that changes side shows. One guard read in review fails closed only through another cell: in
  `Inputs!B129`, `IF(IFERROR($B$130+1<Tax_Tables!$H$284,FALSE()),"State tax rules for … start in …",…)` skips
  its message when the opening year is an error, and the plan is still refused because `Inputs!B133`
  requires `ISNUMBER(B130)`.
- It does not see what the engine's code does with a cell. A defined name is a reader of a blank whether or
  not a formula uses it, because the engine reads most inputs through names. The engine also loads blocks
  by sheet and address. Two of them hold kept cells: `Plan Inputs!A1:F139` holds the seven blanks and
  `Income_Targeting!B5:B36` holds the zero at `B6`. The test reads the engine's sources and holds that the
  addresses the engine uses from those blocks include none of them.
- It does not follow `OFFSET`, `INDIRECT`, a reference across several sheets or a reference to another
  workbook: each stops the audit with the cell that holds it.
- A print area or print title is a reader only of what its formula computes with. The print area of
  `Annual Detail` reads `Report_Data!$Q$2` to find its last row; the range it prints is not read.

A call is judged in the formula its generator wrote. The build moves whole arguments of a long formula to
helper cells (unit K9-6), and 25 of the calls sit in 14 helper cells. The audit puts each helper's text back
where its formula reads it, by the splitter's own rules, and leaves the helper cell out: such a call is
counted once, at the cell its formula belongs to, and stands where it stood before the split. A helper that
anything but its formula reads, that two formulas read, or that stands where the build puts none stops the
audit.

`test_cutover_phase_7` holds the rule on small workbooks, the counts by sheet and class, the guards' sides
and places, each rewrite to its text of before, the references to the three zeros, the engine modules to
their digest, and with `RISK_FRESH_WORKBOOK` the saved values. Without it the module authors the build's
formulas in Python and starts no spreadsheet program. The `release_workbook` job runs it with the fresh
build, after phase 6. A new call must pass the rule. One that passes still changes the count of its sheet
and class: the test then lists the calls of that sheet and class, and the count table in the test is changed
with it.

A build holds the active state, `Inputs!B136`, bare, and the published v1.7.0 workbook holds it in `IFERROR`.
The Python reader and the layout check take each text on its own layout only (the published layout is the
one with a `Trial_Inputs` sheet), and the audit of a build (`audit_engine_candidate`) refuses the published
text.

The readiness script (`tests/phase_readiness_acceptance.py`) no longer runs on the v1.7.0 workbook.
`tests/test_cutover_phase_3m.py` recalculates its six cases on the current build in Calc with the script's
own entries and expected values, and runs its entry rules there. Its 76 trial-number cases retired with
the trial selector in cutover unit K9-4. Of the
script's 52 checks in those cases, 50 are held, each compared exactly as the script compared it; the
other two were refusals of a saved cell that the engine workbook's reader does not read, and the row in
`RETIRED` names them. The same
module holds the move of the market identity: the assumption record and the readiness cells are on
`Engine_State` (`BB3`, `AL3:AL6`) at the addresses they had on `Market_Paths`, every reader
reads them there, and a completed run stays current. Its Calc classes are skipped by name
unless `ENGINE_PARITY_REQUIRE_CALC=1` is set; the six cases take about two minutes and the completed run
about 20 seconds more unless `RISK_FRESH_RUN` names one.

The closeout of the cutover (task `cp3-k9`) runs every cutover check and closes the count. The modules
`tests/cutover/check_*.py` hold the helpers the cutover wrote; no workflow step ran 45 of the 49, and four
had gone red unseen. `structure_and_reports` now runs them all in one command, after phase 3: 145 tests.
Some are skipped by name in that job. The one live Calc check runs with Calc in `release_workbook`, through
`test_engine_cutover`. The 15 tests of `check_documents`, `check_fresh_diagnostic` and
`check_registered_modes` read the workflow with PyYAML, which the locked test requirements do not hold, so
no workflow job runs them: run the command on a development host, where all but the Calc check run. One
test needs the Git history of v1.7.0, which a pull request's checkout does not have; a local job run has
it. `CLOSEOUT_TESTS` names the 17 tests the closeout retired, none of them held by another test: a census
of the build script and reader routes of before the cutover, which read files that are gone. One more
stale test is kept: the trace of a report's conditional format in `check_retirement_paths` asserts the
chain the tracer follows now, which no longer runs on to a sheet that unit K9-3m moved. `CLOSEOUT_COUNTS`
closes the count: 3,348 tests before the cutover, less 159 and plus 19 at K9-4, less 113 and plus 13 at
K9-5, plus 15 at K9-6, plus 24 at K9-7, less 17 and plus 11 at the closeout, 3,141 then. Each
task after it has one `TaskCount` record in `LATER_COUNTS`, and `tests_now` adds them up.
`test_engine_cutover` holds that count, the command, and the row heights, stated range and run limit below.

No comparison of the whole population of checks with the tree of before the cutover is run. The roadmap
asked for one against a recorded baseline, C0 (`tests/cutover_record.py --compare-map`), and no accepted
baseline record exists: the ones on disk are previews. The count records above are the accounting, unit by
unit. They count test methods and workflow commands; they do not show, for a check that ran before the
cutover through a script mode or the nightly registry, that a row accounts for it.

The result rows of `Risk_Trials` (8 to 2040) keep a set height of 16 points, the sheet's default, written
on each row. Without it LibreOffice measured the wrapped assumption record in two columns for each of
2,033 rows whenever it loaded a completed run, which took about 16 minutes on a Mac (971 s, against 5 s
now); the unrun sheet looks the same. The sheet states its range to row 2040 in the build, as a completed
run saved by LibreOffice does. `MEASURED_RUN_SECONDS` in `tests/fresh_risk_fixture.py` is the
longest Calc call of the completed run on a Mac, and `RUN_TIMEOUT` follows the rule above (measured time
times 2.55, never under 60). Phase 6 recalculates 54 states in one session and has its own measured limit.

`test_engine_release_laws` reads an engine build. Name one in `RISK_FRESH_WORKBOOK`, as below; without
the variable the test builds one with LibreOffice first.

```sh
RISK_FRESH_WORKBOOK=/path/to/portfolioworkbench-model.xlsm PYTHONPATH=tools:tests python3 -m unittest test_engine_release_laws
PYTHONPATH=tools:tests python3 -m unittest test_cutover_phase_3
PYTHONPATH=tools:tests python3 -m unittest discover -s tests/cutover -p 'check_*.py'
ENGINE_PARITY_REQUIRE_CALC=1 PYTHONPATH=tools:tests python3 -m unittest test_cutover_phase_3m
python3 tests/workbook_protection_acceptance.py "$RISK_FRESH_WORKBOOK"
```

### Check implied returns on the engine candidate

Run `PYTHONPATH=tools:tests python -m unittest test_engine_written_view`. The funding detail
test checks all 2,169 plan years across 52 households. It compares the original v1.7.0 return
and both layers of the candidate view against `tests/engine_expected_moves/k6-m2.json`.
Each row identifies the household, calendar year, Projection cell, reason for the blank
and original value in hexadecimal. There are 52 first years and 371 later years with zero
capital. The opening value stays zero. A flat return on invested capital stays numeric.

Keep these candidate changes separate from the released workbook and Python precision
records. For cutover, inventory all files and entries under `tests/engine_expected_moves`,
`tests/golden/expected_moves` and `tests/golden/precision_moves` recursively and record
their hashes. Include the conversion grid's `MOVED` values and any market changes separately.

## Check the VBA port rules, packaging, parity harness and engine skeleton

The v1.8.0 engine starts as a skeleton: run control, an all-or-nothing writer, a sheet reader,
typed inputs and a stub kernel that holds no financial rule (`tools/vba/engine/`). The tests
package it only into a fictional fixture workbook that they build. It is not in the product
workbook, and `test_engine_skeleton` fails if it appears there. The released workbook, its macro
and every workbook figure are unchanged.
[The engine record](../docs/decisions/engine-architecture.md#the-engine-skeleton) has the design,
and [its results sections](../docs/decisions/engine-architecture.md#harness-results) have what was measured.

**Roth conversion comparison.** Run this check from a clean, committed `tools` tree with
the project's Python environment and LibreOffice available.

```sh
ENGINE_PARITY_REQUIRE_CALC=1 PYTHONPATH=tools:tests python -m unittest test_engine_conversion_parity
```

The structure job runs the offline controls and the comparison workbook checks. The full
route adds the three host checks in `engine_base_calc`. Time the combined job on the
release candidate before qualification.

The local check builds 52 fictional base plans in VBA and compares 148 selections and
5,390 requests with P-6. It checks the exact binary values and which cells are absent.
For the twelve state cases and the Texas example it repeats the default prices in
reverse order, first from the VBA opening and then from an independently supplied
Python opening. A disposable test profile forces a funding review and verifies that a
new comparison can recover. The check covers the calculation, before workbook routing
or publication.

**Packaging.** `package_macro` and `verify_project` in `tools/package_macro.py` take `engine=True`.
The default is off and packages the runner alone, as before. With the flag, each engine module is
added beside the runner as its own text, compared with its own source, and held to the port rules.
The caller sets the flag. It is never read from the workbook, so a workbook that carries an engine
module fails the default audit. There is no command-line option. Only the fixture builder
(`tests/engine_fixture_workbook.py`) and the packaging tests pass the flag.

**The port-rule lint.** `tools/vba_lint.py` reads the VBA text and needs neither Excel nor LibreOffice.
It fails on any finding: a broken port rule that tokens or raw text can decide, a public name that
two modules declare, an identifier spelled with two casings, a fault passed to the run from anywhere
but the test entry, or a listed module with no file that is not marked as not written. A comment
cannot suppress a finding. What it leaves out is counted and named:

- **Left to review: 13 rules** (2, 3, 5, 8, 9, 10, 12, 13, 14, 16, 17, 19, 23). `--review-sites`
  lists each place a reviewer must read: 785 sites in the 42 modules today (685 in the thirty-three engine
  modules, 100 in the nine harness modules).
- **Not in that list: the header fields of rule 21.** The lint checks only that a comment line
  with text comes directly before each procedure. `test_vba_declarations` checks the `Rule:` and
  `Source:` lines, and `test_engine_step_names` the `Python:` lines against the step register,
  `contracts/engine_steps.json` (see the record's [rule 21 headers](../docs/decisions/engine-architecture.md#rule-21-headers)).
- **Not written yet: 0 modules.** All thirty-three engine modules and all nine harness modules have a file.
- **Excluded: no module.** The old market runner was the one excluded module. It was deleted with the
  trial model in cutover unit K9-4.

**Reproduce a VBA seed.** Python v4 keeps its 90 strata. In the VBA tests, each cycle takes the
72 supported positions in that order. For slot `i`, `vba_seed_cases.source(i)` returns the original
v4 seed shown in the exported name. Shard by slot before mapping. The first and second batches
start at slots 0 and 10,000. An unbuilt case keeps its slot. No replacement is drawn.
The first expects 9,697 built, 303 without an aim point and no refusals. Each shard checks the
source and status digest in `reference/vba_seeds.json`. A ledger has ten constant rows.
The nightly comparison counts four ledgers, so its expected total is 30 higher than one export.

Shard 1 of the first batch also sends the original 1,895 and 1,916 rejected years to Calc separately.
Each must return `NotPorted`. The dated California credit and Kansas candidate do not displace
the California forecast, California continuous or Kansas shared cases.

**The exact transport and the parity harness.** `tests/engine_fixture.py` writes each number as four
integers, so no decimal text is parsed or printed. `tests/engine_parity.py` installs the harness
modules (`tools/vba/harness/`) in a throwaway LibreOffice profile, runs them headless and compares
each value with Python bit for bit. `ParityCodec` and `ParityHarness` name nothing of the engine,
so the `codec` and `transform` modes run without it. The `loader` mode sends input blocks through
the engine's typed store. It lives in `ParityLoader`, which is installed only beside the engine's
kernel modules and starts at its own entry point.

**The run states.** `tests/engine_state_cases.py` holds 18 cases. Each runs the engine's macros on
a fresh copy of the fixture workbook and then compares every cell of every saved copy. A case saves
a copy before its first run and compares each later copy whole with an earlier one: every cell of
every sheet but the cells its steps were meant to change, which the case lists, and each sheet's
protection. The checker fails a case that saves a copy it does not compare this way. The same
cases run in headless LibreOffice on every pull request and in Excel for Mac when a person runs
[the Mac driver](#record-the-excel-for-mac-receipt).

| Module | What it proves | Needs |
| --- | --- | --- |
| `test_vba_lint` | Each rule passes its good snippet and fails its bad one. A comment cannot suppress a finding. No module is excluded. A name that no installed module declares is found. The modules that exist are clean. | Python |
| `test_engine_packaging` | The package is the engine modules, each compared with its own source. A module that breaks a port rule, repeats a public name, splits a casing or is not in the list is refused, and so is a workbook without the state sheet. Every listed module has a file. | Python |
| `test_engine_fixture` | Every sample double round-trips through the four integers bit for bit, negative zero included. Infinity and NaN are refused and counted. A stale field list is refused. Fixture files are refused inside the repository. The eight input blocks of the facts fixture keep their order and sizes and give the same plan inputs back bit for bit, negative zero and the extreme magnitudes included; an absent row and a `None` row are both blank and only the `dated_history` rule tells them apart; one-time expenses are sorted and a year given twice is refused; each kind of fact (number, whole number, flag, code, tuple, optional tuple) round-trips and refuses a value of another type. | Python |
| `test_engine_parity` | With a stand-in process (41 tests): the time limits, the fail-not-skip rule, the difference report, that the harness holds the digests of today's three field lists, the `facts` comparison against Python's own output (exact passes against the pinned total; one unit in the last place, the sign of a zero, and a missing, extra or repeated value each fail by household, path, year and field; no process starts until the facts modules are listed), and that every name a harness module uses is declared in the modules installed with it, with and without the engine. In Calc (13 tests): 10,000 doubles unchanged; the line reader reads LF and CRLF files alike, and a manifest and values file with CRLF line ends pass unchanged; the stub equal to Python on 7,260 values; a wrong stub caught to the last bit; a manifest for another field list refused by the VBA side; infinity and NaN refused; a negative count, a run-time error, an unbuilt mode, the loader mode without the engine, a compile error and an endless loop each reported, with no process left. | Python; Calc for 13 |
| `test_engine_skeleton` | Only the Writer changes a sheet or names the stored contexts. The write clears the stored context first and stores the new one last. A fault reaches the run only from the test entry. The draft runner still calls the synthetic helpers. A separate in-memory projection uses real funding and posting. The test checks both sets of exports and the runner’s calls. The product workbook holds no engine module. Each kind of cell the sheet reader loads has its own branch and marker in the context formula. The checker of the state cases fails for each wrong outcome, message, protection, status, banner, context, cell, input kind, context segment and report total, for a cell or a protection setting changed in any copy of any case, and for a copy that no check compares whole (34 tests). | Python |
| `test_engine_state_mac` | The Mac driver sends each case's steps in order and closes the workbook on every exit. A receipt verifies only for this commit, these sources and every case passed. Excel is not started (15 tests). | Python |
| `test_engine_state_calc` | The 18 run-state cases on the fixture workbook. The sheet reader loads each cell as its own type. A cell of every kind shows the context marker of the kind the reader loads. A workbook from another engine version is refused. Every ledger is written by some case (22 tests). | Calc |
| `test_engine_status_formulas` | The `none`, `current` and `stale` status formulas, and the market batch following the base. What a LibreOffice save does to exact numbers (3 tests). | Calc |
| `test_engine_facts_export` | The registry `contracts/engine_facts.json` lists every field of the engine's facts in order with its kind, and the two generated files of constants are fresh. The facts fixture: its 71 households (52 recorded, 3 older-layout, 12 constructed, 4 with confirmed payroll) and every count, computed by the exporter and pinned; every household reloaded from its files gives the same inputs and recomputes the same facts bit for bit; every exported field varies or is named as constant with its reason; each federal policy value is read from the year's quote; the constructed households change only the rows they name and hold negative zero, subnormal values, the smallest double, the largest amounts the money-input cap admits, every household and filing code and every entered coverage choice for each person; only the constructed edge household holds subnormal facts, 84 counted by field as the record states, and the comparison allows them there alone (lead ruling of 2026-12-18); the households built for one rule each hold what the rule needs (an asset mix that rounds differently in reverse order, a rate step that is a tie, an owner at each bound of the early-withdrawal window, the unpublished tax tables for a single and a joint filer); Python's answer to each of the 86 refusal cases is pinned, 67 of them refusals, and no household holds an input the new refusals refuse; all 117 seeded VBA mutants are defined against the modules as written and named to end as caught by field (92), by values written under other keys (1) or by a refusal (4), equivalent (11) or a gap (9), and the review's verdict fails for each one that ends another way; the lines and branch arms of `facts.py` and `plan_inputs.py` that neither a household nor a refusal case runs are named by rule. In Calc, the VBA facts modules (`EnginePlan`, `EngineFacts`, `EnginePolicy`, with the harness module `ParityFacts`) run every household, and all 748,374 values equal Python's bit for bit, none missing, extra or repeated, within the 300-second limit, and the 86 refusal cases are answered as Python answers them; 31 seeded VBA mutants, at least one for each rule class, each fail by the fields they move in exactly the households named, and 13 payroll mutants, at least one for each payroll amount, do the same on the 4 payroll households, so a household that alone catches a mutant cannot leave the fixture unnoticed; the VBA facts answer every refusal case as Python does (a rate or an entered rate that is not finite or not above -100%, a coverage choice that is not a whole number from 0 to 4, an account owner that is not 1 or 2, an opening year before 2026, a price path of the wrong length, a blank or text where a number belongs, a money input above the cap or not a number), and six wrong ports of a refusal each change exactly the cases named; with `ENGINE_FACTS_ALL_MUTANTS=1` the review run takes all 117 mutants over the whole fixture (about an hour; skipped by name otherwise). A stand-in host shows that only that result passes. No value of the extreme household can overflow: the money-input cap bounds an entry at 10^12 and a year's one-time expenses at 8 x 10^12, every such amount meets one index below 2, and each result stays below 10^14 (Excel's VBA stops on an overflow where Python and LibreOffice give infinity). The block order of `EnginePlan` is the generated one (4 tests in Calc; 35 tests that need no Calc). | Python; Calc for 4 |
| `test_engine_payroll_facts` | Confirmed payroll in the VBA facts (K-3p). The `Payroll` block holds everything a payroll value depends on: values computed from the block and the facts alone equal the ones `AnnualModel` binds from the receipts, bit for bit. Payroll values exist under a confirmed year only, 14 a year and path, and the confirmed years are the working years. A money cell is whole cents below 10^15, and the exporter refuses any other amount. The wage rule the VBA engine uses gives the cents of `annual_payroll._cents` on 40,468 wages, the half-cent bounds and their neighbours among them, where rounding the double's product by 100 differs on 656 of 20,234; both engines refuse a wage of a trillion dollars or more. Each of 22 changed receipts is refused by Python with its one reason, and 2 changed blocks by the Python reader; the cases that isolate one condition of a check are accepted once that condition is undone. In Calc, the VBA facts refuse the same 22 and the same 2 with the same reason, refuse 2 amounts only VBA can meet (half a cent, sixteen digits) and do not refuse the unchanged household; 9 wrong ports of a check, each with one condition dropped or read from the other owner, change exactly the answers named; 4 seeded VBA mutants that break a check or read a blank each stop the households they break, by name (2 tests in Calc; 7 tests that need no Calc). | Python; Calc for 2 |
| `test_engine_facts_mac` | The Mac facts route up to Excel itself: the packaged workbook holds every engine and harness module as written; the fixture has the pinned 71 households, 748,374 values and 86 refusal cases, and its digest changes with one byte of any file, a refusal file included; on a stand-in host that writes the expected values the receipt passes `--verify`, while one bit changed counts as differing and a dropped line as missing; `--verify` refuses a receipt from another host, of another commit, with a value differing, a count short, a module changed since, a household that stopped with an error, or a refusal case answered differently from Python or not at all, and recomputes the refusal answers from the saved files; the Excel host opens the exact file, runs the facts mode and always closes the workbook. In Calc, the whole route with LibreOffice in Excel's place: every value equal and only the host refused; a household that stops with an error is named and the others still compare, and the refusal cases are still answered (17 tests that need no Calc; 2 in Calc). | Python; Calc for 2 |
| `test_engine_quote_parity` | The VBA quote (K-4) against the Python quote. The facts places, rule codes, status codes and plain outputs of `EngineQuote` and `EngineSchedule` are the Python lists they copy, and `ParityQuote` writes the fields of the quote list, whose digest `ParityHarness` holds; no module under `tools` builds, from a workbook, the facts of a quote VBA refuses as not ported (the Kansas candidate, the dated California credit) or that both engines refuse as needing review (owned brokerage and the Missouri at-par quote); the comparison names a one-ulp change, a signed zero, a missing or extra value, a repeated answer that differs, a year whose facts or schedules a quote changed and a shortest decimal that differs, and excuses only a VBA-only refusal where Python answered; a fixture from another `tools` tree is refused; the owner amounts hold 7 decimal half-percent ties that the binary amounts miss, among them ties at 99.5 percent and the constructed Missouri tie year's; a Python mirror of VBA's shortest decimal equals `repr` on all 989 values of the digits check and reaches each of its four rounding branches (printed). The quote fixture (13 recorded years, one of each state kind with and without a premium credit and a conversion, with every rule change Python reports walked on both sides, and 32 constructed years at the boundaries no recorded year reaches, owned brokerage, a Missouri couple with no income left to share, the Missouri at-par quote, taxable Social Security in Oregon, Kansas and California and a Missouri spouse aged 62 among them) is pinned at 18,556 requests, 330,064 values and 429 refusals; the chained leg's table names, for each of the 112 fixed places of the quote facts, the VBA policy or fact value it is built from (80) or why it still comes from Python (32: the walk's balances and cash, which K-5 builds, and the transport's constants), `ParityQuote` writes the places the table names, and the same assembly in Python equals the quote facts on 2,178 of the 2,195 recorded years of 55 households (no engine can build the 17 years in which v1.7.0 paid a benefit claimed at 45); the Python quote's outputs on the recorded population (2,195 years, 81,193 requests, 1,665,437 values) are pinned by digest, the one the Python of the integration branch it last merged gives (I8); the rules it reaches are printed and pinned by side (62 of 65 on side +1, 61 on side -1, each one not reached named with the reason), and 25 local quotes that fail the self-check are counted. In an interpreter, with no office program, the VBA quote equals the Python quote on the 10 constructed Missouri years. In Calc, the chained leg (design section 4.2) loads 12 households' entered inputs, builds VBA's own facts, federal policy and state policy and from them each of 13 recorded years' quote facts, and both the assembled facts (3,869 places) and the answers to 874 requests (18,186 values) equal Python's by hex; and `ParityQuote_Run` answers every request and every value equals Python's by hex, none missing, extra or repeated, with 9 refusal statuses answered as Python answers them; VBA's own self-check (I3) agrees with Python's on every local quote, every tenth request asked again gives the same bits and every year keeps its facts and schedules (I6); on the decimal fixture all 748 owner percents and all 989 shortest decimals equal Python's (both runs print their figures and time). With `ENGINE_QUOTE_MUTANTS=1` the 44 seeded mutants of `engine_quote_mutants` run on the decimal fixture (those of `EngineDecimal`) or on the thin, quote and review fixtures in turn, and each must end as `EXPECTED` says: 34 caught by the fields they move, 2 stopped by an error, 4 equivalent and 4 gaps, each with the reason; `EXCLUDED` names the 9 design mutants not seeded and why. With `ENGINE_QUOTE_END_STATE=1` the end-state test (K-4d, `test_vba_quote_parity_end_state`) runs every year the recorded populations quote and the constructed ones (2,227 years, 82,916 requests, 1,699,100 values, 7,224 refusals), all equal by hex with no VBA-only refusal, then the policy fixture and the chained leg on those recorded years (55 households, 2,178 years, 1,648,979 answer values and 479,029 places, held without Calc too), and checks the I8 digest and the mutant tables; it passes only with the receipts of a run of every quote mutant on the same tools tree (`ENGINE_QUOTE_MUTANT_RECEIPTS`, written by `engine_quote_mutants.py OUT` as `OUT/receipt.json`), each mutant ended as `EXPECTED` says; it prints by state the years, quotes and positions, the refusals, the rules reached and not reached, the platform and the tools tree, and names the mutant runs it leaves to their own opt-in tests. K-4c: the seeded batch's VBA refusals as not ported are explained without Calc: a year is not ported exactly when its state quote is the dated California credit or the Kansas quote of `KansasTaxInputs`, on every year of the seeded pool, the quote fixture and the funding populations; the seeded pool (1,726 base years) holds 4 such years, the hand-built variants of `test_risk_state_schedules.california_variants` (a 2026 dated credit in plan year 2027; a joint Kansas return on the 2026 Kansas tables under a Single federal return in 2027), each named with why no workbook builds it; they fill 18 of the 90 seeded strata whole and no other stratum; none of the 4,442 years of the quote fixture and the funding populations holds one; and every candidate in the 72 eligible strata uses a ported quote. | Python; Calc for 3 |
| `test_risk_senior_deduction` | The deduction for people aged 65 or over inside the quote of both engines (cp5-m1); `test_policy_m1` holds it in a plan: the worked cases and 2,088 incomes against `tests/reference`, the two points where the deduction starts to fall and is gone, the recorded populations by hex without it, the `cp5-m1` mistakes of `mutants_cp5.json`, and VBA against Python by hex on 25 years: a part in an interpreter, all 8,278 quotes in LibreOffice |
| `test_m1_end_state` | Every recorded and added plan, and the example, with the deduction for people aged 65 or over (cp5-m1): each year is the reference's, only a plan with a taxed person of 65 or over moves, the 13 audit checks of the task show their correct values, and one place in each engine works it out | Python |
| `test_combined_households` | Six households where the policy rules meet (CX1 to CX6): the first year against the figures worked by hand, the identities of every year, the points of the quote, and VBA against Python | Python; the VBA comparison in Calc |
| `test_audit_closure` | The July 2026 audit is closed (audit-close): the result of each of the 190 checks and 23 cases, 25 amounts of every year to the plan's end and to age 125 against `tests/reference/annual.py`, each first gap before and after, no mutant that waits, and `golden/policy_final` as the v1.7.0 base with every unit's moves | Python |
| `test_sheet_layers` | Every tab has the color of its group, and Appendix names the colors. Appendix links every sheet a person can see after it, no link is dead, the order is the one typed in the test, and the names and properties of the sheets are those of before (cp6-u3). Start Here shows each text of its list and names only buttons and sheets that exist | Python |
| `test_tab_cleanup_ledger` | The checks of a year are on Checks alone, and Cash_Flow ends at its unpaid bills (tab-cleanup-ledger). Every v1.7.0 address is still known and compared, the moved columns hold their own values, and the reader takes both layouts. |
| `test_cp6_scope` | What L07 may change (cp6-u3): no figure moved from `golden/policy_final` (two notes of `Tax_Tables` have a new text there, and only their texts are left out), only the cells and looks named in `DISPLAY` and `LOOKS` changed, no formula is on Start Here or Appendix, and the code of each engine and harness module is the code of the L06 close but for the rows of `CODE`. A comment is not code, and one continued on the next line hides none. A task that changes a display cell or a module adds or changes its own row | Python; `golden/policy_final` |
| `test_tab_cleanup` | The workbook without what nothing uses (tab-cleanup). Exactly the cells named and counted in `tests/tab_cleanup.py` are gone, and no part names the removed sheet. Six sheets are hidden and protected, and no link, visible text or message sends a person to one. Summary is second and Appendix follows the entries, with a row for each visible sheet after it. Risk Results gives the code of each path, only for a current run. Both engines price a plan the same without the older surcharge table | Python; `golden/policy_final` |
| `test_summary_assumptions` | Summary says on page 1 what state the result is in, and page 6 ends with how to read the results (cp6-u2). The dialog has a sentence for each stop code, names an entry by its cell on Plan Inputs and quotes what the page asks for; the message a run keeps does not change. Both readers refuse a Medicare start age outside 0 to 126 when healthcare is priced by person | Python; one live test needs LibreOffice and `RISK_FRESH_WORKBOOK` |
| `test_plan_inputs_layout` | Each number on Plan Inputs has a unit from one short list. The age beside a birth year is that of the scenario in use, and the savings limits are those of the first plan year and show only for a current result (cp6-u1). No row is taller than 58 points, nothing on the page is hidden and nothing in the build reads its status column. | Python |
| `test_public_freshness` | No old number looks current (cp6-freshness). One packaged workbook goes through 14 steps, from not calculated to a cancelled market run, a refused market setting, an altered trial and a saved copy that is out of date. At each one the same short list of cells must show the state, and a figure only where it is current. A test of the findings, and one of the grey rows of an old market run, need no spreadsheet program | Python; the walk needs LibreOffice |
| `test_engine_state_policy` | The VBA state policy (K-4a, invariant I7) against `TaxTables.for_year`. `EngineStatePolicy`'s value places, state law places, policy codes and statuses are the Python lists they copy, and `ParityHarness` holds the digest of the policy field list; every policy a workbook input names (the six of the shared state table and `ca-individual-v1`) is ported and admitted, while the two Kansas 2027 policies (the candidate and its nominal planning policy) are refused by every resolver, are named in only the 3 modules that define and price them (by name, attribute, import or version text, and by a plain text search), and are priced for parity but refused as not admitted, counted and named; the Missouri owner preview is no `for_year` policy (`TaxTables` refuses it); the statuses no household reaches are named with the reason. The policy fixture (the 71 households of the facts fixture and 20 constructed policy households: California on `ca-individual-v1`, on the unpublished tables, without the published disability rate, with a credit interval off whole dollars, a missing surcharge cell and floors that do not ascend; the Kansas candidate and its planning policy; California with an indexed credit at an even and at an odd dollar and a half, with two equal floors and with a credit reduction of 0; a deflation price path, where the tax index falls below 1, in Oregon (single and joint), Missouri and California) is pinned at 91 households, 7,884 years, 260 refused years and 1,795,938 values. In Calc, `ParityQuote_Run` in mode `policy` builds every year's federal policy, state policy and state schedules from the entered inputs, and every value equals Python's by hex, none missing, extra or repeated, with 4 refusal statuses answered as Python answers them and the 5 households on a Kansas 2027 policy not admitted (it prints its figures by state and its time). With `ENGINE_POLICY_MUTANTS=1` the 9 seeded policy mutants run, and each must end as `POLICY_EXPECTED` says: 8 caught (the SDI year off by one, the Kansas factor set to the tax index, a Kansas projected year using the published table, the Oregon 50 floor set to 5, whole dollars rounded to even, the Oregon floor not held at its 2026 value, equal floors refused, California steps reviewed at a zero reduction) and 1 equivalent with the reason (the Kansas factor not reset to 1: the facts already give a factor of exactly 1 there). K-4c: on every year of the policy fixture, both price paths, the Kansas 2027 policies included, `for_year` builds no dated California credit and a Kansas return only on its own year and filing status (7,624 priced years, 20 of them Kansas; the 260 it refuses are the statuses named above), so it builds none of the seeded years VBA refuses as not ported (2 tests in Calc, 1 opt-in; 10 tests that need no Calc). | Python; Calc for 2 |
| `test_excel_equals` | Checks the throwaway precision measurement and rejects missing or stale native results. Run `python tests/excel_equals.py` with the Mac funding check, no open workbooks and automatic calculation. Keep the boolean comparison and saved operand precision separate in `private/v18-evidence/k6/excel-equals-probe.json`. | Python |
| `test_port_state`, `test_port_paths`, `test_port_transport` | Run with continuous years in the funding job and Devloop K-5f. Check settlement invalidation and recovery, extreme path arithmetic, whole-number selectors and malformed requests in Calc. | Python and Calc |
| `test_fund_width` | One to ten assets in both market engines. Each asset has its own random draw and none shares inflation's. An asset nobody holds changes no path. The early-loss flags alone choose the assets that fall. A kept setup gives what a full one gives, after refusals too. | Python and Calc |
| `test_fund_data` | The figures of the fund list. Volatility and correlations are rebuilt from 888 SEC filings, and a missing, repeated, moved or altered month is refused. Yearly returns equal the prospectuses, and fiscal-year returns the annual reports, within 0.05 points; the one exception and the funds with no figure to compare are named. The sheet `Fund_List` shows the stored figures, and `Not available` where there is none. The yearly download asks no site but the SEC's | Python |
| `test_funds`, `test_fund_parity` | The funds and mixes of a plan. Python resolves them from the raw cells or refuses with one sentence, and VBA gives the same sentence or the same figures, bit for bit, for every case and for 400 seeded plans. | Python and Calc |
| `test_fund_plan` | The same cases typed into the workbook: the sheet gives the refusal or the figures of both engines before Calculate. Both contexts change with every cell an engine reads and with no history cell. Notes name replaced figures, borrowed history and own funds. The early-loss tests lower the marked funds alone, and ten funds that follow few indexes are accepted. An error in a cell stops the plan in the engines' words. The calculation columns are hidden, and the reader takes a formula in an own fund's name. Two cases of a TRUE in a number cell are checked in Excel, because LibreOffice counts it as 1. | Python and Calc |
| `test_treasury_state_tax` | The state tax leaves out the interest of funds marked Y, for the part of the taxable account that is not sold. Each state's saving equals an amount worked out by hand, and federal tax does not move for the same withdrawals. 800 drawn years agree with a plain second calculation, and the traced price with the point price. An impossible amount is refused. A year without a marked fund keeps every digit. A year whose income sits on a tier, a half percent or a chart step is solved, not sent to review. VBA equals Python by hex on 71 years and 24 whole plans, and each planted mistake is seen. | Python and Calc |
| `test_continuous_years` | The continuous baseline fixture supplies plans and year identities. Each VBA year posts a full closing state, including both owners’ conversion history, before the next year opens. Compare each close and each applicable annual field with Python across 71 distinct plans. A second fixture runs baseline and supplied returns against the same plan facts. Test different rates by account, a late shock, a total loss, fixed employer deposits, conversion seasoning and a repeated baseline. For each posted scenario year, compare the 145 policy positions a rule writes, including source years and absent California values. Compare funding detail separately, including selected and posted requests, legal kind, status and both sets of pass counters. Malformed paths and rejected openings must invalidate the affected result. Market-generated inflation, medical reserves and guardrails remain separate checks. | Python and Calc |
| `test_engine_opening` | K-5e opens the first year from the plan in VBA and takes later opening balances from Python. The `years` job compares every input to the solver, its last pass and the posted answer across 71 households. Two additional Oregon plans require a second pass at a $10 mandatory floor and expose the stale conversion mutation that survives K-5d. A failed input check between successful years must post nothing. Continuous posting belongs to K-5f. | Python and Calc |
| `test_engine_funding_parity` | The VBA funding walk (K-5) against Python. Unit K-5a1: `ParityFunding` holds the probe codes and the probe field list's digest that `engine_funding_export` writes; the host probes show what they claim (each double-rounding case double-rounds, each product error term is exact), the Ulp probes reach every power of two from 2^0 to 2^1023 and the domain below 1, the sum lists tell a compensated sum from a plain one (22 lists) and the running-sum lists a compensated running sum from the plain one (15), and CPython 3.12 adds a whole-number int term without compensation (the named limit of `EngineMath_Sum`: its terms are floats); the comparison names a one-ulp change; the synthetic-margin pin of red test 3 is the count `test_risk_funding_direct` checks (run here), and `test_risk_seeded_cases` at `RISK_SEEDED_CASES=10000` checks the seeded pin of red test 1. Unit K-5a2: the probe sets of `EngineLegal` are pinned (6,499 exact-cent probes, 18,019 values; 4,456 legal-set probes, 555,683 values), the population probes walk 2,216 years and none of them ends in a fault, the cent probes reach every branch of the proof (the small branch, a rounding tie, a cent outside the range, a product on the cent, the exact distance boundary), the plain-distance probes are where the plain test is wrong, `RefuseLarge` with `>=` is equivalent on every double near the limit, `RefuseLarge` returns below 2^40 before it forms the product by 100 (the mutant without that shortcut changes no compared output, so its place is held here), each equivalent mutant names the test that holds it, each time limit is its measured LibreOffice time times 1.7 hosted plus 50%, the chained-comparison mutant is a lint finding, and each of the design's 17 mutants of K-5a2 is seeded or excluded by name. Unit K-5b1: the walk probes are pinned (8,048 probes, 29,453 values: the walk's constants, the year scale, the reprice threshold on both sides of its 2^30 branch and at negative scales, the public root `EngineSchedule_FirstRootAfter` with the quote's status after it, and the class of every quote status, on 94 constructed cases and on the 7,954 roots, scales and thresholds the Python walk takes on the populations), VBA's SignedZero refusal of a root is reached by 5 constructed roots, named, and by none of the populations', each status has the class of the exception Python raises (status 15 named as mixed: a NeedsReview and a ValueError), and each walk mutant names the checks it moves. Unit K-5b2: `ParityFunding` and `EngineWalk` hold the walk field list's digest and the export's codes (ends, review rules and sites, refusals, trace kinds, counters, the not-built fault and the replay miss), and `EngineQuote` numbers the allocation facts in the order the walk reads them; no packaged module sets the table flag (two planted mutants are named); the table walks are pinned (155: the 120 distinct walks of the 288 synthetic margins, 48 that reach no part K-5c built, 59 with a declared jump and 13 that reach best failed, and 35 constructed walks, each with its end; 7,886 values) and reach eight of the nine review sites (the ninth, a legal request after `r` that is not above it, cannot be reached from a sorted legal set, named), every counter the walk moves and all seven trace kinds, with what the parts K-5c built move pinned (56 jumps' cents of 62 declared jumps, 34 knots on a cent, 2 flat jumps, 5 edges and 42 best-failed candidates priced); the funding walks are every no-tax pass of the populations (1,108, 37,654 values), with their Roth access layers; 747 of the 1,070 that reach no part K-5c built stop at zero (323 walk further, named), and the 38 that do (27 with a declared jump, 11 reaching best failed) list 42 jumps' cents of 43 declared, 2 knots on a cent and 1 flat jump; three constructed convert walks (211 values) reach no part K-5c built, with convert on, and convert decides a plain answer on each; Python's `found` is asked 128 times on the table walks and 350 times on the funding walks, never without a legal request below (which holds an equivalent mutant; the export counts the asks as it records each pass); and each walk mutant names the walks it moves. In Calc, `ParityFunding_Run` in mode `legal` answers 3,220 probes (the direct host probes of the design's section 4.7: the product error term, no fused multiply-add, double rounding, `Int` near 2^52, plain subtraction and comparison, `Sqr`, subnormals kept; `EngineMath_Ulp`, its domain fault, `EngineMath_Sum` and `EngineMath_Accumulate`) and all 6,564 values equal Python's by hex, 14 of them subnormal on purpose and named; it answers the exact-cent probes and the legal-set probes of K-5a2 (`EngineLegal`: `CentOf`, `EdgePair`, `RefuseLarge`, `SumSign`, the legal set and its five lookups, the exhaustion points and the module's constants, on constructed cases and on every call the Python walk makes on the populations), all 573,702 values equal by hex, each fault where Python's mirror of the domain expects it; it answers the walk probes of K-5b1 (`EngineWalk` and K-4's root and status classes for the walk), all 29,453 values equal by hex, 2 of them subnormal on purpose and named, and each fault where Python's mirror expects it; in mode `table` it walks the 155 table walks on Python's replayed quotes (design test 3, unit K-5c: the export counts the 288 synthetic margins `test_risk_funding_direct` checks) and in mode `funding` the 1,108 no-tax walks and the 3 convert walks through K-4's quote, each whole: all 7,886, 37,654 and 211 values equal by hex, each receipt equal to Python's, with no replay miss and one SignedZero refusal of the walk's own (the planted vertex margin, where Python walks); each red test's run (a `funding` run that counts no walks, `base`) and the modes `audit` and `paths` fail by name, naming the unit that removes the test's marker. Every end-state test of the K-5 design is an expected failure until the unit in its name builds its part (6 in Calc, 1 in Python); a stand-in host shows that only a part not built yet (refused naming its unit) or an end state not met is their expected failure: a run that does not finish, a refusal naming no unit, a host error or a typo in the test fails, and a harness that only answers done stays red. The 11 seeded mutants of `MUTANTS` run on the probe set, and each must end as the table says: 9 caught by the checks named (Ulp capped at 2^60, Ulp doubling before its test, Ulp without its domain check, a plain sum, a sum started from its first term, a compensated running sum, a running sum started from 0.0, `Fix` for `Int` and the product error left to the host) and 2 equivalent, each with the reason; the 18 of `CENT_MUTANTS` and `SET_MUTANTS` run on the K-5a2 constructed probes, 16 caught by the checks named and 2 equivalent (`RefuseLarge` with `>=`, and without its 2^40 shortcut); the 8 of `WALK_MUTANTS` run on the K-5b1 constructed probes, all caught by the checks named; the 45 of `TABLE_MUTANTS` (K-5b's 24 and K-5c's 21) run on the table walks, 42 caught by the walks named or the receipt (the listed points read from the second with its replay miss counted once; the SignedZero refusal left out of the walk's count by the receipt alone) and 3 equivalent (`Min` for `PyMin` at a piece end, the request below priced before its test, and a chained comparison in best failed's filter, which `vba_lint` rule 24 finds), each with the reason; the 4 of `FUNDING_MUTANTS` (the allocation facts read out of place, broker low read as broker high, the Roth access layers dropped, the plain quote priced without convert) run on every 20th funding walk and the 3 convert walks, all caught (the first and the last also by the receipt). The module prints each Calc test's time and its skips. | Python and Calc |
| `test_reachable_seeds` | Enumerate the legal requests and run the cent checks on both eligible batches. Reproduce the original receipts, including both sets of refusals, in Python. | Python |
| `test_engine_funding_years` | The VBA funding year (K-5d: `EngineFunding`, the passes, the settlement and the posting) against Python's `solve_funding_counted`, each pass's walk and the posted quote by hex. The year field list keeps the walk's fields and `ParityFunding` holds its digest; the fault codes are the module's own, and a fault sets the end record before it is raised; the two named edits of other modules carry full headers; 19 year controls and 10 walk controls priced by hand are Python's answers; the 41 regression cases are pinned by name; Python's receipts of each population and Python's identities S1 to S9, S11 and S12 on 17,840 audited years hold, and a planted failure is counted and named (10 tests that need no Calc). Both 10,000-slot VBA batches draw from 72 reachable strata before construction. Keep all unbuilt slots and require zero positive refusals. Replay the historical refusals separately in the first shard. Check the source order, per-stratum counts and payment probes with `test_reachable_seeds`. In Calc: the seeds (`ENGINE_FUNDING_SEEDS`, by shard with `ENGINE_FUNDING_SEED_SHARD`), the regression cases, the recorded, constructed and stress years, the price paths, the controls, 17 seeded mutants (12 caught by name, 2 equivalent and 3 surviving, each with its reason) and a manifest that counts neither walks nor years (7 tests). | Python; Calc for 7 |
| `test_engine_funding_mac` | Verify 280 separate one-year funding cases, process ownership, host build, exact results and receipts. Only the lead runs the native driver. | Python and one Calc test |
| `test_native_funding_controls` | Offline guards for the separate Mac host, boundary and timing checks. With Excel empty and the local host reserved, the lead runs `PYTHONPATH=tools:tests python tests/native_funding_controls.py OUT` in a clean checkout. Use a new private evidence folder. Only the test driver opens the disposable copies under Excel’s Documents folder. Stop on any failed launch or comparison. | Python |
| `test_engine_context` | The engine candidate's base context (K-6c, end-state 5). With no workbook: the segment of each K-1 value (blank, empty text, TRUE, the text TRUE, 1, 0, a formula and a literal of equal value) is distinct, a number past 15 digits makes its segment an error, the segment formula has each kind branch and the 15-digit guard, chunks keep order and stay within 800 characters, the status order is invalid, none, stale, review, current, the cap cells cover `money_cap`'s rows and `EnginePlan.IsMoneyRow` agrees, the Plan row mask is what the Python reader reads, every `Mix` cell is a plain reference or a profile choice, and the K-1 fixture shares the branches (10 tests). On the built candidate (it fails, never skips, without one): the closure census with its 7 named locked literals and the mutant of a `Mix` cell that reads a stored chunk, `Engine_State` equal to the generator, 838 segments in 6 chunks within their limits, the generated order, no entry cell past 15 digits, the market context `BB3` reading every entry of the base context but the scenario names, and the `Rules` cells equal to Python's reader (22 tests). | Python |
| `test_retired_sheet_readers` | Retired-sheet readers, the candidate's differences from the release and the report census (K-6c, end-state 7). With the tracked workbook only: Python literals naming a retired sheet equal `retired_sheet_readers.json`, every family names its unit (K9-4 removed the `Trial_*` and `Random_Numbers` families with their sheets, and the `Risk_Trials` count fell from 1,842 to 1,709 because nothing reads the removed trial number `Risk_Trials!B3`), the candidate is built only under the ignored `scratch/` cache and its audit refuses a path in the repository outside `scratch/`, the tracked workbook has no engine part and a copy with an `Engine_State` sheet is refused, the gate and re-point rules and Summary button placement. On the built candidate and the release example beside it: no part names `Funding_Calc` or `Targeting_Calc` and there is no `#REF!`, the other families equal the pinned counts, the census pinned, every census cell gated and off the live plan shape, the candidate equal to the release except the listed kinds, the engine modules only, the four Summary actions and their macro targets, the fixed macro notice, the path selector links, and the `engine_candidate` budget. | Python |
| `test_engine_market_parity` | The VBA market generator and paths (K-7a) against Python. `ParityMarket` holds the digests of the six market field lists and the export's operation and field codes, `EnginePaths` the places of the setting vector and Python's code bases, and the nine path constants (1e-12, 0.001, -0.02, 0.04, 0.05, `SHORTFALL` 0.01, pi, 18,000 and 25,000) are Python's literals by hex. In Calc: mode `hostmath` (M19; it lands in the same commit as the path code, so the history does not show it ran first) answers 1,040,318 probes in 13 operand classes (the Box-Muller `Log`, `Sqr`, `Cos` and `Sin`, the `Exp` of every asset shock and the parameter operands of a 1,000-pair Texas Example batch, the other twelve cases' parameters, and 10,000 sampled operands near 1 for the shared `log1p` form), all equal by hex; mode `exact` answers `EngineMath_FSum` on CPython's documented cases, sums near the largest double and 10,000 seeded adversarial lists, and every constant (10,020 probes, 20,048 values), all equal; mode `words` draws the 28 recorded trials of `golden/market_draws_v170.json` (21,000 words) equal to the record; mode `draws` specifies every code of 109 settings (the 13 cases with inflation varied and not at seeds 2026 and 4,294,967,295 at 5 pairs, 21 constructed edges, 35 refused settings and a 1,000-pair subset of codes): 1,044,977 words, normals, account returns, inflation rates, last ages, medical floors, flexible flags and path counts equal by hex, and each of the 35 refusals carries Python's message. The edges include the review's: the symmetry tolerance exactly at 1e-12 (and one unit past it, refused), bounds -0 and +0, weights totalling 99.95%, a near-singular factor, 125 years, correlation -1, seed 0, return basis 2 at multiplier 1e152 (and 1e154, refused), and a no-equity account whose base return r has (1 + r) - 1 != r (the setting gives its own base returns). The 121,856 account returns of random codes equal Python's as it is, now that the CP2 stage LS gives it the shared `log1p` and `sqrt` forms; mode `full` runs the Texas five-pair batch plus stresses and three ranked audits. The fixture uses a fixed date and identity. The test compares all 595,823 positions with the native Python capture, including blanks, then checks malformed manifests cannot leave prior answers. With `ENGINE_MARKET_MUTANTS=1` the 18 planted defects run on eleven sentinel settings and 200 exact probes, each ending as `MUTANTS` says: 17 caught by the settings named and 1 equivalent with the reason (the angle divided before the multiply); skipped by name otherwise, not in CI. The batch order probe compares active execution codes with independently ordered output positions and rejects inactive codes. The batch state checks preserve the first review through later failures and prevent publication on cancellation, including after the third audit. Two in-memory runs compare the stored records and ranked ledgers against independent Python release captures. Separate refusals and reloads test access to discarded results. A disposable ranking probe checks shuffled trial IDs, half-cent boundaries, ties, malformed rows and all 3,000 positions against Python. Three independent reruns check each selected funding row from opening through the final posting, even when all three ranks select the same trial. Forced failures check diagnostics and recovery. Without Calc it pins the workbook's rank position `1 + INT(p * (n - 1) + 0.5)` against Python's `(p * (n - 1) + 50) // 100` for every n in 1..1,000 at the three ranks (3,000 agree), and that each review edge holds the property its name states (16 tests in Calc, 1 opt-in; 6 tests that need no Calc). | Python; Calc for 16 |
| `test_market_path_run` | The market kernel runs both spending policies, the medical reserves and the longevity stresses. In `record` mode the test submits one household and a contiguous block of trial codes. Calc reads its settings from that household. Python compares all 285 trial positions, including blanks, and 40 audit values per posted year. The 126 slots per balance hold the opening plus up to 125 postings. An adjacent fixed and flexible pair shares its draw and price path. The test checks each result with and without reuse of a zero-cut year series. The harness leaves context and time blank. Ranking, the published batch and the workbook path view require separate checks. | Python and Calc |
| `test_engine_market_mac` | The Mac driver of the market modes (`engine_market_mac.py`, mode `hostmath`): a receipt passes only from Excel for Mac, this commit, its modules, driver files and fixture, with the run done and all 1,040,318 probes compared and none differing, missing, extra or repeated, each fault named; the pinned count is the parity test's; the launcher script runs `ParityMarket_RunIn` in one place. The whole route with LibreOffice in Excel's place packages the workbook, runs the probes and writes a receipt the saved evidence gives again (1 test in Calc; 4 that need no Calc). | Python; Calc for 1 |
| `test_engine_sum_sites` | Every `sum` and `fsum` call (by `ast` name) in the files the market batch runs has its VBA port or owner named in a committed map (17 sites: 4 `EngineMath_FSum` sites of K-7a, 3 of K-7b, 6 of K-5's year loop, 4 not on the batch, each with the reason); the analysis report's 6 sites are counted outside the map; a planted site is found and a textual `decimal_sum` is not a site. | Python |
| `test_engine_market_refusals` | Every `raise` of the path and settings code (`paths.py`, `native_paths.py`, `market.py`, `risk_engine/generator.py`: 40) has an owner. K-7a covers 23 with constructed settings and two with direct checks because the age checks run first. K-7b owns five. Ten cannot reach the VBA engine. Each has a reason. The refused settings beyond one a raise are named; a planted raise is found. | Python |
| `test_engine_kernel_parity` | Every input block passes the typed store unchanged. A cell read as another type is an error. Base and audit runs must each produce a fresh 5,880-value Texas ledger. Audit also checks transactions and balances. Five California paths must match Python at 5,150 positions, including the third path's review and the restart. | Python and Calc |
| `test_excel_digits` | The 17-digit measurement up to the host: the 136,001 fictional test doubles are pinned by class and digest; the five line-end files hold their stated bytes; the test workbook holds the shortest exact text of every double and both modules, and values are written last; on a stand-in host an exact run passes `--verify` on every channel and class; a moved bit, a dropped, repeated or extra line, a refused value and a lost negative zero are each counted in their channel and class; cent and dollar flips are counted; `verify` refuses a gated channel that moved, recomputes every count from the saved files, takes the phases and their budgets from the host's table and not from the receipt, and for Excel requires both macros to have read precision as displayed as off; a file that ends a line with CR alone and is not split is a named limit, not a gate; a receipt of an earlier commit verifies only when the host ran the files of this one; the summary counts every moved value by kind; `ParityCodec.bas`, the decision record and the parity tests say what the measurement found: `Line Input` ends a piece at LF and keeps a CR before it (21 tests). | Python |
| `test_excel_digits_mac` | The two hosts of the measurement. Behind a fake launcher, the Excel host sends its steps in order, each under its limit, and closes the workbook after a failure; a second Excel process, an open workbook, an evidence folder that exists or lies in the repository, and a changed Excel process, also at the last close, are refused; a run started while Excel is already open verifies; a timeout in any phase writes `timeout.json`, closes and removes nothing, and blocks the next run until `--clear-stale`; `tests/ExcelDigits.bas` passes the port-rule lint and the script never quits Excel; the workbook code name LibreOffice's save drops is written back with no cell changed (14 tests that need no Calc). With `EXCEL_DIGITS_CALC=1`, the workbook's own module runs in headless LibreOffice: the whole route on 2,001 doubles with the figures of LibreOffice 26.8.3 pinned, and the macro's refusal of precision as displayed (2 tests, skipped by name otherwise). Excel is not started. | Python; Calc for 2, opt-in |
| `test_excel_digits_record` | `docs/development/excel-digits.md` equals its evidence figure for figure, names or counts every moved value and states one consequence for each measured channel; the figures of the run in Excel for Mac 16.118 are pinned, the line-end gate and its named limit are stated, the record is stale by test once a file the host ran or the scoring changes; it says plainly that the run failed the designed M6 gate and that the gate was narrowed after it, names the design amendment and the two cell rules, cites the kept receipt with its SHA-256 and pins the evidence's; `--verify` runs on the kept receipt when this machine has it (in `private/`, or the main checkout's `private/` from a worktree) and the record must say whether it verifies here (9 tests; 4 are skipped by name for a record that says "not measured", and the receipt test is skipped by name where the kept receipt is absent). | Python |
| `test_cell_numbers` | The two cell rules of the lead ruling of 2026-12-17 (Excel holds -0 and every subnormal number as 0): the workbook writers (`xlsx_values.write_values`, the risk snapshot, `cache_model.py`) write -0 as 0 and count and name each such cell, and refuse a subnormal value by cell before any file is written; only the Excel measurement writes them as they are; the engine comparison counts, names and fails a subnormal value on either side, and only the transport's stub and K-3's constructed edge household `constructed-signed-zero` (counted and named) may compare them (12 tests). | Python |
| `test_vba_declarations` | Every VBA procedure has one `Rule:` line and one `Source:` line, and each source exists (port rule 21). After the modules change, `PYTHONPATH=tools:tests python tests/test_vba_declarations.py --write` writes the counts in the engine record and the new steps, and prints each new procedure that needs a header (11 tests). | Python |
| `test_engine_step_names` | Each step of `contracts/engine_steps.json` is a VBA procedure whose `Python:` line gives the same name, and that Python function can be imported (4 tests). | Python |

```sh
python3 tools/vba_lint.py
PYTHONPATH=tools:tests python3 -m unittest test_vba_lint test_engine_packaging test_engine_fixture test_engine_parity test_engine_skeleton test_engine_state_mac
PYTHONPATH=tools:tests python3 -m unittest test_engine_facts_export test_engine_payroll_facts test_engine_facts_mac
ENGINE_PARITY_REQUIRE_CALC=1 PYTHONPATH=tools:tests python3 -m unittest test_engine_parity test_engine_state_calc test_engine_status_formulas test_engine_kernel_parity
PYTHONPATH=tools:tests python3 tests/engine_parity.py --count 100000
python3 tools/engine_fields.py --check
python3 tests/parity_fields.py
PYTHONPATH=tools:tests python3 -m unittest test_engine_quote_parity test_engine_state_policy
PYTHONPATH=tools:tests python3 tests/engine_quote_fixture.py ../quote-review --run
PYTHONPATH=tools:tests python3 tests/engine_quote_mutants.py ../quote-mutants
```

The first two lines need no LibreOffice, and the `structure_and_reports` job runs them: 176 tests. The third line
needs LibreOffice for 8 of its 66 tests. `structure_and_reports` runs it without LibreOffice, where the 8 are
skipped by name, and `engine_facts_calc`, a job of its own, runs 3 of the 4 of `test_engine_facts_export` with
`ENGINE_PARITY_REQUIRE_CALC=1` (`-k FactsInLibreOffice`; the fourth is the review run of every seeded
mutant, which needs `ENGINE_FACTS_ALL_MUTANTS=1`; no CI job sets it, and it is run by hand after a change
to the fixture or a facts module), the 2 of `test_engine_payroll_facts` (`-k PayrollInLibreOffice`),
and the household that stops in
`test_engine_facts_mac` (`-k test_a_household_that_stops`). The whole Mac route in LibreOffice repeats the
facts parity, so CI leaves it to a local run. The facts parity prints its count and its time: on a Mac
running other work the 71 households took 81.8 seconds, the whole module, with its 31 mutants on 16
households and its 13 payroll mutants on 4, 1,110 seconds, and the facts run of the whole route in
LibreOffice 80.8 seconds. The three take about 21 minutes in Calc on a Mac, so they have their own job
(120-minute limit): `published_workbook_calc` previously took 79.4 of its original 90 minutes on the hosted runner without
them (run 49994636277). On a quiet Mac the 62
households of the fixture before took 61 seconds and its 23 mutants on 10 households about 9 seconds each.
Without `soffice` the 13 Calc tests of `test_engine_parity` are skipped and each skip names its
reason. One test of `test_engine_fixture` is also skipped on a file system that tells casings apart,
such as the CI runner's. The fourth line covers the parity checks in `published_workbook_calc`.
The kernel suite requires both Texas ledgers and a real five-path review. `ENGINE_PARITY_REQUIRE_CALC=1` makes a missing `soffice` or a timeout a failure.
The fifth line prints the timings and the comparison for a larger
sample. Run one LibreOffice process at a time. The quote parity (K-4) and the state policy parity (K-4a) run in
`engine_facts_calc` as a step of their own after the facts: `test_engine_quote_parity` and
`test_engine_state_policy` with `ENGINE_PARITY_REQUIRE_CALC=1`, their mutants and the end-state run left out
(opt-in). Each test prints the time of each Calc run. On a Mac with three other LibreOffice runs going the
step took 885 seconds (the quote module 670, the chained leg among them, and the state policy module 215; 729
seconds on a quiet Mac before the chained leg); at 1.7 times that on the hosted runner it takes about 25
minutes, and with the facts step (22 minutes 40 seconds on the hosted runner, 1,297 seconds on a quiet Mac and
1,907 on the loaded one) the two steps were expected to need about 48 of the job's 60 minutes. With the mutants added since, the first step alone did not finish in 60 minutes (run 52573515056), so the limit is now 120. The funding step after them (`test_engine_funding_parity`, K-5a1, K-5a2, K-5b and K-5c) took, on K-5c's branch: 395 seconds on a Mac with no other LibreOffice run going, failing only on two receipt pins and a red count fixed after it (the table, funding and convert walks and their mutants 155 seconds of it, as that run printed them); 402 seconds passing, with the no-Calc step beside it for its first minutes; 636 seconds passing in the review of K-5c, with three other LibreOffice runs and the Python suites going; and 558 seconds passing after that review's three walks and three mutants, with three other LibreOffice runs going (commit deb28197). K-5b's figures were 346 seconds quiet and 487 and 581 seconds loaded (commit dd29ffe8). At 1.7 times the quiet figure, about 672 seconds hosted, the three steps need about 59 of the job's 60 minutes; at 1.7 times the loaded figures, about 950 to 1,080 seconds, about 64 to 66 minutes, over the limit. These figures count the steps only, not the job's setup (installing the Python dependencies and Calc). Unit K-5d moved the funding step to a job of its own, `engine_funding`, with the year runs (see above). Only a hosted run measures its margin. `engine_quote_fixture.py OUT --run` writes the review fixture (the selected
years of every plan and the constructed ones; `--all` for every year the populations quote), runs it in
LibreOffice and prints the comparison's figures. `engine_quote_mutants.py OUT` writes the mutant fixtures, runs
every seeded mutant (or those named after OUT) and prints how each ended; it is the run of the opt-in test.

The VBA harness holds a digest of each ordered field list and refuses a manifest that carries
another. After a change to `tests/parity_fields.py` or to the facts registry, `python3 tests/parity_fields.py` prints the five
constant lines, and `python3 tests/parity_fields.py --write` puts them into
`tools/vba/harness/ParityHarness.bas`. `test_engine_parity` fails until they match. After a change to
`contracts/engine_facts.json`, `python3 tools/engine_fields.py` writes `tools/risk_engine/fact_fields.py`
and `tools/vba/engine/EngineFactFields.bas`; `python3 tools/engine_fields.py --check` fails while either is stale.

### The run-state cases and their invariants

A result is `none` (no stored context), `current` (the stored context equals the live context) or
`stale` (they differ). The base result and the market batch each have their own state. The eight
invariants, as [the engine record](../docs/decisions/engine-architecture.md#run-states-and-invariants)
numbers them:

1. A run that fails or is cancelled before the write begins changes no cell, and each sheet keeps
   its protection.
2. The write is never left half done and shown as current. After a failed write the prior values
   and the prior context are back, or the stored context is empty.
3. `current` needs a stored context equal to the live inputs, and only a completed run sets it.
   The inputs are what the sheet reader loads, so a cell that reads the same and changes its kind
   (a logical value replaced by its text) is an edited input. The context marks each kind of cell.
4. The market batch is `current` only while the base result is `current` with the same context.
5. Every year posts exactly one transaction and the balances close. This belongs to the kernel, so
   no state case tests it. A red test holds it.
6. A batch with a path that needs review is incomplete. It does not replace the prior batch.
7. Viewing a path writes only to `Path_Ledger`.
8. One run at a time. A request made while a run is in progress is refused as busy, and the running
   run finishes as it was requested.

| Case | Invariant |
| --- | --- |
| `base-success` | 3 |
| `edit-turns-stale` | 3 |
| `logical-value-replaced-by-its-text-turns-stale` | 3 |
| `market-success` | 3 and 4 |
| `market-needs-current-base` | 4 |
| `base-rerun-leaves-market-stale` | 4 |
| `base-stops-before-write` | 1 |
| `market-stops-before-write` | 1 and 6 |
| `review-from-none` | 6 |
| `input-changes-during-run` | 1 and 3 |
| `formula-in-a-result-range-is-refused` | 1 |
| `written-result-must-show-current` | 2 and 3 |
| `write-fails-and-restores` | 2 |
| `restore-brings-back-blank-cells` | 2 |
| `restore-fails-too` | 2 |
| `stopped-write-is-not-current` | 2 |
| `second-request-is-busy` | 8 |
| `view-writes-only-the-path-ledger` | 7 |

[The record says what each case must hold](../docs/decisions/engine-architecture.md#the-run-state-cases).

The cases reach a failure through the test entry `EngineTest_Run`, which runs with a fault at one
stage and shows no dialog. Two stages stand in for what no driver can do. `BUSY` sends a second
request while a run is in progress (invariant 8). `ABANDON` stops the write and puts nothing back,
as when Excel itself stops part way through a write. After a failed write the Writer reads the
restored cells back, and says "restored" only when every cell holds what it held.

**What no case shows.** 16 items, named in `UNTESTED` in `tests/engine_state_cases.py` and carried
in the Mac receipt. Check them by hand in Excel, or say in the pull request that they were not checked:

1. `cancel-by-a-click`: a real click on Cancel, or a second button press, during a run.
2. `excel-stops-mid-write`: Excel itself stopping a write. The `ABANDON` stage stands in for it.
3. `only-the-writer-sets-current`: held by a scan of the sources, not by a run.
4. `fault-only-from-the-test-entry`: a scan only.
5. `stub-holds-no-rule`: a scan only.
6. `a-clear-that-fails`: no case makes `ClearContents` fail.
7. `a-restore-that-silently-fails`: no case makes a host leave a cell unrestored without an error.
8. `protection-or-settings-not-restored`: no case makes `Protect` or an Excel setting fail to restore.
9. `detail-unreadable-in-excel`: no case makes Excel fail to read a sheet's detailed protection.
10. `write-to-a-protected-sheet`: only the Excel run shows that the Writer must unprotect.
11. `excel-settings-in-libreoffice`: Excel's settings are compared in Excel only, and the cursor
    is not read at all.
12. `path-ledger-has-no-state`: after a new batch, `Path_Ledger` shows the old path unmarked. It
    has no state of its own. This is an open decision for the cutover unit (K-6), not a tested behaviour.
13. `two-runners-in-one-workbook`: the old runner and the engine could nest. No case runs both.
14. `numbers-past-fifteen-digits`: the context holds 15 significant digits of a number, so two
    numbers that differ only past them share a context. Measured in LibreOffice with 62 and
    61.99999999999999. A typed number has at most 15 digits; a formula in an input can hold more.
    Open for the cutover unit (K-6).
15. `cell-kinds-in-excel`: only the logical value replaced by its text runs in Excel. A blank and
    an empty text, a number and its text, and a date are compared with the reader in LibreOffice only.
16. `negative-zero`: LibreOffice shows negative zero in the context and its reader loads it as
    zero. What Excel shows and reads for it is not measured.

**What LibreOffice does not show.** The cases pass in LibreOffice even if the Writer never
unprotects a sheet, because LibreOffice lets a macro write to a protected sheet. It has no detailed
protection settings: the Writer reports that on every run there, and the cases require that note.
It reads an input cell that holds a calculation error as a number. Nothing there compares Excel's
settings. Its `Range.Value2` returns 2 of 2,001 sample doubles changed, and the test names both.
It holds a logical value as a number, so there the result already turned stale when a logical
value was replaced by its text, before each kind of cell had its own context marker; the logical
value shared its segment with the number one instead. Without the markers, the case's check of
the context segment and the test of the cell kinds fail there. Only Excel shows the status itself
stay `current`.
Excel for Mac is the authority for all of these.

### The facts parity

The VBA facts are compared with Python's on every value of the facts fixture: each household's
facts on the entered inflation rate and on its price path, the 54 federal policy values of each
year, and the opening, assumption and law values. The comparison is exact to the last bit, so a
negative zero written as zero fails. The fixture is exported once by `tests/engine_fixture.py` and
is the same for both sides. Six of the twelve constructed households take facts branches no recorded
household takes (a seventh runs under other tax figures, with surcharges that depend on their grouping
and one rate step that is a tie; five more are built for one rule each: an owner who retires at exactly
60 and one at 57 with early withdrawals elected, the unpublished tax tables for a single and a joint
filer, and an asset mix whose sums round differently in reverse order): rows 130 to 132 absent, Marketplace
cover past 65 with Medicare never started, a zero benchmark, a guideline year after which some plan
years fall, a Medicare owner who dies while the budget is detailed, early withdrawals planned from
age 62, a constant price path off the entered rate, signed zeros, the smallest double and the largest amounts
the money-input cap admits, and
long-term care on the detailed budget with a fixed expense that ends part way through a year. The branch arms of `facts.py` that still no household
takes are named in `NOT_TAKEN` with their reason: the refusal of an older layout, `saved_rows`, the
`end_age` override, an empty price path, a plan year at step 0 and indexes outside the normal binary64
range. `test_risk_calendar_indexes` checks those index failures separately in Python and the offline VBA
interpreter, including the first failing field, calendar year and recovery on the next request.
Two arms of the VBA port are for a
plan year before 2027, which no household has: the premium bands of row 204 and the Roth phase-out rows
256 to 259. Each has a seeded mutant that is named as a gap.

The refusal cases ride in the same fixture (`refusals/`): 75 inputs, each one file of blocks with one
number put into it, and Python's answer to each. The harness answers them after the households and the
comparison names each answer that differs. The VBA engine names no row, cell or value in a reason (port
rule 16), so fifteen answers are worded differently and the fixture holds the VBA wording for them. Five
of the cases put a money amount into the Plan block: a row above the money-input cap either way, a NaN
and the spouse's benefit above it are refused as `InputAboveCap` by both engines, and one step under the
cap is admitted. The cap itself, 10^12, has low bits the refusal transport cannot carry, so the nearest
carried values either side stand for it. Four cases check negative, fractional and out-of-range
projection ages, six check a Social Security claim age at and past each end of 62 to 70, eight
check the two yearly benefits below 0 and the survivor's share at and past each end of 0% to 100%, and
eight check which age each benefit is for. Both
engines must refuse them before building a calendar. Eleven more check a birth month, where one is needed and where
none is, and the two exempt amounts of the earnings test. These need the calendar, so they are refused after it. The opening is a balance
snapshot. From age zero through age 125, at most 125 annual returns and postings are possible.

The 31 pinned and 13 payroll field checks use one Calc process at a time by default. On a local
machine you can reserve two, three or four independent Calc slots for the entire command and set
`ENGINE_FACTS_WORKERS` to that number. Reserve them together before starting the timer and release
them only after all processes have exited. Each worker uses a private profile and a separate copy
of every input, including the refusal cases. The pinned checks finish before payroll starts.
The two full household checks, refusal checks and separate review below still run serially.

Every seeded mutant is in `tests/engine_facts_mutants.py` with what it must end as. The review run
takes them all, first on the 16 households the pinned mutants need and then, for each one that passes
there, on the whole fixture:

```sh
PYTHONPATH=tools:tests python3 tests/engine_facts_mutants.py scratch/facts-mutants
PYTHONPATH=tools:tests python3 tests/engine_facts_mutants.py --check scratch/facts-mutants
```

The first command resumes from `results.jsonl` in that folder; both print the counts and exit 1 when a
mutant ends another way than the module names (a gap that is now caught, or a caught one that passes).
The whole run is about 80 minutes of LibreOffice on a Mac, in 131 runs: 24 seconds a mutant on the 16
households, and 79 seconds on the whole fixture for the modules as written and each of the 27 mutants
that pass the first stage (21 pass there too; 6 are caught there).

The seeded mutants show what the comparison catches: `Int` in place of `Fix`, `max` keeping its
second argument on a tie, the spouse's dental premium priced for the primary, the spouse dropped
from the legacy Medicare count, and a price index one year short. The first two are caught only by
the signed-zero household.

Four households have confirmed payroll, which the Python engine takes as a dated receipt for every
working year. The fixture writes the receipts as an optional ninth input block, `Payroll`, in whole
cents, and each confirmed year holds 14 payroll values. Thirteen of the seeded mutants change one
payroll amount each and fail by the payroll values they move, on the four payroll households
alone. A change that breaks a check or reads a blank cell, the short price index among them, stops
a payroll household with a reason instead, so the payroll households are not among the 16 the
other pinned mutants run on; those four changes, the refusal cases and the nine wrong ports of a
check are in `test_engine_payroll_facts`. The review run takes a payroll mutant past the 16
households, where it passes, to the whole fixture.

### Kernel base, audit and review checks

The loader profile runs `base` and `audit` through `ParityFunding`. The Texas ledger
in `actual_base.txt` has 60 years of 98 fields. `audit.txt` counts actual
transactions, balance checks and any unclosed years. The separate continuous
comparison in `actual_annual.txt` adds only applicable payroll and state fields.
The 71 distinct plans cover 130 memberships across the facts, taxed states, state
matrix with Texas, older layouts, and recalculated audit cases. Each plan runs
once. The 3,070 years are the sum across households. The longest case runs from
age 55 to age 125. The generator also checks the maximum horizon from age 0 to
age 125. Each 126-row series has one opening and up to 125 annual postings.
Tests that supply 126 years require rejection before a path is generated.
Checks include years with no payroll field and years
with a reported zero. The trajectory includes every conversion-history pair.

The synthetic California household in `kernel_review.py` has two annual postings.
It starts in 2150 at age 60. The five first-year returns are the baseline, −20%,
40%, 10% and the baseline again. The second year uses the baseline in each case.
Only the third path hits the 600-step budget in 2152. The transport supplies the
typed plan and tapes without naming a failing path. The check requires nine
posted years, all six review fields and an exact restart, including blank cells.
A timeout or an expected failure cannot earn a nightly receipt.

### The nightly parity run

`tests/nightly_parity.py` runs every comparison of VBA with Python that is too slow for a pull
request. Each suite makes its expected values in Python and its actual values in headless
LibreOffice on the same host, and writes a receipt. The states and invariants are at the top of
that file, and `test_nightly_parity_workflow` checks them.

Run `python tests/nightly_parity.py --list-shards` to see the current jobs.
The transport suites include `codec` (100,000 doubles), `facts` (all households
and refusals), `kernel` (Texas base, audit and the five California paths), `quote`
(4,131,323 comparisons), `ledger` (71 plans and 3,070 years), `seeded-vba`
(9,689 built and 311 with no target) and `words` (32-bit generator words).
The `seeded-python` suite checks a separate batch of 10,000 seeds in four partitions.
The sheet checks include `run-states` for input changes and `base-plan` for 13 plans.

The nightly registry has 15 suites and 62 jobs. Four run in Python alone. Six
`product-states` jobs share a normalized candidate identity and cover the run
states, input refusals and restores. `shown-verdict` checks the visible result and shortfall
age under five controls, including an altered result. The `report-equivalence` suite retired
with cutover unit K9-5: it recalculated the formula draft on 13 plans and compared the
candidate's report cells with it, and the draft prices nothing now. A missing host, dropped
job or changed package prevents a complete run. Native Excel receipts are
required separately.

The `full` suite compares all 595,823 market cells per household, including text,
the context, three fixed trial IDs and blank tails. It runs five pairs and 33 stresses for each of the 12 recorded
state cases and the Texas Example. Each shard keeps the recorded seed and inflation settings.
The 900-second limit is provisional. Verification stops at the first invalid batch and records
the reason as an error.

The `pairs` suite runs the Texas Example at 1,000 pairs and 33 stresses in 20 blocks.
The first 19 run 51 fixed and flexible pairs each. The last runs 31 pairs and all 33 stresses.
Separate fresh runs check fixed codes 675, 171 and 299 against the Python audit. These checks
cover 273,007 trial values and 4,887,400 annual audit values. For each trial, two metadata
columns (context and date) are reserved for `full`, and the remaining 283 positions include
every blank. The 1,530-second limit per nightly block is provisional. A fresh local whole
batch checks the actual ranking, funding rows and metadata. The sheet write requires its own
workbook evidence.

The `conversion` suite checks 1,287,781 numeric values by exact hex across five
transport shards. The first compares 148 requests from 52 households. For the separate I9f
active-year check, 48 match and conversion permission differs for the Kansas and Oregon single
and joint households. Each of the next three shards checks all 13 recorded plans at one display
limit (250,000, 0.49 or 0), with 234 requests and 39 active years. Nine active years match per
limit and 30 have different permission. The last shard checks decimal ties and signed zero,
then review, invalidation and recovery with a disposable test hook. The 1,800-second limit
per shard is provisional.

```sh
ENGINE_PARITY_REQUIRE_CALC=1 NIGHTLY_REQUIRE=1 PYTHONPATH=tools:tests python tests/nightly_parity.py --all --out ../nightly-receipts
PYTHONPATH=tools:tests python tests/nightly_parity.py --verify ../nightly-receipts
```

#### Mac cutover checks at P1 and P6

For v1.8 at P6, run all 62 nightly jobs, including five pairs per plan and all 20 Texas
blocks. Use the ordinary nightly commands above. Also capture the twelve Excel for Mac
households and the Example, each with 1,000 pairs and 33 stresses. See the
[market evidence decision](../docs/decisions/engine-architecture.md#native-arm64-qualification).

The remaining instructions describe the historical B3 pilot. Keep the P1 receipt as a
record of the method only. The v1.8 release needs no second pilot. For a historical replay,
keep the full pilot directory, including unsuccessful attempts. Review the worker logs and
archive digest independently. Neither command below starts a new pilot session.

Use one reviewed JSON manifest per phase with these exact fields.

| Field | Value |
| --- | --- |
| `schema`, `phase` | `B3-nightly-1` and either `P1` or `P6` |
| `source` | Object with `commit` and `tree`, both full Git object IDs |
| `nightly`, `pilot` | Separate absolute paths outside the repository for the fresh nightly and the 26 retained pilot sessions |
| `archive_sha256` | Reviewed pilot archive digest, including paths and all attempts, as computed by `nightly_b3_pilot.archive_digest` |
| `prior` | At P1 use JSON null. At P6 use an object with the P1 `commit`, absolute P1 `result` file path and approved result `sha256` |

Keep the manifest and both phase outputs outside the raw stores. Supply the reviewed manifest
path and SHA-256 separately. Run on a clean checkout of the approved phase commit.

```sh
export ENGINE_PARITY_REQUIRE_CALC=1 NIGHTLY_REQUIRE=1 PYTHONPATH=tools:tests
python tests/nightly_parity.py --all --out "$NIGHTLY" --b3-phase "$MANIFEST" --b3-sha256 "$REVIEWED"
```

For `phase.json`, retain `phase.result.pin` and `phase.result.json` next to the manifest.
After independently checking the successful run, supply the approved SHA-256 of the result
as `RESULT` and verify the entire phase. Verification repeats the Python comparisons against
the retained captures. It never writes a phase pin.

```sh
python tests/nightly_parity.py --verify "$NIGHTLY" --b3-phase "$MANIFEST" --b3-sha256 "$REVIEWED" --b3-result-sha256 "$RESULT"
```

A historical phase comparison requires both successful exits. Keep the original manifest,
nightly, pilot and result files together. Preserve unsuccessful attempts and investigate
before using a fresh destination.

#### Texas checks

For the separate local Texas checks, use a clean checkout and a folder outside the repository.
Each `--block N` from 1 through 20 can run independently with a shared output folder.
Use `--all-blocks --resume` to verify completed blocks and run the missing ones in order.
A stopped `--full` session restarts from scratch with `--full --resume`. Each attempt keeps its
own receipt and capture. Verification checks the build, host identity across sessions, inputs
and saved outputs, then repeats the Python comparison without invoking Calc.

```sh
PYTHONPATH=tools:tests python tests/market_thousand.py --all-blocks --out ../texas-captures
PYTHONPATH=tools:tests python tests/market_thousand.py --all-blocks --verify-only --out ../texas-captures
PYTHONPATH=tools:tests python tests/market_thousand.py --full --out ../texas-captures
PYTHONPATH=tools:tests python tests/market_thousand.py --full --verify-only --out ../texas-captures
```

The provisional local macro limits are 600 seconds per block and 10,800 seconds per whole batch.
Use `--limit SECONDS` to apply a measured limit. The verified block summary suggests a full-run
limit of 1.5 times the summed macro durations.

`--all` runs every built shard in turn, one LibreOffice process at a time, then judges the receipts
and prints the summary. The folder must hold no receipts yet. Keep it outside the working copy: a
receipt records the commit and the tree, and a tree with uncommitted or untracked files cannot be
green. `--suite NAME` runs part of the registry, and that run ends `incomplete`.

A run is `green` only when every built shard passes, every pinned count and list is met, and
every receipt names the same commit, tree, registry and schema version. `red` means a value, a
count, a refusal, a known failure or an input read through the sheet differs, or a shard stopped,
timed out or found no LibreOffice. `incomplete` means a receipt is absent or from another tree.
Without LibreOffice a shard is skipped by name and the run is `red`; `NIGHTLY_REQUIRE=1` makes the
command fail as well. Nothing is retried.

**Reading a receipt.** `receipt-SUITE-I-N.json` holds the state and its reasons, every count, the
differences by field and by what a household would see (a status or request, the shortfall age or a
failing trial, a value that is not a dollar amount, a displayed dollar, a displayed cent, less than
a cent), the first 20 differences, highest class first, with both values in hexadecimal, the seconds
against the limit, and the LibreOffice version, system and Python that ran it. Only a money field is
classed by its displayed dollar and cent. A rate, index, divisor, share, age, year, count, flag or
code, by the facts contract's unit, or a field with no known unit, is classed as not a dollar amount:
it feeds every later figure, whatever its size. A refusal case of the facts that VBA answers
otherwise than Python is a failure no pin allows. A suite prints a measure it does not fill (near-zero
years, refusals by code, years between two dollars) as not measured, never as zero.
`differences-SUITE-I-N.txt` lists the same differences as text. Every summary says that it covers
LibreOffice only: the Excel for Mac receipts are separate.

**Local Linux runs.** Use native ARM64 Linux on Apple silicon. Ordinary development
can run on the Mac or in an ARM container. A quick check of one module or suite
cannot qualify the release. Reserve x86-64 checks for hosted release runs.

For qualification, use the reviewed image built from `ubuntu:24.04` for
`linux/arm64`, with Ubuntu's archive LibreOffice, the matching `python3-uno` bridge the
build drives Calc through, Git and a Python environment installed from the locked requirements. Pin the exact local image ID. Check the
guest architecture, Python, glibc, Calc and package versions before running. Keep
the host record and image ID with the receipts. Use a local ARM64 daemon with
`--platform=linux/arm64`, `--pull=never` and `--network=none`. Supply a read-only
full clone and a fresh external output folder mounted at `/out`. From a clean,
detached full-history clone inside the guest, verify the requested commit and tree.
Set `NIGHTLY_IMAGE` to the verified image ID. Run the two Python commands as
separate steps with the same environment.

```sh
export PYTHONPATH=tools:tests ENGINE_PARITY_REQUIRE_CALC=1 NIGHTLY_REQUIRE=1
export NIGHTLY_IMAGE="${NIGHTLY_IMAGE:?missing verified ARM64 image ID}"
/venv/bin/python tests/nightly_parity.py --all --out /out/receipts
/venv/bin/python tests/nightly_parity.py --verify /out/receipts
```

Keep both exit statuses and logs outside the receipt folder. Require both commands
to succeed, and check that verification left all receipts unchanged. Use a separate
folder for the Mac run. Keep each host's complete set together. Apply the
[native ARM64 qualification rule](../docs/decisions/engine-architecture.md#native-arm64-qualification)
at each registration and checkpoint. Keep the [release evidence](../docs/publishing.md#parity-evidence-for-v18)
on the exact tree to be merged. The local Linux time measures this guest only.

**Local job runs.** `tests/ci_container_local.py` runs whole jobs of `workbook-checks.yml` in the same
image, on a clean clone of one commit, with no network and no download. Give it a checkout with its own
`.git` folder at the tested commit, a new output folder outside the checkout, and the full commit and tree
IDs. The three jobs that build and calculate the workbooks run together and pass their artifacts on:

```sh
python tests/ci_container_local.py --repo /path/to/checkout --out /path/to/new-output \
    --sha FULL_SHA --tree FULL_TREE --route full fresh_workbooks published_workbook_calc release_workbook
```

`tests/ci_job_local.py` runs each job's steps and refuses a job whose text in the workflow is not the
reviewed one (`JOB_PINS`), and `tests/ci_results_local.py` holds each step to its commands and the count of
tests each runs. A change to a pinned job or to the tests one of its commands runs moves those pins in the
same change. The receipts are in the output folder; a run with `--probe` checks the image and the clone
only and is never a job receipt.

**The workflow.** `.github/workflows/nightly-parity.yml` runs the same shards on GitHub's Ubuntu
24.04 runners, at 09:41 UTC or by hand, against the highest `integration/<version>` branch (or the
branch given when starting it by hand). GitHub starts a schedule or a manual run only from the copy
of the file on `main`, so the workflow does nothing until the release merge puts it there.
For v1.8.0 keep both local receipts. From v1.8.1 a green hosted run on the release tree
replaces the Linux release receipt. The workflow only reads the repository. It
opens no issue: GitHub mails a failed scheduled run to the last person who edited the schedule.
GitHub turns a schedule off after 60 days without activity in a public repository; turn it on again
with `gh workflow enable nightly-parity.yml`.

**A failing seed.** No built suite draws seeded cases yet. When one does, the failing seed is in
its receipt, and a person adds it to the kept seeds by hand, because CI writes nothing.

### Check input precision in Excel for Mac

On a clean checkout with the matching candidate built and an empty Excel session,
run `PYTHONPATH=tools:tests python3 tests/native_base_plan.py --precision scratch/precision`.
Use a new output folder for each run. A disposable copy checks that a changed
formula is stale, that the values immediately around 62 used by the probe are
invalid, and that restoring the original balance returns the plan to current.
The check closes without saving. A publish, save and reopen test is separate.

### Check base saves and reopening in Excel for Mac

Use a clean checkout, a matching built candidate and one reserved Excel process with no
workbooks open. Keep Automatic calculation and the existing macro policy. Run
`PYTHONPATH=tools:tests python3 tests/native_base_plan.py scratch/base-saves` with a new folder.
The driver opens its own copy and does not overwrite the candidate.

For a build where AppleScript cannot save the model, add `--in-app-save`. The driver prints
the requested file and waits up to ten minutes for each save. Use Save in Excel for that
exact file and leave it open. Do not use Save As or edit the file. The fresh workbook needs
a real save to store formula results. Later steps already marked saved require no action.
If a check fails, stop and check the remaining Excel session before retrying with a new folder.

Both paths compare the live plan status and report row count before and after saving against
the twelve expected states. The saved copies must retain the candidate's VBA source and
protection. The driver checks the saved ledgers, rollback and context,
then reopens a new disposable copy of each saved file. It reads the live status and row count
without requesting a calculation or saving the reopened file. Only `reopened.json` records the
complete check. The separate [workbook isolation check](native_isolation.md) covers a second
active workbook and manual calculation.

### Record the Excel for Mac receipt

Use the frozen build commit for the Excel for Mac run-state check. Keep the
receipt and private saves together outside the release package.
Close every workbook in Excel, set calculation to Automatic, and name a folder that does not exist yet:

```sh
PYTHONPATH=tools:tests python3 tests/engine_state_mac.py scratch/engine-mac-receipt
PYTHONPATH=tools:tests python3 tests/engine_state_mac.py --verify scratch/engine-mac-receipt/receipt.json
```

The first command builds the fixture workbook, runs the 18 cases in Excel, one workbook and one
Excel process at a time, and writes `receipt.json`. The second checks the receipt against the
current commit and prints the table for the pull request. The receipt holds:

- the commit, the Excel build, the macOS build and the architecture;
- the SHA-256 of every module source, of the cases, the driver, its script and the fixture builder,
  and of each fixture workbook;
- for each case its id, invariant, result, cells compared, cells differing and failures;
- the six Excel settings compared before and after every run, the one not checked (the cursor),
  every differing line with its value before and after, and the count of sheets whose protection
  was compared;
- the name of every packaged module that Excel's own save changed;
- the 16 untested items;
- the parity counts, which are zero while the kernel is a stub.

`--verify` exits 0 only for a receipt of this commit and these files in which every case passed
with cells compared and no failure listed, the settings and the protection of all 13 fixture sheets
were compared and restored, and Excel’s save changed no packaged module.
This fixture checks state transitions. Its financial parity counters must stay
at zero. Record the verified receipt’s SHA-256 in the Mac qualification notes
before moving to the artifact commit. Later commits have different identities.

### Record the Excel for Mac facts receipt

LibreOffice runs the VBA facts on every pull request; this run shows them in Excel, where a
`Double` that overflows stops the macro with error 6 instead of giving infinity. Run the facts, funding and market drivers with one existing Excel process, no open
workbooks and Automatic calculation. Use a fresh output directory each time. On an uncertain
open, timeout, process change or unconfirmed close, stop and inspect the retained private session.
The driver prints the session path. Verify Excel has released the workbook before cleanup.

```sh
PYTHONPATH=tools:tests python3 tests/engine_facts_mac.py scratch/engine-facts-mac
PYTHONPATH=tools:tests python3 tests/engine_facts_mac.py --verify scratch/engine-facts-mac/receipt.json
```

The market generator's host math (unit K-7a, M19) runs in Excel for Mac the same way: the driver packages
`engine-market.xlsm`, runs mode `hostmath` through the launcher's `market` action and writes the receipt.

```sh
PYTHONPATH=tools:tests python3 tests/engine_market_mac.py --mode hostmath scratch/engine-market-mac
PYTHONPATH=tools:tests python3 tests/engine_market_mac.py --verify scratch/engine-market-mac/receipt.json
```

The facts driver packages a test workbook (the fixture workbook with every engine module and the
four harness modules), exports the facts fixture of all 71 households (about 22 MB) into a new
folder inside Excel's container, opens the workbook in Excel, calls `ParityFacts_RunIn` on that
folder, closes the workbook without saving, compares every value with Python's and writes
`receipt.json`. The facts read the fixture files through the typed store, as in LibreOffice; the
workbook's sheets are not read. The receipt holds the commit, Excel's build, macOS's build and the
architecture; the SHA-256 of every module source, of the driver, its script, the exporter, the
comparison and the fixture builder, of the workbook and of the fixture files; the households; the
values expected, compared, differing, missing, extra and repeated; the refusal cases and each one
answered differently from Python; the first differences by
household, path, year and field; each household that stopped with a run-time error, an overflow
included, by household and path (a path's facts are built for every year at once, so an error
names no year or field); and the time. `--verify` exits 0 only for a receipt from Excel for Mac of
this commit and these files, with the run done, no household error, 71 households and 748,374
values compared, none differing, missing, extra or repeated, and the 86 refusal cases answered as
Python answers them. With `--calc` in place of Excel
the same route runs in headless LibreOffice; its receipt is refused only for its host.

Use a separate folder to check the funding year in Excel. The verifier
checks the year counts and compares the saved values with the Python ledger.

```sh
PYTHONPATH=tools:tests python3 tests/engine_funding_mac.py scratch/engine-funding-mac
PYTHONPATH=tools:tests python3 tests/engine_funding_mac.py --verify scratch/engine-funding-mac/receipt.json
```

### Record the Excel for Mac 17-digit measurement

This run shows which doubles Excel's cells, its saved text and its reopening keep, and that the exact
transport holds there. Have at most one Excel process with no workbook open, calculation Automatic and
"Set precision as displayed" off, and name a folder outside the repository that does not exist yet:

```sh
PYTHONPATH=tools:tests python3 tests/excel_digits_mac.py OUT_DIR
PYTHONPATH=tools:tests python3 tests/excel_digits_mac.py --verify OUT_DIR/receipt.json
PYTHONPATH=tools:tests python3 tests/excel_digits_mac.py --summary OUT_DIR/receipt.json > evidence.json
PYTHONPATH=tools:tests python3 tests/excel_digits_record.py evidence.json
```

The driver works in a new `session-*` folder inside Excel's container, opens three files in turn (the
edge doubles alone, the test workbook, and the copy Excel saved), closes only the workbook it opened and
never quits Excel. The last command writes `docs/development/excel-digits.md` and its evidence. A receipt
of an earlier commit can be verified and summarised again after a change to the scoring
(`tests/excel_digits.py`) alone; a change to a file the host ran needs a new run. After a
`timed-out` run, quit Excel, run `--clear-stale OUT_DIR` and start again with a new folder. The same
route runs in headless LibreOffice with `--calc --classes edge,sample`.

## Verify ordered inputs

Run the check on the [built workbook](#build-the-workbook) to test the Plan
Inputs layout and the entry rules in Calc: two ready cases, four refused
entries, an unused phase and an explicit zero. It also enters each value that
one of the rows added in v1.8.0 accepts or refuses (`VALUES` in
`test_ordered_inputs`), and reads the message of its row. It reads the sheets' own cells
and no base projection, because the workbook holds no formula model; the
engines' tests hold the projection.

```sh
PYTHONPATH=tools python3 tests/ordered_inputs_acceptance.py "$build_dir/portfolioworkbench-model.xlsm"
```

In Mac Excel, use **Start Here** to open **Plan Inputs**. Confirm the shared
opening year, state and filing dropdowns and ages. Add the worked expense,
switch scenarios, save a disposable copy, and inspect the result in Summary
and the 2032 projection row.

## Check the policy movement chain

Milestone L06 changes rules on purpose, one policy unit at a time. The policy movement chain holds
every figure and every part of the build that a unit does not name. It took the place of the CP4
no-movement gate at task `cp5-h7-a`. It starts no spreadsheet program and needs no built workbook.

```sh
PYTHONPATH=tools:tests python3 -m unittest test_policy_h7_a test_policy_h7_b test_policy_c1 test_policy_h5a test_policy_h5b test_policy_h4_1 test_policy_h4_2 test_policy_h4_3 test_policy_h4_4 test_policy_h4_5 test_policy_h1_1 test_policy_h1_2 test_policy_h1_3 test_policy_h1_4 test_policy_h1_5 test_policy_m1 test_audit_closure
```

L06 is closed. The live tree is now held in three places: `test_audit_closure` holds the plan and market
figures to `tests/golden/policy_final`, `test_cp6_scope` holds the build to the end of this chain but for the
cells and looks it names, and the VBA code to the code of the close, and the newest unit here holds the
facts of each plan. The units' files are the history of L06. Each is still compared with the chain before it.

The command takes about nine minutes. `tests/policy_moves.py` says what the chain recorded:

- the 55 recorded base plans and seven more households near the ages at which withdrawals start;
- the facts of each plan, the 312 price paths and the example's market run;
- the example of the build in four readings: its inputs and its base view;
- what the engine shows for each of the 190 checks of the July 2026 audit;
- every formula, literal and defined name of the build, how 24 of its sheets look, and each
  procedure of each VBA engine module.

The base (`tests/golden/policy_moves/base.json.gz`) is of the last tree of milestone L05. A unit that
lands adds one file, `tests/golden/policy_moves/<task>.json.gz`, with each cell it moves, its old value
and its new one. When a unit landed, the engine had to give the base with every file applied, by hex. On a
machine other than the one that recorded the market, market amounts are compared to the cent and
digests are not compared.

A file alone proves nothing, since the engine writes it. So the unit's test module also has, typed
by hand:

- each plan that moves and the first year a result moves (`MOVED`);
- one row for each reason a plan moves, with the figures of its first year (`CAUSES`);
- the facts the rule moves and the ledger fields it fills (`FACTS`, `FILLED`);
- the formulas, literals and VBA procedures it changes (`EDITS`);
- the inputs and law figures that no rule uses yet (`UNUSED`), each of which must leave a Single and a
  Joint plan as they are.

Every year of a moved plan is then compared with the independent reference in `tests/reference/`. Both
the typed figures and the reference meet the figures the unit's own file records, in every run and for
every unit, so a later unit cannot silence them.

What a unit does:

1. Type the plans, years and figures it expects, before the rule changes.
2. Change the rule in both engines and commit it.
3. Run `PYTHONPATH=tools:tests python3 tests/policy_moves.py --show cp5-h7-a`, with its own task name,
   and read every plan and edit it prints. A plan that was not expected stops the work.
4. Add the task to `UNITS` in `tests/policy_moves.py`, run `--write` with its name and commit the file. A
   file is never written over.
5. Name its own test in `ENGINE` in `tests/cutover/audit_chain.py`, and fill its own `TaskCount` record in
   `tests/cutover/dispositions.py` with the tests it adds and retires.

Change a source block in `tools/law_sources.py` only. Take each figure from the source its row names,
opened that day, and never from another file of the repository: `tests/law_block_check.py` compares the
blocks with a second reading, which is worth nothing if one was copied from the other. A figure that
cannot be confirmed stays blank with the note "Unavailable". `test_new_fields_inactive` holds the blocks,
their sources and the counts in the [CP4 gate record](../docs/decisions/engine-architecture.md#the-cp4-gate-record).

What the chain does not hold:

- The VBA engine's figures. It runs only in Calc and Excel. The chain holds its text, and each unit's
  Calc checks hold its figures.
- The visible labels against their inputs: `test_ordered_inputs` does.
- How `Plan Inputs`, `Inputs` and `Engine_State` look: their formats, validations, conditional formats,
  protection, widths and links have tests of their own.
- The base view of the recorded plans. Their ledger and funding numbers and the newly filled fields are held by
  hex; every field of the view is held for the example's four readings only.
- The birth months in every plan that has no use for one: `test_new_inputs_inactive` enters them in five recorded plans.
- Saved results and the build stamp (`Engine_State!B12`), which the draft does not have.

The records of the earlier stages (`tests/golden/python_*`) are still compared with each other. The
engine is compared with them no longer, and the yearly amounts of their 312 price paths are not rebuilt
stage by stage. To run those comparisons, check out commit `7e309e75`: its `tools` tree differs from the
base's (`policy_moves.CP4_TOOLS`, commit `102e066c`) only in notes of `tools/law_sources.py`.

## Check a change

Use a clean scratch directory for a fresh engine workbook.
`tools/build_model.sh` builds it: it runs the entered plan once and saves the
base ledgers with market risk and conversion analysis unrun. The build needs
LibreOffice. On a Mac the office itself runs the Calc step as a script of a
disposable profile, because macOS refuses to start LibreOffice's bundled Python
from another program. On Linux the system Python with `python3-uno` drives it.
The script takes no option: `--formula-candidate` went when the cutover removed
the formula trial model (unit K9-4). The command below is the same build with its JSON
log, which includes the host, normalized zeros and report cache changes.

```sh
scratch=$(mktemp -d)
export RISK_FRESH_WORKBOOK="$scratch/portfolioworkbench-model.xlsm"
export PYTHONPATH=tools:tests
python3 tools/example_values.py workbook/build-template.xlsx "$RISK_FRESH_WORKBOOK" > "$scratch/build.log"
python3 -m unittest test_engine_cutover.Cutover.test_shipped_values_equal_python \
  test_release_empty_results.EmptyResultsWidthTests.test_release_ships_empty
```

Keep the same `RISK_FRESH_WORKBOOK` for the checks that follow. The first check
compares all seven ledgers on the build host, including the opening and empty
tail. The second checks the empty result areas and the prompts shown on first open.
The engine command produces a development workbook until release qualification.

For the K9 field record, run
`python3 -IB tests/cutover/host_sensitivity.py "$RISK_FRESH_WORKBOOK" "$scratch/fields.json"`.
This reads the example without saving it. It compares an ordinary calculation
with an instrumented one, then moves floating results at one source location
at a time by one representable step. Integer results, predicates and square
roots keep their values. The JSON lists the affected columns and the calls
that reached them. An empty list applies only to the measured example.
Every saved position still has to match on the build host.

GitHub recalculates sample plans in LibreOffice and compares them with expected results. A failure lists the command and case. Follow the separate annual review for tax changes. [Workbook checks workflow](../.github/workflows/workbook-checks.yml) · [Annual tax review](../docs/annual-tax-review.md)

Open a pull request into `main`. **Workbook checks**, **Greptile Review**, **Gemini Review** and **drift / Repository drift check** must pass on the latest commit. Address every open review thread before merging. [Branch rules](https://github.com/Jon-275/portfolio-workbench/rules)

Keep the PR up to date with `main` and check the tested commit and tree
in the workbook run summary. Submit one full workbook run at a time.
Reuse a passing result while GitHub accepts it for the same candidate.
If that candidate encounters a transient runner failure, retry just the
failed jobs with `gh run rerun RUN_ID --failed`. Use
`python3 tools/workbook_ci_receipt.py RUN_ID` to report runner-minutes
for each attempt. Queue time is separate.

Pushes to `main` run the guides, tracked workbook and published example
smoke tests. Run the full suite for publication using the
[release qualification steps](../docs/publishing.md#qualify-the-reviewed-release-source).

## Use dev-loop during development

Install the pinned dev-loop revision with `uv`. It uses Python 3.12 or later.

```sh
uv tool install --force --python 3.12 'git+https://github.com/Jon-275/dev-loop@48e3ed7581be038dc700e461b5082390190a6666' # v0.15.0
devloop doctor --check
devloop changelog check
```

1. Work on one change per branch. For changes to financial calculations or saved market results, describe the expected behavior and how to verify it in the pull request.
2. For code, workbook, or workflow changes, add a short release note in `changes/<slug>.<section>.md`. The supported sections are `breaking`, `added`, `changed`, `fixed` and `security`. Run `devloop changelog check` and the relevant workbook checks before review.
3. After committing, run `devloop size --base origin/main`, or use the predecessor ref for a stacked pull request. The pilot uses an 800-line budget, and lines under `tests/` count half. Workbooks, the example PDF and the images in `docs/images/` are listed in `pr.exclude` and count as zero lines, so describe their changes and link the validation evidence in the pull request. Any other binary file counts its lines as text; list it in `pr.exclude` in `devloop.toml`.
4. Wait for reviewers on the current commit. Reply to findings with `accepted:` or `rejected:` and explain the fix or decision. Batch fixes into one push per review round.

The separate [repository drift check](../.github/workflows/drift-check.yml) is required. The [hygiene workflow](../.github/workflows/devloop.yml) reports drift, PR size and changelog validation. Use `devloop sync` after editing `devloop.toml` or a project skill, then commit the generated updates with the source change. Keep `.githooks` enabled for the workbook privacy check; the hook runs it with the checkout's `.venv`, then the main checkout's, then `python3`. Before preparing a release, use `devloop changelog build --dry-run` to preview the notes.

Use the normal repository identity for commits. Keep coding-tool attribution out of commit metadata, messages and pull request descriptions. The repository setting disables automatic commit trailers.

## Verify a changed workbook in Excel

1. Open a test copy in **desktop Excel for Mac** without a repair prompt. Go from **Start Here** to **Plan Inputs**. Change an input and **Plan through age**. Check that **Summary** updates, **Annual Detail** ends at that age and old market results become out of date.
2. Review **Asset_Allocation** and **Risk_Settings**, then choose **Run market risk** on **Summary**. Test **Cancel**, rerun and save when the status says **Risk results are current**. If market calculations changed, compare saved results with an independent reference using the same fictional inputs and seed. [Market result comparison](native_excel_acceptance.py)
3. Switch dollar views on **Summary**. Preview all six pages on Letter and A4, including both decision records. Record the Excel version, checks performed and checks still open in the pull request. [Print instructions](../docs/model-guide.md#print-your-plan)

### Verify the California v2 report candidate

Use a disposable explicit-policy workbook with a completed, independently reconciled run. Check the opening year, `CA`, `ca-individual-v2` and published California income and disability insurance table years on Summary, Annual Detail and Risk Results. Switch to baseline tables and confirm the caption shows `Baseline tax tables` and the previous run’s caption disappears from Risk Results. Rerun and verify the baseline caption there. Use a separate invalid fixture to check that changing the jurisdiction or policy version clears the valid scope and prompts a review of the inputs.

On each supported desktop platform, preview Summary in both dollar views on Letter and A4. Confirm the six pages and existing breaks, that the complete scope is readable on page one and that the separately printed Annual Detail shows its scope without clipping. Compare each export’s printed values and chart with the corresponding saved workbook. Distribution also requires the sample PDF acceptance command below and the matching fictional workbook and release checks.

### Check the Single filing example

Use the same fresh engine workbook for both checks. The filing case verifies
the entered household, dated Medicare return history, exact base values and
independent inflation and return sequences. Use `--pairs 1000` on the first
command for the release-size case through age 95.

```sh
python3 tests/native_filing_bootstrap_acceptance.py "$RISK_FRESH_WORKBOOK"
python3 tests/native_filing_identity_acceptance.py "$RISK_FRESH_WORKBOOK"
```

The second check covers changes to active and inactive records, stale saved
values and missing return history. A missing required return must block the
calculation without publishing a new result. For the Mac checks below, keep
the first completed run, the state after restoring the inputs, and the
reopened result. Check that restoring inputs withholds stale figures until
both the plan and market calculations finish.

## Check saved market results

The trial ranges below belong to **Risk_Trials**. The funding ranges point to **Funding_Path_Data**. Both sheets are hidden, and so is **Risk_Data**.

| Data | Saved values | Saved IDs |
| --- | --- | --- |
| Trial outcomes and annual balances | `RiskTrialResults` | `RiskTrialIDs` |
| Three ranked funding histories | `RiskPathResults` | `RiskPathTrials` |

On **Risk_Data**, Z1 gives the report status. Z6 through Z11 hold the run state, completion time, assumptions, message, pair count and seed. Each saved trial includes up to 126 annual balances in each dollar view. Each of the three funding examples stores 38 values per year, including the opening year.

The release workbook ships with empty market results. From the repository root, use these commands to run the market analysis on it with the independent runner, compare representative saved trials with the independent calculation and check how the report handles incomplete results. They require the project dependencies and LibreOffice. Desktop Excel checks cover the macro itself, including refresh, cancellation and recovery.

```sh
run=$(mktemp -d)/release-run.xlsx
python3 tests/release_example_run.py workbook/portfolioworkbench-model.xlsm "$run"
python3 tests/native_capture_acceptance.py "$run" --codes pairs
python3 tests/native_integrity_acceptance.py
```

## Share an updated workbook

### Capture the release example on the owner Mac

Use the reviewed owner build. Keep the private approval record, raw input
blocks, saved workbook and capture folder outside the release source tree.
The approval JSON supplies the exact build `stamp`, workbook `sha256` and
`modules` map of module names to SHA-256 values of their UTF-8 source.
Use the reviewed Excel build number from CFBundleVersion. The preview carries
a development stamp and cannot be used here.

```sh
PYTHONPATH=tools:tests python3 tests/mac_qualification.py capture "$book" "$folder" "$approved" "$excel_build"
```

The driver uses an empty Excel session. It opens a disposable copy, reads
the unchanged plan and both unrun analyses, then calculates through age
93 and restores 95. It saves the restored plan and opens it again. The
original workbook stays untouched. A successful capture writes `base.json`
in the new folder. To inspect those records without opening Excel, use
`verify` in place of `capture` on the same Mac.

### Qualify the six-state Mac release

The release is qualified by 12 [shared ordinary plans](../docs/development/shared-state-fixture-design.md), Single and Joint for each state, run in Excel for Mac with 1,000 pairs and 33 stresses. Write the spec for the exact release workbook, then stage one input per case. Staging checks the shared editor, including that every scenario's state dropdown lists the state table header `Tax_Tables!$B$282:$G$282`, and that each profile's household matches across states.

Set `book` to the absolute path of the reviewed release build. At this stage the tracked workbook may still be the previous release. Use fresh absolute paths outside the checkout for `spec` and `bundle`. Keep the raw Excel saves private.

```sh
cd tests
export PYTHONPATH=../tools:.
python3 six_state_release_matrix.py spec "$book" "$spec" &&
python3 six_state_release_matrix.py stage "$book" "$spec" "$bundle"
```

Run each case in an Excel session with no open workbooks, one case at a time. The [Mac session command](shared_state_mac.py) first runs the case with the selected scenario's retirement spending raised by 1,000 and saves `first.xlsm`. It restores the staged amount, requires Excel to mark that result stale, and saves `stale.xlsm`. It then reruns, saves, closes and reopens `reopened.xlsm` and records `before.txt`, `reopened.txt` and `native.json`.

The audit checks the saved files and runs the case's verifier, [shared_state_verify.py](shared_state_verify.py). The verifier builds an independent reference from the staged input in LibreOffice, then compares the saved base projection, every outcome and the three ranked funding histories with it. Its last line reports `outcomes`, `ranked_histories`, `compared_fields`, `base_years` (43), `base_compared_fields` and the two market tape hashes, which must agree across states within each profile. The Python annual model prices all six states, so the verifier checks every case.

Audit California Single first so a problem with the shared inputs or verifier stops the run early. Let LibreOffice exit before timing the other eleven plans. Run their audits after the last capture. Reserve the local calculation lock during each audit phase. Stop on the first failure and keep the failed case for diagnosis.

```sh
(
  set -e
  python3 shared_state_mac.py "$bundle" ca-single
  python3 six_state_release_matrix.py audit "$bundle" ca-single
  set -- ca-joint fl-single fl-joint tx-single tx-joint \
         ks-single ks-joint or-single or-joint mo-single mo-joint
  for plan in "$@"; do
    python3 shared_state_mac.py "$bundle" "$plan"
  done
  for plan in "$@"; do
    python3 six_state_release_matrix.py audit "$bundle" "$plan"
  done
  python3 six_state_release_matrix.py verify-matrix "$bundle"
)
```

After every case passes, prepare the public workbook and its tagged PDF as described in [Audit an updated workbook](#audit-an-updated-workbook) and [Prepare a tagged fictional example PDF](#prepare-a-tagged-fictional-example-pdf). Windows remains unverified.

### Audit an updated workbook

Use a fresh workbook with fictional inputs. Set `workbook` to that file and inspect its inputs and file properties. The audit requires empty market results (owner rule R1). Verify the engine modules against their sources and calculate the release checksum.

```sh
python3 -S -B tools/check_workbook_commit.py --engine-candidate "$workbook"
PYTHONPATH=tools python3 - "$workbook" <<'PY'
import sys
from package_macro import verify_engine_candidate

verify_engine_candidate(sys.argv[1])
PY
```

Review the results, then record the release checksum and reviewed runner mode in `tools/release_workbook.py`. Stage the files and run `python3 -S -B tools/check_workbook_commit.py --tracked` to verify the staged workbook and template. It holds the template to its checksum and the privacy audit, and the workbook to its approved hash, the privacy audit and sheet protection; it reads nothing of the formula model. [Workbook privacy check](../tools/check_workbook_commit.py) · [VBA verification](../tools/package_macro.py)

Check the report against the approved version in the checkout. For v1.8.0, wait until the tracked workbook, its engine receipt and the new PDF are together. The check reads the tracked receipt to select the run. It uses the current calculation for the engine release and the historical calculation for the v1.7.0 PDF. Both runs must match the same example inputs, pair count and seed. The check reports each changed market figure and ignores run times and preparation dates.

Run from the repository root. Set `workbook` to the reviewed build with empty market results. Reuse the independent run from the print instructions below. The historical run below uses the earlier calculation rules to produce a comparison from the same build. Include the [license](../LICENSE) with shared workbooks.

```sh
(
  set -e
  export PYTHONPATH=tools:tests
  python3 tests/release_example_run.py "$workbook" "$scratch/release-run-h2-undone.xlsx" --h2-undone
  python3 tests/example_pdf_acceptance.py "$workbook" docs/examples/retirement-plan-example.pdf \
    --run "$scratch/release-run.xlsx" --run-h2-undone "$scratch/release-run-h2-undone.xlsx"
)
```

### Prepare a tagged fictional example PDF

Use the checkout that built the engine workbook. Set these absolute paths outside the checkout before running the commands from its root.

- `workbook` holds the reviewed release build with no saved market run.
- `mac_capture` holds the Excel for Mac save of **Example plan**, scenario 1, from that build. Run 1,000 pairs with seed 2026 and save the desired **Dollar view** on **Summary**. The Texas Single matrix case uses a different household.
- `scratch` names a new folder for the independent calculation, the Calc profile, the print workbook and the PDFs.

Both print steps read the Mac save, check the entries and protection against the release workbook, and compare the saved market results with the independent calculation. The temporary print workbook shows only **Summary**. It uses cached chart values and sparse age labels for the Calc export. The final pass adds bookmarks, headings, column headers and a chart description, then checks the values, age labels and vectors.

```sh
(
  set -e
  export PYTHONPATH=tools:tests
  mkdir "$scratch"
  profile=$(python3 -c 'from pathlib import Path; import sys; print(Path(sys.argv[1]).as_uri())' "$scratch/calc")
  python3 tests/release_example_run.py "$workbook" "$scratch/release-run.xlsx"
  python3 tests/prepare_report_print.py "$mac_capture" "$scratch/summary.xlsx" \
    --fictional-footer --calc-export --state-catalog-desktop "$scratch/release-run.xlsx" --release "$workbook"
  soffice "-env:UserInstallation=$profile" --headless \
    --convert-to 'pdf:calc_pdf_Export:{"UseTaggedPDF":{"type":"boolean","value":"true"},"ExportBookmarks":{"type":"boolean","value":"true"}}' \
    --outdir "$scratch" "$scratch/summary.xlsx"
  python3 tests/prepare_example_pdf.py "$mac_capture" "$scratch/summary.pdf" "$scratch/retirement-plan-example.pdf" \
    --state-catalog-desktop "$scratch/release-run.xlsx" --release "$workbook"
)
```

Inspect all six pages and the reading order. Use the verified PDF to generate the website previews. Keep the workbook and PDF hashes together in the release record. Verify native Excel display, printing and save and reopen separately. [Report preview commands](../docs/publishing.md#report-previews)

Use one matching candidate option for each archived file. For the v1.4.0 report, the print and workbook audit option is `--state-filing-candidate`. For the Florida v4 report the print option is `--florida-candidate`. For a California v2 candidate, use `--california-candidate` in the print and workbook audit commands. The VBA verifier of those files went with the old runner in cutover unit K9-4.

For the guarded Single report, set `workbook` to the [verified Single Mac save](../docs/development/filing-status-plan.md#mac-1000-pair-run). Use `--single-reference "$expected"` as the candidate option in both Python print commands. Set `expected` to the matched independent JSON. The commands check both file hashes and the completed batch before using the saved report values.

## Verify the one-year separate-return case

Run the fictional 2026 California case from the repository root.

```sh
python3 tools/mfs_synthetic_manifest.py tests/fixtures/mfs_funding_2026.json
```

The command reads the source file unchanged and writes JSON to the terminal. The example draws $25,001 and leaves $0.0572 after spending and both returns. To test the funding limit, copy the fixture and set `max_draw` to `25000`. It should leave a $0.718 shortfall. Use fictional codes and dollar strings with up to two decimal places. Unsupported cases return an explanation and no result.

Build a protected workbook snapshot to review the calculation.

```sh
scratch=$(mktemp -d)
python3 tools/mfs_workbook.py tests/fixtures/mfs_funding_2026.json "$scratch/separate-returns.xlsx"
```

The command prints how many amounts it wrote as 0 because they were negative zero, and names each cell. It refuses an amount too small for a cell to hold, naming the cell. Open **MFS Diagnostic** for the cash decision, **MFS Returns** for each owner’s obligations, and **MFS Audit** for the funding checks. Compare the formulas with the independent quote after recalculation and reopen. Build a new workbook after changing the input file. The Retirement Planner runner and release checks reject this snapshot.

## Maintainer references

- [Review annual tax data](../docs/annual-tax-review.md)
- [Understand the VBA runner](../docs/macro-runner.md)
- [Maintain the website and downloads](../docs/publishing.md)
- [Model contracts](../docs/development/model-contracts.md)
- [Implement and track planner enhancements](../docs/development/enhancement-plan.md)

### Local v1.8 release artifact review

Use `release_workbook.validate_release` from the reviewed source checkout.
Pass the repository, full candidate commit, verified Mac `base.json` bytes,
their independently retained SHA-256, the reviewed `build_site.MacRelease`
and the thirteen audited `MacRun` rows. Hash the host key as UTF-8 JSON with
sorted keys and compact separators. Keep the raw evidence outside the release.

The build commit precedes the workbook, PDF, three report previews, version
notes, Mac records, approval and changelog section. Commit those together.
The next commit changes only the site manifest and points back to that
workbook commit. This avoids a circular reference to the manifest itself.

Use `PYTHONPATH=tools:tests python3 -m unittest test_release_workbook` for the
fictional release history. The historical path classification in
`cutover.check_release_replay` requires the full local Git history.

Keep the SHA-256 printed by `mac_release_rows.py write` with the reviewed
base receipt digest. The release auditor uses that earlier row digest when
constructing `MacRelease`. The two commits have different checks.

- **Artifact commit.** Check all eleven paths against the build. Review all
  six PDF pages, the three previews and the release text. The manifest still
  describes the previous release, so wait to build the site.
- **Manifest commit.** Set both `source_commit` and `guides_revision` to the
  full artifact commit ID. Keep `site/activation.json` unchanged. Check the
  thirteen native rows against the manifest and require
  `release_workbook.validate_release` to return the approved workbook digest.
  A fixture result from before the artifact commit cannot qualify the release.

Build locally from the manifest commit. Confirm that the builder reports
the deployment hold. Inspect the generated site, including the guide links
and previews, and check the three downloads against the checksum file.

```sh
(
  set -e
  output=$(mktemp -d)
  python3 tools/build_site.py --output "$output"
  (cd "$output/downloads" && shasum -a 256 -c SHA256SUMS.txt)
  printf 'Local site at %s\n' "$output"
)
```
