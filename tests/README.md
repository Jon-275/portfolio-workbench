# Maintain the workbook

Choose a task. Each page has the goal, the steps, the result you should see and what to do if it differs. To use the workbook, see the [guides](../docs/README.md).

```mermaid
flowchart LR
  A["Change the source"] --> B["Build a fictional workbook"]
  B --> C["Compare it with Python"]
  C --> D{"Do the checks pass?"}
  D -- No --> A
  D -- Yes --> E["Verify it in Excel for Mac"]
  E --> F["Merge"]
  F --> G["Qualify and publish"]
```

## Tasks

| I want to | Page |
| --- | --- |
| Prepare a computer | [Set up a working copy](../docs/maintain/set-up.md) |
| Produce a workbook from the source | [Build the workbook](../docs/maintain/build.md) |
| Know which tests a change needs | [Check a change](../docs/maintain/check-a-change.md) |
| Verify a workbook in Excel | [Check in Excel for Mac](../docs/maintain/check-in-excel.md) |
| Read or rerun a hosted check | [Hosted checks](../docs/maintain/ci.md) |
| Review tax and benefit figures for a new year | [Annual tax data review](../docs/annual-tax-review.md) |
| Refresh the fund list | [Update the fund data](../docs/maintain/fund-data.md) |
| Publish a version and its website | [Publish a release](../docs/publishing.md) |
| Return to an earlier version | [Recover a release](../docs/maintain/recover-a-release.md) |

## Rules for every change

- Use fictional data in tests, reviews, workbooks and reports. Keep personal workbooks outside the repository or in its ignored `private/` folder.
- Price the plan twice. The VBA engine in the workbook and the Python engine in `tools/risk_engine/` follow the same rules, and the checks compare their results.
- Fix a failing check. Do not skip or bypass it, and name every check that did not run.
- Run one LibreOffice job at a time, and one Excel session at a time.

## References

| Reference | What it holds |
| --- | --- |
| [Test reference](../docs/maintain/test-reference.md) | Recorded results, test modules, settings and known gaps |
| [Engine record](../docs/decisions/engine-architecture.md) | The rules of the two engines and why they were chosen |
| [Model contracts](../docs/development/model-contracts.md) | The scope of each state and filing status |
| [Plan file format](../contracts/README.md) | The fields of a plan file |
| [Linux container](../dev/arm64/README.md) | Development in native ARM64 Linux on Apple silicon |
