# Excel for Mac base isolation check

Use this check on a clean commit with the matching fictional engine candidate already built.
The existing Excel process must be reserved for this test, with no workbooks open. Calculation
must be Automatic when the candidate opens. Use the existing approved macro policy. The driver
does not enable macros, dismiss security prompts or modify Trust Center settings. Keep Excel
idle until both modes finish. Do not run this check alongside another host job.

From the repository root, choose a new evidence directory and run the driver with the project
Python environment.

```sh
PYTHONPATH=tools:tests python tests/native_isolation.py scratch/isolation
```

The driver looks in the ordinary candidate cache. A matching `ENGINE_CANDIDATE` path is also
accepted. Use the Python driver as the entry point. It verifies the VBA project before opening
the disposable copy. The AppleScript is a helper for this command.

## What the check observes

Each mode opens a private copy of the unmodified plan and a new macro-free control in Excel's
container. The control remains the active window. Its B1 formula adds one to A1. In manual mode,
B1 must stay at 11 as A1 changes from 21 to 25. Returning to Automatic after the last observation
must bring B1 to 26. A second run starts from fresh copies in Automatic. There B1 must already
track each edit before the macro runs. The automatic run checks the active window, settings and
plan results. The manual run detects an unintended recalculation of the other workbook.

| Action | Plan status | Report rows |
| --- | --- | ---: |
| Calculate the original plan through age 95 | current | 61 |
| Change the last age to 93 and the state from TX to FL, then cancel | stale | 0 |
| Interrupt the write after storing the new context and restore the prior plan | stale | 0 |
| Interrupt the write and then interrupt recovery | none | 0 |
| Calculate again through age 93 | current | 59 |

The driver checks the stored context and last age across cancellation and rollback. It compares
the active workbook, sheet, window caption, application settings and sheet protection across
each macro call. The AppleScript dictionary does not expose a readable cursor setting. This
check samples the live plan and its report. Use `native_base_plan.py` separately to check saved
results, every ledger cell and the reopened workbook.

At each step the selected state on Inputs in B136 must agree with its segment of the market
assumption record on Engine_State in BB710. Engine_State!AL3 must show OK, Risk_Data!Z1 must
show missing because there is no market batch, and Risk_Settings!A44 must have no warning. These
checks detect a missed state refresh even when the base report has the expected number of rows.
The runner no longer refreshes the trial model's sheets, so the driver reads none of them.

## Evidence and recovery

The initial `started.json` records the commit and hashes for the launcher and candidate.
The mode files `manual.json` and `automatic.json` contain the control and plan hashes, launcher
output and diagnostics. Each numbered observation gives the step, control value before and
after, status, report row count, the two state codes, the three market indicators, outcome
and message. Only `passed.json` records successful
completion of both modes against one build and one unchanged source. A failed run stops before
the next mode.

The check normally restores settings and closes both owned files without saving. On a process
or ownership mismatch it stops instead of acting on an unrelated session. If cleanup is
uncertain, keep the evidence and the indicated session directory, check Excel's open workbooks
and calculation mode, and resolve the interrupted session before attempting a new run.
