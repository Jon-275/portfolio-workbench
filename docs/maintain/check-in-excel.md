# Check in Excel for Mac

**Goal:** evidence that the workbook opens, calculates, saves and recovers in the program people use.

[Maintainer tasks](../../tests/README.md)

Excel for Mac is the authority for the shipped workbook. LibreOffice does not show Excel's sheet protection, settings, overflow or speed. Excel for Windows has not been verified.

## Before you start

- Use a copy with fictional entries on **Plan Inputs**. Never open a personal workbook for a check.
- Commit your changes and [build the engine candidate](build.md#the-engine-candidate) from that commit.
- Open Excel with no workbook and set **Formulas > Calculation Options** to **Automatic**. Use one Excel process.
- Keep your present macro security setting. A driver does not change it.
- Name a new folder for each run. A driver refuses a folder that exists.
- Leave Excel alone until the driver ends, and start no LibreOffice job beside it.

## Steps

1. **Look at the workbook.** Open a copy. Go from **Start Here** to **Plan Inputs**, change **Plan through age** and choose **Calculate plan** on **Summary**. Check that **Annual Detail** ends at that age and that old market results are marked out of date.
2. **Run the market analysis.** Choose **Run market risk**, cancel it once, then run it again. Save when the status says that the results are current.
3. **Preview the report.** Switch **Dollar view**. Preview all six pages on Letter and A4. [Print steps](../use-cases/compare-and-save.md)
4. **Check run states.** This driver runs the 18 cases of a run that starts, stops, fails and restores.

   ```sh
   python tests/engine_state_mac.py scratch/engine-mac
   python tests/engine_state_mac.py --verify scratch/engine-mac/receipt.json
   ```

5. **Compare VBA with Python.** Run the driver for each part you changed.

   ```sh
   python tests/engine_facts_mac.py scratch/facts-mac
   python tests/engine_facts_mac.py --verify scratch/facts-mac/receipt.json
   python tests/engine_funding_mac.py scratch/funding-mac
   python tests/engine_funding_mac.py --verify scratch/funding-mac/receipt.json
   python tests/engine_market_mac.py --mode hostmath scratch/market-mac
   python tests/engine_market_mac.py --verify scratch/market-mac/receipt.json
   ```

6. **Check saves, settings and a second workbook.** Use one parent folder for the three drivers, then verify them together.

   ```sh
   mkdir -p scratch/product
   python tests/native_base_plan.py scratch/product/precision --precision
   python tests/native_base_plan.py scratch/product/matrix --in-app-save
   python tests/native_isolation.py scratch/product/isolation
   python tests/native_product_receipts.py scratch/product
   ```

   With `--in-app-save`, choose **Save** in Excel for the file the driver names. Do not use **Save As**, and leave the file open.
7. Record the Excel version, the macOS version, each check and each check that did not run in the pull request.

## What you should see

Each driver writes its receipt in the folder you named, and `--verify` ends without an error. A receipt is valid only for the commit, the files and the Excel version it names.

## If it differs

| Finding | What to do |
| --- | --- |
| Excel offers to repair the file | Stop. Do not publish the workbook. Keep a copy for diagnosis |
| A driver says that a workbook is open | Close every workbook yourself and start with a new folder |
| A driver times out or cannot confirm that it closed its file | Keep the folder. Look at the open workbooks and the calculation mode in Excel. Start again only when Excel is empty and **Automatic** |
| A receipt belongs to another commit | Run that driver again. A changed file needs a new receipt |
| A value differs | The receipt names the plan, year and field. Compare that rule in both engines |

## Next

[Publish a release](../publishing.md), or open the pull request with the receipts named.

## Which run each change needs

| Change | Steps |
| --- | --- |
| Text, color or layout | 1 to 3 |
| A tax, benefit or funding rule | 1 to 3, and the facts and funding drivers of step 5 |
| Market paths | 1 to 3, and the market driver of step 5 |
| Run control, writing or protection | 1 to 4, and step 6 |
| A release | All, then the [release captures](../publishing.md#capture-the-release-in-excel) |

## What the second workbook shows

`native_isolation.py` keeps a small workbook active while the plan calculates in another window. Its cell B1 adds one to A1.

- In manual mode, B1 stays at 11 while A1 changes from 21 to 25. So the macro did not recalculate a workbook that is not its own.
- In automatic mode, B1 follows each edit.

| Action | Plan status | Report rows |
| --- | --- | ---: |
| Calculate through age 95 | current | 61 |
| Change the last age to 93 and the state to Florida, then cancel | stale | 0 |
| Stop the write, then restore | stale | 0 |
| Stop the write, then stop the restore | none | 0 |
| Calculate through age 93 | current | 59 |

`passed.json` exists only when both modes pass.

## Measure what Excel keeps of a number

A cell in Excel keeps fewer digits than the engine uses. This measurement shows which numbers change in a cell, in a saved file and after a reopen. Run it again only when `tests/excel_digits.py` or `tests/ExcelDigits.bas` changes.

```sh
python tests/excel_digits_mac.py "$folder"
python tests/excel_digits_mac.py --verify "$folder/receipt.json"
python tests/excel_digits_mac.py --summary "$folder/receipt.json" > evidence.json
python tests/excel_digits_record.py evidence.json
```

Set `folder` to a new path outside the repository. Turn off **Set precision as displayed** first. The last command writes the [record of the measurement](../development/excel-digits.md). After a timeout, quit Excel and run `python tests/excel_digits_mac.py --clear-stale "$folder"`.
