# Update the fund data

**Goal:** current fees, yields and returns for the listed funds, each traced to a filing with the Securities and Exchange Commission (SEC).

[Maintainer tasks](../../tests/README.md)

## Before you start

- [Set up a working copy](set-up.md). Refresh the data once a year.
- Choose a new folder outside the repository, or in its ignored `private/` folder.
- Have a contact email ready. The SEC asks automated programs for one. The script sends it to `www.sec.gov` only and does not save it.
- Two people are needed: one reads the annual reports, and one checks the figures.

## Steps

1. Name the SEC prospectus data sets of the last twelve months and collect the filings. A run that stops carries on where it was.

   ```sh
   python tools/collect_fund_data.py private/fund-refresh 2025q4 2026q1 2026q2 2026q3 2026-10 2026-11
   ```

   To collect only a fund that is to join the list, add `--funds` and its ticker at the end, and use a new folder. In step 3, add its rows to the files in `tools/fund_data/`. Do not replace them.

2. Read `problems.txt`. Resolve each line or explain it in the pull request.
3. Copy `returns-by-filing.csv` into `tools/fund_data/`. Take the yearly and part-year returns from the `prospectus-*-num.csv` files into `prospectus-returns.csv`. Take the last day of a part year from the `txt` file, because `num` holds another date.
4. Read each fund's fee, distributions, index and returns from its reports into `facts.csv`. A second person compares each figure with the report.
5. Set the last month, `END`, and the digest of the filings, `SOURCE_SHA256`, in `tools/fund_risk.py`. In `tests/test_fund_data.py`, set the digests of the two files a person read, and those in `BEFORE`. `BEFORE` holds the earlier funds to their figures when a fund joins the list, so it changes only when the months change. Then rebuild the derived tables.

   ```sh
   python tools/fund_risk.py --write
   python tools/fund_risk.py --check
   ```

6. Add the last full year to `yearly-returns.csv` by hand. It holds the long-run returns of the S&P 500 and of 3-month Treasury bills, from the [table of Aswath Damodaran](https://pages.stern.nyu.edu/~adamodar/). Update the years and averages that [How the plan works](../model-methods.md) gives.
7. Run the fund tests, then [build the workbook](build.md).

   ```sh
   python -m unittest test_fund_data test_funds test_fund_width.FundWidth
   ENGINE_PARITY_REQUIRE_CALC=1 python -m unittest test_fund_parity test_fund_plan
   ```

## What you should see

`--check` ends without an error. The yearly returns equal the prospectus, and the fiscal-year returns equal the annual report, within 0.05 percentage points. A figure with no source shows `Not available` on **Fund_List**.

## If it differs

| Finding | What to do |
| --- | --- |
| The SEC refuses a request | Wait ten minutes and run the same command |
| A month is missing, repeated or moved | Open the filing at its address in the row. Correct the row, not the derived table |
| A return is far from its peers | Compare it with the filing. Record a true difference with its reason |
| A fund has no filing for a figure | Leave the figure blank. Do not estimate it |

## Next

[Check a change](check-a-change.md).

## How the files depend on each other

```mermaid
flowchart LR
  A["Monthly returns in SEC filings"] --> B["returns-by-filing.csv"]
  B --> C["fund_risk.py"]
  C --> D["monthly-returns, risk and correlations"]
  E["Annual reports and prospectuses"] --> F["facts.csv"]
  D --> G["Fund_List"]
  I["Long-run market returns"] --> J["yearly-returns.csv"]
  J --> G
  F --> G
  H["Planning assumptions"] --> G
```

- Nobody edits `monthly-returns.csv`, `risk.csv` or `correlations.csv` by hand. A test compares it with a rebuild.
- Volatility and correlations cover the same months for every fund. A newer fund borrows its earlier months from the fund named in `FILL`. **SGOV** uses its own months only.
- The starting returns are planning assumptions. `RETURNS` in `tools/fund_list.py` sets one for each type of fund, before fees. They are not forecasts from a filing.
- [How the plan uses these figures](../model-methods.md#investment-mix-and-account-values)
