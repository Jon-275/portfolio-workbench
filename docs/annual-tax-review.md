# Annual tax data review

**Goal:** every tax and benefit figure in the workbook is the published one for its year, or is marked as an estimate.

[Maintainer tasks](../tests/README.md) · [Tax rules in the plan](model-methods.md#tax-rates-and-healthcare-credits)

## Before you start

- Review before the first release of each tax year, and when an agency changes a figure the plan uses.
- [Set up a working copy](maintain/set-up.md).
- Two people are needed. One enters the figures of `tools/law_sources.py`. The other reads the same sources for `tests/reference/law.json`. Neither copies from the other.
- Record the reviewer, the date, the source and the year, even when nothing changes.

## Steps

1. Open **Tax_Tables** and compare each value and its year with the source in the [table below](#sources).
2. Update the figure in the file that holds it.

   | Figures | File |
   | --- | --- |
   | Federal and payroll tables | [published_tax.py](../tools/published_tax.py) |
   | State rules and tables | [state_policy.py](../tools/state_policy.py) |
   | Workplace and health savings limits, Medicare surcharges, claim factors, earnings test, senior deduction and required withdrawals | [law_sources.py](../tools/law_sources.py) |
   | IRA limits and Roth income limits | [roth_contributions.py](../tools/roth_contributions.py) |
   | Marketplace credit and poverty guidelines | [healthcare.py](../tools/healthcare.py) |

3. Have the second person update the fixture in [law.json](../tests/reference/law.json) from the source: value, year, section, link, date read and a short quote. Resolve each fixture whose `review_by` date has passed.
4. Mark a figure that is not published as an estimate and say how it is calculated. Leave a figure that nobody can confirm blank, with the note `Unavailable`.
5. If a rule changed, and not only a figure, follow [change a calculation rule](maintain/check-a-change.md#change-a-calculation-rule).
6. Compare the two readings, and price the worked cases.

   ```sh
   python -m unittest test_reference_tables test_new_fields_inactive test_policy_h6_2
   env -u PYTHONPATH python -I -m unittest discover -s tests/reference -p 'test_*.py'
   ```

7. Write the record of the final results again, and read what moved. Write it on the machine that wrote the other records: the first command prints `True` there. On another machine, stop, because the script refuses to write. It also stops if the old file is still there.

   ```sh
   python -c "import policy_moves; print(policy_moves.by_hex_here())"
   rm tests/golden/policy_final/record.json.gz
   python tests/test_audit_closure.py --write
   python -m unittest test_audit_closure test_policy_m1
   ```

   If `test_policy_m1` names a recorded plan that moved, record the movement as for [a rule](maintain/check-a-change.md#change-a-calculation-rule).

8. [Build the workbook](maintain/build.md). Compare the plan and a market run for Single and Joint in each state the change affects. A shared rule affects all six.
9. [Check in Excel for Mac](maintain/check-in-excel.md), then open one pull request with the source, tests and evidence.

## What you should see

`tests/law_block_check.py` finds the same figure in both readings. Only plans that use a changed figure move, and the pull request names them.

## If it differs

| Finding | What to do |
| --- | --- |
| The two readings differ | Both people open the source again. Do not copy one reading to the other |
| A plan moves without a reason | Stop. Find the figure or formula that moved it |
| A table has a new shape, such as another bracket | Treat it as a rule change |
| The template changed | Check its content and privacy before you approve its checksum. [Audit the workbook](publishing.md#audit-the-workbook) |

## Next

[Publish a release](publishing.md).

## Sources

Use the table for the year under review.

| Figures | Source |
| --- | --- |
| Federal brackets, deductions, capital gains and alternative minimum tax | [IRS Internal Revenue Bulletin](https://www.irs.gov/irb) |
| Deduction for people aged 65 or over | [26 U.S.C. 151](https://uscode.house.gov/us/usc/t26/s151/) |
| Social Security wage limit | [Social Security: wage limits by year](https://www.ssa.gov/oact/cola/cbb.html) |
| Claim ages and the earnings test | [42 U.S.C. 402](https://uscode.house.gov/us/usc/t42/s402/) · [20 CFR 404.430](https://www.ecfr.gov/current/title-20/section-404.430) |
| Workplace, IRA and Roth limits | [IRS 2027 limits](https://www.irs.gov/pub/irs-drop/n-26-66.pdf) · [IRS contribution guidance](https://www.irs.gov/retirement-plans/plan-participant-employee/retirement-topics-contributions) |
| Health savings account limits | [IRS 2027 amounts](https://www.irs.gov/pub/irs-drop/rp-26-24.pdf) · [26 U.S.C. 223](https://uscode.house.gov/us/usc/t26/s223/) |
| Required withdrawals | [IRS Publication 590-B](https://www.irs.gov/publications/p590b) |
| Marketplace credit and poverty guidelines | [IRS Internal Revenue Bulletin](https://www.irs.gov/irb) · [HHS poverty guidelines](https://aspe.hhs.gov/topics/poverty-economic-mobility/poverty-guidelines) |
| Medicare premiums and surcharges | [2027 premium tables](https://www.cms.gov/newsroom/fact-sheets/2027-medicare-parts-b-premiums-deductibles) · [2026 premium tables](https://www.cms.gov/newsroom/fact-sheets/2026-medicare-parts-b-premiums-deductibles) · [How income is used](https://www.ssa.gov/OP_Home/handbook/handbook.25/handbook-2504.html) |
| California | [Franchise Tax Board](https://www.ftb.ca.gov/file/personal/tax-calculator-tables-rates.asp) · [Employment Development Department](https://edd.ca.gov/en/payroll_taxes/rates_and_withholding) |
| Florida | [Income tax](https://floridarevenue.com/faq/Pages/FAQDetails.aspx?FAQID=1466) · [Reemployment tax](https://floridarevenue.com/taxes/taxesfees/pages/reemployment.aspx) |
| Kansas | [Income tax guide](https://www.ksrevenue.gov/pdf/ip25.pdf) · [Notice 26-11](https://www.ksrevenue.gov/taxnotices/notice26-11.pdf) |
| Missouri | [2026 estimated tax form](https://dor.mo.gov/forms/MO-1040ES_2026.pdf) |
| Oregon | [2026 estimated tax guide](https://www.oregon.gov/dor/forms/FormsPubs/publication-or-estimate_101-026_2026.pdf) · [Publication OR-17](https://www.oregon.gov/dor/forms/FormsPubs/publication-or-17_101-431_2025.pdf) |
| Texas | [Comptroller tax guide](https://comptroller.texas.gov/transparency/revenue/docs/96-1774.pdf) · [Workforce Commission](https://apps.twc.texas.gov/UBS/afbfaq.do) |

`law.json` holds the exact document and section of each fixture. [Filing policy evidence](development/filing-policy-evidence.md) holds the rules by filing status.
