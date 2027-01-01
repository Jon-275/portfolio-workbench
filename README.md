# PortfolioWorkbench

A retirement planner for Excel. Test whether income and savings can cover spending and taxes through retirement. Compare retirement ages, budgets and market returns.

Build the plan from a list of 32 low-cost US funds, or add your own. [How funds and mixes work](docs/input-reference.md#funds-and-mixes)

Plan as a Single or Joint filer living all year in California, Florida, Texas, Kansas, Oregon or Missouri. Every state uses the same inputs and can run market risk. [Check what the workbook covers before entering figures](docs/model-guide.md#state-choices)

**[Download the workbook](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/portfolioworkbench-model.xlsm)** · **[View the website](https://jon-275.github.io/portfolio-workbench/)** · **[Preview the report](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf)**

<a href="https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf"><img src="docs/images/summary.png" alt="Fictional retirement report showing the outlook and simulated portfolio balances" width="680"></a>

*Page 1 of the six-page report for a fictional single filer in Texas.*

## Before you start

PortfolioWorkbench is an educational planning tool, not financial, tax, investment or legal advice. Results are estimates based on the figures you enter and do not predict or guarantee what will happen. Funds are listed as examples, not recommendations. Consider speaking with a qualified professional before making decisions.

Use **desktop Excel for Mac** and save a private copy in `.xlsm` format. Keep calculation set to **Automatic**. If you trust the workbook, enable macros to calculate the plan and run market risk. With macros off, you can read the saved results. Windows is unverified. [Release notes](https://github.com/Jon-275/portfolio-workbench/releases/latest)

## Learn with the fictional workbook

Start by reading the included plan, then try a one-input comparison. The lessons cover investing early, entering your own figures, and reading and saving the report. [Workbook lessons](docs/README.md#learn-by-doing)

<a id="test-different-scenarios"></a>

## Test one change

Open **Example plan**, scenario 1, and note the estimated portfolio on **Summary**. Change the retirement age on **Plan Inputs**. After each change, choose **Calculate plan** on **Summary** and compare the new estimate with the first one. [Try the example](docs/getting-started.md)

## Follow the workbook

Start with **Start Here**, edit **Plan Inputs** and read the results on **Summary**. [Find help for each tab](docs/README.md#follow-the-workbook)

## Help

[Ask a question or report a problem](https://github.com/Jon-275/portfolio-workbench/issues/new/choose). Include your Excel version, steps and exact message. Use fictional figures and keep your personal workbook private.

## Development

For development, see the [build and test guide](tests/README.md) and the [state expansion pilot](docs/development/state-expansion-plan.md#published-workbook-and-pilot). [Tax data review](docs/annual-tax-review.md) · [Website and release maintenance](docs/publishing.md) · [Releases](https://github.com/Jon-275/portfolio-workbench/releases)

The [shared plan contract](contracts/README.md) documents the allocation handoff and fictional parity fixtures.

The original workbook, source code and documentation use the [Apache 2.0 license](LICENSE).
