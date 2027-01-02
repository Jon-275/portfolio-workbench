# PortfolioWorkbench

A retirement planner for Excel. Test whether income and savings can cover spending and taxes through retirement. Compare retirement ages, budgets and market returns.

Build the plan from a list of 35 low-cost US funds, or add your own. [How funds and mixes work](docs/input-reference.md#funds-and-mixes)

Plan as a Single or Joint filer living all year in California, Florida, Texas, Kansas, Oregon or Missouri. Every state uses the same inputs and can run market risk. [Check that it fits your case](docs/use-cases/check-fit.md)

**[Download the workbook](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/portfolioworkbench-model.xlsm)** · **[View the website](https://jon-275.github.io/portfolio-workbench/)** · **[Preview the report](https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf)**

<a href="https://github.com/Jon-275/portfolio-workbench/releases/latest/download/retirement-plan-example.pdf"><img src="docs/images/summary.png" alt="Fictional retirement report showing the outlook and simulated portfolio balances" width="680"></a>

*Page 1 of the six-page report for a fictional single filer in Texas.*

## Before you start

PortfolioWorkbench is an educational planning tool, not financial, tax, investment or legal advice. Results are estimates based on the figures you enter and do not predict or guarantee what will happen. Funds are listed as examples, not recommendations. Consider speaking with a qualified professional before making decisions.

Use **desktop Excel for Mac** and save a private copy in `.xlsm` format. Keep calculation set to **Automatic**. If you trust the workbook, enable macros to calculate the plan and run market risk. With macros off, you can read the saved results. Windows is unverified. [Release notes](https://github.com/Jon-275/portfolio-workbench/releases/latest)

<a id="learn-with-the-fictional-workbook"></a>
<a id="test-different-scenarios"></a>
<a id="follow-the-workbook"></a>

## Use it

1. [Check that it fits your case](docs/use-cases/check-fit.md).
2. [Try the example](docs/getting-started.md). Change one entry on **Plan Inputs**. After each change, choose **Calculate plan** on **Summary**.
3. Enter your own plan for [one person](docs/use-cases/plan-for-one.md) or [a couple](docs/use-cases/plan-for-a-couple.md).
4. [Test market risk](docs/risk-analysis.md), then [compare, print and save](docs/use-cases/compare-and-save.md).

[All guides, by what you want to do](docs/README.md)

## Help

[Ask a question or report a problem](https://github.com/Jon-275/portfolio-workbench/issues/new/choose). Include your Excel version, steps and exact message. Use fictional figures and keep your personal workbook private.

## Development

[Maintain the workbook](tests/README.md) · [Tax data review](docs/annual-tax-review.md) · [Website and releases](docs/publishing.md) · [Plan file format](contracts/README.md)

The original workbook, source code and documentation use the [Apache 2.0 license](LICENSE).
