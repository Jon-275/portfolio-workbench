# Guides

Choose what you want to do. Each page has the steps, the result you should see and what to do if it differs.

```mermaid
flowchart TD
  A["Check that it fits your case"] --> B["Try the example"]
  B --> C["Plan for one person or a couple"]
  C --> D{"Does the plan pay every bill?"}
  D -- No --> E["Fix a shortfall"]
  E --> C
  D -- Yes --> F["Test market risk"]
  F --> G["Compare, print and save"]
```

## Start

| I want to | Page |
| --- | --- |
| Know whether the workbook covers my household | [Check that it fits your case](use-cases/check-fit.md) |
| See a result with fictional figures | [Try the example](getting-started.md) |
| See what saving earlier changes | [Investing early lesson](investing-early.md) |

## Build a plan

| I want to | Page |
| --- | --- |
| Plan for myself | [Plan for one person](use-cases/plan-for-one.md) |
| Plan for two people, or test a first death | [Plan for a couple](use-cases/plan-for-a-couple.md) |
| Stop work before 60 | [Retire before 60](use-cases/retire-before-60.md) |
| Check a plan with no wages | [Already retired](use-cases/already-retired.md) |
| Match the plan to my investments | [Choose funds and a mix](use-cases/choose-funds.md) |
| Bring figures from an older workbook | [Move a plan to a new version](use-cases/move-a-plan.md) |

## Test a decision

| I want to | Page |
| --- | --- |
| See how the plan does when returns change | [Test market risk](risk-analysis.md) |
| See what a Roth conversion costs | [Test a Roth conversion](use-cases/test-a-conversion.md) |
| Find out why a bill goes unpaid | [Fix a shortfall](use-cases/fix-a-shortfall.md) |
| Keep a record of two versions | [Compare, print and save](use-cases/compare-and-save.md) |

## Get help

[Fix a problem](use-cases/fix-a-problem.md) covers messages, blank pages and macros. [Report a problem](https://github.com/Jon-275/portfolio-workbench/issues/new/choose) with fictional figures.

<a id="learn-by-doing"></a>
<a id="follow-the-workbook"></a>

## Look up a detail

| Reference | What it holds |
| --- | --- |
| [Inputs](input-reference.md) | Every entry by row, with its unit and limits |
| [Sheets, colors and states](model-guide.md) | What each tab is for, and how to read **Summary** |
| [Yearly and detail sheets](workbook-schedules.md) | The sheets after **Appendix** |
| [Buttons and messages](macro-runner.md) | What each button does and what each message means |
| [How the plan is calculated](model-methods.md) | Rules, equations and a worked year |
| [Glossary](glossary.md) | Terms and short forms |
| [Selling for a gain or a loss](portfolio-management.md) | Notes on a decision outside the workbook |

## Maintain the workbook

[Maintainer tasks](../tests/README.md) cover the build, checks, tax review and releases.
