**A new check follows the workbook from one state to the next and looks for an old number that seems current.** It opens the workbook, calculates the plan and the market results, changes an entry, enters an amount that is too large, corrects it, changes a market setting and cancels a run. At each step it reads the same short list: the messages at the top of the sheets, the line on Summary, the main figures, one row of Annual Detail, the chart's data and the legal limits on Plan Inputs. It also opens a saved copy whose results were out of date.

No figure and no part of the workbook changes.

For maintainers: `test_public_freshness` needs LibreOffice for the walk. A cancelled market run writes nothing, so the former market results keep their state.
