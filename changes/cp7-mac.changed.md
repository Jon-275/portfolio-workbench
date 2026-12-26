**No change for users.** This prepares the checks of the v1.8.0 release build.

For maintainers:
- The commit check accepts an engine workbook only under the release name and only with an engine receipt in `tools/release_workbook.py`. It then has to pass the engine audit. Every other engine file is refused as before.
- `tools/example_values.py --owner-mac PIN APPROVAL` builds the release on the Mac that a reviewed pin file names, and writes the approval file that `tests/mac_qualification.py` asks for.
- `tests/mac_release_rows.py` compares the Excel for Mac saves with Python in all eleven kinds, and writes the public evidence and the portable spec. Excel saves no market tape, so "returns" compares the yearly balances in future dollars and "inflation" the saved price indexes. The evidence says so.
- `tests/shared_state_mac.py` also records how long the first market run of a case takes (`first_seconds`). Receipts written before this have no first time and cannot become release rows.
- The example print accepts the Mac save of an engine workbook, held to the independent run of the release. It prints a copy without the account name and folder that Excel adds.
