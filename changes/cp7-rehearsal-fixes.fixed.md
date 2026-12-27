**No change for users in Excel.** Market runs also work in LibreOffice 24.2 on Linux, where each one stopped with "Data type mismatch".

For maintainers:
- `EngineMarket` passes every argument of its procedures. LibreOffice 24.2 leaves an omitted text argument missing, whatever its default is, and `tests/test_vba_lint.py` refuses an optional text argument in every engine and harness module.
- The release checks hold once the v1.8.0 workbook is in place: those that need the v1.7.0 workbook read the published one.
- The nightly verdict suite and the market preview compare with the inputs this release's sheets hold.
- The release check of the built workbook reads this release's `Summary`: printing to row 192 and 15 helper cells. The checks of the entry sheet and of the filing facts read its units and its row numbers.
- The size budget leaves out the build's description of its machine, so a build of one source measures the same on a Mac and on Linux.
- One more test that put this release's engine back to an older stage is retired, with its reason in `tests/cutover/dispositions.py`. No workflow ran it.
