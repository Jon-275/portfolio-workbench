**No change for users in Excel.** Market runs also work in LibreOffice 24.2 on Linux, where each one stopped with "Data type mismatch".

For maintainers:
- `EngineMarket` passes every argument of its procedures. LibreOffice 24.2 leaves an omitted text argument missing, whatever its default is, and `tests/test_vba_lint.py` refuses an optional text argument in every engine and harness module.
- The release checks hold once the v1.8.0 workbook is in place: those that need the v1.7.0 workbook read the published one.
- The nightly verdict suite and the market preview compare with the inputs this release's sheets hold.
