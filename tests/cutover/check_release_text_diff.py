"""Synthetic I7 release text changes, without importing a candidate source file."""
from unittest import TestCase

from release_text_diff import validate_approval, validate_changelog


OLD = 'a' * 64
NEW = 'b' * 64
RECEIPT = 'ReleaseWorkbookReceipt(False, state_catalog_preflight=True)'
ENGINE = "EngineReleaseReceipt('v1.9.0')"
HISTORY = f"    '{OLD}': {RECEIPT},\n"
ENTRY = f"    '{NEW}': {ENGINE},\n"
PREAMBLE = '# Café\nraise RuntimeError("do not execute the staged source")\n'
REGISTRY = PREAMBLE + 'APPROVED_WORKBOOKS = {\n' + HISTORY
BEFORE = REGISTRY + '}\n'
AFTER = REGISTRY + ENTRY + '}\n'
INTRO = '# Changelog\n\n## [Unreleased]\n\n### Changed\n\n'
PREVIOUS = '## 1.8.0 - 2026-12-29\n\nPrevious release.\n'
SECTION = '## 1.9.0 - 2027-01-02\n\n### Added\n\n- New engine.\n\n'


class Approval(TestCase):
    """Preserve executable code and the exact historical approval meaning."""

    def test_only_one_literal(self) -> None:
        """Both insertion orders and multiline receipt formatting are supported."""
        validate_approval(BEFORE.encode(), AFTER.encode(), NEW)
        inserted = AFTER.replace(HISTORY + ENTRY, ENTRY + HISTORY).replace(
            RECEIPT, 'ReleaseWorkbookReceipt(\n        False, state_catalog_preflight=True,\n    )')
        validate_approval(BEFORE.encode(), inserted.encode(), NEW)

    def test_reject_registry_changes(self) -> None:
        """Malformed, repeated, computed and unrelated entries must fail before publication."""
        bad = [BEFORE, AFTER.replace(HISTORY, ''), AFTER.replace(HISTORY, HISTORY * 2),
               AFTER.replace(ENTRY, ENTRY * 2), AFTER.replace(ENTRY, ENTRY + ENTRY.replace(NEW, 'c' * 64)),
               AFTER.replace(OLD, 'd' * 64), AFTER.replace(NEW, NEW.upper()),
               AFTER.replace(f"'{NEW}'", "'b' * 64"), AFTER.replace(f"'{NEW}'", "'b' '" + NEW[1:] + "'"),
               AFTER.replace(ENTRY, '    **other,\n'), AFTER + BEFORE,
               AFTER.replace('Café', 'Cafe'), AFTER.replace('raise', 'return'),
               AFTER.rstrip() + '  # edited\n', AFTER + 'APPROVED_WORKBOOKS.clear()\n',
               AFTER.replace('APPROVED_WORKBOOKS =', 'other = APPROVED_WORKBOOKS ='),
               AFTER.replace('APPROVED_WORKBOOKS =', 'APPROVED_WORKBOOKS = dict(')]
        for text in bad:
            with self.subTest(text=text), self.assertRaises(ValueError):
                validate_approval(BEFORE.encode(), text.encode(), NEW)
        for digest in [NEW[:63], OLD, NEW.upper(), 'c' * 64]:
            with self.subTest(digest=digest), self.assertRaises(ValueError):
                validate_approval(BEFORE.encode(), AFTER.encode(), digest)

    def test_engine_receipt_only_for_new_digest(self) -> None:
        """Only the added digest can name the v1.9.0 engine receipt."""
        for expression in [RECEIPT, ENGINE.replace('1.9.0', '1.8.0'), 'EngineReleaseReceipt()',
                           "EngineReleaseReceipt(version='v1.9.0')", 'other()', 'receipt', 'None']:
            with self.subTest(expression=expression), self.assertRaises(ValueError):
                validate_approval(BEFORE.encode(), AFTER.replace(ENGINE, expression).encode(), NEW)
        with self.assertRaises(ValueError):
            validate_approval(BEFORE.encode(), AFTER.replace(RECEIPT, ENGINE).encode(), NEW)
        with self.assertRaises(ValueError):
            validate_approval(BEFORE.replace(RECEIPT, ENGINE).encode(),
                              AFTER.replace(RECEIPT, ENGINE).encode(), NEW)

    def test_historical_receipt(self) -> None:
        """Python's True equals 1, but approval types must remain distinct."""
        for expression in [RECEIPT.replace('True', '1'), RECEIPT.replace('False', '0'),
                           RECEIPT.replace('True', 'False'), RECEIPT.replace('catalog', 'filing'),
                           'ReleaseWorkbookReceipt(False)', 'other()', 'receipt', 'None']:
            with self.subTest(expression=expression), self.assertRaises(ValueError):
                validate_approval(BEFORE.encode(), AFTER.replace(RECEIPT, expression).encode(), NEW)


class Changelog(TestCase):
    """Only one new release block may differ."""

    def test_one_section(self) -> None:
        """Support both newest-first and appended release notes."""
        before = (INTRO + PREVIOUS).encode()
        validate_changelog(before, (INTRO + SECTION + PREVIOUS).encode())
        validate_changelog(before, before + b'\n' + SECTION.encode())

    def test_outside_change(self) -> None:
        """Reject unrelated bytes, duplicate releases and a title without release notes."""
        before = INTRO + PREVIOUS
        after = INTRO + SECTION + PREVIOUS
        for edit in [before, after.replace('Changed', 'Security'), after.replace('Previous', 'Edited'),
                     after.replace(SECTION, SECTION * 2), after.replace('1.9.0', '1.9.01'),
                     after.replace('1.9.0', '1.9.0-beta'), after.replace('1.9.0', '1.10.0'),
                     after.replace(SECTION, SECTION + '## 1.10.0\n\nLater.\n'),
                     after.replace(SECTION, SECTION + ' # Other title\n'),
                     after.replace(SECTION, SECTION.splitlines()[0] + '\n\n'),
                     after.replace('## 1.9.0', 'Unexpected text\n## 1.9.0')]:
            with self.subTest(edit=edit), self.assertRaises(ValueError):
                validate_changelog(before.encode(), edit.encode())
        with self.assertRaises(ValueError):
            validate_changelog(after.encode(), after.replace('New engine', 'Updated').encode())
