"""Task cp5-h6-2: the law figures, the independent references and the mutant register that later policy units use."""
from __future__ import annotations

import importlib
import importlib.util
import json
import shutil
import unittest
from collections import Counter
from decimal import Decimal
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any

import law_block_check
import mutation_cp5
from policy_reference import LAW, NAMES, law, social_security, worked_cases
from reference.test_isolation import static_violations, tool_stems

ROOT = Path(__file__).resolve().parents[1]
FOLDER = ROOT / 'tests' / 'reference'
FIRST_ROW = 39  # the first evidence row read for these references
NEW = {name: fixture for name, fixture in LAW.fixtures.items() if fixture.evidence_row >= FIRST_ROW}
# Mutants the plan lists for each task, plus one VBA mutant for h7-a and one for h4-4 (reading a blank has no Python twin),
# plus the eight the review of this unit added.
MUTANTS = {'cp5-h7-a': 7 + 1, 'cp5-h7-b': 5, 'cp5-c1': 6, 'cp5-h5a': 8 + 1, 'cp5-h5b': 5, 'cp5-h4-1': 4 + 1, 'cp5-h4-2': 3, 'cp5-h4-3': 4,
           'cp5-h4-4': 5 + 1 + 1, 'cp5-h4-5': 5 + 1, 'cp5-h1-1': 2, 'cp5-h1-2': 3 + 1, 'cp5-h1-3': 5 + 1, 'cp5-h1-4': 8 + 2, 'cp5-h1-5': 3,
           'cp5-m1': 11}


def misses(changed: Any) -> list[str]:
    """Name the worked cases that differ from their hand figure under a set of fixtures."""
    expected = worked_cases.hand_figures()
    return [name for name, found in worked_cases.cases(changed).items() if worked_cases.differs(found, expected[name])]


class Fixtures(unittest.TestCase):
    def test_every_number_has_evidence(self) -> None:
        """Each new figure was read in a saved official source, and the record holds the same figure."""
        record = law.load_verification()
        self.assertEqual(law.evidence_problems(LAW, record), [])
        rows = [row for row in record['rows'] if row['row'] >= FIRST_ROW]
        self.assertEqual({row['id'] for row in rows if row['id']}, set(NEW))
        self.assertEqual((len(NEW), sum(len(fixture.values) for fixture in NEW.values()), len(rows)), (58, 145, 78))
        for row in rows:
            with self.subTest(row=row['row']):
                self.assertRegex(row['url'], '^https://')
                self.assertRegex(row['sha256'], '^[0-9a-f]{64}$')
                self.assertTrue(row['quote'] and row['section'] and row['bytes'] > 0)
                self.assertTrue(row['id'] or row['source_value'], 'a row without a figure says what the source states')
        unsettled = {name: fixture.review_by for name, fixture in LAW.fixtures.items() if fixture.status == 'provisional'}
        print(f'\nprovisional law figures and the day to look again: {unsettled}')
        self.assertEqual(unsettled, {'rmd.start_age.born_1959': '2027-01-05'})

    def test_one_unit_change_is_seen(self) -> None:
        """Changing any new figure by one unit in its last place, up or down, changes a worked case or stops one."""
        for name, fixture in NEW.items():
            for place, value in enumerate(fixture.values):
                unit = Decimal(1).scaleb(int(value.as_tuple().exponent))
                for moved in (value + unit, value - unit):
                    with self.subTest(fixture=name, place=place, moved=moved):
                        planted = LAW.changed(name, (*fixture.values[:place], moved, *fixture.values[place + 1:]))
                        try:
                            self.assertNotEqual(misses(planted), [])
                        except ValueError as stopped:
                            self.assertRegex(str(stopped), 'is missing')


    def test_the_block_comparison_can_fail(self) -> None:
        """A faithful grid passes; a wrong, missing, swapped, moved or unread figure is named."""
        for name, block in law_block_check.expected(LAW, social_security.factor).items():
            top: list[list[object]] = [['A title', 'A source'], ['', *law_block_check.LAYOUT[name].heads]]
            faithful: list[list[object]] = [[label, *row] for label, row in block.items()]
            with self.subTest(block=name):
                self.assertEqual(law_block_check.differences(name, block, [*top, *faithful]), [])
                self.assertEqual(len(law_block_check.differences(name, block, [top[0], *faithful])), 1)
                self.assertEqual(len(law_block_check.differences(name, block, [*top, *faithful, [None, 7]])), 1)
                self.assertEqual(len(law_block_check.differences(name, block, [*top, *faithful, faithful[0]])), 1)
            for place, (label, *row) in enumerate(faithful):
                others = [*top, *faithful[:place], *faithful[place + 1:]]
                moved = [[label, *row[1:], row[0]]] if len(set(row)) > 1 else []
                for line in ([label, *row[:-1], 7], [label, None, *row[1:]] if row[0] else [label, 7, *row[1:]], [label, None, *row], *moved):
                    with self.subTest(block=name, line=line):
                        self.assertNotEqual(law_block_check.differences(name, block, [*others, line]), [])
                with self.subTest(block=name, missing=label):
                    self.assertEqual(len(law_block_check.differences(name, block, others)), 1)
                for other, *theirs in faithful[place + 1:]:
                    if row != theirs:
                        swapped = [[label, *theirs] if line[0] == label else [other, *row] if line[0] == other else line for line in faithful]
                        with self.subTest(block=name, swapped=(label, other)):
                            self.assertGreaterEqual(len(law_block_check.differences(name, block, [*top, *swapped])), 2)

    def test_tax_table_source_blocks_equal_the_fixtures(self) -> None:
        """Each source block of cp4-l2b holds the figures of law.json. Red until cp4-l2b lands.

        It reads law_sources.BLOCKS, a mapping from the block id to a block whose ``rows`` are its cells, A to H,
        laid out as law_block_check.LAYOUT says.
        If cp4-l2b gives the cells under another name, change that one line here.
        """
        if importlib.util.find_spec('law_sources') is None:
            self.fail('waiting for cp4-l2b: tools/law_sources.py does not exist yet')
        blocks = importlib.import_module('law_sources').BLOCKS
        for name, block in law_block_check.expected(LAW, social_security.factor).items():
            with self.subTest(block=name):
                self.assertIn(name, blocks)
                self.assertEqual(law_block_check.differences(name, block, blocks[name].rows), [])


class Reference(unittest.TestCase):
    def test_worked_cases_of_the_plan(self) -> None:
        """Every case is priced, has a hand figure and equals it."""
        priced, expected = worked_cases.cases(LAW), worked_cases.hand_figures()
        self.assertEqual(set(priced), set(expected))
        for name, found in priced.items():
            with self.subTest(case=name):
                self.assertFalse(worked_cases.differs(found, expected[name]), f'{found} is not {expected[name]}')
        for wages in (141_840, 95_000):
            by_month = worked_cases.by_month(LAW, wages, 30_000)
            print(f'\nwithheld in the year of 67, wages {wages:,}, benefit 30,000: {float(min(by_month)):,.0f} to {float(max(by_month)):,.0f} '
                  f'by birth month')

    def test_births_that_never_meet_a_rule(self) -> None:
        """From 2027 nobody born before 1957 needs a claim factor, and nobody born before 1960 is under the year of 67."""
        for birth in range(1927, 1970):
            for opening in range(2026, 2036):
                age = opening - birth
                # Basis 2 is refused once the benefit is in payment, so a claim comes after the opening age and by 70.
                claims = range(max(62, age + 1), 71)
                if claims:
                    self.assertGreaterEqual(birth, 1957)
                    social_security.factor(LAW, birth, claims[0])
                if age + 1 <= 67:
                    self.assertGreaterEqual(birth, 1960)


class Mutants(unittest.TestCase):
    def test_register_is_complete(self) -> None:
        """Every mutant of the plan is registered to its unit with a case that sees it, or a reason."""
        mutants, cases = mutation_cp5.load(), set(worked_cases.hand_figures())
        self.assertEqual(mutation_cp5.problems(mutants, cases), [])
        # A unit may add mutants, never drop one.
        held = Counter(item['task'] for item in mutants)
        self.assertEqual({task: held[task] for task, least in MUTANTS.items() if held[task] < least}, {})
        self.assertLessEqual({item['task'] for item in mutants}, set(MUTANTS))
        print(f'\nmutants registered: {len(mutants)}, pending: {len(mutation_cp5.pending(mutants))}')
        first = mutants[0]
        for change in ({'status': 'pending'}, {'status': 'pending: cp5-m1'}, {'status': 'unreachable: '}, {'status': 'ready'},
                       {'case': 'no.such.case'}, {'case': None}, {'engine': 'excel'}, {'mistake': ' '}, {'extra': 'x'}):
            with self.subTest(change=change):
                self.assertEqual(len(mutation_cp5.problems([{**first, **change}], cases)), 1)
        self.assertEqual(mutation_cp5.problems([first, first], cases), [f'{first["id"]}: registered twice'])

    def test_the_runner_sees_a_mistake_and_never_touches_the_tree(self) -> None:
        """A planted mistake is seen, a harmless change is not, and a test that did not run is an error."""
        with TemporaryDirectory() as folder:
            root = Path(folder)
            (root / 'tools').mkdir()
            (root / 'tests').mkdir()
            source = root / 'tools' / 'planted_rule.py'
            source.write_text('LIMIT = 5\nNOTE = 1\n', encoding='utf-8')
            (root / 'tests' / 'test_planted_rule.py').write_text(
                'import unittest\nimport planted_rule\nclass Rule(unittest.TestCase):\n'
                '    def test_limit(self) -> None:\n        self.assertEqual(planted_rule.LIMIT, 5)\n'
                '    @unittest.skip("planted")\n    def test_skipped(self) -> None:\n        pass\n', encoding='utf-8')
            mutant = {'id': 'planted', 'file': 'tools/planted_rule.py', 'old': 'LIMIT = 5', 'new': 'LIMIT = 6', 'test': 'test_planted_rule.Rule.test_limit'}
            self.assertFalse(mutation_cp5.survives(mutant, root))
            self.assertTrue(mutation_cp5.survives({**mutant, 'old': 'NOTE = 1', 'new': 'NOTE = 2'}, root))
            for change in ({'old': 'ABSENT'}, {'old': '\n'}, {'test': 'test_planted_rule.Rule.test_skipped'}, {'test': 'test_planted_rule.Rule.test_none'}):
                with self.subTest(change=change), self.assertRaises(ValueError):
                    mutation_cp5.survives({**mutant, **change}, root)
            self.assertEqual(source.read_text(encoding='utf-8'), 'LIMIT = 5\nNOTE = 1\n')


class Isolation(unittest.TestCase):
    def test_reference_imports_nothing_from_tools(self) -> None:
        """The references use the standard library and each other only, and an import of a tools module is caught."""
        self.assertEqual(static_violations(FOLDER, tool_stems(ROOT)), [])
        self.assertTrue(all((FOLDER / f'{name}.py').is_file() for name in NAMES))
        with TemporaryDirectory() as folder:
            copy = Path(folder) / 'reference'
            shutil.copytree(FOLDER, copy, ignore=shutil.ignore_patterns('__pycache__'))
            with (copy / 'rmd.py').open('a', encoding='utf-8') as handle:
                handle.write('import contribution_policy\n')
            self.assertEqual(len(static_violations(copy, tool_stems(ROOT))), 1)
        json.loads((FOLDER / 'worked_cases.json').read_text(encoding='utf-8'), object_pairs_hook=self.no_repeats)

    def no_repeats(self, pairs: list[tuple[str, Any]]) -> dict[str, Any]:
        """Refuse a hand figure written twice."""
        self.assertEqual(len(pairs), len(dict(pairs)))
        return dict(pairs)


if __name__ == '__main__':
    unittest.main()
