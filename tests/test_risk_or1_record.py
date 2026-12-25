"""Hold the record of the engine after stage OR1 (the Oregon Department of Revenue basis), and the rule for who may write it.

Invariants:

1. The recorder refuses a checkout whose ``tools`` tree is not the named one, a named commit
   with another tree, a working tree that is not clean, a folder that is not empty and a
   machine other than the one the market was recorded on.
2. The manifest is pinned here by hash; it names the stage, the engine commit and its
   ``tools`` tree, and lists every file with its hash. The folder holds those files and no other.
3. The stage S4 record with the stage OR1 movement applied is this record, by hex: the base
   plans of ``golden/python_s4`` with the shifts and values of OR1, and its market with the
   same section's market moves (the 2,000 endings and the 33 stress codes number for number;
   each price
   path's ending, first shortfall age and digests, as ``market_record.path_findings`` reads them).
   The release tapes do not move.
4. The engine that gave the record is that of the commit the manifest names. The policy units of L06 move
   the engine on, so this checkout's engine is held to ``policy_moves`` and not to this record. The last
   ``tools`` tree on which it still gives every stage by hex is ``policy_moves.CP4_TOOLS``.
5. Only Oregon plans differ from the S4 record; the Example's endings, stress codes and tapes are its.
"""

from __future__ import annotations

from collections import Counter
from subprocess import CalledProcessError
from unittest import TestCase

import market_record
import precision_moves as moves
import precision_record
import python_baseline as baseline
import or1_record as record
import s4_record
from test_python_baseline import differences

MANIFEST_SHA256 = '26907adb74eaeeaa188f83bc0cecbd013a44d02fe268f528bc54360e33e926a2'
SEEN: Counter[str] = Counter()


def tearDownModule() -> None:
    """Print what was compared, so that a figure in a description comes from a run."""
    print(f'\n{record.GOLDEN.name}: the stage S4 record with the OR1 movement equals the record in {SEEN["plans"]} '
          f'base plans ({SEEN["numbers"]} numbers), {SEEN["market_numbers"]} market numbers and the parts the '
          f'records hold of {SEEN["paths"]} price paths by hex')


def s4_plan(population: str, name: str) -> moves.Parts:
    """Return one base plan of the stage S4 record."""
    return s4_record.read(population, name)


def with_or1(population: str, name: str, figures: moves.Parts) -> moves.Parts:
    """Apply the shifts and values of OR1 to one base plan."""
    for section in record.SECTIONS:
        figures = moves.placed(moves.shifted(figures, moves.stage_file(section)[population].get(name, {})),
                               moves.stage_values(section).get(population, {}).get(name, {}))
    return figures


def moved_market(population: str, figures: dict[str, str]) -> dict[str, str]:
    """Apply the market moves of OR1."""
    for section in record.SECTIONS:
        figures = moves.moved_figures(figures, moves.stage_file(section)[population].get(baseline.EXAMPLE, {}),
                                      moves.stage_values(section).get(population, {}).get(baseline.EXAMPLE))
    return figures


class RecorderTests(TestCase):
    """Only a clean checkout of the named ``tools`` tree, on the recording machine, may write the record, and only once."""

    def test_each_wrong_state_is_refused_and_the_right_one_is_not(self) -> None:
        """Another tree, a changed file, a present file and another machine each stop the recorder."""
        tree, other, machine = record.ENGINE_TREE, '0' * 40, baseline.read(baseline.EXAMPLE)['market']['machine']
        self.assertIsNone(record.refusal(tree, tree, '', [], machine))
        for state, said in (((other, tree, '', [], machine), 'tools folder of this checkout'),
                            ((tree, other, '', [], machine), 'tools folder of commit'),
                            ((tree, tree, ' M tools/risk_engine/quote.py', [], machine), 'not clean'),
                            ((tree, tree, '?? scratch.txt', [], machine), 'not clean'),
                            ((tree, tree, '', ['MANIFEST.json'], machine), 'never written over'),
                            ((tree, tree, '', [], 'linux-x86_64'), 'recorded on')):
            with self.subTest(state=state):
                self.assertIn(said, record.refusal(*state) or '')

    def test_writing_in_this_checkout_is_refused_and_changes_nothing(self) -> None:
        """``write`` asks ``refusal`` first: here the folder holds the record, so it stops before any file is opened."""
        before = {str(path): precision_record.digest(path) for path in sorted(record.GOLDEN.rglob('*')) if path.is_file()}
        try:
            with self.assertRaises(SystemExit) as refused:
                record.write()
        except CalledProcessError:  # A shallow clone does not hold the named commit.
            self.skipTest('1 check skipped: the named engine commit is not in this clone, so its tree cannot be read')
        self.assertRegex(str(refused.exception.code), 'never written over|not clean|tools folder|recorded on')
        self.assertEqual({str(path): precision_record.digest(path) for path in sorted(record.GOLDEN.rglob('*'))
                          if path.is_file()}, before)


class RecordTests(TestCase):
    """The record is the named engine's, and it is the stage S4 record moved by the stage OR1 section."""

    def test_the_manifest_is_pinned_and_lists_exactly_the_files(self) -> None:
        """The manifest's hash, its names, its counts and each file's hash are the reviewed ones."""
        self.assertEqual(precision_record.digest(record.MANIFEST), MANIFEST_SHA256)
        found = record.manifest()
        self.assertEqual((found['schema'], found['stage'], found['engine_commit'], found['engine_tools_tree'],
                          found['inputs']), (record.SCHEMA, record.STAGE, record.ENGINE_COMMIT, record.ENGINE_TREE,
                                             record.INPUTS))
        self.assertEqual(found['machine'], baseline.read(baseline.EXAMPLE)['market']['machine'])
        on_disk = {str(path.relative_to(record.GOLDEN)) for path in record.GOLDEN.rglob('*') if path.is_file()}
        self.assertEqual(on_disk, {record.MANIFEST.name, *found['files']})
        for name, digest in found['files'].items():
            self.assertEqual(precision_record.digest(record.GOLDEN / name), digest, name)
        self.assertEqual(found['counts']['market'], market_record.counts(record.read_market()))
        self.assertEqual(found['counts']['households']['plans'] + found['counts']['older_plans']['plans'], 55)
        self.assertEqual(record.SECTIONS, moves.STAGES[-3:-2])  # OR2 (unit OR-2) and LS (CP2 shared forms) follow it

    def test_the_s4_base_plans_with_the_or1_movement_are_the_record(self) -> None:
        """All 55 base plans, every number and every value, by hex; only Oregon plans differ from the S4 record."""
        oregon = moves.oregon_plans()
        for population in moves.RECORDED:
            for name in moves.names(population):
                with self.subTest(population=population, plan=name):
                    expected, found = with_or1(population, name, s4_plan(population, name)), record.read(population, name)
                    self.assertEqual(differences(expected, found)[:12], [])
                    self.assertEqual(expected, found)
                    if name not in oregon:
                        self.assertEqual(found, s4_plan(population, name))
                    SEEN['moved_plans'] += found != s4_plan(population, name)
                    SEEN['plans'] += 1
                    SEEN['numbers'] += baseline.count_numbers(found['ledger']) + baseline.count_numbers(found['funding'])
        self.assertEqual(SEEN['plans'], 55)

    def test_the_s4_endings_and_stresses_with_the_or1_movement_are_the_record(self) -> None:
        """The 2,000 endings and the 33 stress codes of the S4 record, moved by OR1, by hex: the Example is Texas, so equal."""
        before, after = s4_record.read_market(), record.read_market()
        for population in (moves.ENDINGS, 'stress_codes'):
            with self.subTest(population=population):
                moved = moved_market(population, before[population])
                self.assertEqual(moved, after[population])
                self.assertEqual(after[population], before[population])
                SEEN['market_numbers'] += sum(baseline.is_hex(value) for value in moved.values())
        first = moves.summary()['stages'][record.SECTIONS[0]][moves.ENDINGS]
        last = moves.summary()['stages'][record.SECTIONS[-1]][moves.ENDINGS]
        self.assertEqual(before['release_digests'], {**first['before'], 'failing_trials': first['failing_trials']['before']})
        self.assertEqual(after['release_digests'], {**last['after'], 'failing_trials': last['failing_trials']['after']})
        self.assertEqual(after['tapes'], before['tapes'])

    def test_the_s4_price_paths_with_the_or1_movement_are_the_record(self) -> None:
        """Each of the 312 price paths: the S4 ending moved by OR1, the age, and both digests where OR1 moves nothing."""
        before, after = s4_record.read_market()['price_paths'], record.read_market()['price_paths']
        self.assertEqual(market_record.path_findings(before, after, record.SECTIONS), [])
        SEEN['paths'] += sum(map(len, after.values()))
        self.assertEqual(SEEN['paths'], 312)

    def test_one_number_one_double_away_is_seen(self) -> None:
        """A record that differs from the movement's result by one representable double fails each comparison."""
        population, name = moves.RECORDED[0], baseline.EXAMPLE
        found = record.read(population, name)
        place = next(place for place, value in moves.flat(found) if baseline.is_hex(value) and float.fromhex(value) > 1)
        nudged = moves.shifted(found, {place: 1})
        self.assertEqual(len(differences(with_or1(population, name, s4_plan(population, name)), nudged)), 1, place)
        stresses = record.read_market()['stress_codes']
        planted = moves.moved_figures(stresses, {'2011.end': 1})
        self.assertEqual([place for place in stresses if stresses[place] != planted[place]], ['2011.end'])
