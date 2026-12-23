"""Offline controls for the K9 preflight. No host, build or parity result is implied."""
from hashlib import sha256
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

from cutover import collect_ids
import cutover_record as record
import parity_fields


class Inventory(unittest.TestCase):
    """A partial census must never become an accepted freeze."""

    def test_scripts_and_modes(self) -> None:
        """Preserve script arguments across continued lines and both interpreter routes."""
        commands = ('python -I tools/a.py --flag \\\n "$book"\n'
                    'exec "$python" tools/check.py\nexec python3 tools/check.py\n'
                    'node --test tests/run.mjs\nbash .github/scripts/go.sh\n'
                    "python -m unittest discover -p 'test_a.py'\n")
        self.assertEqual(collect_ids.scripts(commands), {
            'script:tools/a.py --flag "$book"', 'script:tools/check.py',
            'script:tests/run.mjs', 'script:.github/scripts/go.sh'})
        checks = collect_ids.checks({'jobs': {'a': {'steps': [{'run': commands}, {'uses': 'actions/checkout'}]}}},
                                    'exec python3 tools/check.py', ['full'], ['--test-states'])
        self.assertEqual(set(checks), {'step:a:1', 'step:a:2', 'hook:pre-commit', 'nightly:full', 'mode:--test-states'})
        self.assertEqual(checks['step:a:1']['run'], commands)

    def test_discovery_refuses_a_broken_import(self) -> None:
        """Fail with the offending module even if other tests load."""
        with TemporaryDirectory() as folder:
            Path(folder, 'test_bad_import_c0.py').write_text('raise ImportError("bad import")')
            with self.assertRaisesRegex(ValueError, 'test_bad_import_c0'):
                collect_ids.discover(Path(folder))

    def test_discovery_never_launches_a_build(self) -> None:
        """Refuse an import attempting to launch a subprocess before any command runs."""
        with TemporaryDirectory() as folder:
            Path(folder, 'test_import_job.py').write_text('import subprocess\nsubprocess.run(["never-invoke"])')
            with self.assertRaisesRegex(ValueError, 'process launch during discovery'):
                collect_ids.discover(Path(folder))

    def test_cutover_uses_registered_selectors(self) -> None:
        """Collect the real engine job, including conditional native cases, without running a check."""
        from ci_job_local import ENGINE, PARTS
        from preview_crosswalk import RECEIPTS
        steps, ids, jobs, owners = collect_ids.catalog()
        self.assertIn(ENGINE, jobs)
        self.assertEqual(set(owners['matrix']), set(PARTS))
        self.assertTrue(all(owners['matrix'].values()))
        self.assertTrue(set(owners['native']) <= ids)
        self.assertEqual(len(owners['native']), 5)
        self.assertTrue(set(RECEIPTS) <= ids)
        self.assertIn('nightly:conversion', steps)
        self.assertTrue(any(i.startswith('script:') for i in ids))
        self.assertFalse(owners['acceptance'])
        self.assertFalse(owners['ci_gaps'])

    def test_modes_are_joined_to_their_actual_owners(self) -> None:
        """Missing or displaced selectors cannot silently enter the changeover map."""
        owners = {'nightly': ['full'], 'kernel': ['refusal', 'calculate'], 'matrix': {'market': ['path']}}
        modes = {'nightly': {'suites': {'full': {}}, 'kernel_tests': ['calculate', 'refusal']},
                 'legacy': {'paths': {'test': 'refusal'}},
                 'workflow': {'market': {'commands': [{'count': 1}]}, 'kernel': {'commands': [{'count': 2}]}}}
        record.join_modes(owners, modes)
        for missing in ({'nightly': ['other']}, {'kernel': ['calculate']}, {'matrix': {'market': []}}):
            with self.subTest(change=missing), self.assertRaises(ValueError):
                record.join_modes({**owners, **missing}, modes)

    def test_publication_requirements_survive_cutover(self) -> None:
        """Reserve the release count for the shipped base and the twelve actual household runs."""
        import six_state_release_matrix as release
        rows = record.release_requirements(release.CASES)
        self.assertEqual(set(rows), {'tools/build_site.py:read_manifest', 'docs/publishing.md:step-3'})
        for row in rows.values():
            self.assertEqual(row['status'], 'retargeted')
            self.assertEqual(row['target'], 'test_engine_cutover.Cutover.test_reconciled_runs_from_the_mac_evidence')
            self.assertEqual(row['runs'], ['shipped-base', *release.CASES])
            with self.assertRaisesRegex(ValueError, 'missing check'):
                record.reconcile({'site'}, {'site': row}, {'site'})
        for cases in (release.CASES[:-1], release.CASES[::-1], ('texas-example',) + release.CASES[1:]):
            with self.subTest(cases=cases), self.assertRaises(ValueError):
                record.release_requirements(cases)

    def test_map_cannot_drop_a_check_or_hide_a_missing_replacement(self) -> None:
        """Only existing targets can carry a check after it moves."""
        cases = {'a': {'status': 'kept'}, 'b': {'status': 'retired', 'target': 'c', 'reason': 'renamed'}}
        record.reconcile({'a', 'b'}, cases, {'a', 'c'})
        for old, new in [({'a', 'b', 'lost'}, {'a', 'c'}), ({'a', 'b'}, {'a'}), ({'a', 'b'}, {'c'})]:
            with self.assertRaises(ValueError):
                record.reconcile(old, cases, new)
        cases['b']['reason'] = ''
        with self.assertRaises(ValueError):
            record.reconcile({'a', 'b'}, cases, {'a', 'c'})

    def test_never_digest_a_fallthrough_as_a_completed_parity_mode(self) -> None:
        """A newly invented name also takes the default field list."""
        for mode in ('full', 'conversion', 'paths', 'unknown'):
            for fallback in (parity_fields.FIELDS, parity_fields.STUB_FIELDS, ()):
                with self.assertRaisesRegex(ValueError, mode):
                    record.mode_digest(mode, fallback)
        self.assertEqual(record.mode_digest('words', ('a', 'b'))['sha256'], sha256(b'a\nb\n').hexdigest())

    def test_stage_mutation_must_fail(self) -> None:
        """Require the declared movement file, including supplemental market entries."""
        with TemporaryDirectory() as folder:
            path = Path(folder, 'stage.json.gz')
            path.write_bytes(b'valid')
            stage = {'file': path.name, 'file_sha256': sha256(b'valid').hexdigest()}
            record.verify_stage(path.parent, stage)
            path.write_bytes(b'changed')
            with self.assertRaisesRegex(ValueError, 'stage.json.gz'):
                record.verify_stage(path.parent, stage)

    def test_stale_candidate_refused_before_open(self) -> None:
        """A stale product must not supply frozen formulas, even when its path looks right."""
        with TemporaryDirectory() as folder:
            book = Path(folder, 'retirement-model.xlsm')
            book.write_bytes(b'stale')
            book.with_name('tree-hash.txt').write_text('old')
            with self.assertRaisesRegex(ValueError, 'build hash differs'):
                record.formulas(book, {'builder_sha256': 'current'})

    def test_live_movement_inventory(self) -> None:
        """Preserve the oracle chain and the separate P6 comparison movement."""
        manifest = record.movement()
        self.assertIn('tests/golden/python_ls/MANIFEST.json', manifest['files'])
        self.assertIn('tests/golden/precision_moves/S1a.market.json.gz', manifest['files'])
        self.assertEqual(manifest['comparison_moved']['statuses'], 33)


class Readers(unittest.TestCase):
    """The provisional inventory names every source, preserves scopes and surfaces unresolved reads."""

    def test_sources_include_real_mac_and_runner_sites_and_absolute_controls(self) -> None:
        """Use exact tracked lines, including fragments, even when Excel adds dollar signs."""
        found = record.readers()
        for label, file in [('AL3', 'tests/native_isolation.applescript'),
                            ('Engine_MarketReady', 'tools/vba/engine/EngineSheetRead.bas'),
                            ('Market_Paths', 'tools/native_risk.py'),
                            ('Risk_Trials', 'tools/native_funding_paths.py'),
                            ('Engine_MarketReady', 'tools/engine_market_layout.py'),
                            ('Z8', 'tools/engine_market_layout.py')]:
            with self.subTest(label=label, file=file):
                lines = (record.ROOT / file).read_text().splitlines()
                self.assertTrue(any(label in lines[i-1].replace('$', '') for i in found[label][file]))

    def test_cache_never_replaces_literal_identity(self) -> None:
        """An empty stored control is different from a formula with a cached text answer."""
        cached = record.control(record.Cell('A1', 'missing', 'f'))
        self.assertEqual(cached['cached'], 'missing')
        self.assertIsNone(cached['literal'])
        self.assertIsNone(record.control(record.Cell(None, 'complete', 's'))['cached'])

    def test_scoped_readers_chart_rule_validation_and_control_graph(self) -> None:
        """Pin actual external readers, local masking, a quoted lookalike and unresolved references."""
        from zipfile import ZipFile
        from openpyxl import Workbook
        from openpyxl.formatting.rule import FormulaRule
        from openpyxl.worksheet.datavalidation import DataValidation
        from openpyxl.workbook.defined_name import DefinedName
        from workbook_formulas import FormulaView

        with TemporaryDirectory() as directory:
            book = Path(directory, 'audit.xlsx')
            wb = Workbook()
            wb.active.title = 'Report'
            market = wb.create_sheet('Engine_State')
            market.sheet_state = 'hidden'
            settings = wb.create_sheet('Risk Settings')
            wb.defined_names.add(DefinedName('Gate', attr_text="'Engine_State'!$AL$3"))
            settings.defined_names.add(DefinedName('Gate', attr_text="'Risk Settings'!$A$1"))
            settings['B1'] = '=Gate'
            wb.active['C1'] = '=Gate'
            wb.active['C2'] = '="Engine_State!BB3"'
            wb.active['C3'] = "='Engine_State'!$BB$3"
            wb.active['C4'] = '=INDIRECT("Engine_State!BB3")'
            wb.active['C5'] = '=MissingSheet!A1'
            market['AL3'] = '=IF(AL6="OK",AL4,AL6)'
            market['AL4'] = "='Risk Settings'!B5"
            market['BB3'] = '=BD5'
            market['BD5'] = '=BC5&BC6'
            market['BC5'] = "='Risk Settings'!B6"
            market['BC6'] = "='Risk Settings'!B7"
            wb.active.conditional_formatting.add('C1', FormulaRule(formula=['Gate="OK"']))
            rule = DataValidation(type='custom', formula1='Engine_State!AL3="OK"')
            wb.active.add_data_validation(rule)
            rule.add('D1')
            # Mirror the candidate's omitted caches instead of openpyxl's empty numeric <v>.
            draft = Path(directory, 'draft.xlsx')
            wb.save(draft)
            with ZipFile(draft) as source, ZipFile(book, 'w') as held:
                for name in source.namelist():
                    held.writestr(name, source.read(name).replace(b'<v></v>', b''))
                held.writestr('xl/charts/chart1.xml', '<c:chart xmlns:c="urn:chart">'
                              '<c:f>Engine_State!$BB$3</c:f></c:chart>')
            with FormulaView(book) as view:
                result = record.inventory_workbook(view)
        self.assertEqual(result['names']['Gate'], "'Engine_State'!$AL$3")
        self.assertEqual(result['local_names']['Risk Settings']['Gate'], "'Risk Settings'!$A$1")
        self.assertEqual(result['readers']['Engine_State'], {'Report': ['C1', 'C3']})
        self.assertEqual(set(result['unresolved']), {'Report!C4', 'Report!C5'})
        self.assertEqual(result['formulas']['Report!C1'], 'Gate')
        extras = result['other_formulas']
        self.assertEqual({row['kind'] for row in extras.values()}, {'formula', 'formula1', 'f'})
        self.assertTrue(all('Engine_State' in row['sheets'] for row in extras.values()))
        self.assertTrue(any('chart1.xml' in key for key in extras))
        chains = result['market_helpers']
        self.assertEqual(chains['AL3']['Engine_State!AL4'], ['Risk Settings!B5'])
        self.assertEqual(chains['BB3']['Engine_State!BC6'], ['Risk Settings!B7'])
        self.assertIn('Engine_State!AL6', chains['AL3']['Engine_State!AL3'])

    def test_shared_formulas_count_each_reader_and_resolve_each_address(self) -> None:
        """A follower reads its translated target and a text containing a name is not a reader."""
        from zipfile import ZipFile
        from workbook_formulas import FormulaView, R, X

        with TemporaryDirectory() as directory:
            path = Path(directory) / 'shared.xlsx'
            with ZipFile(path, 'w') as held:
                held.writestr('xl/workbook.xml', f'<workbook xmlns="{X[1:-1]}" xmlns:r="{R[1:-1]}"><sheets>'
                              '<sheet name="Left" r:id="a"/><sheet name="Right" r:id="b"/></sheets></workbook>')
                held.writestr('xl/_rels/workbook.xml.rels', '<Relationships><Relationship Id="a" Target="a.xml"/>'
                              '<Relationship Id="b" Target="b.xml"/></Relationships>')
                held.writestr('xl/a.xml', f'<worksheet xmlns="{X[1:-1]}"><c r="B1">'
                              '<f t="shared" si="1">Right!A1</f></c><c r="B2"><f t="shared" si="1"/></c></worksheet>')
                held.writestr('xl/b.xml', f'<worksheet xmlns="{X[1:-1]}"/>')
            with FormulaView(path) as view:
                result = record.inventory_workbook(view)
            self.assertEqual(result['readers']['Right']['Left'], ['B1', 'B2'])
            self.assertEqual(result['formulas']['Left!B2'], 'Right!A2')

    def test_appendix_sources(self) -> None:
        """Connect the author's row geometry and removed funding row to the package census."""
        import engine_candidate
        import plan_report
        from cutover.navigation import HEADINGS, ROUTES

        self.assertEqual(engine_candidate.DROPPED, ('Funding_Calc', 'Market_Paths'))
        authored = {}

        def collect(sheet: str, ref: str, label: str, style: str) -> None:
            """Capture labels from the actual Appendix author."""
            self.assertEqual(sheet, 'Appendix')
            self.assertNotIn(ref, authored)
            authored[ref] = label

        plan_report.configure_index(collect)
        names = {f'B{row + offset}': name for row, _, schedules in plan_report.index_rows()
                 for offset, (name, _, _) in enumerate(schedules, 1)}
        self.assertEqual(names.pop('B24'), 'Funding_Calc')
        for key in ('B24', 'E24'):
            self.assertTrue(authored.pop(key))
        names[f'B{plan_report.INDEX_LINK_ROW}'] = 'Summary'
        expected = dict(HEADINGS)
        for ref, (location, title, detail) in ROUTES.items():
            self.assertEqual(names.pop(ref), location.split('!')[0].strip("'"))
            expected[ref] = title
            if detail:
                expected['E' + ref[1:]] = detail
        self.assertEqual(names, {})
        self.assertEqual(authored, expected)

    def test_retirement_coordinates_are_pinned(self) -> None:
        """Matching counts alone cannot justify replacing a formula with another reader."""
        from cutover.retirement_paths import BOUNDARY, require_boundary

        direct = {sheet: [f'Bridge!B{n}' for n in range(1, count + 1)]
                  for sheet, (count, _) in BOUNDARY.items()}
        with self.assertRaisesRegex(ValueError, 'Market_Paths: changed C0 readers'):
            require_boundary(dict(direct=direct, report_direct=[]))
