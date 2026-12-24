"""I13 controls using the tracked workflow and in-memory document edits.

The inventory reads the workflow with PyYAML, which the jobs' locked requirements do not hold. Where it is
absent the tests are skipped by name.
"""
from pathlib import Path
from unittest import TestCase

from cutover.collect_ids import WORKFLOW

try:
    from cutover.documents import DESIGN, GUIDES, classify, job_inventory
except ModuleNotFoundError as missing:
    if missing.name != 'yaml':
        raise
    NO_YAML = 'PyYAML is not installed (the locked test requirements hold none): run this check on a development host'
else:
    NO_YAML = ''

ROOT = Path(__file__).resolve().parents[2]


class Documents(TestCase):
    """The full route, integration route and historic exemptions have distinct scopes."""

    def setUp(self) -> None:
        """Skip by name where the workflow cannot be read."""
        if NO_YAML:
            self.skipTest(NO_YAML)

    def test_history_is_by_name(self) -> None:
        """A new runbook beside a dated record must still be maintained."""
        record = 'docs/development/enhancement-plan.md'
        guide = 'docs/development/new-runbook.md'
        rows = classify({record: 'native_bootstrap.py', guide: 'run_risk.py\nnative_bootstrap.py',
                         DESIGN: 'CI rules', 'ordinary.md': 'No scripts here'})
        self.assertEqual(rows[record]['status'], 'historical')
        self.assertTrue(rows[record]['reason'])
        self.assertEqual(rows[DESIGN]['status'], 'maintained')
        self.assertEqual(rows[guide]['references']['native_bootstrap'], {'owner': 'K9-1', 'lines': [2]})
        self.assertEqual(rows[guide]['status'], 'maintained')
        self.assertNotIn('ordinary.md', rows)

    def test_job_lists(self) -> None:
        """Catch missing full checks, wrong counts and a swapped integration job."""
        workflow = (ROOT / WORKFLOW).read_text()
        guides = {name: (ROOT / name).read_text() for name in GUIDES}
        jobs = job_inventory(workflow, guides)
        self.assertEqual(len(jobs['core']), 6)
        self.assertEqual(jobs['count'], len(jobs['checks']))
        for name, term, wrong in (('AGENTS.md', 'risk_tests', 'engine_funding'),
                                  ('tests/README.md', 'input_validation', 'risk_tests'),
                                  ('tests/README.md', 'all 10 workbook jobs', 'all 9 workbook jobs'),
                                  (DESIGN, 'other four workbook jobs', 'other two workbook jobs')):
            changed = guides[name].replace(term, wrong, 1)
            self.assertNotEqual(changed, guides[name])
            with self.assertRaisesRegex(ValueError, name):
                job_inventory(workflow, {**guides, name: changed})
        for term, wrong in (('($jobs | length) == ', '($jobs | length) == 5'),
                            ('.key == "risk_tests"', '.key == "engine_funding"')):
            changed = workflow.replace(term, wrong, 1)
            self.assertNotEqual(changed, workflow)
            with self.assertRaises(ValueError):
                job_inventory(changed, guides)
