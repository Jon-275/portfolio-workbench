"""I13 inventory of the workbook routes and references to the retiring runner.

A reference is an edit assignment, not proof that the entire named module
will be deleted. Mark only specific records historical. All new files are
maintained by default, including new files in the development notes.
"""
from pathlib import Path
import re
import subprocess

import yaml

from ci_job_local import Scope, UniqueLoader, allowed
from cutover.collect_ids import WORKFLOW
from test_docs_and_glossary import NUMBER_WORDS

DESIGN = 'docs/development/docs-only-ci-design.md'
GUIDES = ('AGENTS.md', 'tests/README.md', DESIGN)
HISTORICAL = {
    'CHANGELOG.md': 'Published release notes describe checks used for those releases.',
    'docs/development/enhancement-plan.md': 'The November 30, 2026 delivery ledger records the former runner.',
    'docs/development/excel-digits.md': 'The December 2026 numeric transport experiment records its original writers.',
    'docs/development/v1.8.0-cutover.md': 'The cutover record must identify the tools replaced by the switch.',
}
# Each owner reviews the references when moving or retiring that route.
ROUTES = {
    'K9-1': 'native_bootstrap',
    'K5g': 'workbook_cent_requests',
    'K9-3': 'test_state_payroll texas_annual_preview_acceptance test_risk_mfs_workbook test_state_rules_equivalence',
    # K9-4 deleted each of these with the trial model. Seven names left this list when it landed, because they
    # stay: native_capture, native_funding_paths, native_results, native_layout, native_package and native_risk
    # author the stored results and the identity block of the engine build, and shared_state_mac drives the
    # engine in Excel. A reference to one of them needs no owner.
    'K9-4': ('native_random native_capture_layout native_balance_checks native_order_acceptance '
             'RunMarketRisk RunnerFilingPreflight RunnerMultiStatePreflight RunnerStatePreflight RunnerChecks '
             'mac_funding_proof_driver state_policy_runner filing_policy_runner filing_native_candidate'),
    'K9-5': 'funding_search targeting.py cache_model risk_cleanup run_risk risk_workbook prepare_native_cache',
    'CP7': 'h2_undone',
}
OWNERS = {name: unit for unit, names in ROUTES.items() for name in names.split()}
REFERENCES = re.compile(r'\b(?:' + '|'.join(map(re.escape, OWNERS)) +
                        r'|native_\w+_acceptance|test_native_\w+|desktop_(?!vba\b)\w+)\b')


def classify(documents: dict[str, str]) -> dict:
    """List exact line references for all relevant tracked guides and records."""
    result = {}
    for name, text in documents.items():
        references = {}
        for line, row in enumerate(text.splitlines(), 1):
            for term in sorted(set(REFERENCES.findall(row))):
                info = references.setdefault(term, {'lines': []})
                if name not in HISTORICAL:
                    info['owner'] = OWNERS.get(term, 'K9-4')
                info['lines'].append(line)
        if name in HISTORICAL:
            result[name] = dict(status='historical', reason=HISTORICAL[name], references=references)
        elif references or name in GUIDES:
            owners = {item['owner'] for item in references.values()}
            if name in GUIDES:
                owners.add('K9-8')
            result[name] = dict(status='maintained', owners=sorted(owners), references=references)
    return result


def number(token: str) -> int:
    """Read numeric counts and the number words used by the documentation checks."""
    return int(token) if token.isdigit() else NUMBER_WORDS.index(token)


def claims(name: str, body: str, checks: list[str], core: list[str]) -> dict:
    """Extract the job IDs from the existing full and integration descriptions."""
    text = ' '.join(body.split())

    def section(pattern: str) -> tuple:
        """Require one unambiguous declaration per route."""
        matches = [m.groups() for m in re.finditer(pattern, text)]
        if len(matches) != 1:
            raise ValueError(f'{name}: missing or repeated job declaration')
        return matches[0]

    def names(part: str) -> list[str]:
        """Keep repeated entries visible."""
        return re.findall(r'`([\w-]+)`', part)

    for count in re.findall(r'\ball (\w+) workbook jobs\b', text):
        if number(count) != len(checks):
            raise ValueError(f'{name}: wrong full-route count')
    for count in re.findall(r'\bthe (\w+) core (?:workbook )?jobs\b', text):
        if number(count) != len(core):
            raise ValueError(f'{name}: wrong core count')

    if name == DESIGN:
        total, listing = section(r'The workflow has (\w+) workbook jobs: ([^.]+)\.')
        first, = section(r'runs the first (\w+), the core jobs')
        full = names(listing)
        active = full[:number(first)]
        skipped, = section(r'other (\w+) workbook jobs to be skipped')
        if number(skipped) != len(checks) - len(core):
            raise ValueError(f'{name}: wrong skipped count')
    else:
        first, listing = section(r'\b(?:the|The) (\w+) core (?:workbook )?jobs(?: \(|: )([^.]+)\.')
        total, repeated, extra = section(r'all (\w+)(?: workbook jobs \(|: )the (\w+) core jobs, ([^.)]+)')
        active = names(listing)
        full = active + names(extra)
        if number(repeated) != len(core):
            raise ValueError(f'{name}: wrong repeated core count')
    if (number(total) != len(checks) or number(first) != len(core) or sorted(full) != checks
            or sorted(active) != core):
        raise ValueError(f'{name}: documented checks or integration list changed')
    return dict(count=number(total), checks=full, core=active)


def job_inventory(workflow: str, documents: dict[str, str]) -> dict:
    """Compare the workflow, its aggregate and its three maintained lists."""
    jobs = yaml.load(workflow, Loader=UniqueLoader)['jobs']
    checks = sorted(set(jobs) - {'scope', 'workbook'})
    summary = jobs['workbook']
    scope = Scope('1' * 40, '2' * 40, 'integration')
    core = [job for job in checks if allowed(jobs[job]['if'], scope)]
    script = '\n'.join(step.get('run', '') for step in summary['steps'])
    counts = re.findall(r'\(\$jobs \| length\) == (\d+)', script)
    integration = script.partition('elif $route == "integration" then')[2].partition('then .value.result')[0]
    required = sorted(re.findall(r'\.key == "(\w+)"', integration))
    if sorted(summary['needs']) != sorted(['scope', *checks]) or counts != [str(len(checks))]:
        raise ValueError('Workbook summary dependency or check count mismatch')
    forbidden = ('engine_funding', 'engine_base_calc', 'engine_market_calc', 'engine_conversion_calc')
    if len(core) != 6 or required != core or any(job.startswith(forbidden) for job in core):
        raise ValueError('Integration allow-list and the six core job conditions must agree')
    guides = {name: claims(name, documents[name], checks, core) for name in GUIDES}
    return dict(checks=checks, core=core, count=len(checks), summary_core=required, guides=guides)


def document_inventory(root: Path) -> dict:
    """Collect the tracked Markdown and workflow from the caller's cutover tree."""
    tracked = subprocess.check_output(['git', 'ls-files', '-z', '*.md'], cwd=root, text=True)
    docs = {name: (root / name).read_text() for name in tracked.split('\0') if name}
    return dict(schema=1, entry_accepted=False, scanned=len(docs),
                jobs=job_inventory((root / WORKFLOW).read_text(), docs), documents=classify(docs),
                planned_records={name: reason for name, reason in HISTORICAL.items() if name not in docs})
