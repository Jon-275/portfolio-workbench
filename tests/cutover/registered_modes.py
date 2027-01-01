"""Read the pre-cutover mode registrations. No workbook, test execution or parity credit."""
from __future__ import annotations

import ast
from hashlib import sha256
import json
from pathlib import Path
import re
from typing import Any

import ci_job_local as jobs
import ci_results_local as results
import nightly_parity as nightly
import parity_fields as fields

# Reviewed CP3 nightly inventory. The digest covers counts and limits, but not callback identities.
# Moved with cutover unit K9-4: the report suite pinned fewer formulas once the trial model was gone. Moved
# again with unit K9-5: that suite, report-equivalence, retired with the formula model it recalculated.
# Moved with task cp4-l2a: the base-plan suite reads 64 more ledger columns of each plan.
# And with cp4-l1b: three suites read 12 more input rows of each plan, and the reader has two more probes.
# And with cp4-l2b: the reader has one more probe.
# And with cp5-h7-a: one more probe, 12 more refusals of the facts, and the source figures in what each plan reads.
# And with cp5-h1-3: 8 more refusals of the facts, and one more probe.
# And with cp5-h1-4: 11 more refusals of the facts, and the two exempt amounts of each year.
# And with cp5-h1-5: one more constructed year in the nightly quote.
# And with cp5-m1: the senior deduction's two places in every quote, in the quote and conversion counts, and
# the ledger suite counted again: it still had the values of the tree before CP5.
# And with cp6-u2: the reader has one more probe, so two more values are compared.
# And with the tab cleanup: ten ledger columns fewer in the ledger suite and in the base-plan suite,
# and in the facts suite no yearly sum of the older surcharge table and none of its cells.
# And with the fund plan: each plan reads five more figures, for the funds after the first five.
REGISTRY = '0728a48934c2f754938f1d0d386db5e9e7a95518803f911b315ee8804a6f1a23'
KERNEL = ('test_the_kernel_base_plan_equals_python',
          'test_the_kernel_every_year_posts_one_transaction_and_balances_close',
          'test_the_kernel_a_path_that_cannot_post_returns_needs_review')
LEGACY = 'test_legacy_paths_hint_is_never_a_successful_review'
MARKET = ('exact', 'draws', 'words', 'record', 'full')


def _kernel(root: Path) -> dict[str, Any]:
    """Keep the positive kernel methods separate from the old unsupported paths request."""
    source = (root / 'tests/test_engine_kernel_parity.py').read_text(encoding='utf-8')
    tree = ast.parse(source)
    owner, = [n for n in tree.body if isinstance(n, ast.ClassDef) and n.name == 'KernelInLibreOffice']
    expected = {
        KERNEL[0]: "self.checked_base('base')",
        KERNEL[1]: "counts = self.checked_base('audit')",
        KERNEL[2]: 'self.assertEqual(compared, 5365)',
        LEGACY: "self.assertEqual(outcome.detail, 'Error 20702: Parity mode paths is not built yet.')",
    }
    if owner.decorator_list or nightly.LEDGER_TESTS != KERNEL:
        raise ValueError('Changed kernel test ownership.')
    for name, statement in expected.items():
        method, = [n for n in owner.body if isinstance(n, ast.FunctionDef) and n.name == name]
        body = [ast.unparse(node) for node in method.body]
        if method.decorator_list or statement not in body:
            raise ValueError(f'Changed kernel witness: {name}')
        if name in KERNEL[:2] and body[0] != statement:
            raise ValueError(f'The ledger check must run first: {name}')
        if name == KERNEL[2]:
            attempt = method.body[0]
            if (len(body) != 2 or not isinstance(attempt, ast.Try)
                    or [ast.unparse(n) for n in attempt.body] != ['compared = kernel_review.run(self.profile)']
                    or attempt.orelse or attempt.finalbody or len(attempt.handlers) != 1
                    or not isinstance(attempt.handlers[0].body[-1], ast.Raise)):
                raise ValueError('Missing live review call or hidden host failure.')
        if name == LEGACY and ("self.assertEqual(outcome.status, 'failed')" not in body or
                              not body[0].startswith("outcome = self.run_mode('paths',")):
            raise ValueError('The legacy paths request must be refused.')
    return {'paths': {'error': 20702, 'test': 'test_engine_kernel_parity.KernelInLibreOffice.' + LEGACY,
                      'replacement_coverage': ['kernel', 'market-paths', 'full', 'pairs']}}


def _nightly() -> dict[str, Any]:
    """Reject absent, redirected, placeholder or known-failing adapters before inventorying suites."""
    registry = nightly.REGISTRY
    suites = {entry.id: entry for entry in registry}
    expected = {'kernel': nightly.kernel_checks, 'words': nightly.words, 'full': nightly.market_full_batch,
                'pairs': nightly.market_pairs, 'conversion': nightly.conversion}
    if (nightly.SCHEMA_VERSION != 1 or nightly.registry_digest(registry) != REGISTRY
            or len(suites) != len(registry) or any(not callable(s.run) or s.known_failures for s in registry)
            or any(name not in suites or suites[name].run is not callback for name, callback in expected.items())):
        raise ValueError('Changed CP3 nightly registration.')
    return {'registry': REGISTRY, 'shards': sum(s.shards for s in registry),
            'suites': {s.id: {'shards': s.shards, 'unit': s.unit, 'adapter': s.run.__name__}
                       for s in registry if s.run is not None},
            'kernel_tests': ['test_engine_kernel_parity.KernelInLibreOffice.' + name for name in KERNEL]}


def _workflow() -> dict[str, Any]:
    """Read the existing reviewed workflow body and command pins without invoking a shell."""
    workflow = jobs.read()
    routes = {}
    for job in (results.PUBLISHED, results.ENGINE):
        config = workflow['jobs'][job]
        stamp = sha256(json.dumps(config, sort_keys=True, separators=(',', ':')).encode()).hexdigest()
        if stamp != jobs.JOB_PINS[job]:
            raise ValueError(f'Unreviewed workflow registration: {job}')
        if job == results.PUBLISHED:
            label = 'Run the parity harness and the engine skeleton in Calc'
            parts = ('',)
        else:
            label = results.DISPATCH
            parts = ('conversion', 'market', 'market-kernel', 'market-paths')
            if tuple(config['strategy']['matrix']['part']) != jobs.PARTS:
                raise ValueError('Changed candidate matrix ownership.')
        step, = [row for row in config['steps'] if row.get('name') == label]
        for part in parts:
            selected = dict(step, env=jobs.environment(step['env'], part))
            commands = results._commands(job, part, selected)
            if part == '':
                commands = [c for c in commands if "'test_engine_kernel_parity.py'" in c[0]]
            if not commands:
                raise ValueError(f'Missing registration in {job} {part}')
            routes[part or 'kernel'] = {'job': job, 'job_sha256': stamp, 'step': label,
                                        'commands': [{'command': c, 'count': n} for c, n in commands]}
    return routes


def _schemas(root: Path) -> dict[str, Any]:
    """Match each ordered list to its VBA manifest guard. Ledger and walk have independent routes."""
    harness = root / 'tools/vba/harness'
    texts = {module: (harness / f'Parity{module}.bas').read_text(encoding='ascii')
             for module in ('Harness', 'Funding', 'Market', 'Conversion')}
    if set(fields.MARKET_MODES) != {'hostmath', *MARKET}:
        raise ValueError('Unreviewed market modes.')
    sources = {
        'base': ('Funding', 'BASE_DIGEST', fields.FIELDS),
        'audit': ('Funding', 'BASE_DIGEST', fields.FIELDS),
        'facts': ('Harness', 'FACT_FIELDS_DIGEST', fields.FACT_FIELDS),
        'quote': ('Harness', 'QUOTE_FIELDS_DIGEST', fields.QUOTE_FIELDS),
        'policy': ('Harness', 'POLICY_FIELDS_DIGEST', fields.POLICY_FIELDS),
        'legal': ('Funding', 'PROBE_FIELDS_DIGEST', fields.PROBE_FIELDS),
        'conversion': ('Conversion', 'CV_SCHEMA', fields.CONVERSION_FIELDS),
        **{name: ('Funding', 'WALK_FIELDS_DIGEST', fields.WALK_FIELDS) for name in ('walk', 'funding', 'table')},
        **{name: ('Market', name.upper() + '_FIELDS_DIGEST', fields.MARKET_MODES[name]) for name in MARKET},
    }
    schema = {}
    for name, (module, constant, names) in sources.items():
        if (not names or names == fields.STUB_FIELDS or (names == fields.FIELDS) != (name in ('base', 'audit'))
                or (name != 'walk' and fields.mode_fields(name) != names)):
            raise ValueError(f'Missing or default field registration: {name}')
        digest = fields.fields_digest(names)
        if re.findall(rf'^Private Const {constant} As String = "([^"]*)"$', texts[module], re.M) != [digest]:
            raise ValueError(f'Unmatched VBA field digest: {name}')
        schema[name] = {'count': len(names), 'sha256': digest}
    # The ledger guard is an inline digest. mode_fields('ledger') would supply generic base fields.
    ledger = fields.fields_digest(fields.LEDGER_FIELDS)
    if (fields.LEDGER_MODES != ('ledger',) or
            texts['Funding'].count(f'If carried <> "{ledger}" Then Refuse "Wrong ledger fields."') != 1):
        raise ValueError('Missing written view registration.')
    schema['written_view'] = {'count': len(fields.LEDGER_FIELDS), 'sha256': ledger}
    return schema


def registered_modes(root: Path) -> dict[str, Any]:
    """Return static registration evidence for one checkout or refuse any unverified component."""
    root = root.resolve(strict=True)
    for module in (jobs, results, nightly, fields):
        if Path(module.__file__).resolve() != root / 'tests' / (module.__name__ + '.py'):
            raise ValueError('Mode inventory imports must come from the selected checkout.')
    return {'legacy': _kernel(root), 'nightly': _nightly(), 'fields': _schemas(root), 'workflow': _workflow()}
