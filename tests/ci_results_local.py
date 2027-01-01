"""Check direct unittest and Node results in a Linux preview, including on replay.

These are the reviewed workflow commands, not a shell interpreter. Pin the
whole body before extracting invocations in order. A shell result gives no
test credit. The caller checks the exit status and retains the same log.
"""
from __future__ import annotations

import ast
from hashlib import sha256
from pathlib import Path
import re
from typing import Any

ENGINE = 'engine_base_calc'
DISPATCH = "Check the candidate's context, census and retired-sheet readers"
ENGINE_SHA = 'fdabe5104d392ac778e6fa9db41df4aeeec7fd212bc1e70ed2be5d2de66a766c'
PART_COUNTS = {
    'cutover': (1,), 'package': (22, 12, 9, 2), 'base': (2, 2), 'ledgers': (14,), 'conversion': (3, 1, 1),
    'market': (5, 4, 6, 4, 1, 1, 2), 'market-kernel': (18, 1), 'market-paths': (16, 1, 1, 10, 2),
    'recovery': (32, 1, 1, 13, 1),
    'reader-0': (2,), 'reader-1': (2,), 'reader-2': (2,), 'reader-3': (2,),
    'grid-0': (1, 1), 'grid-1': (1,), 'grid-2': (1,), 'grid-3': (1,),
}
NATIVE = ['logical-value-replaced-by-its-text-turns-stale', 'seventeen-digit-entry-makes-context-error',
          'pasted-17-digit-input-is-invalid', 'save-and-reopen-stays-current', 'second-workbook-open-and-active']

# Ordered discovery counts for the exact commands, including both direct script
# entry points and the isolated reference suite. Review changes to these pins
# with the corresponding workflow and tests. Never learn them from a run log.
STRUCTURE = 'structure_and_reports'
# This pinned check precedes the fresh workbook download in the structure job.
EARLY_NODE = (STRUCTURE, 'Test Gemini review outcomes')
NODE_COMMAND = 'node --test tests/gemini_review.test.mjs'
NODE_CASES = 'acd1b30765a5fedfd5248ff0fd7c00cd99a41375aaa126989a1d6c7db7dff3c8'
PUBLISHED = 'published_workbook_calc'
RELEASE = 'release_workbook'
STEPS: dict[tuple[str, str], tuple[str, tuple[int, ...], dict[str, str]]] = {
    (RELEASE, "Check each state's payroll rules"): (
        '00064f195c81a5e603f7a6fdfa643806c4bef3e8dda3d5d2c2b6d06e4e5e5a06', (3,), {}),
    (RELEASE, 'Price the representative scenarios and check the engine build'): (
        '687dada8c25407dd5af43afe34762895afbd617e05f5ee3c74556e3562ba5d09',
        (8, 2, 21, 13, 13, 10, 15, 22, 3, 29, 15, 25, 9, 33, 17, 31, 25, 30, 28, 22, 26, 34, 41, 23, 30, 36, 46, 20, 38, 6,
         10, 14, 12, 4, 15, 17, 13, 3, 16),
        {'ENGINE_PARITY_REQUIRE_CALC': '1'}),
    (RELEASE, "Check the six states' recorded baseline"): (
        '2d925c962fb2b49bb08eda08bd27fda1b7b2cac483834d0726edc2a904c4c2cc', (11,), {}),
    (PUBLISHED, 'Check first shortfall reporting in Calc'): (
        'ec95e4ecefecb78df0ebdbdf7e5d70d6e8727c4b408a9090117a96c9c8160db4', (4,), {}),
    (PUBLISHED, "Check the shared state table and the spouse's Marketplace start age in Calc"): (
        '68a1e4a6aa5441000d6ed88f0fd19eab3729396cca5ecfa5ca8a3a101238d539', (19, 4), {}),
    (PUBLISHED, 'Reconcile the one-year separate-return workbook in Calc'): (
        'ef4a54c69a139105aae91fffe880a6c81064f9bb3753be3bdf3469df39b6c1aa', (4,), {}),
    (PUBLISHED, 'Run the parity harness and the engine skeleton in Calc'): (
        '85e0ee154644576371f256e23b301c098d0288df0be69bbea69df36e6ae7bcd9', (55, 22, 2, 3, 12),
        {'ENGINE_PARITY_REQUIRE_CALC': '1'}),
    (STRUCTURE, 'Test workbook content privacy'): (
        'ebd65d92545fae0148198bb9440d52974582c29dca727070dcee6c43698ad22f', (19, 11, 1, 11, 10), {}),
    (STRUCTURE, 'Test workbook fixture and standalone script portability'): (
        '37c8d0da191510ad108dfb3413ec924933ae44b17713938472f4e1ff2f82b819', (15, 23, 12, 10, 15, 8), {}),
    (STRUCTURE, 'Run financial, report and runner tests'): (
        'c55d3f839c0c4999fbbd5a2c3c82cf589e008d40dda5c9974df683009724bf8b',
        (9, 171, 14, 10, 22, 14, 9, 41, 6, 6, 26, 7, 7, 171, 20, 10, 2, 20, 5, 17, 25, 20, 14, 32, 3, 8, 4, 8, 6), {}),
    (STRUCTURE, 'Lint the VBA port rules and test the engine packaging, skeleton and parity harness'): (
        'c1da675b3a571bbf199b01b8a99f9f04c8001c5ebbe4b374dc428cea32f70215',
        (39, 9, 30, 11, 4, 13, 7, 13, 33, 55, 36, 13, 1, 8, 15, 19, 43, 21, 9, 3, 7, 3, 3, 6, 6, 4, 8, 1, 6, 6,
         3, 4, 2, 4, 10, 15, 5, 3, 4, 9, 7, 7, 8, 3, 7, 6, 9, 4, 4, 5, 6, 32, 8, 13, 19, 35, 14, 18, 10, 1, 14, 11, 10,
         4, 6, 44, 6, 11, 7, 7, 10, 22, 5, 14, 145), {}),
}

# One-based discovery positions on the Linux structure runner without Calc.
# Require the actual progress marks too. A skip cannot move to another test.
NO_CALC = 'Calc is absent in structure'
SKIPS = {
    'test_excel_digits_record.py': ((5, 7), 'two private Excel receipts are absent'),
    'test_python_baseline.py': ((1,), 'market hex record is darwin-arm64 only'),
    'test_native_*.py': ((93,), 'AppleScript requires macOS'),
    'test_audit_cases.py': ((19,), NO_CALC),
    'test_engine_facts_export.py': ((20, 21, 22, 26), 'Calc and the full seeded mutant review are separate'),
    'test_engine_payroll_facts.py': ((8, 9), NO_CALC),
    'test_engine_fixture.py': ((27,), 'Linux distinguishes path case'),
    'test_engine_parity.py': (tuple(range(12, 25)), NO_CALC),
    'test_engine_facts_mac.py': ((11, 12), NO_CALC),
    'test_engine_funding_parity.py': (tuple(range(1, 15)), NO_CALC),
    'test_engine_funding_years.py': (tuple(range(14, 22)), NO_CALC),
    'test_engine_funding_mac.py': ((8,), NO_CALC),
    'test_nightly_parity_workflow.py': ((21,), 'planted Calc change runs in the host lane'),
    'check_*.py': ((13, 14, 18, *range(44, 53), *range(115, 119)),
                   'one live Calc check, and three modules that read the workflow with PyYAML, which the job lacks'),
}


# Nonverbose logs identify counts, not individual methods. Check the reviewed
# additions against the detached sources on execution and replay, without
# importing test modules into the verifier. The offline discovery test checks
# actual unittest selection and order for every invocation, including these.
REVIEWED = {
    ("test_market_b3_pilot", ""): (STRUCTURE, (
        "EvidenceControls.test_approved_phases",
        "EvidenceControls.test_changed_p1_at_final_read",
        "EvidenceControls.test_failed_or_ambiguous_receipts",
        "EvidenceControls.test_filtered_command_and_replay_inventory",
        "EvidenceControls.test_pair_even_when_filtered",
        "EvidenceControls.test_phase_arguments",
        "EvidenceControls.test_phase_binding",
        "EvidenceControls.test_phase_options_before_replay",
        "EvidenceControls.test_pin_every_context_and_value_kind",
        "EvidenceControls.test_receipt_types_and_recovery",
        "EvidenceControls.test_recheck_before_writing",
        "EvidenceControls.test_replay_never_requests_a_host",
        "PilotControls.test_complete_fixture_and_forbidden_tail",
        "PilotControls.test_contract",
        "PilotControls.test_full_aggregate",
        "PilotControls.test_half_cent_rank_uses_raw_numbers",
        "PilotControls.test_only_literal_canonical_plan",
        "PilotControls.test_producer_roots",
        "PilotControls.test_raw_tape",
        "PilotControls.test_reject_wrong_household",
        "PilotControls.test_stopped_attempts",
        "PilotControls.test_tape_years_and_prices",
    )),
    ("test_cutover_market_preview", "PreviewControls"): (STRUCTURE, (
        "PreviewControls.test_candidate_binding",
        "PreviewControls.test_complete_pair",
        "PreviewControls.test_missing_or_changed_request",
        "PreviewControls.test_ordered_tape",
        "PreviewControls.test_wrong_leg_or_counts",
    )),
    ("test_cutover_market_preview", "CandidateInCalc"): ("cutover", (
        "CandidateInCalc.test_original_and_observed_match",
    )),
    ("test_devloop_product_union", ""): (STRUCTURE, (
        "Inventory.test_offline_driver_requires_exact_disposable_instrumentation",
        "Inventory.test_reader_partition_cannot_move_two_valid_edits_between_groups",
        "Inventory.test_real_cold_inventory_and_21_plus_one_contingency",
        "Inventory.test_real_unittest_lifecycle_including_class_cleanup",
        "Inventory.test_same_count_substitution_order_or_missing_suite_refused",
        "Round.test_callbacks_require_success_after_start_and_clean_exit",
        "Round.test_complete_join_and_post_replay_mutation",
        "Round.test_external_reader_and_other_input_roots_are_pinned",
        "Round.test_lost_or_substituted_shown_evidence_refused",
        "Round.test_missing_wrong_or_reused_role_and_linked_profile",
        "Round.test_old_live_marker_and_oversized_focus_are_not_current_evidence",
        "Round.test_session_candidate_and_raw_file_drift",
        "Round.test_stale_or_interrupted_evidence_cannot_restart",
        "Round.test_synthetic_summary_cannot_reuse_an_unrelated_worker")),
    ("test_conversion_isolation", "Offline"): (STRUCTURE, (
        "Offline.test_conversion_call_tree_state", "Offline.test_disposable_harness",
        "Offline.test_independent_transport_and_false_greens", "Offline.test_state_drift_fails_by_name")),
    ("test_conversion_isolation", "InCalc"): ("conversion", (
        "InCalc.test_conversion_signed_tie_and_fresh_requests",)),
    ("test_engine_shown_verdict", ""): ("package", (
        "Offline.test_center_and_adjacent_cents", "Offline.test_driver_only_resolves_the_sheet_name",
        "Offline.test_every_repointed_reader_and_summary_must_agree",
        "Offline.test_following_receipt_must_replay_from_intact_inputs",
        "ShownVerdict.test_mutant_age_from_br", "ShownVerdict.test_short_plan",
        "ShownVerdict.test_sub_cent_unfunded", "ShownVerdict.test_subcent_then_larger_gap",
        "ShownVerdict.test_texas_example")),
    ("test_engine_chart_cache", ""): ("package", (
        "SummaryChartCache.test_only_the_series_caches_are_removed",
        "SummaryChartCache.test_unexpected_sources_are_refused")),
    ("test_engine_market_status", ""): ("market", (
        "Binding.test_candidate_replaces_the_decision_only",
        "Live.test_precedence_and_invalid_equal_value_edits",
        "Live.test_selected_trial_is_a_literal",
        "LiveMarketFreshness.test_displays_follow_edits_without_a_second_batch")),
    ("test_live_market", "RankReload"): ("market", ("RankReload.test_two_pair_rank_survives_save",)),
    ("test_engine_denominators", ""): ("recovery", (
        "DenominatorTransitions.test_edited_plan_withholds_both_undefined_results_and_recovers",)),
    ("test_engine_calendar", ""): ("recovery", ("CalendarRecovery.test_refuse_unrepresentable_cpi_and_restore",)),
}


def reviewed_cases(part: str, command: str) -> list[str]:
    """Bind each reviewed selector to the required methods and specific job or matrix arm."""
    match = re.fullmatch(r"python -m unittest discover -s tests -p '(test_\w+)[.]py'(?: -k (\w+))?", command)
    if not match or match.groups('') not in REVIEWED:
        return []
    module, selector = match.groups('')
    owner, expected = REVIEWED[module, selector]
    path = Path(__file__).with_name(module + '.py')
    source = ast.parse(path.read_text(encoding='utf-8'))
    methods = sorted(f'{cls.name}.{node.name}' for cls in source.body if isinstance(cls, ast.ClassDef)
                     for node in cls.body if isinstance(node, ast.FunctionDef)
                     and node.name.startswith('test_') and selector in f'{cls.name}.{node.name}')
    if owner != part or methods != list(expected) or any(
            isinstance(node, ast.FunctionDef) and node.name == 'load_tests' for node in source.body):
        raise ValueError(f'Unreviewed selector or case ownership for {module} in {part}.')
    return [f'{module}.{method}' for method in methods]


def _commands(job: str, part: str, step: dict[str, Any]) -> list[tuple[str, int]]:
    """Resolve one pinned shell body to the selected ordered unittest calls."""
    body, name = step['run'], step.get('name', '')
    digest = sha256(body.encode()).hexdigest()
    if job == ENGINE:
        env = {'PART': part, 'ENGINE_PARITY_REQUIRE_CALC': '1', 'ENGINE_MARKET_MUTANTS': '1'}
        if name != DISPATCH or part not in PART_COUNTS or digest != ENGINE_SHA or step.get('env') != env:
            raise ValueError(f'Unreviewed engine dispatch or environment for {part!r}')
        label = re.sub('-[0-3]$', '-*', part)
        body = body.split(f' {label})\n', 1)[1].split(';;', 1)[0]
        if label == 'grid-*' and part != 'grid-0':
            body = body.split('if [', 1)[0]
        counts = PART_COUNTS[part]
    elif (job, name) in STEPS:
        expected, counts, flags = STEPS[job, name]
        if part or digest != expected or step.get('env', {}) != flags:
            raise ValueError(f'Changed test commands or environment in {name}')
    else:
        if (part or re.search(r'unittest|tests/test_|test_engine_cutover', body)
                or body.strip() in ('', ':', 'true', 'exit 0')):
            raise ValueError(f'Unreviewed or empty test command in {name}')
        return []
    lines = body.replace('\\\n', ' ').splitlines()
    commands = [' '.join(line.split()) for line in lines if '-m unittest' in line or 'python tests/test_' in line]
    return list(zip(commands, counts, strict=True))


def _conversion_witnesses(text: str) -> list[str]:
    """Distinguish the two adjacent one-case commands despite buffered stdout."""
    lines = re.findall(r'^(?:alone[: ]|one-request[: ]|K8a isolation |\d+ live comparison checks,).*',
                       text, re.MULTILINE)
    expected = [r'alone: 3 inputs, 15074 matched by hex\.', r'alone alone elapsed \d+\.\d{2}s']
    for row in (1, 26, 53):
        expected.extend((r'one-request: 1 inputs, 195 matched by hex\.', rf'one-request {row} elapsed \d+\.\d{{2}}s'))
    expected.extend((
        re.escape('K8a isolation a018c52f56c917d7fe142c7739366522ca9a72b89563d02a03d583e1668d332a probe '
                  'e61ea233c31e6437a7ce2df01eea9509b9bcf89db1a6f57b78e0d3e12a8a80d2 census (225, 215). '
                  '56 standalone rows, signed-zero TX and SEPP, three first solves matched by hex.'),
        r'26 live comparison checks, 31460 detail slots, one base and one market batch in \d+\.\ds\.'))
    if len(lines) != len(expected) or not all(re.fullmatch(pattern, line)
                                               for pattern, line in zip(expected, lines, strict=True)):
        raise ValueError('Missing, reordered or wrong isolation or live comparison evidence.')
    return lines


# How many of the 62 live refusal edits each reader group runs.
READER_GROUPS = (16, 16, 15, 15)


def _witnesses(part: str, text: str) -> list[str]:
    """Check what the selected workers print, including the split of native tests."""
    expected: list[str] = []
    if part == 'cutover':
        expected = ['KS preview ks-single seed 2026 vary on: normal 5 pairs, 2 legs, 43 outcomes, '
                    '3 replays, 595823 positions per leg, ordered tape verified.']
    elif part.startswith('reader-'):
        n = int(part[-1])
        expected = [f'Reader group {n}: {READER_GROUPS[n]} edits and restores verified.']
    elif part.startswith('grid-'):
        n = int(part[-1])
        positions = list(range(n + 1, 14, 4))
        expected = [f'Partial worker {n}/4, limit {x}, households {positions}.' for x in (250000., 0.49, 0.)]
    elif part == 'recovery':
        expected = ['Excel evidence required separately for ' + ' '.join(NATIVE),
                    'Reader mapping only here. Four independent live groups are required.']
    observed = re.findall(r'(?:KS preview|Reader group |Partial worker |Excel evidence required separately for |'
                          r'Reader mapping only here\.).*', text)
    if observed != expected:
        raise ValueError(f'{part}: missing, extra or wrong worker or exclusion evidence: {observed}')
    if part == 'conversion':
        observed.extend(_conversion_witnesses(text))
    return observed


# The pinned commands use CPython 3.12's default non-verbose TextTestRunner.
FOOTER = re.compile(r'^-{70}\nRan ([1-9][0-9]*) (tests?) in [0-9]+\.[0-9]{3}s\n\n'
                    r'OK(?: \(skipped=([1-9][0-9]*)\))?\n', re.MULTILINE)


def _node_results(job: str, part: str, step: dict[str, Any], raw: bytes) -> dict[str, Any]:
    """Verify the reviewed Node 24 spec output against the detached case declarations."""
    if (job, step.get('name')) != EARLY_NODE or part or step['run'] != NODE_COMMAND or step.get('env', {}) != {}:
        raise ValueError('Unreviewed Node command, owner or environment.')
    source = Path(__file__).with_name('gemini_review.test.mjs').read_text(encoding='utf-8')
    cases = re.findall(r"^test\('([^'\n]+)', ", source, re.MULTILINE)
    count = len(cases)
    if count != 36 or len(set(cases)) != count or sha256('\n'.join(cases).encode()).hexdigest() != NODE_CASES:
        raise ValueError('Unreviewed Node case inventory.')

    # The log comes from a pipe on Linux. Require exactly one named pass per case,
    # followed by the complete summary, with only the elapsed times varying.
    lines = raw.decode('utf-8').split('\n')
    duration = r'(?:0|[1-9][0-9]*)(?:[.][0-9]+)?'
    summary = [f'ℹ tests {count}', 'ℹ suites 0', f'ℹ pass {count}', 'ℹ fail 0',
               'ℹ cancelled 0', 'ℹ skipped 0', 'ℹ todo 0']
    if (len(lines) != count + len(summary) + 2 or lines[-1] or lines[count:-2] != summary
            or not re.fullmatch('ℹ duration_ms ' + duration, lines[-2])):
        raise ValueError('Expected all 36 Node tests and one complete passing summary.')
    for name, line in zip(cases, lines[:count], strict=True):
        if not re.fullmatch('✔ ' + re.escape(name) + r' \(' + duration + r'ms\)', line):
            raise ValueError(f'Expected Node pass for {name!r}.')
    command = dict(command=NODE_COMMAND, reviewed_cases=cases, ran=count, passed=count,
                   failed=0, cancelled=0, skipped=0, todo=0, expected_failures=0)
    return dict(kind='node', log_sha256=sha256(raw).hexdigest(), commands=[command], ran=count,
                passed=count, skipped=0, expected_failures=0, excluded=[])


# The Linux pipe can flush this field census before its newline. An adjacent
# progress suffix belongs to this command only, and the census ends in a count.
FIELD_PREFIX = 'nonzero compared cells by new field: '
FIELD_CENSUS = '9e9100dcc8a5fba4eaaf1d482ddd83ed847120f4b4730eef0caca8c037ff030b'
LIMIT_MESSAGE = "Limit 0.0, 234 comparisons, 234 values: {'matched': 9, 'allowance differs': 30}"


def _interruption(key: str, text: str, following: list[str], position: int) -> bool:
    """Recognize a diagnostic sharing a progress line, including its required continuation."""
    if text == ('/venv/lib/python3.12/site-packages/openpyxl/reader/workbook.py:118: '
                'UserWarning: Print area cannot be set to Defined name: '
                "'Annual Detail'!$B$2:INDEX('Annual Detail'!$J$5:$J$131,MAX(1,Report_Data!$Q$2+1))."):
        return following[:1] == ['  warn(f"Print area cannot be set to Defined name: {defn.value}.")']
    if key == 'test_nightly_parity_workflow.py':
        return position == 3 and text == LIMIT_MESSAGE
    if key == 'test_conversion_matrix.py':
        return position == 7 and text == 'Starting texas-example at 0.'
    trace = 'ResourceWarning: Enable tracemalloc to get the object allocation traceback'
    if key == 'test_engine_parity.py' and re.fullmatch(
            r'/usr/lib/python3\.12/subprocess\.py:1127: ResourceWarning: subprocess [0-9]+ is still running', text):
        return following == ['  _warn("subprocess %s is still running" % self.pid,', trace]
    if key == 'test_engine_written_view.py' and re.fullmatch(
            r"/usr/lib/python3\.12/xml/etree/ElementTree\.py:\d+: ResourceWarning: unclosed file "
            r"<_io\.BufferedReader name='/tmp/job-[a-z0-9_]+/work/workbook/portfolioworkbench-model\.xlsm'>", text):
        return following == ['  self._parser.feed(data)', trace]
    return False


def _structure_marks(output: str, key: str) -> str:
    """Recover exact unittest order across reviewed interleaving in Linux structure logs."""
    marks = ''
    ended = False
    seen_census = False
    lines = output.split('\n')
    for i, line in enumerate(lines):
        if key == 'test_engine_written_view.py' and line.startswith(FIELD_PREFIX):
            prefix = line.rstrip('.')
            if seen_census or sha256(prefix.encode()).hexdigest() != FIELD_CENSUS:
                raise ValueError('Unexpected or repeated field census.')
            seen_census = True
            suffix = line[len(prefix):]
            if suffix:
                if suffix != '.......' or lines[i + 1:] != [''] or len(marks) != 28:
                    raise ValueError('Unexpected progress after field census.')
                marks += suffix
            continue
        match = re.match(r'[.sxuFE]+', line)
        if not match:
            continue
        rest = line[match.end():]
        if rest and not _interruption(key, rest, lines[i + 1:i + 3], len(marks) + len(match[0])):
            # Keep words such as "strata", but reject even a lone skip before a misplaced diagnostic.
            if '.' in match[0] or rest.startswith(('/', 'Limit ', 'Starting ', FIELD_PREFIX)):
                raise ValueError('Unexpected output attached to unittest progress.')
            continue
        if ended:
            raise ValueError('Unexpected second progress line.')
        marks += match[0]
        ended = not rest
    return marks


def check_results(job: str, part: str, step: dict[str, Any], log: Path) -> dict[str, Any]:
    """Reconstruct required results from a successful step's retained combined log."""
    raw = log.read_bytes()
    if (job, step.get('name')) == EARLY_NODE or re.search(r'(?m)^\s*node\s', step['run']):
        return _node_results(job, part, step, raw)
    required = _commands(job, part, step)
    report: dict[str, Any] = {'kind': 'unittest' if required else 'shell', 'log_sha256': sha256(raw).hexdigest(),
                              'commands': [], 'ran': 0, 'passed': 0, 'skipped': 0, 'expected_failures': 0,
                              'excluded': NATIVE.copy() if part == 'recovery' else []}
    if not required:
        return report
    text = raw.decode('utf-8').replace('\r\n', '\n')
    report['witnesses'] = _witnesses(part, text)
    matches = list(FOOTER.finditer(text))
    if len(matches) != len(required) or re.search(
            r'^(?:Ran \d+ tests?\b|OK\b|FAILED\b|NO TESTS RAN\b)', FOOTER.sub('', text), re.MULTILINE):
        raise ValueError(f'{job} {part}: expected exactly {len(required)} successful unittest summaries')
    start = 0
    for (command, count), match in zip(required, matches, strict=True):
        ran, noun, omitted = match.groups()
        pattern = re.search(r"-p '([^']+)'", command)
        key = pattern[1] if job == STRUCTURE and pattern else ''
        skips, reason = SKIPS.get(key, ((), ''))
        if (int(ran) != count or noun != ('test' if count == 1 else 'tests')
                or int(omitted or '0') != len(skips) or len(skips) >= count):
            raise ValueError(f'{command}: expected {count} tests, {len(skips)} skipped, saw {match.group().strip()}')
        output = text[start:match.start()]
        if part == 'cutover':
            # The paired comparison flushes its result immediately before unittest prints the dot.
            if output.split('\n')[-3:] != [*report['witnesses'], '.', ''] or match.end() != len(text):
                raise ValueError('Expected the Kansas comparison on its own line, one dot and the final footer.')
        # Calc methods can flush their own stdout between the progress dots.
        # Reconstruct the ordered mixed suites and the one buffered field census.
        if skips or key == 'test_engine_written_view.py' or (
                key == 'test_conversion_matrix.py' and command.endswith('-k Offline')):
            marks = ''.join('s' if i in skips else '.' for i in range(1, count + 1))
            valid = _structure_marks(output, key) == marks
        else:
            valid = (sum(len(x) for x in re.findall(r'^\.+', output, re.MULTILINE)) == count
                     and not re.search(r'^[.sxuFE]*[sxuFE][.sxuFE]*$', output, re.MULTILINE))
        if not valid:
            raise ValueError(f'{command}: progress disagrees with required tests and skipped positions {skips}')
        start = match.end()
        report['commands'].append({'command': command, 'reviewed_cases': reviewed_cases(part or job, command),
                                   'ran': count, 'passed': count - len(skips),
                                   'skipped': len(skips), 'expected_failures': 0,
                                   'skip_positions': list(skips), 'skip_reason': reason})
        report['ran'] += count
        report['skipped'] += len(skips)
    report['passed'] = report['ran'] - report['skipped']
    return report
