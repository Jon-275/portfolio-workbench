"""Require an exact combined policy layout before reading a native workbook."""

import unittest

from openpyxl import Workbook

import fund_layout
import state_filing
from filing_profile import HOUSEHOLD_LABEL, PROFILE_ROW
from filing_risk_identity import FILING_SELECTOR_FORMULAS, WORKBOOK_FILING_SCHEMA_LABEL
import irmaa_history
from market_validation import LONGER_PLAN, V1_LONGER_PLAN, validation_formula
from native_risk import BATCH_HISTORY_HORIZON, filing_inspection_formula
from risk_engine.scenario import ScenarioError, validate_state_filing_layout, validate_state_runtime_layout
from state_policy import (
    CALIFORNIA_POLICY, FLORIDA_POLICY, PUBLISHED_STATE_POLICY_SELECTOR_FORMULA, WORKBOOK_FLORIDA_POLICY_VERSION_LABEL,
    WORKBOOK_JURISDICTION_LABEL, WORKBOOK_STATE_POLICY_SELECTOR_FORMULA, WORKBOOK_STATE_POLICY_TABLE_LABELS,
)


def workbook(state: str, profile: str) -> Workbook:
    """Author only the layout that the read-only guard needs."""
    raw = Workbook()
    inputs = raw.active
    inputs.title = 'Inputs'
    tax = raw.create_sheet('Tax_Tables')
    market = raw.create_sheet('Market_Paths')
    raw.create_sheet('Risk_Data')['Z2'] = state_filing.NATIVE_SCHEMA
    raw.create_sheet('Projection')['CH4'] = HOUSEHOLD_LABEL
    raw.create_sheet(fund_layout.ASSET_SHEET)[fund_layout.MARKER] = fund_layout.MARKER_TEXT
    inputs['B4'] = 1
    inputs['A136'] = WORKBOOK_JURISDICTION_LABEL
    inputs['B136'] = '=' + WORKBOOK_STATE_POLICY_SELECTOR_FORMULA
    inputs['D136'] = state
    inputs['B128'] = '=IF(EXACT(Inputs!$B$136,"CA"),INDEX($D128:$F128,1,$B$4),0)'
    inputs[f'A{PROFILE_ROW}'] = state_filing.PROFILE_LABEL
    inputs[f'D{PROFILE_ROW}'] = profile
    for row, formula in FILING_SELECTOR_FORMULAS:
        inputs[f'B{row}'] = formula
    inputs['A142'] = irmaa_history.HISTORY_LABEL
    inputs['B142'] = irmaa_history.workbook_status_formula(end_age='$B$53')
    for address, value in (
        *WORKBOOK_STATE_POLICY_TABLE_LABELS, ('B266', 'workbook-state-policy-v2'),
        ('B267', CALIFORNIA_POLICY.version),
        ('A268', WORKBOOK_FILING_SCHEMA_LABEL), ('B268', state_filing.FILING_SCHEMA),
        ('A269', WORKBOOK_FLORIDA_POLICY_VERSION_LABEL), ('B269', FLORIDA_POLICY.version),
    ):
        tax[address] = value
    market['AL3'] = state_filing.BATCH_STATUS_FORMULA
    market['AL4'] = filing_inspection_formula(with_state_policy=True, with_irmaa_history=True, with_state_filing=True)
    market['AL5'] = irmaa_history.workbook_status_formula(end_age='$F$3', prefix='Inputs!')
    market['AL6'] = irmaa_history.workbook_status_formula(end_age=BATCH_HISTORY_HORIZON, prefix='Inputs!')
    market['BB3'] = f'="{state_filing.NATIVE_CONTEXT}"&BD5&BD6'
    return raw


def publish(raw: Workbook, home: str) -> None:
    """Give a layout the trial model of the published v1.7.0 workbook, with that release's state, gate, asset and past-return texts."""
    raw.create_sheet('Trial_Inputs')
    funds, classes = (validation_formula(with_state_policy=True, with_funds=held)[1:] for held in (True, False))
    raw[fund_layout.ASSET_SHEET][fund_layout.MARKER] = fund_layout.CLASS_MARKER_TEXT
    raw[home]['AL4'] = raw[home]['AL4'].value.replace(funds, classes).replace(LONGER_PLAN, V1_LONGER_PLAN)
    raw['Inputs']['B136'] = '=' + PUBLISHED_STATE_POLICY_SELECTOR_FORMULA
    raw['Inputs']['B142'] = irmaa_history.workbook_status_formula(end_age='$B$53', published=True)
    for address, end_age in (('AL5', '$F$3'), ('AL6', BATCH_HISTORY_HORIZON)):
        raw[home][address] = irmaa_history.workbook_status_formula(end_age=end_age, prefix='Inputs!', published=True)


class StateFilingLayoutTests(unittest.TestCase):
    def test_all_four_combinations_use_the_combined_admission(self) -> None:
        """Leave the earlier v4 parser unable to open combined books."""
        for jurisdiction, policy in (('CA', CALIFORNIA_POLICY), ('FL', FLORIDA_POLICY)):
            for profile in ('Joint', 'Single'):
                with self.subTest(state=jurisdiction, profile=profile):
                    raw = workbook(jurisdiction, profile)
                    self.assertIs(validate_state_filing_layout(raw), policy)
                    with self.assertRaises(ScenarioError):
                        validate_state_runtime_layout(raw)

    def test_the_gate_without_the_trial_copies_needs_a_workbook_without_the_trial_model(self) -> None:
        """A workbook with a Trial_Inputs sheet must compare the profile and the state with their copies there."""
        options = dict(with_state_policy=True, with_irmaa_history=True, with_state_filing=True)
        short = filing_inspection_formula(**options, trial_identity=False)
        full = filing_inspection_formula(**options)
        self.assertNotEqual(short, full)
        self.assertEqual((short.count('Trial_Inputs'), full.count('Trial_Inputs')), (0, 2))
        # The draft the engine build starts from: the block on Market_Paths, and no trial model.
        raw = workbook('FL', 'Single')
        raw['Market_Paths']['AL4'] = short
        self.assertIs(validate_state_filing_layout(raw), FLORIDA_POLICY)
        # The published v1.7.0 layout has the trial model, so the shorter gate is not its gate.
        publish(raw, 'Market_Paths')
        with self.assertRaisesRegex(ScenarioError, 'Market_Paths!AL4'):
            validate_state_filing_layout(raw)
        # Nor is the full gate in this release's words (cp6-u2).
        self.assertIn(LONGER_PLAN, full)
        raw['Market_Paths']['AL4'] = full
        with self.assertRaisesRegex(ScenarioError, 'Market_Paths!AL4'):
            validate_state_filing_layout(raw)
        # Nor is a gate for ten funds, because its plan has five asset classes.
        raw['Market_Paths']['AL4'] = full.replace(LONGER_PLAN, V1_LONGER_PLAN)
        with self.assertRaisesRegex(ScenarioError, 'Market_Paths!AL4'):
            validate_state_filing_layout(raw)
        raw['Market_Paths']['AL4'] = filing_inspection_formula(**options, with_funds=False).replace(LONGER_PLAN, V1_LONGER_PLAN)
        self.assertIs(validate_state_filing_layout(raw), FLORIDA_POLICY)
        # An engine workbook has no trial model: its gate is the shorter one, on Engine_State.
        engine = workbook('FL', 'Single')
        engine['Market_Paths'].title = 'Engine_State'
        with self.assertRaisesRegex(ScenarioError, 'Engine_State!AL4'):
            validate_state_filing_layout(engine)
        engine['Engine_State']['AL4'] = short
        self.assertIs(validate_state_filing_layout(engine), FLORIDA_POLICY)
        publish(engine, 'Engine_State')
        with self.assertRaisesRegex(ScenarioError, 'Engine_State!AL4'):
            validate_state_filing_layout(engine)

    def test_each_layout_takes_its_own_state_selection_only(self) -> None:
        """A build holds the active state bare and the published v1.7.0 layout holds it in IFERROR: neither takes the other's text."""
        bare, published = ('=' + text for text in (WORKBOOK_STATE_POLICY_SELECTOR_FORMULA, PUBLISHED_STATE_POLICY_SELECTOR_FORMULA))
        self.assertEqual(published, f'=IFERROR({bare[1:]},"")')
        # A workbook without the trial model is a build, or the draft a build starts from.
        build = workbook('FL', 'Single')
        self.assertEqual(build['Inputs']['B136'].value, bare)
        self.assertIs(validate_state_filing_layout(build), FLORIDA_POLICY)
        build['Inputs']['B136'] = published
        with self.assertRaisesRegex(ScenarioError, 'Inputs!B136: expected the authored selection formula'):
            validate_state_filing_layout(build)
        # A workbook with the trial model is the published v1.7.0 layout.
        publish(build, 'Market_Paths')
        self.assertIs(validate_state_filing_layout(build), FLORIDA_POLICY)
        # Its past-return checks ask nothing of yearly budgets, so this release's text is not its own.
        current = irmaa_history.workbook_status_formula(end_age='$F$3', prefix='Inputs!')
        build['Market_Paths']['AL5'], older = current, build['Market_Paths']['AL5'].value
        self.assertNotEqual(older, current)
        with self.assertRaisesRegex(ScenarioError, 'Market_Paths!AL5'):
            validate_state_filing_layout(build)
        build['Market_Paths']['AL5'] = older
        build['Inputs']['B136'] = bare
        with self.assertRaisesRegex(ScenarioError, 'Inputs!B136: expected the authored selection formula'):
            validate_state_filing_layout(build)

    def test_rejects_removed_policy_and_substituted_selectors(self) -> None:
        """Reject stale contracts before trusting an Excel calculation."""
        for sheet, address, value in (
            ('Tax_Tables', 'B268', 'workbook-filing-profile-v1'),
            ('Tax_Tables', 'B269', None),
            ('Inputs', 'D136', 'fl'),
            ('Inputs', 'D137', '="Single"'),
            ('Inputs', 'B139', '="Single"'),
            ('Market_Paths', 'AL3', '="OK"'),
            ('Market_Paths', 'AL6', '="OK"'),
            ('Market_Paths', 'BB3', '="native-risk-v4|"&BD5&BD6'),
        ):
            with self.subTest(sheet=sheet, cell=address):
                raw = workbook('FL', 'Single')
                raw[sheet][address] = value
                with self.assertRaisesRegex(ScenarioError, f'{sheet}!{address}'):
                    validate_state_filing_layout(raw)
