"""Check the recalculated market gate for phase and policy fixtures, without pricing a batch."""
from contextlib import closing
from pathlib import Path

from openpyxl import Workbook, load_workbook

from risk_engine import scenario
from risk_engine.generator import MASK
from risk_engine.market_layout import trial
import state_catalog
import state_filing
from state_policy import (MULTI_STATE_NATIVE_SCHEMA, WORKBOOK_STATE_POLICY_NATIVE_CONTEXT,
                          WORKBOOK_STATE_POLICY_NATIVE_SCHEMA, WORKBOOK_STATE_POLICY_NATIVE_SUFFIX)

V1 = 'retirement-risk-native-v1'
POLICY_FIXTURES = (V1, WORKBOOK_STATE_POLICY_NATIVE_SCHEMA)
RUNTIME = (MULTI_STATE_NATIVE_SCHEMA, state_filing.NATIVE_SCHEMA, state_catalog.NATIVE_SCHEMA)


def _policy_fixture(raw: Workbook, schema: str, record: str) -> None:
    """The two California fixtures still exercise the versioned policy marker and suffix."""
    explicit = scenario.validate_native_state_policy_format(raw, legacy_schema=V1)
    if explicit != (schema == WORKBOOK_STATE_POLICY_NATIVE_SCHEMA):
        raise ValueError('The native schema cache does not match the workbook.')
    if not record.startswith(WORKBOOK_STATE_POLICY_NATIVE_CONTEXT if explicit else 'native-risk-v1|'):
        raise ValueError('The calculated market assumption record is missing.')
    if explicit and not record.endswith(WORKBOOK_STATE_POLICY_NATIVE_SUFFIX):
        raise ValueError('The market assumption record does not contain the California policy.')


def read_market_context(path: Path) -> str:
    """Return the checked identity only. Callers need no bootstrap settings, date or prices."""
    with closing(load_workbook(path, read_only=True, data_only=True, keep_links=False)) as saved:
        data = saved['Risk_Data']
        schema = data['Z2'].value
        if schema not in (*POLICY_FIXTURES, *RUNTIME) or data['Z4'].value != 'Excel 1.0':
            raise ValueError('Build the native template before preparing its market results.')
        market = saved[scenario._market_controls(saved)]
        gate = market['AL3'].value
        if gate != 'OK':
            raise ValueError(gate or 'Review the market assumptions before building the template.')
        expected = 'none' if 'Engine_State' in saved.sheetnames else 'missing'
        if data['Z1'].value != expected:
            raise ValueError('Build from a fresh template with empty market result areas.')
        record = market['BB3'].value
        if not isinstance(record, str) or not record:
            raise ValueError('The calculated market assumption record is missing.')
        with closing(load_workbook(path, read_only=True, keep_links=False)) as raw:
            if schema in POLICY_FIXTURES:
                _policy_fixture(raw, schema, record)
            else:
                scenario._state_runtime_policy(
                    scenario._native_inputs(raw), saved, native_market=True,
                    with_state_filing=schema in (state_filing.NATIVE_SCHEMA, state_catalog.NATIVE_SCHEMA),
                    with_state_catalog=schema == state_catalog.NATIVE_SCHEMA)
        settings = saved['Risk_Settings']
        scenario._integer(settings['B29'].value, 'Risk_Settings!B29', 1, trial.CAPACITY)
        scenario._integer(settings['B30'].value, 'Risk_Settings!B30', 0, MASK)
        scenario._integer(saved['Inputs']['B4'].value, 'Inputs!B4', 1, 3)
        scenario._integer(saved['Inputs']['B53'].value, 'Inputs!B53', 1, 125)
        return record
