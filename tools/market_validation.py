"""Workbook market checks shared by the author and the saved scenario reader."""

import fund_layout
from filing_profile import PROFILE_ROW
import state_catalog
from risk_engine.generator import MASK as MAX_SEED
from state_filing import MAX_STRESS_END_AGE
from state_policy import CALIFORNIA_POLICY, FLORIDA_POLICY, WORKBOOK_JURISDICTION_ERROR, WORKBOOK_JURISDICTION_ROW

INSPECTION_HISTORY_ADDRESS = 'AL5'
BATCH_HISTORY_ADDRESS = 'AL6'
# The first row of the table of the log returns of the plan's funds.
MARKET_RETURN_ROW = 23
BATCH_HISTORY_HORIZON = f'MAX(Inputs!$B$53,{MAX_STRESS_END_AGE})'


# What the market check says while the plan has no year after the opening one, and what the published v1.7.0 workbook says.
LONGER_PLAN = ('Market risk needs a plan with at least one year after the opening year. '
               'Check Plan through age and any message on Plan Inputs.')
V1_LONGER_PLAN = 'Extend or correct the plan'


def asset_checks(*, with_funds: bool = True) -> list[str]:
    """The checks of the correlations and returns that ask to review the settings, for the ten funds of a plan or the five asset classes of v1.8.0 and earlier."""
    if not with_funds:
        return ['COUNT($AO$8:$AS$12)=25', 'SUM($AU$8:$AY$12)=25', 'COUNT($AR$18:$AS$22)=10']
    funds = fund_layout.PLAN_FUNDS
    first, last = MARKET_RETURN_ROW, MARKET_RETURN_ROW + funds - 1
    return [fund_layout.tables_whole(), f'COUNT($AR${first}:$AS${last})={2 * funds}']


def validation_formula(*, with_state_policy: bool = False, with_funds: bool = True) -> str:
    """Build the shared annual assumptions gate with optional state validation."""
    def number(row: int, condition: str) -> str:
        """Require a numeric setting before evaluating its bounds."""
        return f'IF(ISNUMBER(Risk_Settings!B{row}),{condition},FALSE())'

    checks = [
        number(5, 'AND(Risk_Settings!B5=INT(Risk_Settings!B5),Risk_Settings!B5>=0,Risk_Settings!B5<=125)'),
        *(number(row, f'AND(Risk_Settings!B{row}>=0,Risk_Settings!B{row}<=1)') for row in (6, 7, 8)),
        number(29, 'AND(Risk_Settings!B29=INT(Risk_Settings!B29),Risk_Settings!B29>=1,Risk_Settings!B29<=1000)'),
        number(30, f'AND(Risk_Settings!B30=INT(Risk_Settings!B30),Risk_Settings!B30>=0,Risk_Settings!B30<={MAX_SEED})'),
        number(31, 'Risk_Settings!B31>=0'),
        'OR(Risk_Settings!B9=1,Risk_Settings!B9=2)',
        'OR(Risk_Settings!B32=0,Risk_Settings!B32=1)',
        *asset_checks(with_funds=with_funds),
        'AND(COUNT(Risk_Settings!B14:B26)=13,MIN(Risk_Settings!B14:B26)>=-1)',
        'IF(Risk_Settings!B32=1,AND(COUNT(Risk_Settings!B33:B36)=4,Risk_Settings!B33>=0,'
        'Risk_Settings!B34>=0,Risk_Settings!B34<1,Risk_Settings!B35>-1,'
        'Risk_Settings!B35<=Inputs!B14,Risk_Settings!B36>=Inputs!B14),TRUE())',
    ]
    retirement_in_tests = f'MAX(Inputs!B53,{MAX_STRESS_END_AGE})>=MAX(Inputs!B10,Inputs!B8+1)'
    missing_budget = 'COUNT(INDEX(Inputs!D37:F37,1,Inputs!B4))<>1'
    validation = (f'IF(Inputs!B70<2,"{LONGER_PLAN}",'
                  f'IFERROR(IF(AND({retirement_in_tests},{missing_budget}),'
                  '"Enter retirement spending on Inputs for the longer market tests.",'
                  f'IF(AND({",".join(checks)}),"OK","Review risk assumptions")),"Review risk assumptions"))')
    if with_funds:
        # The funds' correlations are locked. A changed table that no set of returns could have is named by its sheet.
        funds = fund_layout.PLAN_FUNDS
        validation = f'IF(AND(Inputs!B70>1,COUNT($AO$8:$AX$17)<>{funds * funds}),"{fund_layout.DAMAGED}",{validation})'
    if with_state_policy:
        validation = f'IF(Inputs!B129="{WORKBOOK_JURISDICTION_ERROR}",Inputs!B129,{validation})'
    return '=' + validation


def filing_inspection_formula(*, with_state_policy: bool, with_irmaa_history: bool,
                              with_state_filing: bool = False, with_state_catalog: bool = False,
                              with_state_table: bool = False, trial_identity: bool = True, with_funds: bool = True) -> str:
    """Build the annual trial gate from the effective household and market inputs.

    ``with_state_table`` admits every state the shared state tax table lists.
    ``trial_identity`` compares the household profile and the state with the trial model's
    copies on ``Trial_Inputs``. The engine workbook's gate on ``Engine_State`` leaves both
    comparisons out: each copy is the input it would be compared with.
    ``with_funds`` is false for a workbook of v1.8.0 or earlier, whose plan has five asset classes.
    """
    selected = f'Inputs!$B${PROFILE_ROW}'
    profile = [f'OR(EXACT({selected},"Joint"),EXACT({selected},"Single"))']
    if trial_identity:
        profile.append(f'EXACT({selected},Trial_Inputs!$B${PROFILE_ROW})')
    matching = 'AND(' + ','.join(profile) + ')'
    annual_validation = validation_formula(with_state_policy=with_state_policy, with_funds=with_funds)[1:]
    if with_irmaa_history:
        annual_validation = f'IF({INSPECTION_HISTORY_ADDRESS}="OK",{annual_validation},{INSPECTION_HISTORY_ADDRESS})'
    household = f'IF(IFERROR({matching},FALSE()),{annual_validation},"Check household identity for the annual trial")'
    if with_state_filing:
        state = f'Inputs!$B${WORKBOOK_JURISDICTION_ROW}'
        policies = state_catalog.POLICIES if with_state_catalog else (CALIFORNIA_POLICY, FLORIDA_POLICY)
        known_states = 'OR(' + ','.join(f'EXACT({state},"{policy.jurisdiction}")' for policy in policies) + ')'
        if with_state_table:
            from state_tax_table import admitted

            known_states = admitted(state)
        listed = [known_states]
        if trial_identity:
            listed.append(f'EXACT({state},Trial_Inputs!$B${WORKBOOK_JURISDICTION_ROW})')
        state_matches = 'IFERROR(AND(' + ','.join(listed) + '),FALSE())'
        return (f'=IF(Inputs!B129<>"OK",Inputs!B129,IF({state_matches},{household},'
                '"Check state identity for the annual trial"))')
    return '=' + household
