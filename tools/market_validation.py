"""Workbook market checks shared by the author and the saved scenario reader."""

from filing_profile import PROFILE_ROW
import state_catalog
from state_filing import MAX_STRESS_END_AGE
from state_policy import CALIFORNIA_POLICY, FLORIDA_POLICY, WORKBOOK_JURISDICTION_ERROR, WORKBOOK_JURISDICTION_ROW

# Risk_Settings B30 carries an unsigned 32-bit seed.
MAX_SEED = 2**32 - 1
INSPECTION_HISTORY_ADDRESS = 'AL5'
BATCH_HISTORY_ADDRESS = 'AL6'
BATCH_HISTORY_HORIZON = f'MAX(Inputs!$B$53,{MAX_STRESS_END_AGE})'


def validation_formula(*, with_state_policy: bool = False) -> str:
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
        'COUNT($AO$8:$AS$12)=25', 'SUM($AU$8:$AY$12)=25', 'COUNT($AR$18:$AS$22)=10',
        'AND(COUNT(Risk_Settings!B14:B26)=13,MIN(Risk_Settings!B14:B26)>=-1)',
        'IF(Risk_Settings!B32=1,AND(COUNT(Risk_Settings!B33:B36)=4,Risk_Settings!B33>=0,'
        'Risk_Settings!B34>=0,Risk_Settings!B34<1,Risk_Settings!B35>-1,'
        'Risk_Settings!B35<=Inputs!B14,Risk_Settings!B36>=Inputs!B14),TRUE())',
    ]
    retirement_in_tests = f'MAX(Inputs!B53,{MAX_STRESS_END_AGE})>=MAX(Inputs!B10,Inputs!B8+1)'
    missing_budget = 'COUNT(INDEX(Inputs!D37:F37,1,Inputs!B4))<>1'
    validation = ('IF(Inputs!B70<2,"Extend or correct the plan",'
                  f'IFERROR(IF(AND({retirement_in_tests},{missing_budget}),'
                  '"Enter retirement spending on Inputs for the longer market tests.",'
                  f'IF(AND({",".join(checks)}),"OK","Review risk assumptions")),"Review risk assumptions"))')
    if with_state_policy:
        validation = f'IF(Inputs!B129="{WORKBOOK_JURISDICTION_ERROR}",Inputs!B129,{validation})'
    return '=' + validation


def filing_inspection_formula(*, with_state_policy: bool, with_irmaa_history: bool,
                              with_state_filing: bool = False, with_state_catalog: bool = False,
                              with_state_table: bool = False) -> str:
    """Build the annual trial gate from the effective household and market inputs.

    ``with_state_table`` admits every state the shared state tax table lists.
    """
    selected = f'Inputs!$B${PROFILE_ROW}'
    cloned = f'Trial_Inputs!$B${PROFILE_ROW}'
    matching = (f'AND(OR(EXACT({selected},"Joint"),EXACT({selected},"Single")),'
                f'EXACT({selected},{cloned}))')
    annual_validation = validation_formula(with_state_policy=with_state_policy)[1:]
    if with_irmaa_history:
        annual_validation = f'IF({INSPECTION_HISTORY_ADDRESS}="OK",{annual_validation},{INSPECTION_HISTORY_ADDRESS})'
    household = f'IF(IFERROR({matching},FALSE()),{annual_validation},"Check household identity for the annual trial")'
    if with_state_filing:
        state = f'Inputs!$B${WORKBOOK_JURISDICTION_ROW}'
        trial_state = f'Trial_Inputs!$B${WORKBOOK_JURISDICTION_ROW}'
        policies = state_catalog.POLICIES if with_state_catalog else (CALIFORNIA_POLICY, FLORIDA_POLICY)
        known_states = 'OR(' + ','.join(f'EXACT({state},"{policy.jurisdiction}")' for policy in policies) + ')'
        if with_state_table:
            from state_tax_table import admitted

            known_states = admitted(state)
        state_matches = f'IFERROR(AND({known_states},EXACT({state},{trial_state})),FALSE())'
        return (f'=IF(Inputs!B129<>"OK",Inputs!B129,IF({state_matches},{household},'
                '"Check state identity for the annual trial"))')
    return '=' + household
