"""Author the market risk settings, the market identity block and the sheets that hold saved market results.

The trial model that priced one market path at a time in worksheet formulas is gone (cutover unit
K9-4): the engine prices every path. What is authored here is what the engine workbook keeps. The
market identity block (the readiness checks, the stress end age and the correlation and return
parameters they read) is authored on ``MARKET``, a staging sheet of the draft. The engine build
moves the block to ``Engine_State`` at the same addresses and drops the sheet.
"""
import fund_layout
import irmaa_history
import state_catalog
import state_filing
from types import ModuleType

from openpyxl import Workbook
from openpyxl.utils.cell import get_column_letter as L
from filing_profile import MARKET_DISABLED_REASON
from market_validation import (
    MARKET_RETURN_ROW,
    BATCH_HISTORY_ADDRESS, BATCH_HISTORY_HORIZON, INSPECTION_HISTORY_ADDRESS,
    filing_inspection_formula, validation_formula as _validation,
)
from state_policy import MULTI_STATE_NATIVE_SCHEMA, MULTI_STATE_PREVIEW_MARKET_DISABLED

import native_capture
import native_results
import native_funding_paths

TRIAL = 'Risk_Trials'
MARKET = 'Market_Paths'
NATIVE_SHEETS = (TRIAL, MARKET)
# The stress end age the readiness checks read: the plan's own end age. The longer stress tests
# are covered by the full-batch history check, which reads its own horizon.
END_AGE = '=MAX(Inputs!B53,0)'


def _settings(m: ModuleType) -> None:
    """Author the market simulation settings on Risk_Settings."""
    m.put('Risk_Settings', 'A28', 'Market simulation', 'detail_band')
    settings = (
        (29, 'Paired market paths', 1000, 'Enter 1 to 1,000. Use 100 while editing and 1,000 for the final report.', 'input'),
        (30, 'Random seed', 2026, 'A whole number from 0 to 4,294,967,295. Keep it fixed to compare plans.', 'input'),
        (31, 'Market variation multiplier', 1, '1 uses the asset volatility assumptions. 0 repeats the expected returns.', 'decimal_input'),
        (32, 'Vary annual inflation?', 0, '0 = expected inflation only. 1 = annual variation around that expectation.', 'input'),
        (33, 'Long-run inflation variation', .015, 'Illustrative annual standard deviation: 1.5 percentage points.', 'percent_input'),
        (34, 'Inflation persistence', .5, 'The share of the prior year’s inflation difference carried into the next year.', 'percent_input'),
        (35, 'Lowest annual inflation', -.02, 'Lower bound for the variable-inflation option.', 'percent_input'),
        (36, 'Highest annual inflation', .10, 'Upper bound for the variable-inflation option.', 'percent_input'),
    )
    for row,label,value,note,style in settings:
        for column, item, kind in (('A',label,'label'),('B',value,style),('C',note,'report_caption')):
            m.put('Risk_Settings',f'{column}{row}',item,kind)
    m.put('Risk_Settings','A38','Refresh market risk','report_section')
    m.put('Risk_Settings','A39','Use Run market risk on Summary after changing the plan or risk settings.','report_body')
    m.put('Risk_Settings','A40','The success rate depends on these assumptions. It is not a forecast or guarantee.','report_caption')
    m.put('Risk_Settings','A42','Last run status','report_section')
    m.put('Risk_Settings','A43','=IF(Risk_Data!Z6="","No completed workbook run",Risk_Data!Z6)','report_body')
    m.put('Risk_Settings','A44','=IF(Market_Paths!AL3<>"OK",Market_Paths!AL3,IF(Risk_Data!Z9="","",Risk_Data!Z9))','report_caption')


def _readiness(m: ModuleType, *, with_state_policy: bool = False,
               with_single_native_profile: bool = False, with_irmaa_history: bool = False,
               with_filing_identity: bool = False, with_filing_candidate: bool = False,
               with_multi_state_pilot: bool = False, with_state_filing_preview: bool = False,
               with_state_filing_runtime: bool = False, with_state_catalog: bool = False) -> None:
    """Author the stress end age and the applicable market input checks."""
    put = lambda a,v,s=None:m.put(MARKET,a,v,s)
    put('F3', END_AGE, 'whole')
    put('AK3','Risk assumptions','label')
    if with_single_native_profile:
        with_state_filing = with_state_filing_preview or with_state_filing_runtime
        batch_status = '=IF(AL6="OK",AL4,AL6)' if with_filing_candidate else MARKET_DISABLED_REASON
        if with_state_filing_preview:
            batch_status = (state_catalog.PREVIEW_MARKET_DISABLED if with_state_catalog
                            else state_filing.PREVIEW_MARKET_DISABLED)
        elif with_state_filing_runtime:
            batch_status = state_filing.BATCH_STATUS_FORMULA
        put('AL3', batch_status, 'report_caption')
        put('AK4', 'Annual trial verification', 'label')
        if with_irmaa_history:
            put('AK5', 'Trial Medicare return history', 'label')
            put(INSPECTION_HISTORY_ADDRESS, irmaa_history.workbook_status_formula(end_age='$F$3', prefix='Inputs!'),
                'report_caption')
            if with_filing_identity or with_state_filing:
                put('AK6', 'Full-batch Medicare return history', 'label')
                put(BATCH_HISTORY_ADDRESS,
                    irmaa_history.workbook_status_formula(end_age=BATCH_HISTORY_HORIZON, prefix='Inputs!'),
                    'report_caption')
        # Every catalog uses the table. The gate compares nothing with a trial model's copies: there are none.
        put('AL4', filing_inspection_formula(with_state_policy=with_state_policy, with_irmaa_history=with_irmaa_history,
                                            with_state_filing=with_state_filing, with_state_catalog=with_state_catalog,
                                            with_state_table=with_state_catalog, trial_identity=False),
            'report_caption')
    elif with_multi_state_pilot:
        put('AL3', MULTI_STATE_PREVIEW_MARKET_DISABLED, 'report_caption')
        put('AK4', 'Annual trial verification', 'label')
        put('AL4', _validation(with_state_policy=True), 'report_caption')
    else:
        put('AL3', _validation(with_state_policy=with_state_policy), 'report_caption')
    _correlation(m)


def _correlation(m: ModuleType) -> None:
    """Author the correlation calculation and the annual return parameters of the plan's funds in the identity block.

    An empty row of the plan has no correlation with any other. ``Asset_Allocation`` checks the correlations themselves.
    """
    put = lambda a,v,s=None:m.put(MARKET,a,v,s)
    funds, sheet, used = fund_layout.PLAN_FUNDS, fund_layout.ASSET_SHEET, fund_layout.PLAN_USED
    put('AO6','Correlation calculation','detail_title')
    for i in range(funds):
        for j in range(funds):
            a=f'{L(41+j)}{8+i}'
            if j>i:put(a,0,'decimal');continue
            held=f'{sheet}!{fund_layout.shown_correlation(i, j)}'
            source=f'IF(ISNUMBER({held}),{held},{1 if i==j else 0})'
            if j:
                left=f'$AO${8+i}:${L(40+j)}${8+i}'
                right=f'$AO${8+j}:${L(40+j)}${8+j}'
                residual=f'{source}-SUMPRODUCT({left},{right})'
                valid=f'AND(COUNT({left})={j},COUNT({right})={j})'
            else:residual=source;valid='TRUE()'
            if i==j:formula=f'IF({valid},IF(({residual})>=-0.000000000001,SQRT(MAX(0,{residual})),"Check correlation"),"Check correlation")'
            else:
                diagonal=f'${L(41+j)}${8+j}'
                formula=f'IF(AND({valid},ISNUMBER({diagonal})),IF({diagonal}>0,({residual})/{diagonal},IF(ABS({residual})<=0.000000000001,0,"Check correlation")),"Check correlation")'
            put(a,'='+formula,'decimal')
    put(f'AO{MARKET_RETURN_ROW-2}','Annual return parameters','detail_title')
    for col,label in (('AO','Fund'),('AP','Expected return'),('AQ','Annual volatility'),('AR','Log scale'),('AS','Log shift')):
        put(f'{col}{MARKET_RETURN_ROW-1}',label,'header')
    for row,plan_row in enumerate(fund_layout.PLAN_ROWS,MARKET_RETURN_ROW):
        mean=f'{sheet}!${used["net"]}${plan_row}';sd=f'{sheet}!${used["volatility"]}${plan_row}'
        variance=f'({sd}/(1+{mean})*Risk_Settings!$B$31)^2'
        logvar=f'LN(1+{variance}/IF(Risk_Settings!$B$9=1,0.5+SQRT(0.25+{variance}),1))'
        put(f'AO{row}',f'={sheet}!A{plan_row}','label')
        put(f'AP{row}','='+mean,'percent_active');put(f'AQ{row}','='+sd,'percent_active')
        valid=f'IF(AND(ISNUMBER({mean}),ISNUMBER({sd}),ISNUMBER(Risk_Settings!$B$31)),AND({mean}>-1,{sd}>=0,Risk_Settings!$B$31>=0),FALSE())'
        put(f'AR{row}',f'=IF({valid},SQRT({logvar}),"Review asset returns")','decimal')
        put(f'AS{row}',f'=IF({valid},IF(Risk_Settings!$B$9=1,0,-({logvar})/2),"Review asset returns")','decimal')


def configure(m: ModuleType, baseline: Workbook, *, with_state_policy: bool = False,
              with_single_native_profile: bool = False, with_irmaa_history: bool = False,
              with_filing_identity: bool = False, with_filing_candidate: bool = False,
              with_multi_state_pilot: bool = False, with_multi_state_runtime: bool = False,
              with_state_filing_preview: bool = False, with_state_filing_runtime: bool = False,
              with_state_catalog: bool = False) -> None:
    """Author the market settings, the identity block and the result sheets for the selected workbook mode."""
    if with_filing_identity and not (with_state_policy and with_single_native_profile and with_irmaa_history):
        raise ValueError('Native filing identity requires the guarded California diagnostic with dated Medicare history.')
    if with_filing_candidate and not with_filing_identity:
        raise ValueError('The disposable filing candidate requires the complete filing identity.')
    if with_multi_state_runtime and (with_multi_state_pilot or not with_state_policy
                                     or with_single_native_profile or with_irmaa_history):
        raise ValueError('Use the dedicated state-only profile for multi-state risk qualification.')
    if with_state_filing_preview or with_state_filing_runtime:
        if (not (with_state_policy and with_single_native_profile and with_irmaa_history)
                or with_filing_identity or with_multi_state_pilot or with_multi_state_runtime
                or (with_state_filing_preview and with_state_filing_runtime)):
            raise ValueError('Use one combined mode with state, household and dated Medicare inputs.')
    if with_state_catalog and not (with_state_filing_preview or with_state_filing_runtime):
        raise ValueError('The state catalog requires the combined workbook.')
    _settings(m)
    _readiness(m, with_state_policy=with_state_policy, with_single_native_profile=with_single_native_profile,
               with_irmaa_history=with_irmaa_history, with_filing_identity=with_filing_identity,
               with_filing_candidate=with_filing_candidate, with_multi_state_pilot=with_multi_state_pilot,
               with_state_filing_preview=with_state_filing_preview,
               with_state_filing_runtime=with_state_filing_runtime, with_state_catalog=with_state_catalog)
    m.put(TRIAL,'A1','Market trial results','detail_title')
    m.put(TRIAL,'A2','Saved trials start in row 8. Use View path on Summary to see one path year by year.','report_caption')
    # The stored trials stay when the plan changes, so the sheet says of which batch they are, in the words of Risk Results.
    m.put(TRIAL,'A3',"='Risk Results'!$B$3",'report_caption')
    m.put(TRIAL,'A4','Each pair has two saved rows. Random path 1 pairs with 1001 (add 1,000). Early-loss tests 2001–2013 pair with 2101–2113 (add 100). Tests 2201–2207 use fixed spending.','report_caption')
    combined_runtime = {}
    if with_state_filing_runtime:
        combined_runtime = {'with_state_filing_runtime': True}
        if with_state_catalog:
            combined_runtime['with_state_catalog'] = True
    native_capture.configure(m, baseline, with_state_policy=with_state_policy, with_filing_identity=with_filing_identity,
                             with_multi_state_runtime=with_multi_state_runtime, **combined_runtime)
    native_funding_paths.configure(m)
    native_results.configure(m, with_state_policy=with_state_policy, with_filing_identity=with_filing_identity,
                             with_multi_state_runtime=with_multi_state_runtime, **combined_runtime)
    if with_multi_state_pilot or with_state_filing_preview:
        if with_state_filing_preview:
            schema, message = ((state_catalog.PREVIEW_SCHEMA, state_catalog.PREVIEW_MARKET_DISABLED)
                               if with_state_catalog else (state_filing.NATIVE_SCHEMA, state_filing.PREVIEW_MARKET_DISABLED))
            short_status = 'Saved results unavailable in this preview'
        else:
            schema, message = MULTI_STATE_NATIVE_SCHEMA, MULTI_STATE_PREVIEW_MARKET_DISABLED
            short_status = 'Saved results unavailable in this pilot'
        m.put('Risk_Data', 'Z2', schema, 'note')
        m.put(MARKET, 'BB3', '', 'note')
        m.put('Summary', 'F13', short_status, 'report_caption')
        m.put('Summary', 'B31', message, 'report_caption')
        m.put('Risk Results', 'B3', message, 'report_caption')
        m.put('Risk_Data', 'AA4', message, 'report_caption')
    if with_single_native_profile and not (with_filing_candidate or with_state_filing_preview
                                           or with_state_filing_runtime):
        m.native_names[MARKET] = {'SingleNativePublicationGuard': '$AL$3'}
    m.MODULES.extend(NATIVE_SHEETS)
