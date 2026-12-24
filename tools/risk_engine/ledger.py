"""Ledger field constants, written by ``tools/ledger_fields.py``; do not edit by hand.

Change ``contracts/ledger_fields.json`` and run ``python tools/ledger_fields.py``. There is one
constant a field (``PROJECTION_GROSS_WAGES`` for ``projection.gross_wages``), ``BY_NAME`` finds a
field by its name and ``COLUMNS`` lists each sheet's fields from the left.
"""

from __future__ import annotations

from ledger_fields import Field

HEADER_ROW, FIRST_ROW, LAST_ROW = 4, 5, 130

PROJECTION_PLAN_YEAR_NUMBER = Field('projection.plan_year_number', 'Projection', 'A', 'A', 1, 'Yr', 'count', 'integer', 'facts')
PROJECTION_CALENDAR_YEAR = Field('projection.calendar_year', 'Projection', 'B', 'B', 2, 'Calendar year', 'year', 'integer', 'facts')
PROJECTION_PRIMARY_AGE = Field('projection.primary_age', 'Projection', 'C', 'C', 3, 'Age You', 'age', 'integer', 'facts')
PROJECTION_SPOUSE_AGE = Field('projection.spouse_age', 'Projection', 'D', 'D', 4, 'Age Sp.', 'age', 'integer', 'facts')
PROJECTION_PHASE = Field('projection.phase', 'Projection', 'E', 'E', 5, 'Phase', 'text', 'text', 'facts')
PROJECTION_FILING_STATUS = Field('projection.filing_status', 'Projection', 'F', 'F', 6, 'Filing status', 'text', 'text', 'facts')
PROJECTION_INFLATION_INDEX = Field('projection.inflation_index', 'Projection', 'G', 'G', 7, 'Inflation index', 'index', 'number', 'facts')
PROJECTION_TAX_INDEX_FACTOR = Field('projection.tax_index_factor', 'Projection', 'H', 'H', 8, 'Tax index factor', 'index', 'number', 'facts')
PROJECTION_GROSS_WAGES = Field('projection.gross_wages', 'Projection', 'I', 'I', 9, 'Gross wages', 'usd_nominal', 'number', 'facts')
PROJECTION_DEFERRALS_401K = Field('projection.deferrals_401k', 'Projection', 'J', 'J', 10, '401(k) deferrals', 'usd_nominal', 'number', 'facts')
PROJECTION_HSA_CONTRIBUTION = Field('projection.hsa_contribution', 'Projection', 'K', 'K', 11, 'HSA contrib.', 'usd_nominal', 'number', 'facts')
PROJECTION_EMPLOYER_MATCH = Field('projection.employer_match', 'Projection', 'L', 'L', 12, 'Employer match', 'usd_nominal', 'number', 'facts')
PROJECTION_ROTH_IRA_SAVINGS_FUNDED = Field('projection.roth_ira_savings_funded', 'Projection', 'M', 'M', 13, 'Roth IRA savings funded', 'usd_nominal', 'number', 'settle')
PROJECTION_SOCIAL_SECURITY = Field('projection.social_security', 'Projection', 'N', 'N', 14, 'Social Security', 'usd_nominal', 'number', 'facts')
PROJECTION_OTHER_TAXABLE_INCOME = Field('projection.other_taxable_income', 'Projection', 'O', 'O', 15, 'Other taxable income', 'usd_nominal', 'number', 'facts')
PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE = Field('projection.hsa_reimbursement_for_eligible_healthcare', 'Projection', 'P', 'P', 16, 'HSA reimbursement for eligible healthcare', 'usd_nominal', 'number', 'facts')
PROJECTION_CASH_NEED_BEFORE_CURRENT_TAX = Field('projection.cash_need_before_current_tax', 'Projection', 'Q', 'Q', 17, 'Cash need before current tax', 'usd_nominal', 'number', 'facts')
PROJECTION_SEPP_72T_PAYMENT = Field('projection.sepp_72t_payment', 'Projection', 'R', 'R', 18, '72(t) SEPP payment', 'usd_nominal', 'number', 'facts')
PROJECTION_RMD_REQUIRED = Field('projection.rmd_required', 'Projection', 'S', 'S', 19, 'RMD required', 'usd_nominal', 'number', 'facts')
PROJECTION_FORCED_DISTRIBUTIONS = Field('projection.forced_distributions', 'Projection', 'T', 'T', 20, 'Forced distributions', 'usd_nominal', 'number', 'facts')
PROJECTION_ORDINARY_INCOME_HEADROOM = Field('projection.ordinary_income_headroom', 'Projection', 'U', 'U', 21, 'Ordinary income headroom', 'usd_nominal', 'number', 'facts')
PROJECTION_TAXABLE_WITHDRAWAL = Field('projection.taxable_withdrawal', 'Projection', 'V', 'V', 22, 'Taxable withdrawal', 'usd_nominal', 'number', 'funding')
PROJECTION_TRADITIONAL_WITHDRAWAL = Field('projection.traditional_withdrawal', 'Projection', 'W', 'W', 23, 'Traditional withdrawal', 'usd_nominal', 'number', 'funding')
PROJECTION_ACCESSIBLE_ROTH_AT_YEAR_START = Field('projection.accessible_roth_at_year_start', 'Projection', 'X', 'X', 24, 'Accessible Roth at year start', 'usd_nominal', 'number', 'facts')
PROJECTION_ROTH_WITHDRAWAL = Field('projection.roth_withdrawal', 'Projection', 'Y', 'Y', 25, 'Roth withdrawal', 'usd_nominal', 'number', 'funding')
PROJECTION_ESSENTIAL_FUNDING_SHORTFALL = Field('projection.essential_funding_shortfall', 'Projection', 'Z', 'Z', 26, 'Essential funding shortfall', 'usd_nominal', 'number', 'settle')
PROJECTION_ROTH_CONVERSION = Field('projection.roth_conversion', 'Projection', 'AA', 'AA', 27, 'Roth conversion', 'usd_nominal', 'number', 'funding')
PROJECTION_BASIS_PER_TAXABLE_DOLLAR = Field('projection.basis_per_taxable_dollar', 'Projection', 'AB', 'AB', 28, 'Basis per taxable dollar', 'rate', 'number', 'facts')
PROJECTION_TAXABLE_ACCOUNT_INTEREST = Field('projection.taxable_account_interest', 'Projection', 'AC', 'AC', 29, 'Taxable a/c interest', 'usd_nominal', 'number', 'facts')
PROJECTION_NON_SOCIAL_SECURITY_ORDINARY_INCOME = Field('projection.non_social_security_ordinary_income', 'Projection', 'AD', 'AD', 30, 'Non-SS ordinary income', 'usd_nominal', 'number', 'funding')
PROJECTION_REALIZED_GAIN_OR_LOSS = Field('projection.realized_gain_or_loss', 'Projection', 'AE', 'AE', 31, 'Realized gain or loss', 'usd_nominal', 'number', 'funding')
PROJECTION_QUALIFIED_DIVIDENDS = Field('projection.qualified_dividends', 'Projection', 'AF', 'AF', 32, 'Qualified dividends', 'usd_nominal', 'number', 'facts')
PROJECTION_TAX_EXEMPT_INTEREST = Field('projection.tax_exempt_interest', 'Projection', 'AG', 'AG', 33, 'Tax-exempt interest', 'usd_nominal', 'number', 'facts')
PROJECTION_PROVISIONAL_INCOME = Field('projection.provisional_income', 'Projection', 'AH', 'AH', 34, 'Provisional income', 'usd_nominal', 'number', 'funding')
PROJECTION_TAXABLE_SOCIAL_SECURITY = Field('projection.taxable_social_security', 'Projection', 'AI', 'AI', 35, 'Taxable Social Security', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_ORDINARY_INCOME = Field('projection.federal_ordinary_income', 'Projection', 'AJ', 'AJ', 36, 'Fed ordinary income', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_AGI = Field('projection.federal_agi', 'Projection', 'AK', 'AK', 37, 'Fed AGI', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_STANDARD_DEDUCTION = Field('projection.federal_standard_deduction', 'Projection', 'AL', 'AL', 38, 'Fed std deduction', 'usd_nominal', 'number', 'policy')
PROJECTION_FEDERAL_ORDINARY_TAXABLE = Field('projection.federal_ordinary_taxable', 'Projection', 'AM', 'AM', 39, 'Fed ordinary taxable', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_ORDINARY_TAX = Field('projection.federal_ordinary_tax', 'Projection', 'AN', 'AN', 40, 'Fed ordinary tax', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_LTCG_TAX = Field('projection.federal_ltcg_tax', 'Projection', 'AO', 'AO', 41, 'Fed LTCG tax', 'usd_nominal', 'number', 'funding')
PROJECTION_NIIT = Field('projection.niit', 'Projection', 'AP', 'AP', 42, 'NIIT', 'usd_nominal', 'number', 'funding')
PROJECTION_ADDITIONAL_FEDERAL_AMT = Field('projection.additional_federal_amt', 'Projection', 'AQ', 'AQ', 43, 'Additional federal AMT', 'usd_nominal', 'number', 'funding')
PROJECTION_PAYROLL_TAX = Field('projection.payroll_tax', 'Projection', 'AR', 'AR', 44, 'Payroll tax by earner', 'usd_nominal', 'number', 'funding')
PROJECTION_STATE_TAXABLE_INCOME = Field('projection.state_taxable_income', 'Projection', 'AS', 'AS', 45, 'State taxable income', 'usd_nominal', 'number', 'funding')
PROJECTION_STATE_INCOME_TAX = Field('projection.state_income_tax', 'Projection', 'AT', 'AT', 46, 'State income tax', 'usd_nominal', 'number', 'funding')
PROJECTION_STATE_PAYROLL_TAX = Field('projection.state_payroll_tax', 'Projection', 'AU', 'AU', 47, 'State payroll tax', 'usd_nominal', 'number', 'funding')
PROJECTION_CURRENT_YEAR_TAX = Field('projection.current_year_tax', 'Projection', 'AV', 'AV', 48, 'Current-year tax', 'usd_nominal', 'number', 'funding')
PROJECTION_SPENDING = Field('projection.spending', 'Projection', 'AW', 'AW', 49, 'Spending', 'usd_nominal', 'number', 'facts')
PROJECTION_ONE_OFF_EXPENSES = Field('projection.one_off_expenses', 'Projection', 'AX', 'AX', 50, 'One-off expenses', 'usd_nominal', 'number', 'facts')
PROJECTION_LONG_TERM_CARE = Field('projection.long_term_care', 'Projection', 'AY', 'AY', 51, 'Long-term care', 'usd_nominal', 'number', 'facts')
PROJECTION_IRMAA_SURCHARGE = Field('projection.irmaa_surcharge', 'Projection', 'AZ', 'AZ', 52, 'IRMAA surcharge', 'usd_nominal', 'number', 'facts')
PROJECTION_GROSS_HEALTHCARE_BEFORE_MARKETPLACE_CREDIT = Field('projection.gross_healthcare_before_marketplace_credit', 'Projection', 'BA', 'BA', 53, 'Gross healthcare before Marketplace credit', 'usd_nominal', 'number', 'facts')
PROJECTION_TAXABLE_SAVINGS_DEPOSITED = Field('projection.taxable_savings_deposited', 'Projection', 'BB', 'BB', 54, 'Taxable savings deposited', 'usd_nominal', 'number', 'settle')
PROJECTION_TAXABLE_BALANCE = Field('projection.taxable_balance', 'Projection', 'BC', 'BC', 55, 'Taxable balance', 'usd_nominal', 'number', 'settle')
PROJECTION_TAXABLE_COST_BASIS = Field('projection.taxable_cost_basis', 'Projection', 'BD', 'BD', 56, 'Taxable cost basis', 'usd_nominal', 'number', 'settle')
PROJECTION_TRADITIONAL_BALANCE = Field('projection.traditional_balance', 'Projection', 'BE', 'BE', 57, 'Traditional balance', 'usd_nominal', 'number', 'settle')
PROJECTION_ROTH_BALANCE = Field('projection.roth_balance', 'Projection', 'BF', 'BF', 58, 'Roth balance', 'usd_nominal', 'number', 'settle')
PROJECTION_HSA_BALANCE = Field('projection.hsa_balance', 'Projection', 'BG', 'BG', 59, 'HSA balance', 'usd_nominal', 'number', 'settle')
PROJECTION_TOTAL_PORTFOLIO = Field('projection.total_portfolio', 'Projection', 'BH', 'BH', 60, 'TOTAL PORTFOLIO', 'usd_nominal', 'number', 'settle')
PROJECTION_DEFERRED_TAX_ON_TRADITIONAL = Field('projection.deferred_tax_on_traditional', 'Projection', 'BI', 'BI', 61, 'Deferred tax on traditional', 'usd_nominal', 'number', 'settle')
PROJECTION_AFTER_TAX_NET_WORTH = Field('projection.after_tax_net_worth', 'Projection', 'BJ', 'BJ', 62, 'AFTER-TAX NET WORTH', 'usd_nominal', 'number', 'settle')
PROJECTION_FI_TARGET = Field('projection.fi_target', 'Projection', 'BK', 'BK', 63, 'FI target', 'usd_nominal', 'number', 'facts')
PROJECTION_ACA_MAGI = Field('projection.aca_magi', 'Projection', 'BL', 'BL', 64, 'ACA MAGI', 'usd_nominal', 'number', 'funding')
PROJECTION_MAGI_TO_FPL = Field('projection.magi_to_fpl', 'Projection', 'BM', 'BM', 65, 'MAGI as % of FPL', 'rate', 'number', 'funding')
PROJECTION_PORTFOLIO_IN_TODAYS_DOLLARS = Field('projection.portfolio_in_todays_dollars', 'Projection', 'BN', 'BN', 66, "Portfolio in today's $", 'usd_real', 'number', 'settle')
PROJECTION_NET_PORTFOLIO_CASH_FLOW = Field('projection.net_portfolio_cash_flow', 'Projection', 'BO', 'BO', 67, 'Net portfolio cash flow', 'usd_nominal', 'number', 'settle')
PROJECTION_IMPLIED_PORTFOLIO_RETURN = Field('projection.implied_portfolio_return', 'Projection', 'BP', 'BP', 68, 'Implied portfolio return', 'rate', 'number', 'settle')
PROJECTION_PORTFOLIO_IN_HORIZON = Field('projection.portfolio_in_horizon', 'Projection', 'BQ', 'BQ', 69, 'Portfolio in horizon', 'usd_nominal', 'number', 'settle')
PROJECTION_SHORTFALL_IN_HORIZON = Field('projection.shortfall_in_horizon', 'Projection', 'BR', 'BR', 70, 'Shortfall in horizon', 'usd_nominal', 'number', 'settle')
PROJECTION_FI_REACHED_FLAG = Field('projection.fi_reached_flag', 'Projection', 'BS', 'BS', 71, 'FI reached flag', 'flag', 'integer', 'settle')
PROJECTION_PRIMARY_WAGES = Field('projection.primary_wages', 'Projection', 'BT', 'BT', 72, 'Primary wages', 'usd_nominal', 'number', 'facts')
PROJECTION_SPOUSE_WAGES = Field('projection.spouse_wages', 'Projection', 'BU', 'BU', 73, 'Spouse wages', 'usd_nominal', 'number', 'facts')
PROJECTION_FEDERAL_CAPITAL_INCOME_IN_AGI = Field('projection.federal_capital_income_in_agi', 'Projection', 'BV', 'BV', 74, 'Federal capital income in AGI', 'usd_nominal', 'number', 'funding')
PROJECTION_FEDERAL_CAPITAL_LOSS_CARRYFORWARD = Field('projection.federal_capital_loss_carryforward', 'Projection', 'BW', 'BW', 75, 'Federal capital loss carryforward', 'usd_nominal', 'number', 'funding')
PROJECTION_CALIFORNIA_CAPITAL_INCOME_IN_AGI = Field('projection.california_capital_income_in_agi', 'Projection', 'BX', 'BX', 76, 'California capital income in AGI', 'usd_nominal', 'number', 'funding')
PROJECTION_CALIFORNIA_CAPITAL_LOSS_CARRYFORWARD = Field('projection.california_capital_loss_carryforward', 'Projection', 'BY', 'BY', 77, 'California capital loss carryforward', 'usd_nominal', 'number', 'funding')
PROJECTION_AMT_TAXABLE_AFTER_EXEMPTION = Field('projection.amt_taxable_after_exemption', 'Projection', 'BZ', 'BZ', 78, 'AMT taxable after exemption', 'usd_nominal', 'number', 'funding')
PROJECTION_AMT_INCOME_ELIGIBLE_FOR_GAIN_RATES = Field('projection.amt_income_eligible_for_gain_rates', 'Projection', 'CA', 'CA', 79, 'AMT income eligible for gain rates', 'usd_nominal', 'number', 'funding')
PROJECTION_TENTATIVE_MINIMUM_TAX = Field('projection.tentative_minimum_tax', 'Projection', 'CB', 'CB', 80, 'Tentative minimum tax', 'usd_nominal', 'number', 'funding')
PROJECTION_STATE_ADJUSTED_GROSS_INCOME = Field('projection.state_adjusted_gross_income', 'Projection', 'CC', 'CC', 81, 'State adjusted gross income', 'usd_nominal', 'number', 'funding')
PROJECTION_STATE_EXEMPTION_CREDIT = Field('projection.state_exemption_credit', 'Projection', 'CD', 'CD', 82, 'State exemption credit', 'usd_nominal', 'number', 'funding')
PROJECTION_TAXABLE_BASIS_REMOVED = Field('projection.taxable_basis_removed', 'Projection', 'CE', 'CE', 83, 'Taxable basis removed', 'usd_nominal', 'number', 'settle')
PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS = Field('projection.basis_added_to_retained_investments', 'Projection', 'CF', 'CF', 84, 'Basis added to retained investments', 'usd_nominal', 'number', 'settle')
PROJECTION_SOCIAL_SECURITY_PRICE_INDEX = Field('projection.social_security_price_index', 'Projection', 'CG', 'CG', 85, 'Social Security price index', 'index', 'number', 'facts')
PROJECTION_HOUSEHOLD_PROFILE = Field('projection.household_profile', 'Projection', 'CH', 'CH', 86, 'Household profile', 'text', 'text', 'facts')
PROJECTION_DEFERRAL_EXCESS_PRIMARY = Field('projection.deferral_excess_primary', 'Projection', 'CI', '', 87, 'Deferral excess, primary', 'usd_nominal', 'number', 'facts')
PROJECTION_DEFERRAL_EXCESS_SPOUSE = Field('projection.deferral_excess_spouse', 'Projection', 'CJ', '', 88, 'Deferral excess, spouse', 'usd_nominal', 'number', 'facts')
PROJECTION_HSA_CONTRIBUTION_EXCESS = Field('projection.hsa_contribution_excess', 'Projection', 'CK', '', 89, 'HSA contribution excess', 'usd_nominal', 'number', 'facts')
PROJECTION_EMPLOYER_UNMADE_PRIMARY = Field('projection.employer_unmade_primary', 'Projection', 'CL', '', 90, 'Employer unmade, primary', 'usd_nominal', 'number', 'facts')
PROJECTION_EMPLOYER_UNMADE_SPOUSE = Field('projection.employer_unmade_spouse', 'Projection', 'CM', '', 91, 'Employer unmade, spouse', 'usd_nominal', 'number', 'facts')
PROJECTION_CONTRIBUTION_STATUS_PRIMARY = Field('projection.contribution_status_primary', 'Projection', 'CN', '', 92, 'Contribution status, primary', 'text', 'text', 'facts')
PROJECTION_CONTRIBUTION_STATUS_SPOUSE = Field('projection.contribution_status_spouse', 'Projection', 'CO', '', 93, 'Contribution status, spouse', 'text', 'text', 'facts')
PROJECTION_HSA_CONTRIBUTION_STATUS = Field('projection.hsa_contribution_status', 'Projection', 'CP', '', 94, 'HSA contribution status', 'text', 'text', 'facts')
PROJECTION_BENEFIT_INDEX_PRIMARY = Field('projection.benefit_index_primary', 'Projection', 'CQ', '', 95, 'Benefit index, primary', 'index', 'number', 'facts')
PROJECTION_BENEFIT_INDEX_SPOUSE = Field('projection.benefit_index_spouse', 'Projection', 'CR', '', 96, 'Benefit index, spouse', 'index', 'number', 'facts')
PROJECTION_BENEFIT_GROSS_PRIMARY = Field('projection.benefit_gross_primary', 'Projection', 'CS', '', 97, 'Benefit gross, primary', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_GROSS_SPOUSE = Field('projection.benefit_gross_spouse', 'Projection', 'CT', '', 98, 'Benefit gross, spouse', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_WITHHELD_PRIMARY = Field('projection.benefit_withheld_primary', 'Projection', 'CU', '', 99, 'Benefit withheld, primary', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_WITHHELD_SPOUSE = Field('projection.benefit_withheld_spouse', 'Projection', 'CV', '', 100, 'Benefit withheld, spouse', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_RECEIVED_PRIMARY = Field('projection.benefit_received_primary', 'Projection', 'CW', '', 101, 'Benefit received, primary', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_RECEIVED_SPOUSE = Field('projection.benefit_received_spouse', 'Projection', 'CX', '', 102, 'Benefit received, spouse', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_GROSS_TOTAL = Field('projection.benefit_gross_total', 'Projection', 'CY', '', 103, 'Benefit gross, total', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_WITHHELD_TOTAL = Field('projection.benefit_withheld_total', 'Projection', 'CZ', '', 104, 'Benefit withheld, total', 'usd_nominal', 'number', 'facts')
PROJECTION_BENEFIT_TIMING_STATUS_PRIMARY = Field('projection.benefit_timing_status_primary', 'Projection', 'DA', '', 105, 'Benefit timing status, primary', 'text', 'text', 'facts')
PROJECTION_BENEFIT_TIMING_STATUS_SPOUSE = Field('projection.benefit_timing_status_spouse', 'Projection', 'DB', '', 106, 'Benefit timing status, spouse', 'text', 'text', 'facts')
PROJECTION_RMD_START_AGE_STATUTORY = Field('projection.rmd_start_age_statutory', 'Projection', 'DC', '', 107, 'RMD start age, statutory', 'age', 'integer', 'facts')
PROJECTION_RMD_START_AGE_USED = Field('projection.rmd_start_age_used', 'Projection', 'DD', '', 108, 'RMD start age, used', 'age', 'integer', 'facts')
PROJECTION_RMD_START_AGE_BASIS = Field('projection.rmd_start_age_basis', 'Projection', 'DE', '', 109, 'RMD start age basis', 'text', 'text', 'facts')
PROJECTION_SURCHARGE_MAGI_USED = Field('projection.surcharge_magi_used', 'Projection', 'DF', '', 110, 'Surcharge MAGI used', 'usd_nominal', 'number', 'facts')
PROJECTION_SURCHARGE_LOOKBACK_STATUS = Field('projection.surcharge_lookback_status', 'Projection', 'DG', '', 111, 'Surcharge lookback status', 'text', 'text', 'facts')
PROJECTION_SURCHARGE_TIER_PRIMARY = Field('projection.surcharge_tier_primary', 'Projection', 'DH', '', 112, 'Surcharge tier, primary', 'count', 'integer', 'facts')
PROJECTION_SURCHARGE_TIER_SPOUSE = Field('projection.surcharge_tier_spouse', 'Projection', 'DI', '', 113, 'Surcharge tier, spouse', 'count', 'integer', 'facts')
PROJECTION_SENIOR_DEDUCTION = Field('projection.senior_deduction', 'Projection', 'DJ', '', 114, 'Senior deduction', 'usd_nominal', 'number', 'funding')
CASH_FLOW_YEAR = Field('cash_flow.year', 'Cash_Flow', 'A', 'A', 1, 'Year', 'year', 'integer', 'facts')
CASH_FLOW_AGE = Field('cash_flow.age', 'Cash_Flow', 'B', 'B', 2, 'Age', 'age', 'integer', 'facts')
CASH_FLOW_CASH_INCOME = Field('cash_flow.cash_income', 'Cash_Flow', 'C', 'C', 3, 'Cash income', 'usd_nominal', 'number', 'funding')
CASH_FLOW_REQUIRED_SPENDING = Field('cash_flow.required_spending', 'Cash_Flow', 'D', 'D', 4, 'Required spending', 'usd_nominal', 'number', 'facts')
CASH_FLOW_HSA_PAID = Field('cash_flow.hsa_paid', 'Cash_Flow', 'E', 'E', 5, 'HSA paid', 'usd_nominal', 'number', 'facts')
CASH_FLOW_OPENING_TAX_PAYABLE = Field('cash_flow.opening_tax_payable', 'Cash_Flow', 'F', 'F', 6, 'Opening tax payable', 'usd_nominal', 'number', 'facts')
CASH_FLOW_ROTH_TARGET = Field('cash_flow.roth_target', 'Cash_Flow', 'G', 'G', 7, 'Roth target', 'usd_nominal', 'number', 'facts')
CASH_FLOW_TAXABLE_AVAILABLE = Field('cash_flow.taxable_available', 'Cash_Flow', 'H', 'H', 8, 'Taxable available', 'usd_nominal', 'number', 'facts')
CASH_FLOW_TRADITIONAL_AVAILABLE = Field('cash_flow.traditional_available', 'Cash_Flow', 'I', 'I', 9, 'Traditional available', 'usd_nominal', 'number', 'facts')
CASH_FLOW_ROTH_AVAILABLE = Field('cash_flow.roth_available', 'Cash_Flow', 'J', 'J', 10, 'Roth available', 'usd_nominal', 'number', 'facts')
CASH_FLOW_GROSS_DRAW_CAPACITY = Field('cash_flow.gross_draw_capacity', 'Cash_Flow', 'K', 'K', 11, 'Gross draw capacity', 'usd_nominal', 'number', 'facts')
CASH_FLOW_FUNDING_STATUS = Field('cash_flow.funding_status', 'Cash_Flow', 'L', 'L', 12, 'Funding status', 'text', 'text', 'funding')
CASH_FLOW_CURRENT_TAX = Field('cash_flow.current_tax', 'Cash_Flow', 'M', 'M', 13, 'Current tax', 'usd_nominal', 'number', 'funding')
CASH_FLOW_TAX_PAID = Field('cash_flow.tax_paid', 'Cash_Flow', 'N', 'N', 14, 'Tax paid', 'usd_nominal', 'number', 'settle')
CASH_FLOW_ENDING_TAX_PAYABLE = Field('cash_flow.ending_tax_payable', 'Cash_Flow', 'O', 'O', 15, 'Ending tax payable', 'usd_nominal', 'number', 'settle')
CASH_FLOW_SPENDING_PAID = Field('cash_flow.spending_paid', 'Cash_Flow', 'P', 'P', 16, 'Spending paid', 'usd_nominal', 'number', 'settle')
CASH_FLOW_UNPAID_SPENDING = Field('cash_flow.unpaid_spending', 'Cash_Flow', 'Q', 'Q', 17, 'Unpaid spending', 'usd_nominal', 'number', 'settle')
CASH_FLOW_ROTH_CONTRIBUTION = Field('cash_flow.roth_contribution', 'Cash_Flow', 'R', 'R', 18, 'Roth contribution', 'usd_nominal', 'number', 'settle')
CASH_FLOW_UNFUNDED_ROTH_TARGET = Field('cash_flow.unfunded_roth_target', 'Cash_Flow', 'S', 'S', 19, 'Unfunded Roth target', 'usd_nominal', 'number', 'settle')
CASH_FLOW_TAXABLE_DEPOSIT = Field('cash_flow.taxable_deposit', 'Cash_Flow', 'T', 'T', 20, 'Taxable deposit', 'usd_nominal', 'number', 'settle')
CASH_FLOW_CASH_RESIDUAL = Field('cash_flow.cash_residual', 'Cash_Flow', 'U', 'U', 21, 'Cash residual', 'usd_nominal', 'number', 'identity')
CASH_FLOW_ESSENTIAL_SHORTFALL = Field('cash_flow.essential_shortfall', 'Cash_Flow', 'V', 'V', 22, 'Essential shortfall', 'usd_nominal', 'number', 'settle')
CASH_FLOW_NET_CASH_NEED_BEFORE_TAX = Field('cash_flow.net_cash_need_before_tax', 'Cash_Flow', 'W', 'W', 23, 'Net cash need before tax', 'usd_nominal', 'number', 'facts')
CASH_FLOW_ELIGIBLE_ROTH_SAVINGS_CAP = Field('cash_flow.eligible_roth_savings_cap', 'Cash_Flow', 'X', 'X', 24, 'Eligible Roth savings cap', 'usd_nominal', 'number', 'settle')
CASH_FLOW_CASH_BEFORE_PAYMENTS = Field('cash_flow.cash_before_payments', 'Cash_Flow', 'Y', 'Y', 25, 'Cash before payments', 'usd_nominal', 'number', 'settle')
CASH_FLOW_DRAW_SEARCH_WIDTH = Field('cash_flow.draw_search_width', 'Cash_Flow', 'Z', 'Z', 26, 'Draw search width', 'usd_nominal', 'number', 'funding')
CASH_FLOW_ELIGIBLE_ASSETS_BEFORE_DRAWS = Field('cash_flow.eligible_assets_before_draws', 'Cash_Flow', 'AA', 'AA', 27, 'Eligible assets before draws', 'usd_nominal', 'number', 'facts')
CASH_FLOW_CASH_INCOME_BEFORE_PREMIUM_CREDIT = Field('cash_flow.cash_income_before_premium_credit', 'Cash_Flow', 'AB', 'AB', 28, 'Cash income before premium credit', 'usd_nominal', 'number', 'facts')
CASH_FLOW_ACA_PREMIUM_CREDIT = Field('cash_flow.aca_premium_credit', 'Cash_Flow', 'AC', 'AC', 29, 'ACA premium credit', 'usd_nominal', 'number', 'funding')
CASH_FLOW_CASH_BALANCE_ERROR = Field('cash_flow.cash_balance_error', 'Cash_Flow', 'AD', 'AD', 30, 'Cash balance error', 'usd_nominal', 'number', 'identity')
CASH_FLOW_TAX_BALANCE_ERROR = Field('cash_flow.tax_balance_error', 'Cash_Flow', 'AE', 'AE', 31, 'Tax balance error', 'usd_nominal', 'number', 'identity')
CASH_FLOW_ROTH_BALANCE_ERROR = Field('cash_flow.roth_balance_error', 'Cash_Flow', 'AF', 'AF', 32, 'Roth balance error', 'usd_nominal', 'number', 'identity')
CASH_FLOW_PORTFOLIO_FLOW_ERROR = Field('cash_flow.portfolio_flow_error', 'Cash_Flow', 'AG', 'AG', 33, 'Portfolio flow error', 'usd_nominal', 'number', 'identity')
CASH_FLOW_ROTH_DRAW_OVER_ACCESS = Field('cash_flow.roth_draw_over_access', 'Cash_Flow', 'AH', 'AH', 34, 'Roth draw over access', 'usd_nominal', 'number', 'identity')
CASH_FLOW_NEGATIVE_ACCOUNT_BALANCE = Field('cash_flow.negative_account_balance', 'Cash_Flow', 'AI', 'AI', 35, 'Negative account balance', 'usd_nominal', 'number', 'identity')
CASH_FLOW_ACA_CREDIT_RECONCILIATION = Field('cash_flow.aca_credit_reconciliation', 'Cash_Flow', 'AJ', 'AJ', 36, 'ACA credit reconciliation', 'usd_nominal', 'number', 'identity')
CASH_FLOW_HSA_OVER_ELIGIBLE_COSTS = Field('cash_flow.hsa_over_eligible_costs', 'Cash_Flow', 'AK', 'AK', 37, 'HSA over eligible costs', 'usd_nominal', 'number', 'identity')
CASH_FLOW_TAXABLE_BASIS_RECONCILIATION = Field('cash_flow.taxable_basis_reconciliation', 'Cash_Flow', 'AL', 'AL', 38, 'Taxable basis reconciliation', 'usd_nominal', 'number', 'identity')
CASH_FLOW_RECONCILIATION = Field('cash_flow.reconciliation', 'Cash_Flow', 'AM', 'AM', 39, 'Reconciliation', 'text', 'text', 'identity')
CASH_FLOW_PAY_AFTER_PRE_TAX_SAVINGS = Field('cash_flow.pay_after_pre_tax_savings', 'Cash_Flow', 'AN', 'AN', 40, 'Pay after pre-tax savings', 'usd_nominal', 'number', 'facts')
CASH_FLOW_SOCIAL_SECURITY = Field('cash_flow.social_security', 'Cash_Flow', 'AO', 'AO', 41, 'Social Security', 'usd_nominal', 'number', 'facts')
CASH_FLOW_OTHER_SPENDABLE_INCOME = Field('cash_flow.other_spendable_income', 'Cash_Flow', 'AP', 'AP', 42, 'Other spendable income', 'usd_nominal', 'number', 'facts')
CASH_FLOW_OUTSIDE_CASH_INTEREST = Field('cash_flow.outside_cash_interest', 'Cash_Flow', 'AQ', 'AQ', 43, 'Outside cash interest', 'usd_nominal', 'number', 'facts')
CASH_FLOW_OPENING_UNPAID_SPENDING = Field('cash_flow.opening_unpaid_spending', 'Cash_Flow', 'AR', 'AR', 44, 'Opening unpaid spending', 'usd_nominal', 'number', 'facts')
CASH_FLOW_PRIOR_SPENDING_REPAID = Field('cash_flow.prior_spending_repaid', 'Cash_Flow', 'AS', 'AS', 45, 'Prior spending repaid', 'usd_nominal', 'number', 'settle')
CASH_FLOW_CURRENT_SPENDING_PAID = Field('cash_flow.current_spending_paid', 'Cash_Flow', 'AT', 'AT', 46, 'Current spending paid', 'usd_nominal', 'number', 'settle')
CASH_FLOW_NEWLY_UNPAID_SPENDING = Field('cash_flow.newly_unpaid_spending', 'Cash_Flow', 'AU', 'AU', 47, 'Newly unpaid spending', 'usd_nominal', 'number', 'settle')
CASH_FLOW_CUMULATIVE_NEWLY_UNPAID_SPENDING = Field('cash_flow.cumulative_newly_unpaid_spending', 'Cash_Flow', 'AV', 'AV', 48, 'Cumulative newly unpaid spending', 'usd_nominal', 'number', 'settle')
CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION = Field('cash_flow.spending_obligation_reconciliation', 'Cash_Flow', 'AW', 'AW', 49, 'Spending obligation reconciliation', 'usd_nominal', 'number', 'identity')
HEALTHCARE_YEAR = Field('healthcare.year', 'Healthcare', 'A', 'A', 1, 'Year', 'year', 'integer', 'facts')
HEALTHCARE_PRIMARY_AGE = Field('healthcare.primary_age', 'Healthcare', 'B', 'B', 2, 'Primary age', 'age', 'integer', 'facts')
HEALTHCARE_SPOUSE_AGE = Field('healthcare.spouse_age', 'Healthcare', 'C', 'C', 3, 'Spouse age', 'age', 'integer', 'facts')
HEALTHCARE_PRIMARY_COVERAGE = Field('healthcare.primary_coverage', 'Healthcare', 'D', 'D', 4, 'Primary coverage', 'text', 'text', 'facts')
HEALTHCARE_SPOUSE_COVERAGE = Field('healthcare.spouse_coverage', 'Healthcare', 'E', 'E', 5, 'Spouse coverage', 'text', 'text', 'facts')
HEALTHCARE_PRIMARY_PREMIUMS = Field('healthcare.primary_premiums', 'Healthcare', 'F', 'F', 6, 'Primary premiums', 'usd_nominal', 'number', 'facts')
HEALTHCARE_SPOUSE_PREMIUMS = Field('healthcare.spouse_premiums', 'Healthcare', 'G', 'G', 7, 'Spouse premiums', 'usd_nominal', 'number', 'facts')
HEALTHCARE_PRIMARY_QUALIFIED_EXPENSES = Field('healthcare.primary_qualified_expenses', 'Healthcare', 'H', 'H', 8, 'Primary qualified expenses', 'usd_nominal', 'number', 'facts')
HEALTHCARE_SPOUSE_QUALIFIED_EXPENSES = Field('healthcare.spouse_qualified_expenses', 'Healthcare', 'I', 'I', 9, 'Spouse qualified expenses', 'usd_nominal', 'number', 'facts')
HEALTHCARE_OTHER_EXPENSES = Field('healthcare.other_expenses', 'Healthcare', 'J', 'J', 10, 'Other expenses', 'usd_nominal', 'number', 'facts')
HEALTHCARE_LONG_TERM_CARE = Field('healthcare.long_term_care', 'Healthcare', 'K', 'K', 11, 'Long-term care', 'usd_nominal', 'number', 'facts')
HEALTHCARE_MEDICARE_INCOME_SURCHARGE = Field('healthcare.medicare_income_surcharge', 'Healthcare', 'L', 'L', 12, 'Medicare income surcharge', 'usd_nominal', 'number', 'facts')
HEALTHCARE_ELIGIBLE_MARKETPLACE_PREMIUMS = Field('healthcare.eligible_marketplace_premiums', 'Healthcare', 'M', 'M', 13, 'Eligible Marketplace premiums', 'usd_nominal', 'number', 'facts')
HEALTHCARE_ELIGIBLE_MARKETPLACE_BENCHMARK = Field('healthcare.eligible_marketplace_benchmark', 'Healthcare', 'N', 'N', 14, 'Eligible Marketplace benchmark', 'usd_nominal', 'number', 'facts')
HEALTHCARE_APPLICABLE_POVERTY_GUIDELINE = Field('healthcare.applicable_poverty_guideline', 'Healthcare', 'O', 'O', 15, 'Applicable poverty guideline', 'usd_nominal', 'number', 'policy')
HEALTHCARE_GROSS_HEALTHCARE_COST = Field('healthcare.gross_healthcare_cost', 'Healthcare', 'P', 'P', 16, 'Gross healthcare cost', 'usd_nominal', 'number', 'facts')
HEALTHCARE_HSA_QUALIFIED_HEALTHCARE = Field('healthcare.hsa_qualified_healthcare', 'Healthcare', 'Q', 'Q', 17, 'HSA-qualified healthcare', 'usd_nominal', 'number', 'facts')
HEALTHCARE_MARKETPLACE_TAX_CREDIT = Field('healthcare.marketplace_tax_credit', 'Healthcare', 'R', 'R', 18, 'Marketplace tax credit', 'usd_nominal', 'number', 'funding')
HEALTHCARE_NET_HEALTHCARE_COST = Field('healthcare.net_healthcare_cost', 'Healthcare', 'S', 'S', 19, 'Net healthcare cost', 'usd_nominal', 'number', 'funding')
HEALTHCARE_HEALTHCARE_STATUS = Field('healthcare.healthcare_status', 'Healthcare', 'T', 'T', 20, 'Healthcare status', 'text', 'text', 'facts')
HEALTHCARE_PRIMARY_CREDIT_ELIGIBLE = Field('healthcare.primary_credit_eligible', 'Healthcare', 'U', 'U', 21, 'Primary credit eligible', 'flag', 'integer', 'facts')
HEALTHCARE_SPOUSE_CREDIT_ELIGIBLE = Field('healthcare.spouse_credit_eligible', 'Healthcare', 'V', 'V', 22, 'Spouse credit eligible', 'flag', 'integer', 'facts')
HEALTHCARE_PRIMARY_MEDICARE = Field('healthcare.primary_medicare', 'Healthcare', 'W', 'W', 23, 'Primary Medicare', 'flag', 'integer', 'facts')
HEALTHCARE_SPOUSE_MEDICARE = Field('healthcare.spouse_medicare', 'Healthcare', 'X', 'X', 24, 'Spouse Medicare', 'flag', 'integer', 'facts')
HEALTHCARE_IRMAA_LOOKBACK_MAGI = Field('healthcare.irmaa_lookback_magi', 'Healthcare', 'Y', 'Y', 25, 'IRMAA lookback MAGI', 'usd_nominal', 'number', 'facts')
HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS = Field('healthcare.irmaa_lookback_filing_status', 'Healthcare', 'Z', 'Z', 26, 'IRMAA lookback filing status', 'text', 'text', 'facts')
HEALTHCARE_IRMAA_PER_BENEFICIARY = Field('healthcare.irmaa_per_beneficiary', 'Healthcare', 'AA', 'AA', 27, 'IRMAA per beneficiary', 'usd_nominal', 'number', 'facts')
HEALTHCARE_QUALIFIED_INSURANCE_PREMIUMS = Field('healthcare.qualified_insurance_premiums', 'Healthcare', 'AB', 'AB', 28, 'Qualified insurance premiums', 'usd_nominal', 'number', 'facts')
HEALTHCARE_MARKETPLACE_HOUSEHOLD_MAGI = Field('healthcare.marketplace_household_magi', 'Healthcare', 'AC', 'AC', 29, 'Marketplace household MAGI', 'usd_nominal', 'number', 'funding')
HEALTHCARE_MARKETPLACE_MAGI_TO_FPL = Field('healthcare.marketplace_magi_to_fpl', 'Healthcare', 'AD', 'AD', 30, 'Marketplace MAGI / FPL', 'rate', 'number', 'funding')
HEALTHCARE_HSA_REIMBURSEMENT = Field('healthcare.hsa_reimbursement', 'Healthcare', 'AE', 'AE', 31, 'HSA reimbursement', 'usd_nominal', 'number', 'facts')
HEALTHCARE_HEALTHCARE_PAID_FROM_CASH = Field('healthcare.healthcare_paid_from_cash', 'Healthcare', 'AF', 'AF', 32, 'Healthcare paid from cash', 'usd_nominal', 'number', 'funding')
HEALTHCARE_HSA_QUALIFIED_BUDGET_PORTION = Field('healthcare.hsa_qualified_budget_portion', 'Healthcare', 'AG', '', 33, 'HSA-qualified budget portion', 'usd_nominal', 'number', 'facts')
HEALTHCARE_HSA_QUALIFIED_LTC_PORTION = Field('healthcare.hsa_qualified_ltc_portion', 'Healthcare', 'AH', '', 34, 'HSA-qualified LTC portion', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_YEAR = Field('roth_access.year', 'Roth_Access', 'A', 'A', 1, 'Year', 'year', 'integer', 'facts')
ROTH_ACCESS_PRIMARY_AGE = Field('roth_access.primary_age', 'Roth_Access', 'B', 'B', 2, 'Primary age', 'age', 'integer', 'facts')
ROTH_ACCESS_SPOUSE_AGE = Field('roth_access.spouse_age', 'Roth_Access', 'C', 'C', 3, 'Spouse age', 'age', 'integer', 'facts')
ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING = Field('roth_access.primary_roth_ira_opening', 'Roth_Access', 'D', 'D', 4, 'Primary Roth IRA opening', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING = Field('roth_access.spouse_roth_ira_opening', 'Roth_Access', 'E', 'E', 5, 'Spouse Roth IRA opening', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING = Field('roth_access.primary_workplace_roth_opening', 'Roth_Access', 'F', 'F', 6, 'Primary workplace Roth opening', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING = Field('roth_access.spouse_workplace_roth_opening', 'Roth_Access', 'G', 'G', 7, 'Spouse workplace Roth opening', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS = Field('roth_access.primary_eligible_opening_basis', 'Roth_Access', 'H', 'H', 8, 'Primary eligible opening basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS = Field('roth_access.spouse_eligible_opening_basis', 'Roth_Access', 'I', 'I', 9, 'Spouse eligible opening basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_CONVERSION_BASIS = Field('roth_access.primary_conversion_basis', 'Roth_Access', 'J', 'J', 10, 'Primary conversion basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_CONVERSION_BASIS = Field('roth_access.spouse_conversion_basis', 'Roth_Access', 'K', 'K', 11, 'Spouse conversion basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_SEASONED_BASIS = Field('roth_access.primary_seasoned_basis', 'Roth_Access', 'L', 'L', 12, 'Primary seasoned basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_SEASONED_BASIS = Field('roth_access.spouse_seasoned_basis', 'Roth_Access', 'M', 'M', 13, 'Spouse seasoned basis', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_ROTH_IRA_FIRST_YEAR = Field('roth_access.primary_roth_ira_first_year', 'Roth_Access', 'N', 'N', 14, 'Primary Roth IRA first year', 'year', 'integer', 'facts')
ROTH_ACCESS_SPOUSE_ROTH_IRA_FIRST_YEAR = Field('roth_access.spouse_roth_ira_first_year', 'Roth_Access', 'O', 'O', 15, 'Spouse Roth IRA first year', 'year', 'integer', 'facts')
ROTH_ACCESS_PRIMARY_ROTH_IRA_ACCESSIBLE = Field('roth_access.primary_roth_ira_accessible', 'Roth_Access', 'P', 'P', 16, 'Primary Roth IRA accessible', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_ROTH_IRA_ACCESSIBLE = Field('roth_access.spouse_roth_ira_accessible', 'Roth_Access', 'Q', 'Q', 17, 'Spouse Roth IRA accessible', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_ACCESSIBLE = Field('roth_access.primary_workplace_roth_accessible', 'Roth_Access', 'R', 'R', 18, 'Primary workplace Roth accessible', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_ACCESSIBLE = Field('roth_access.spouse_workplace_roth_accessible', 'Roth_Access', 'S', 'S', 19, 'Spouse workplace Roth accessible', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_ROTH_ACCESSIBLE = Field('roth_access.roth_accessible', 'Roth_Access', 'T', 'T', 20, 'Roth accessible', 'usd_nominal', 'number', 'facts')
ROTH_ACCESS_PRIMARY_ROTH_IRA_DRAW = Field('roth_access.primary_roth_ira_draw', 'Roth_Access', 'U', 'U', 21, 'Primary Roth IRA draw', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_SPOUSE_ROTH_IRA_DRAW = Field('roth_access.spouse_roth_ira_draw', 'Roth_Access', 'V', 'V', 22, 'Spouse Roth IRA draw', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_DRAW = Field('roth_access.primary_workplace_roth_draw', 'Roth_Access', 'W', 'W', 23, 'Primary workplace Roth draw', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_DRAW = Field('roth_access.spouse_workplace_roth_draw', 'Roth_Access', 'X', 'X', 24, 'Spouse workplace Roth draw', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_PRIMARY_SAVINGS = Field('roth_access.primary_savings', 'Roth_Access', 'Y', 'Y', 25, 'Primary savings', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_SAVINGS = Field('roth_access.spouse_savings', 'Roth_Access', 'Z', 'Z', 26, 'Spouse savings', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_CONVERSION = Field('roth_access.primary_conversion', 'Roth_Access', 'AA', 'AA', 27, 'Primary conversion', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_SPOUSE_CONVERSION = Field('roth_access.spouse_conversion', 'Roth_Access', 'AB', 'AB', 28, 'Spouse conversion', 'usd_nominal', 'number', 'funding')
ROTH_ACCESS_PRIMARY_BASIS_REMAINING = Field('roth_access.primary_basis_remaining', 'Roth_Access', 'AC', 'AC', 29, 'Primary basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_BASIS_REMAINING = Field('roth_access.spouse_basis_remaining', 'Roth_Access', 'AD', 'AD', 30, 'Spouse basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_CONVERSION_BASIS_REMAINING = Field('roth_access.primary_conversion_basis_remaining', 'Roth_Access', 'AE', 'AE', 31, 'Primary conversion basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_CONVERSION_BASIS_REMAINING = Field('roth_access.spouse_conversion_basis_remaining', 'Roth_Access', 'AF', 'AF', 32, 'Spouse conversion basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_SEASONED_BASIS_REMAINING = Field('roth_access.primary_seasoned_basis_remaining', 'Roth_Access', 'AG', 'AG', 33, 'Primary seasoned basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_SEASONED_BASIS_REMAINING = Field('roth_access.spouse_seasoned_basis_remaining', 'Roth_Access', 'AH', 'AH', 34, 'Spouse seasoned basis remaining', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING = Field('roth_access.primary_roth_ira_closing', 'Roth_Access', 'AI', 'AI', 35, 'Primary Roth IRA closing', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING = Field('roth_access.spouse_roth_ira_closing', 'Roth_Access', 'AJ', 'AJ', 36, 'Spouse Roth IRA closing', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING = Field('roth_access.primary_workplace_roth_closing', 'Roth_Access', 'AK', 'AK', 37, 'Primary workplace Roth closing', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING = Field('roth_access.spouse_workplace_roth_closing', 'Roth_Access', 'AL', 'AL', 38, 'Spouse workplace Roth closing', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_ROTH_CLOSING = Field('roth_access.roth_closing', 'Roth_Access', 'AM', 'AM', 39, 'Roth closing', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_PRIMARY_SAVINGS_CAPACITY = Field('roth_access.primary_savings_capacity', 'Roth_Access', 'AN', 'AN', 40, 'Primary savings capacity', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_SPOUSE_SAVINGS_CAPACITY = Field('roth_access.spouse_savings_capacity', 'Roth_Access', 'AO', 'AO', 41, 'Spouse savings capacity', 'usd_nominal', 'number', 'settle')
ROTH_ACCESS_ROTH_NET_TRANSFER = Field('roth_access.roth_net_transfer', 'Roth_Access', 'AP', 'AP', 42, 'Roth net transfer', 'usd_nominal', 'number', 'settle')
CHECKS_YEAR = Field('checks.year', 'Checks', 'A', 'A', 1, 'Year', 'year', 'integer', 'facts')
CHECKS_AGE = Field('checks.age', 'Checks', 'B', 'B', 2, 'Age', 'age', 'integer', 'facts')
CHECKS_CASH_BALANCE_ERROR = Field('checks.cash_balance_error', 'Checks', 'C', 'C', 3, 'Cash balance error', 'usd_nominal', 'number', 'identity')
CHECKS_TAX_BALANCE_ERROR = Field('checks.tax_balance_error', 'Checks', 'D', 'D', 4, 'Tax balance error', 'usd_nominal', 'number', 'identity')
CHECKS_ROTH_BALANCE_ERROR = Field('checks.roth_balance_error', 'Checks', 'E', 'E', 5, 'Roth balance error', 'usd_nominal', 'number', 'identity')
CHECKS_PORTFOLIO_FLOW_ERROR = Field('checks.portfolio_flow_error', 'Checks', 'F', 'F', 6, 'Portfolio flow error', 'usd_nominal', 'number', 'identity')
CHECKS_ROTH_DRAW_OVER_ACCESS = Field('checks.roth_draw_over_access', 'Checks', 'G', 'G', 7, 'Roth draw over access', 'usd_nominal', 'number', 'identity')
CHECKS_NEGATIVE_ACCOUNT_BALANCE = Field('checks.negative_account_balance', 'Checks', 'H', 'H', 8, 'Negative account balance', 'usd_nominal', 'number', 'identity')
CHECKS_FUNDING_CALCULATION = Field('checks.funding_calculation', 'Checks', 'I', 'I', 9, 'Funding calculation', 'text', 'text', 'funding')
CHECKS_RECONCILIATION = Field('checks.reconciliation', 'Checks', 'J', 'J', 10, 'Reconciliation', 'text', 'text', 'identity')
CHECKS_ACA_CREDIT_RECONCILIATION = Field('checks.aca_credit_reconciliation', 'Checks', 'K', 'K', 11, 'ACA credit reconciliation', 'usd_nominal', 'number', 'identity')
CHECKS_HSA_OVER_ELIGIBLE_COSTS = Field('checks.hsa_over_eligible_costs', 'Checks', 'L', 'L', 12, 'HSA over eligible costs', 'usd_nominal', 'number', 'identity')
CHECKS_TAXABLE_BASIS_RECONCILIATION = Field('checks.taxable_basis_reconciliation', 'Checks', 'M', 'M', 13, 'Taxable basis reconciliation', 'usd_nominal', 'number', 'identity')
YEAR_POLICY_YEAR = Field('year_policy.year', 'Year_Policy', 'A', '', 1, 'Year', 'year', 'integer', 'facts')
YEAR_POLICY_FEDERAL_DEDUCTION = Field('year_policy.federal_deduction', 'Year_Policy', 'B', '', 2, 'Federal deduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_LOSS_LIMIT = Field('year_policy.loss_limit', 'Year_Policy', 'C', '', 3, 'Loss limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SS_LOW = Field('year_policy.ss_low', 'Year_Policy', 'D', '', 4, 'SS low', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SS_HIGH = Field('year_policy.ss_high', 'Year_Policy', 'E', '', 5, 'SS high', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SS_LOW_RATE = Field('year_policy.ss_low_rate', 'Year_Policy', 'F', '', 6, 'SS low rate', 'rate', 'number', 'policy')
YEAR_POLICY_SS_HIGH_RATE = Field('year_policy.ss_high_rate', 'Year_Policy', 'G', '', 7, 'SS high rate', 'rate', 'number', 'policy')
YEAR_POLICY_NIIT_RATE = Field('year_policy.niit_rate', 'Year_Policy', 'H', '', 8, 'NIIT rate', 'rate', 'number', 'policy')
YEAR_POLICY_NIIT_THRESHOLD = Field('year_policy.niit_threshold', 'Year_Policy', 'I', '', 9, 'NIIT threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_AMT_EXEMPTION = Field('year_policy.amt_exemption', 'Year_Policy', 'J', '', 10, 'AMT exemption', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_AMT_PHASEOUT = Field('year_policy.amt_phaseout', 'Year_Policy', 'K', '', 11, 'AMT phaseout', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_AMT_PHASEOUT_RATE = Field('year_policy.amt_phaseout_rate', 'Year_Policy', 'L', '', 12, 'AMT phaseout rate', 'rate', 'number', 'policy')
YEAR_POLICY_AMT_THRESHOLD = Field('year_policy.amt_threshold', 'Year_Policy', 'M', '', 13, 'AMT threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_AMT_RATE = Field('year_policy.amt_rate', 'Year_Policy', 'N', '', 14, 'AMT rate', 'rate', 'number', 'policy')
YEAR_POLICY_AMT_UPPER_RATE = Field('year_policy.amt_upper_rate', 'Year_Policy', 'O', '', 15, 'AMT upper rate', 'rate', 'number', 'policy')
YEAR_POLICY_PAYROLL_WAGE_CAP = Field('year_policy.payroll_wage_cap', 'Year_Policy', 'P', '', 16, 'Payroll wage cap', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_PAYROLL_SS_RATE = Field('year_policy.payroll_ss_rate', 'Year_Policy', 'Q', '', 17, 'Payroll SS rate', 'rate', 'number', 'policy')
YEAR_POLICY_PAYROLL_MEDICARE_RATE = Field('year_policy.payroll_medicare_rate', 'Year_Policy', 'R', '', 18, 'Payroll medicare rate', 'rate', 'number', 'policy')
YEAR_POLICY_PAYROLL_ADD_MEDICARE_RATE = Field('year_policy.payroll_add_medicare_rate', 'Year_Policy', 'S', '', 19, 'Payroll add medicare rate', 'rate', 'number', 'policy')
YEAR_POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD = Field('year_policy.payroll_add_medicare_threshold', 'Year_Policy', 'T', '', 20, 'Payroll add medicare threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SENIOR_DEDUCTION_COUNT = Field('year_policy.senior_deduction_count', 'Year_Policy', 'U', '', 21, 'Senior deduction count', 'count', 'integer', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_1 = Field('year_policy.ordinary_floor_1', 'Year_Policy', 'V', '', 22, 'Ordinary floor 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_2 = Field('year_policy.ordinary_floor_2', 'Year_Policy', 'W', '', 23, 'Ordinary floor 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_3 = Field('year_policy.ordinary_floor_3', 'Year_Policy', 'X', '', 24, 'Ordinary floor 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_4 = Field('year_policy.ordinary_floor_4', 'Year_Policy', 'Y', '', 25, 'Ordinary floor 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_5 = Field('year_policy.ordinary_floor_5', 'Year_Policy', 'Z', '', 26, 'Ordinary floor 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_6 = Field('year_policy.ordinary_floor_6', 'Year_Policy', 'AA', '', 27, 'Ordinary floor 6', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_FLOOR_7 = Field('year_policy.ordinary_floor_7', 'Year_Policy', 'AB', '', 28, 'Ordinary floor 7', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_FLOOR_1 = Field('year_policy.gains_floor_1', 'Year_Policy', 'AC', '', 29, 'Gains floor 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_FLOOR_2 = Field('year_policy.gains_floor_2', 'Year_Policy', 'AD', '', 30, 'Gains floor 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_FLOOR_3 = Field('year_policy.gains_floor_3', 'Year_Policy', 'AE', '', 31, 'Gains floor 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ACA_BAND_1_START = Field('year_policy.aca_band_1_start', 'Year_Policy', 'AF', '', 32, 'ACA band 1 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_1_END = Field('year_policy.aca_band_1_end', 'Year_Policy', 'AG', '', 33, 'ACA band 1 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_1_LOW = Field('year_policy.aca_band_1_low', 'Year_Policy', 'AH', '', 34, 'ACA band 1 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_1_HIGH = Field('year_policy.aca_band_1_high', 'Year_Policy', 'AI', '', 35, 'ACA band 1 high', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_2_START = Field('year_policy.aca_band_2_start', 'Year_Policy', 'AJ', '', 36, 'ACA band 2 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_2_END = Field('year_policy.aca_band_2_end', 'Year_Policy', 'AK', '', 37, 'ACA band 2 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_2_LOW = Field('year_policy.aca_band_2_low', 'Year_Policy', 'AL', '', 38, 'ACA band 2 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_2_HIGH = Field('year_policy.aca_band_2_high', 'Year_Policy', 'AM', '', 39, 'ACA band 2 high', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_3_START = Field('year_policy.aca_band_3_start', 'Year_Policy', 'AN', '', 40, 'ACA band 3 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_3_END = Field('year_policy.aca_band_3_end', 'Year_Policy', 'AO', '', 41, 'ACA band 3 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_3_LOW = Field('year_policy.aca_band_3_low', 'Year_Policy', 'AP', '', 42, 'ACA band 3 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_3_HIGH = Field('year_policy.aca_band_3_high', 'Year_Policy', 'AQ', '', 43, 'ACA band 3 high', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_4_START = Field('year_policy.aca_band_4_start', 'Year_Policy', 'AR', '', 44, 'ACA band 4 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_4_END = Field('year_policy.aca_band_4_end', 'Year_Policy', 'AS', '', 45, 'ACA band 4 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_4_LOW = Field('year_policy.aca_band_4_low', 'Year_Policy', 'AT', '', 46, 'ACA band 4 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_4_HIGH = Field('year_policy.aca_band_4_high', 'Year_Policy', 'AU', '', 47, 'ACA band 4 high', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_5_START = Field('year_policy.aca_band_5_start', 'Year_Policy', 'AV', '', 48, 'ACA band 5 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_5_END = Field('year_policy.aca_band_5_end', 'Year_Policy', 'AW', '', 49, 'ACA band 5 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_5_LOW = Field('year_policy.aca_band_5_low', 'Year_Policy', 'AX', '', 50, 'ACA band 5 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_5_HIGH = Field('year_policy.aca_band_5_high', 'Year_Policy', 'AY', '', 51, 'ACA band 5 high', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_6_START = Field('year_policy.aca_band_6_start', 'Year_Policy', 'AZ', '', 52, 'ACA band 6 start', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_6_END = Field('year_policy.aca_band_6_end', 'Year_Policy', 'BA', '', 53, 'ACA band 6 end', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_6_LOW = Field('year_policy.aca_band_6_low', 'Year_Policy', 'BB', '', 54, 'ACA band 6 low', 'rate', 'number', 'policy')
YEAR_POLICY_ACA_BAND_6_HIGH = Field('year_policy.aca_band_6_high', 'Year_Policy', 'BC', '', 55, 'ACA band 6 high', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_1 = Field('year_policy.ordinary_rate_1', 'Year_Policy', 'BD', '', 56, 'Ordinary rate 1', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_2 = Field('year_policy.ordinary_rate_2', 'Year_Policy', 'BE', '', 57, 'Ordinary rate 2', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_3 = Field('year_policy.ordinary_rate_3', 'Year_Policy', 'BF', '', 58, 'Ordinary rate 3', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_4 = Field('year_policy.ordinary_rate_4', 'Year_Policy', 'BG', '', 59, 'Ordinary rate 4', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_5 = Field('year_policy.ordinary_rate_5', 'Year_Policy', 'BH', '', 60, 'Ordinary rate 5', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_6 = Field('year_policy.ordinary_rate_6', 'Year_Policy', 'BI', '', 61, 'Ordinary rate 6', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_RATE_7 = Field('year_policy.ordinary_rate_7', 'Year_Policy', 'BJ', '', 62, 'Ordinary rate 7', 'rate', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_1 = Field('year_policy.ordinary_base_1', 'Year_Policy', 'BK', '', 63, 'Ordinary base 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_2 = Field('year_policy.ordinary_base_2', 'Year_Policy', 'BL', '', 64, 'Ordinary base 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_3 = Field('year_policy.ordinary_base_3', 'Year_Policy', 'BM', '', 65, 'Ordinary base 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_4 = Field('year_policy.ordinary_base_4', 'Year_Policy', 'BN', '', 66, 'Ordinary base 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_5 = Field('year_policy.ordinary_base_5', 'Year_Policy', 'BO', '', 67, 'Ordinary base 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_6 = Field('year_policy.ordinary_base_6', 'Year_Policy', 'BP', '', 68, 'Ordinary base 6', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ORDINARY_BASE_7 = Field('year_policy.ordinary_base_7', 'Year_Policy', 'BQ', '', 69, 'Ordinary base 7', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_RATE_1 = Field('year_policy.gains_rate_1', 'Year_Policy', 'BR', '', 70, 'Gains rate 1', 'rate', 'number', 'policy')
YEAR_POLICY_GAINS_RATE_2 = Field('year_policy.gains_rate_2', 'Year_Policy', 'BS', '', 71, 'Gains rate 2', 'rate', 'number', 'policy')
YEAR_POLICY_GAINS_RATE_3 = Field('year_policy.gains_rate_3', 'Year_Policy', 'BT', '', 72, 'Gains rate 3', 'rate', 'number', 'policy')
YEAR_POLICY_GAINS_BASE_1 = Field('year_policy.gains_base_1', 'Year_Policy', 'BU', '', 73, 'Gains base 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_BASE_2 = Field('year_policy.gains_base_2', 'Year_Policy', 'BV', '', 74, 'Gains base 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_GAINS_BASE_3 = Field('year_policy.gains_base_3', 'Year_Policy', 'BW', '', 75, 'Gains base 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_STATE_KIND = Field('year_policy.state_kind', 'Year_Policy', 'BX', '', 76, 'State kind', 'text', 'text', 'policy')
YEAR_POLICY_CA_DEDUCTION = Field('year_policy.ca_deduction', 'Year_Policy', 'BY', '', 77, 'CA deduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_1 = Field('year_policy.ca_floor_1', 'Year_Policy', 'BZ', '', 78, 'CA floor 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_2 = Field('year_policy.ca_floor_2', 'Year_Policy', 'CA', '', 79, 'CA floor 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_3 = Field('year_policy.ca_floor_3', 'Year_Policy', 'CB', '', 80, 'CA floor 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_4 = Field('year_policy.ca_floor_4', 'Year_Policy', 'CC', '', 81, 'CA floor 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_5 = Field('year_policy.ca_floor_5', 'Year_Policy', 'CD', '', 82, 'CA floor 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_6 = Field('year_policy.ca_floor_6', 'Year_Policy', 'CE', '', 83, 'CA floor 6', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_7 = Field('year_policy.ca_floor_7', 'Year_Policy', 'CF', '', 84, 'CA floor 7', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_8 = Field('year_policy.ca_floor_8', 'Year_Policy', 'CG', '', 85, 'CA floor 8', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_FLOOR_9 = Field('year_policy.ca_floor_9', 'Year_Policy', 'CH', '', 86, 'CA floor 9', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_RATE_1 = Field('year_policy.ca_rate_1', 'Year_Policy', 'CI', '', 87, 'CA rate 1', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_2 = Field('year_policy.ca_rate_2', 'Year_Policy', 'CJ', '', 88, 'CA rate 2', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_3 = Field('year_policy.ca_rate_3', 'Year_Policy', 'CK', '', 89, 'CA rate 3', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_4 = Field('year_policy.ca_rate_4', 'Year_Policy', 'CL', '', 90, 'CA rate 4', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_5 = Field('year_policy.ca_rate_5', 'Year_Policy', 'CM', '', 91, 'CA rate 5', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_6 = Field('year_policy.ca_rate_6', 'Year_Policy', 'CN', '', 92, 'CA rate 6', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_7 = Field('year_policy.ca_rate_7', 'Year_Policy', 'CO', '', 93, 'CA rate 7', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_8 = Field('year_policy.ca_rate_8', 'Year_Policy', 'CP', '', 94, 'CA rate 8', 'rate', 'number', 'policy')
YEAR_POLICY_CA_RATE_9 = Field('year_policy.ca_rate_9', 'Year_Policy', 'CQ', '', 95, 'CA rate 9', 'rate', 'number', 'policy')
YEAR_POLICY_CA_BASE_1 = Field('year_policy.ca_base_1', 'Year_Policy', 'CR', '', 96, 'CA base 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_2 = Field('year_policy.ca_base_2', 'Year_Policy', 'CS', '', 97, 'CA base 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_3 = Field('year_policy.ca_base_3', 'Year_Policy', 'CT', '', 98, 'CA base 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_4 = Field('year_policy.ca_base_4', 'Year_Policy', 'CU', '', 99, 'CA base 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_5 = Field('year_policy.ca_base_5', 'Year_Policy', 'CV', '', 100, 'CA base 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_6 = Field('year_policy.ca_base_6', 'Year_Policy', 'CW', '', 101, 'CA base 6', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_7 = Field('year_policy.ca_base_7', 'Year_Policy', 'CX', '', 102, 'CA base 7', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_8 = Field('year_policy.ca_base_8', 'Year_Policy', 'CY', '', 103, 'CA base 8', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_BASE_9 = Field('year_policy.ca_base_9', 'Year_Policy', 'CZ', '', 104, 'CA base 9', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_SURTAX_THRESHOLD = Field('year_policy.ca_surtax_threshold', 'Year_Policy', 'DA', '', 105, 'CA surtax threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_SURTAX_RATE = Field('year_policy.ca_surtax_rate', 'Year_Policy', 'DB', '', 106, 'CA surtax rate', 'rate', 'number', 'policy')
YEAR_POLICY_CA_CREDIT = Field('year_policy.ca_credit', 'Year_Policy', 'DC', '', 107, 'CA credit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_CREDIT_COUNT = Field('year_policy.ca_credit_count', 'Year_Policy', 'DD', '', 108, 'CA credit count', 'count', 'integer', 'policy')
YEAR_POLICY_CA_CREDIT_THRESHOLD = Field('year_policy.ca_credit_threshold', 'Year_Policy', 'DE', '', 109, 'CA credit threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_CREDIT_REDUCTION = Field('year_policy.ca_credit_reduction', 'Year_Policy', 'DF', '', 110, 'CA credit reduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_CREDIT_STEP = Field('year_policy.ca_credit_step', 'Year_Policy', 'DG', '', 111, 'CA credit step', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CA_HAS_SDI_RATE = Field('year_policy.ca_has_sdi_rate', 'Year_Policy', 'DH', '', 112, 'CA has SDI rate', 'flag', 'integer', 'policy')
YEAR_POLICY_CA_SDI_RATE = Field('year_policy.ca_sdi_rate', 'Year_Policy', 'DI', '', 113, 'CA SDI rate', 'rate', 'number', 'policy')
YEAR_POLICY_CA_POLICY_V1 = Field('year_policy.ca_policy_v1', 'Year_Policy', 'DJ', '', 114, 'CA policy v1', 'flag', 'integer', 'policy')
YEAR_POLICY_CA_STEPS_REVIEW = Field('year_policy.ca_steps_review', 'Year_Policy', 'DK', '', 115, 'CA steps review', 'flag', 'integer', 'policy')
YEAR_POLICY_STATE_YEAR = Field('year_policy.state_year', 'Year_Policy', 'DL', '', 116, 'State year', 'year', 'integer', 'policy')
YEAR_POLICY_STATE_FIRST_YEAR = Field('year_policy.state_first_year', 'Year_Policy', 'DM', '', 117, 'State first year', 'year', 'integer', 'policy')
YEAR_POLICY_STATE_JOINT = Field('year_policy.state_joint', 'Year_Policy', 'DN', '', 118, 'State joint', 'flag', 'integer', 'policy')
YEAR_POLICY_STATE_PRIMARY_AGE = Field('year_policy.state_primary_age', 'Year_Policy', 'DO', '', 119, 'State primary age', 'age', 'integer', 'policy')
YEAR_POLICY_STATE_SPOUSE_AGE = Field('year_policy.state_spouse_age', 'Year_Policy', 'DP', '', 120, 'State spouse age', 'age', 'integer', 'policy')
YEAR_POLICY_STATE_TAX_INDEX = Field('year_policy.state_tax_index', 'Year_Policy', 'DQ', '', 121, 'State tax index', 'index', 'number', 'policy')
YEAR_POLICY_STATE_INFLATION = Field('year_policy.state_inflation', 'Year_Policy', 'DR', '', 122, 'State inflation', 'rate', 'number', 'policy')
YEAR_POLICY_STATE_FEDERAL_DEDUCTION = Field('year_policy.state_federal_deduction', 'Year_Policy', 'DS', '', 123, 'State federal deduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_STATE_WAGE_BASE = Field('year_policy.state_wage_base', 'Year_Policy', 'DT', '', 124, 'State wage base', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_KS_DEDUCTION = Field('year_policy.ks_deduction', 'Year_Policy', 'DU', '', 125, 'KS deduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_KS_EXEMPTION = Field('year_policy.ks_exemption', 'Year_Policy', 'DV', '', 126, 'KS exemption', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_OR_DEDUCTION = Field('year_policy.or_deduction', 'Year_Policy', 'DW', '', 127, 'OR deduction', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_MO_PENSION_CAP = Field('year_policy.mo_pension_cap', 'Year_Policy', 'DX', '', 128, 'MO pension cap', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_MO_PENSION_LIMIT = Field('year_policy.mo_pension_limit', 'Year_Policy', 'DY', '', 129, 'MO pension limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_MO_DEDUCTION_CAP = Field('year_policy.mo_deduction_cap', 'Year_Policy', 'DZ', '', 130, 'MO deduction cap', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_KS_TAX_YEAR = Field('year_policy.ks_tax_year', 'Year_Policy', 'EA', '', 131, 'KS tax year', 'year', 'integer', 'policy')
YEAR_POLICY_KS_SOURCE_YEAR = Field('year_policy.ks_source_year', 'Year_Policy', 'EB', '', 132, 'KS source year', 'year', 'integer', 'policy')
YEAR_POLICY_KS_PROJECTED = Field('year_policy.ks_projected', 'Year_Policy', 'EC', '', 133, 'KS projected', 'flag', 'integer', 'policy')
YEAR_POLICY_SCHEDULE_COUNT = Field('year_policy.schedule_count', 'Year_Policy', 'ED', '', 134, 'Schedule count', 'count', 'integer', 'policy')
YEAR_POLICY_FEDERAL_DEDUCTION_BASE_YEAR = Field('year_policy.federal_deduction_base_year', 'Year_Policy', 'EE', '', 135, 'Federal deduction base year', 'year', 'integer', 'policy')
YEAR_POLICY_AMT_EXEMPTION_BASE_YEAR = Field('year_policy.amt_exemption_base_year', 'Year_Policy', 'EF', '', 136, 'AMT exemption base year', 'year', 'integer', 'policy')
YEAR_POLICY_AMT_PHASEOUT_BASE_YEAR = Field('year_policy.amt_phaseout_base_year', 'Year_Policy', 'EG', '', 137, 'AMT phaseout base year', 'year', 'integer', 'policy')
YEAR_POLICY_AMT_THRESHOLD_BASE_YEAR = Field('year_policy.amt_threshold_base_year', 'Year_Policy', 'EH', '', 138, 'AMT threshold base year', 'year', 'integer', 'policy')
YEAR_POLICY_PAYROLL_WAGE_CAP_BASE_YEAR = Field('year_policy.payroll_wage_cap_base_year', 'Year_Policy', 'EI', '', 139, 'Payroll wage cap base year', 'year', 'integer', 'policy')
YEAR_POLICY_ORDINARY_FLOORS_BASE_YEAR = Field('year_policy.ordinary_floors_base_year', 'Year_Policy', 'EJ', '', 140, 'Ordinary floors base year', 'year', 'integer', 'policy')
YEAR_POLICY_GAINS_FLOORS_BASE_YEAR = Field('year_policy.gains_floors_base_year', 'Year_Policy', 'EK', '', 141, 'Gains floors base year', 'year', 'integer', 'policy')
YEAR_POLICY_CA_DEDUCTION_BASE_YEAR = Field('year_policy.ca_deduction_base_year', 'Year_Policy', 'EL', '', 142, 'CA deduction base year', 'year', 'integer', 'policy')
YEAR_POLICY_CA_FLOORS_BASE_YEAR = Field('year_policy.ca_floors_base_year', 'Year_Policy', 'EM', '', 143, 'CA floors base year', 'year', 'integer', 'policy')
YEAR_POLICY_CA_CREDIT_BASE_YEAR = Field('year_policy.ca_credit_base_year', 'Year_Policy', 'EN', '', 144, 'CA credit base year', 'year', 'integer', 'policy')
YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR = Field('year_policy.ca_credit_threshold_base_year', 'Year_Policy', 'EO', '', 145, 'CA credit threshold base year', 'year', 'integer', 'policy')
YEAR_POLICY_DEFERRAL_LIMIT = Field('year_policy.deferral_limit', 'Year_Policy', 'EP', '', 146, 'Deferral limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CATCH_UP_LIMIT = Field('year_policy.catch_up_limit', 'Year_Policy', 'EQ', '', 147, 'Catch-up limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CATCH_UP_60_63_LIMIT = Field('year_policy.catch_up_60_63_limit', 'Year_Policy', 'ER', '', 148, 'Catch-up 60-63 limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ANNUAL_ADDITIONS_LIMIT = Field('year_policy.annual_additions_limit', 'Year_Policy', 'ES', '', 149, 'Annual additions limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_ROTH_CATCH_UP_WAGE_THRESHOLD = Field('year_policy.roth_catch_up_wage_threshold', 'Year_Policy', 'ET', '', 150, 'Roth catch-up wage threshold', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_HSA_SELF_ONLY_LIMIT = Field('year_policy.hsa_self_only_limit', 'Year_Policy', 'EU', '', 151, 'HSA self-only limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_HSA_FAMILY_LIMIT = Field('year_policy.hsa_family_limit', 'Year_Policy', 'EV', '', 152, 'HSA family limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_HSA_CATCH_UP_LIMIT = Field('year_policy.hsa_catch_up_limit', 'Year_Policy', 'EW', '', 153, 'HSA catch-up limit', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR = Field('year_policy.contribution_limits_base_year', 'Year_Policy', 'EX', '', 154, 'Contribution limits base year', 'year', 'integer', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_1 = Field('year_policy.surcharge_floor_single_1', 'Year_Policy', 'EY', '', 155, 'Surcharge floor single 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_2 = Field('year_policy.surcharge_floor_single_2', 'Year_Policy', 'EZ', '', 156, 'Surcharge floor single 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_3 = Field('year_policy.surcharge_floor_single_3', 'Year_Policy', 'FA', '', 157, 'Surcharge floor single 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_4 = Field('year_policy.surcharge_floor_single_4', 'Year_Policy', 'FB', '', 158, 'Surcharge floor single 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_5 = Field('year_policy.surcharge_floor_single_5', 'Year_Policy', 'FC', '', 159, 'Surcharge floor single 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_JOINT_1 = Field('year_policy.surcharge_floor_joint_1', 'Year_Policy', 'FD', '', 160, 'Surcharge floor joint 1', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_JOINT_2 = Field('year_policy.surcharge_floor_joint_2', 'Year_Policy', 'FE', '', 161, 'Surcharge floor joint 2', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_JOINT_3 = Field('year_policy.surcharge_floor_joint_3', 'Year_Policy', 'FF', '', 162, 'Surcharge floor joint 3', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_JOINT_4 = Field('year_policy.surcharge_floor_joint_4', 'Year_Policy', 'FG', '', 163, 'Surcharge floor joint 4', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_FLOOR_JOINT_5 = Field('year_policy.surcharge_floor_joint_5', 'Year_Policy', 'FH', '', 164, 'Surcharge floor joint 5', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_AMOUNT_1 = Field('year_policy.surcharge_amount_1', 'Year_Policy', 'FI', '', 165, 'Surcharge amount 1 (dollars per person per year)', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_AMOUNT_2 = Field('year_policy.surcharge_amount_2', 'Year_Policy', 'FJ', '', 166, 'Surcharge amount 2 (dollars per person per year)', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_AMOUNT_3 = Field('year_policy.surcharge_amount_3', 'Year_Policy', 'FK', '', 167, 'Surcharge amount 3 (dollars per person per year)', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_AMOUNT_4 = Field('year_policy.surcharge_amount_4', 'Year_Policy', 'FL', '', 168, 'Surcharge amount 4 (dollars per person per year)', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_AMOUNT_5 = Field('year_policy.surcharge_amount_5', 'Year_Policy', 'FM', '', 169, 'Surcharge amount 5 (dollars per person per year)', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SURCHARGE_BASE_YEAR = Field('year_policy.surcharge_base_year', 'Year_Policy', 'FN', '', 170, 'Surcharge base year', 'year', 'integer', 'policy')
YEAR_POLICY_EARNINGS_TEST_EXEMPT_BELOW_FRA = Field('year_policy.earnings_test_exempt_below_fra', 'Year_Policy', 'FO', '', 171, 'Earnings test exempt below FRA', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_EARNINGS_TEST_EXEMPT_FRA_YEAR = Field('year_policy.earnings_test_exempt_fra_year', 'Year_Policy', 'FP', '', 172, 'Earnings test exempt FRA year', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_EARNINGS_TEST_BASE_YEAR = Field('year_policy.earnings_test_base_year', 'Year_Policy', 'FQ', '', 173, 'Earnings test base year', 'year', 'integer', 'policy')
YEAR_POLICY_RMD_DIVISOR = Field('year_policy.rmd_divisor', 'Year_Policy', 'FR', '', 174, 'RMD divisor', 'index', 'number', 'policy')
YEAR_POLICY_SENIOR_DEDUCTION_PER_PERSON = Field('year_policy.senior_deduction_per_person', 'Year_Policy', 'FS', '', 175, 'Senior deduction per person', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SENIOR_PHASEOUT_START_SINGLE = Field('year_policy.senior_phaseout_start_single', 'Year_Policy', 'FT', '', 176, 'Senior phaseout start single', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SENIOR_PHASEOUT_START_JOINT = Field('year_policy.senior_phaseout_start_joint', 'Year_Policy', 'FU', '', 177, 'Senior phaseout start joint', 'usd_nominal', 'number', 'policy')
YEAR_POLICY_SENIOR_PHASEOUT_RATE = Field('year_policy.senior_phaseout_rate', 'Year_Policy', 'FV', '', 178, 'Senior phaseout rate', 'rate', 'number', 'policy')
YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT = Field('year_policy.senior_deduction_qualified_count', 'Year_Policy', 'FW', '', 179, 'Senior deduction qualified count', 'count', 'integer', 'policy')
FUNDING_DETAIL_YEAR = Field('funding_detail.year', 'Funding_Detail', 'A', '', 1, 'Year', 'year', 'integer', 'facts')
FUNDING_DETAIL_AGE = Field('funding_detail.age', 'Funding_Detail', 'B', '', 2, 'Age', 'age', 'integer', 'facts')
FUNDING_DETAIL_STATUS = Field('funding_detail.status', 'Funding_Detail', 'C', '', 3, 'Status', 'text', 'text', 'funding')
FUNDING_DETAIL_SELECTED_DRAW = Field('funding_detail.selected_draw', 'Funding_Detail', 'D', '', 4, 'Selected draw', 'usd_nominal', 'number', 'funding')
FUNDING_DETAIL_POSTED_REQUEST = Field('funding_detail.posted_request', 'Funding_Detail', 'E', '', 5, 'Posted request', 'usd_nominal', 'number', 'funding')
FUNDING_DETAIL_POSTED_LOWER_REQUEST = Field('funding_detail.posted_lower_request', 'Funding_Detail', 'F', '', 6, 'Posted lower request', 'usd_nominal', 'number', 'funding')
FUNDING_DETAIL_LEGAL_KIND = Field('funding_detail.legal_kind', 'Funding_Detail', 'G', '', 7, 'Legal kind', 'text', 'text', 'funding')
FUNDING_DETAIL_ONLY_DRAW_IS_M = Field('funding_detail.only_draw_is_m', 'Funding_Detail', 'H', '', 8, 'Only draw is M', 'flag', 'integer', 'funding')
FUNDING_DETAIL_EDGE_CENT = Field('funding_detail.edge_cent', 'Funding_Detail', 'I', '', 9, 'Edge cent', 'flag', 'integer', 'funding')
FUNDING_DETAIL_EXHAUSTION_POINT = Field('funding_detail.exhaustion_point', 'Funding_Detail', 'J', '', 10, 'Exhaustion point', 'flag', 'integer', 'funding')
FUNDING_DETAIL_PASSES = Field('funding_detail.passes', 'Funding_Detail', 'K', '', 11, 'Passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_CONVERSION_PASS = Field('funding_detail.conversion_pass', 'Funding_Detail', 'L', '', 12, 'Conversion pass', 'flag', 'integer', 'funding')
FUNDING_DETAIL_SHORT = Field('funding_detail.short', 'Funding_Detail', 'M', '', 13, 'Short', 'flag', 'integer', 'settle')
FUNDING_DETAIL_SHORTFALL_REASON = Field('funding_detail.shortfall_reason', 'Funding_Detail', 'N', '', 14, 'Shortfall reason', 'text', 'text', 'settle')
FUNDING_DETAIL_LOCAL_QUOTES_ALL_PASSES = Field('funding_detail.local_quotes_all_passes', 'Funding_Detail', 'O', '', 15, 'Local quotes all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_PLAIN_QUOTES_ALL_PASSES = Field('funding_detail.plain_quotes_all_passes', 'Funding_Detail', 'P', '', 16, 'Plain quotes all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_PIECES_ALL_PASSES = Field('funding_detail.pieces_all_passes', 'Funding_Detail', 'Q', '', 17, 'Pieces all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_NEAR_TIES_ALL_PASSES = Field('funding_detail.near_ties_all_passes', 'Funding_Detail', 'R', '', 18, 'Near ties all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_MOVES_DOWN_ALL_PASSES = Field('funding_detail.moves_down_all_passes', 'Funding_Detail', 'S', '', 19, 'Moves down all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_BETWEEN_DOLLARS_ALL_PASSES = Field('funding_detail.between_dollars_all_passes', 'Funding_Detail', 'T', '', 20, 'Between dollars all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_EDGES_ALL_PASSES = Field('funding_detail.edges_all_passes', 'Funding_Detail', 'U', '', 21, 'Edges all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_EDGES_ON_A_CENT_ALL_PASSES = Field('funding_detail.edges_on_a_cent_all_passes', 'Funding_Detail', 'V', '', 22, 'Edges on a cent all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_DECLARED_JUMPS_ALL_PASSES = Field('funding_detail.declared_jumps_all_passes', 'Funding_Detail', 'W', '', 23, 'Declared jumps all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_FLAT_JUMPS_ALL_PASSES = Field('funding_detail.flat_jumps_all_passes', 'Funding_Detail', 'X', '', 24, 'Flat jumps all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_CONSTANT_TAX_ALL_PASSES = Field('funding_detail.constant_tax_all_passes', 'Funding_Detail', 'Y', '', 25, 'Constant tax all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_PAID_INSIDE_THE_ALLOWANCE_ALL_PASSES = Field('funding_detail.paid_inside_the_allowance_all_passes', 'Funding_Detail', 'Z', '', 26, 'Paid inside the allowance all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_STAIRCASE_RUNS_ALL_PASSES = Field('funding_detail.staircase_runs_all_passes', 'Funding_Detail', 'AA', '', 27, 'Staircase runs all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_BISECTION_STEPS_ALL_PASSES = Field('funding_detail.bisection_steps_all_passes', 'Funding_Detail', 'AB', '', 28, 'Bisection steps all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_CENT_SEARCHES_ALL_PASSES = Field('funding_detail.cent_searches_all_passes', 'Funding_Detail', 'AC', '', 29, 'Cent searches all passes', 'count', 'integer', 'funding')
FUNDING_DETAIL_LOCAL_QUOTES_SETTLED_PASS = Field('funding_detail.local_quotes_settled_pass', 'Funding_Detail', 'AD', '', 30, 'Local quotes settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_PLAIN_QUOTES_SETTLED_PASS = Field('funding_detail.plain_quotes_settled_pass', 'Funding_Detail', 'AE', '', 31, 'Plain quotes settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_PIECES_SETTLED_PASS = Field('funding_detail.pieces_settled_pass', 'Funding_Detail', 'AF', '', 32, 'Pieces settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_NEAR_TIES_SETTLED_PASS = Field('funding_detail.near_ties_settled_pass', 'Funding_Detail', 'AG', '', 33, 'Near ties settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_MOVES_DOWN_SETTLED_PASS = Field('funding_detail.moves_down_settled_pass', 'Funding_Detail', 'AH', '', 34, 'Moves down settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_BETWEEN_DOLLARS_SETTLED_PASS = Field('funding_detail.between_dollars_settled_pass', 'Funding_Detail', 'AI', '', 35, 'Between dollars settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_EDGES_SETTLED_PASS = Field('funding_detail.edges_settled_pass', 'Funding_Detail', 'AJ', '', 36, 'Edges settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_EDGES_ON_A_CENT_SETTLED_PASS = Field('funding_detail.edges_on_a_cent_settled_pass', 'Funding_Detail', 'AK', '', 37, 'Edges on a cent settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_DECLARED_JUMPS_SETTLED_PASS = Field('funding_detail.declared_jumps_settled_pass', 'Funding_Detail', 'AL', '', 38, 'Declared jumps settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_FLAT_JUMPS_SETTLED_PASS = Field('funding_detail.flat_jumps_settled_pass', 'Funding_Detail', 'AM', '', 39, 'Flat jumps settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_CONSTANT_TAX_SETTLED_PASS = Field('funding_detail.constant_tax_settled_pass', 'Funding_Detail', 'AN', '', 40, 'Constant tax settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_PAID_INSIDE_THE_ALLOWANCE_SETTLED_PASS = Field('funding_detail.paid_inside_the_allowance_settled_pass', 'Funding_Detail', 'AO', '', 41, 'Paid inside the allowance settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_STAIRCASE_RUNS_SETTLED_PASS = Field('funding_detail.staircase_runs_settled_pass', 'Funding_Detail', 'AP', '', 42, 'Staircase runs settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_BISECTION_STEPS_SETTLED_PASS = Field('funding_detail.bisection_steps_settled_pass', 'Funding_Detail', 'AQ', '', 43, 'Bisection steps settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_CENT_SEARCHES_SETTLED_PASS = Field('funding_detail.cent_searches_settled_pass', 'Funding_Detail', 'AR', '', 44, 'Cent searches settled pass', 'count', 'integer', 'funding')
FUNDING_DETAIL_REVIEW_RULE = Field('funding_detail.review_rule', 'Funding_Detail', 'AS', '', 45, 'Review rule', 'text', 'text', 'funding')
FUNDING_DETAIL_REVIEW_PIECE = Field('funding_detail.review_piece', 'Funding_Detail', 'AT', '', 46, 'Review piece', 'count', 'integer', 'funding')
FUNDING_DETAIL_REVIEW_DETAIL = Field('funding_detail.review_detail', 'Funding_Detail', 'AU', '', 47, 'Review detail', 'text', 'text', 'funding')

COLUMNS: dict[str, tuple[Field, ...]] = {
    'Projection': (
        PROJECTION_PLAN_YEAR_NUMBER,
        PROJECTION_CALENDAR_YEAR,
        PROJECTION_PRIMARY_AGE,
        PROJECTION_SPOUSE_AGE,
        PROJECTION_PHASE,
        PROJECTION_FILING_STATUS,
        PROJECTION_INFLATION_INDEX,
        PROJECTION_TAX_INDEX_FACTOR,
        PROJECTION_GROSS_WAGES,
        PROJECTION_DEFERRALS_401K,
        PROJECTION_HSA_CONTRIBUTION,
        PROJECTION_EMPLOYER_MATCH,
        PROJECTION_ROTH_IRA_SAVINGS_FUNDED,
        PROJECTION_SOCIAL_SECURITY,
        PROJECTION_OTHER_TAXABLE_INCOME,
        PROJECTION_HSA_REIMBURSEMENT_FOR_ELIGIBLE_HEALTHCARE,
        PROJECTION_CASH_NEED_BEFORE_CURRENT_TAX,
        PROJECTION_SEPP_72T_PAYMENT,
        PROJECTION_RMD_REQUIRED,
        PROJECTION_FORCED_DISTRIBUTIONS,
        PROJECTION_ORDINARY_INCOME_HEADROOM,
        PROJECTION_TAXABLE_WITHDRAWAL,
        PROJECTION_TRADITIONAL_WITHDRAWAL,
        PROJECTION_ACCESSIBLE_ROTH_AT_YEAR_START,
        PROJECTION_ROTH_WITHDRAWAL,
        PROJECTION_ESSENTIAL_FUNDING_SHORTFALL,
        PROJECTION_ROTH_CONVERSION,
        PROJECTION_BASIS_PER_TAXABLE_DOLLAR,
        PROJECTION_TAXABLE_ACCOUNT_INTEREST,
        PROJECTION_NON_SOCIAL_SECURITY_ORDINARY_INCOME,
        PROJECTION_REALIZED_GAIN_OR_LOSS,
        PROJECTION_QUALIFIED_DIVIDENDS,
        PROJECTION_TAX_EXEMPT_INTEREST,
        PROJECTION_PROVISIONAL_INCOME,
        PROJECTION_TAXABLE_SOCIAL_SECURITY,
        PROJECTION_FEDERAL_ORDINARY_INCOME,
        PROJECTION_FEDERAL_AGI,
        PROJECTION_FEDERAL_STANDARD_DEDUCTION,
        PROJECTION_FEDERAL_ORDINARY_TAXABLE,
        PROJECTION_FEDERAL_ORDINARY_TAX,
        PROJECTION_FEDERAL_LTCG_TAX,
        PROJECTION_NIIT,
        PROJECTION_ADDITIONAL_FEDERAL_AMT,
        PROJECTION_PAYROLL_TAX,
        PROJECTION_STATE_TAXABLE_INCOME,
        PROJECTION_STATE_INCOME_TAX,
        PROJECTION_STATE_PAYROLL_TAX,
        PROJECTION_CURRENT_YEAR_TAX,
        PROJECTION_SPENDING,
        PROJECTION_ONE_OFF_EXPENSES,
        PROJECTION_LONG_TERM_CARE,
        PROJECTION_IRMAA_SURCHARGE,
        PROJECTION_GROSS_HEALTHCARE_BEFORE_MARKETPLACE_CREDIT,
        PROJECTION_TAXABLE_SAVINGS_DEPOSITED,
        PROJECTION_TAXABLE_BALANCE,
        PROJECTION_TAXABLE_COST_BASIS,
        PROJECTION_TRADITIONAL_BALANCE,
        PROJECTION_ROTH_BALANCE,
        PROJECTION_HSA_BALANCE,
        PROJECTION_TOTAL_PORTFOLIO,
        PROJECTION_DEFERRED_TAX_ON_TRADITIONAL,
        PROJECTION_AFTER_TAX_NET_WORTH,
        PROJECTION_FI_TARGET,
        PROJECTION_ACA_MAGI,
        PROJECTION_MAGI_TO_FPL,
        PROJECTION_PORTFOLIO_IN_TODAYS_DOLLARS,
        PROJECTION_NET_PORTFOLIO_CASH_FLOW,
        PROJECTION_IMPLIED_PORTFOLIO_RETURN,
        PROJECTION_PORTFOLIO_IN_HORIZON,
        PROJECTION_SHORTFALL_IN_HORIZON,
        PROJECTION_FI_REACHED_FLAG,
        PROJECTION_PRIMARY_WAGES,
        PROJECTION_SPOUSE_WAGES,
        PROJECTION_FEDERAL_CAPITAL_INCOME_IN_AGI,
        PROJECTION_FEDERAL_CAPITAL_LOSS_CARRYFORWARD,
        PROJECTION_CALIFORNIA_CAPITAL_INCOME_IN_AGI,
        PROJECTION_CALIFORNIA_CAPITAL_LOSS_CARRYFORWARD,
        PROJECTION_AMT_TAXABLE_AFTER_EXEMPTION,
        PROJECTION_AMT_INCOME_ELIGIBLE_FOR_GAIN_RATES,
        PROJECTION_TENTATIVE_MINIMUM_TAX,
        PROJECTION_STATE_ADJUSTED_GROSS_INCOME,
        PROJECTION_STATE_EXEMPTION_CREDIT,
        PROJECTION_TAXABLE_BASIS_REMOVED,
        PROJECTION_BASIS_ADDED_TO_RETAINED_INVESTMENTS,
        PROJECTION_SOCIAL_SECURITY_PRICE_INDEX,
        PROJECTION_HOUSEHOLD_PROFILE,
        PROJECTION_DEFERRAL_EXCESS_PRIMARY,
        PROJECTION_DEFERRAL_EXCESS_SPOUSE,
        PROJECTION_HSA_CONTRIBUTION_EXCESS,
        PROJECTION_EMPLOYER_UNMADE_PRIMARY,
        PROJECTION_EMPLOYER_UNMADE_SPOUSE,
        PROJECTION_CONTRIBUTION_STATUS_PRIMARY,
        PROJECTION_CONTRIBUTION_STATUS_SPOUSE,
        PROJECTION_HSA_CONTRIBUTION_STATUS,
        PROJECTION_BENEFIT_INDEX_PRIMARY,
        PROJECTION_BENEFIT_INDEX_SPOUSE,
        PROJECTION_BENEFIT_GROSS_PRIMARY,
        PROJECTION_BENEFIT_GROSS_SPOUSE,
        PROJECTION_BENEFIT_WITHHELD_PRIMARY,
        PROJECTION_BENEFIT_WITHHELD_SPOUSE,
        PROJECTION_BENEFIT_RECEIVED_PRIMARY,
        PROJECTION_BENEFIT_RECEIVED_SPOUSE,
        PROJECTION_BENEFIT_GROSS_TOTAL,
        PROJECTION_BENEFIT_WITHHELD_TOTAL,
        PROJECTION_BENEFIT_TIMING_STATUS_PRIMARY,
        PROJECTION_BENEFIT_TIMING_STATUS_SPOUSE,
        PROJECTION_RMD_START_AGE_STATUTORY,
        PROJECTION_RMD_START_AGE_USED,
        PROJECTION_RMD_START_AGE_BASIS,
        PROJECTION_SURCHARGE_MAGI_USED,
        PROJECTION_SURCHARGE_LOOKBACK_STATUS,
        PROJECTION_SURCHARGE_TIER_PRIMARY,
        PROJECTION_SURCHARGE_TIER_SPOUSE,
        PROJECTION_SENIOR_DEDUCTION,
    ),
    'Cash_Flow': (
        CASH_FLOW_YEAR,
        CASH_FLOW_AGE,
        CASH_FLOW_CASH_INCOME,
        CASH_FLOW_REQUIRED_SPENDING,
        CASH_FLOW_HSA_PAID,
        CASH_FLOW_OPENING_TAX_PAYABLE,
        CASH_FLOW_ROTH_TARGET,
        CASH_FLOW_TAXABLE_AVAILABLE,
        CASH_FLOW_TRADITIONAL_AVAILABLE,
        CASH_FLOW_ROTH_AVAILABLE,
        CASH_FLOW_GROSS_DRAW_CAPACITY,
        CASH_FLOW_FUNDING_STATUS,
        CASH_FLOW_CURRENT_TAX,
        CASH_FLOW_TAX_PAID,
        CASH_FLOW_ENDING_TAX_PAYABLE,
        CASH_FLOW_SPENDING_PAID,
        CASH_FLOW_UNPAID_SPENDING,
        CASH_FLOW_ROTH_CONTRIBUTION,
        CASH_FLOW_UNFUNDED_ROTH_TARGET,
        CASH_FLOW_TAXABLE_DEPOSIT,
        CASH_FLOW_CASH_RESIDUAL,
        CASH_FLOW_ESSENTIAL_SHORTFALL,
        CASH_FLOW_NET_CASH_NEED_BEFORE_TAX,
        CASH_FLOW_ELIGIBLE_ROTH_SAVINGS_CAP,
        CASH_FLOW_CASH_BEFORE_PAYMENTS,
        CASH_FLOW_DRAW_SEARCH_WIDTH,
        CASH_FLOW_ELIGIBLE_ASSETS_BEFORE_DRAWS,
        CASH_FLOW_CASH_INCOME_BEFORE_PREMIUM_CREDIT,
        CASH_FLOW_ACA_PREMIUM_CREDIT,
        CASH_FLOW_CASH_BALANCE_ERROR,
        CASH_FLOW_TAX_BALANCE_ERROR,
        CASH_FLOW_ROTH_BALANCE_ERROR,
        CASH_FLOW_PORTFOLIO_FLOW_ERROR,
        CASH_FLOW_ROTH_DRAW_OVER_ACCESS,
        CASH_FLOW_NEGATIVE_ACCOUNT_BALANCE,
        CASH_FLOW_ACA_CREDIT_RECONCILIATION,
        CASH_FLOW_HSA_OVER_ELIGIBLE_COSTS,
        CASH_FLOW_TAXABLE_BASIS_RECONCILIATION,
        CASH_FLOW_RECONCILIATION,
        CASH_FLOW_PAY_AFTER_PRE_TAX_SAVINGS,
        CASH_FLOW_SOCIAL_SECURITY,
        CASH_FLOW_OTHER_SPENDABLE_INCOME,
        CASH_FLOW_OUTSIDE_CASH_INTEREST,
        CASH_FLOW_OPENING_UNPAID_SPENDING,
        CASH_FLOW_PRIOR_SPENDING_REPAID,
        CASH_FLOW_CURRENT_SPENDING_PAID,
        CASH_FLOW_NEWLY_UNPAID_SPENDING,
        CASH_FLOW_CUMULATIVE_NEWLY_UNPAID_SPENDING,
        CASH_FLOW_SPENDING_OBLIGATION_RECONCILIATION,
    ),
    'Healthcare': (
        HEALTHCARE_YEAR,
        HEALTHCARE_PRIMARY_AGE,
        HEALTHCARE_SPOUSE_AGE,
        HEALTHCARE_PRIMARY_COVERAGE,
        HEALTHCARE_SPOUSE_COVERAGE,
        HEALTHCARE_PRIMARY_PREMIUMS,
        HEALTHCARE_SPOUSE_PREMIUMS,
        HEALTHCARE_PRIMARY_QUALIFIED_EXPENSES,
        HEALTHCARE_SPOUSE_QUALIFIED_EXPENSES,
        HEALTHCARE_OTHER_EXPENSES,
        HEALTHCARE_LONG_TERM_CARE,
        HEALTHCARE_MEDICARE_INCOME_SURCHARGE,
        HEALTHCARE_ELIGIBLE_MARKETPLACE_PREMIUMS,
        HEALTHCARE_ELIGIBLE_MARKETPLACE_BENCHMARK,
        HEALTHCARE_APPLICABLE_POVERTY_GUIDELINE,
        HEALTHCARE_GROSS_HEALTHCARE_COST,
        HEALTHCARE_HSA_QUALIFIED_HEALTHCARE,
        HEALTHCARE_MARKETPLACE_TAX_CREDIT,
        HEALTHCARE_NET_HEALTHCARE_COST,
        HEALTHCARE_HEALTHCARE_STATUS,
        HEALTHCARE_PRIMARY_CREDIT_ELIGIBLE,
        HEALTHCARE_SPOUSE_CREDIT_ELIGIBLE,
        HEALTHCARE_PRIMARY_MEDICARE,
        HEALTHCARE_SPOUSE_MEDICARE,
        HEALTHCARE_IRMAA_LOOKBACK_MAGI,
        HEALTHCARE_IRMAA_LOOKBACK_FILING_STATUS,
        HEALTHCARE_IRMAA_PER_BENEFICIARY,
        HEALTHCARE_QUALIFIED_INSURANCE_PREMIUMS,
        HEALTHCARE_MARKETPLACE_HOUSEHOLD_MAGI,
        HEALTHCARE_MARKETPLACE_MAGI_TO_FPL,
        HEALTHCARE_HSA_REIMBURSEMENT,
        HEALTHCARE_HEALTHCARE_PAID_FROM_CASH,
        HEALTHCARE_HSA_QUALIFIED_BUDGET_PORTION,
        HEALTHCARE_HSA_QUALIFIED_LTC_PORTION,
    ),
    'Roth_Access': (
        ROTH_ACCESS_YEAR,
        ROTH_ACCESS_PRIMARY_AGE,
        ROTH_ACCESS_SPOUSE_AGE,
        ROTH_ACCESS_PRIMARY_ROTH_IRA_OPENING,
        ROTH_ACCESS_SPOUSE_ROTH_IRA_OPENING,
        ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_OPENING,
        ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_OPENING,
        ROTH_ACCESS_PRIMARY_ELIGIBLE_OPENING_BASIS,
        ROTH_ACCESS_SPOUSE_ELIGIBLE_OPENING_BASIS,
        ROTH_ACCESS_PRIMARY_CONVERSION_BASIS,
        ROTH_ACCESS_SPOUSE_CONVERSION_BASIS,
        ROTH_ACCESS_PRIMARY_SEASONED_BASIS,
        ROTH_ACCESS_SPOUSE_SEASONED_BASIS,
        ROTH_ACCESS_PRIMARY_ROTH_IRA_FIRST_YEAR,
        ROTH_ACCESS_SPOUSE_ROTH_IRA_FIRST_YEAR,
        ROTH_ACCESS_PRIMARY_ROTH_IRA_ACCESSIBLE,
        ROTH_ACCESS_SPOUSE_ROTH_IRA_ACCESSIBLE,
        ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_ACCESSIBLE,
        ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_ACCESSIBLE,
        ROTH_ACCESS_ROTH_ACCESSIBLE,
        ROTH_ACCESS_PRIMARY_ROTH_IRA_DRAW,
        ROTH_ACCESS_SPOUSE_ROTH_IRA_DRAW,
        ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_DRAW,
        ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_DRAW,
        ROTH_ACCESS_PRIMARY_SAVINGS,
        ROTH_ACCESS_SPOUSE_SAVINGS,
        ROTH_ACCESS_PRIMARY_CONVERSION,
        ROTH_ACCESS_SPOUSE_CONVERSION,
        ROTH_ACCESS_PRIMARY_BASIS_REMAINING,
        ROTH_ACCESS_SPOUSE_BASIS_REMAINING,
        ROTH_ACCESS_PRIMARY_CONVERSION_BASIS_REMAINING,
        ROTH_ACCESS_SPOUSE_CONVERSION_BASIS_REMAINING,
        ROTH_ACCESS_PRIMARY_SEASONED_BASIS_REMAINING,
        ROTH_ACCESS_SPOUSE_SEASONED_BASIS_REMAINING,
        ROTH_ACCESS_PRIMARY_ROTH_IRA_CLOSING,
        ROTH_ACCESS_SPOUSE_ROTH_IRA_CLOSING,
        ROTH_ACCESS_PRIMARY_WORKPLACE_ROTH_CLOSING,
        ROTH_ACCESS_SPOUSE_WORKPLACE_ROTH_CLOSING,
        ROTH_ACCESS_ROTH_CLOSING,
        ROTH_ACCESS_PRIMARY_SAVINGS_CAPACITY,
        ROTH_ACCESS_SPOUSE_SAVINGS_CAPACITY,
        ROTH_ACCESS_ROTH_NET_TRANSFER,
    ),
    'Checks': (
        CHECKS_YEAR,
        CHECKS_AGE,
        CHECKS_CASH_BALANCE_ERROR,
        CHECKS_TAX_BALANCE_ERROR,
        CHECKS_ROTH_BALANCE_ERROR,
        CHECKS_PORTFOLIO_FLOW_ERROR,
        CHECKS_ROTH_DRAW_OVER_ACCESS,
        CHECKS_NEGATIVE_ACCOUNT_BALANCE,
        CHECKS_FUNDING_CALCULATION,
        CHECKS_RECONCILIATION,
        CHECKS_ACA_CREDIT_RECONCILIATION,
        CHECKS_HSA_OVER_ELIGIBLE_COSTS,
        CHECKS_TAXABLE_BASIS_RECONCILIATION,
    ),
    'Year_Policy': (
        YEAR_POLICY_YEAR,
        YEAR_POLICY_FEDERAL_DEDUCTION,
        YEAR_POLICY_LOSS_LIMIT,
        YEAR_POLICY_SS_LOW,
        YEAR_POLICY_SS_HIGH,
        YEAR_POLICY_SS_LOW_RATE,
        YEAR_POLICY_SS_HIGH_RATE,
        YEAR_POLICY_NIIT_RATE,
        YEAR_POLICY_NIIT_THRESHOLD,
        YEAR_POLICY_AMT_EXEMPTION,
        YEAR_POLICY_AMT_PHASEOUT,
        YEAR_POLICY_AMT_PHASEOUT_RATE,
        YEAR_POLICY_AMT_THRESHOLD,
        YEAR_POLICY_AMT_RATE,
        YEAR_POLICY_AMT_UPPER_RATE,
        YEAR_POLICY_PAYROLL_WAGE_CAP,
        YEAR_POLICY_PAYROLL_SS_RATE,
        YEAR_POLICY_PAYROLL_MEDICARE_RATE,
        YEAR_POLICY_PAYROLL_ADD_MEDICARE_RATE,
        YEAR_POLICY_PAYROLL_ADD_MEDICARE_THRESHOLD,
        YEAR_POLICY_SENIOR_DEDUCTION_COUNT,
        YEAR_POLICY_ORDINARY_FLOOR_1,
        YEAR_POLICY_ORDINARY_FLOOR_2,
        YEAR_POLICY_ORDINARY_FLOOR_3,
        YEAR_POLICY_ORDINARY_FLOOR_4,
        YEAR_POLICY_ORDINARY_FLOOR_5,
        YEAR_POLICY_ORDINARY_FLOOR_6,
        YEAR_POLICY_ORDINARY_FLOOR_7,
        YEAR_POLICY_GAINS_FLOOR_1,
        YEAR_POLICY_GAINS_FLOOR_2,
        YEAR_POLICY_GAINS_FLOOR_3,
        YEAR_POLICY_ACA_BAND_1_START,
        YEAR_POLICY_ACA_BAND_1_END,
        YEAR_POLICY_ACA_BAND_1_LOW,
        YEAR_POLICY_ACA_BAND_1_HIGH,
        YEAR_POLICY_ACA_BAND_2_START,
        YEAR_POLICY_ACA_BAND_2_END,
        YEAR_POLICY_ACA_BAND_2_LOW,
        YEAR_POLICY_ACA_BAND_2_HIGH,
        YEAR_POLICY_ACA_BAND_3_START,
        YEAR_POLICY_ACA_BAND_3_END,
        YEAR_POLICY_ACA_BAND_3_LOW,
        YEAR_POLICY_ACA_BAND_3_HIGH,
        YEAR_POLICY_ACA_BAND_4_START,
        YEAR_POLICY_ACA_BAND_4_END,
        YEAR_POLICY_ACA_BAND_4_LOW,
        YEAR_POLICY_ACA_BAND_4_HIGH,
        YEAR_POLICY_ACA_BAND_5_START,
        YEAR_POLICY_ACA_BAND_5_END,
        YEAR_POLICY_ACA_BAND_5_LOW,
        YEAR_POLICY_ACA_BAND_5_HIGH,
        YEAR_POLICY_ACA_BAND_6_START,
        YEAR_POLICY_ACA_BAND_6_END,
        YEAR_POLICY_ACA_BAND_6_LOW,
        YEAR_POLICY_ACA_BAND_6_HIGH,
        YEAR_POLICY_ORDINARY_RATE_1,
        YEAR_POLICY_ORDINARY_RATE_2,
        YEAR_POLICY_ORDINARY_RATE_3,
        YEAR_POLICY_ORDINARY_RATE_4,
        YEAR_POLICY_ORDINARY_RATE_5,
        YEAR_POLICY_ORDINARY_RATE_6,
        YEAR_POLICY_ORDINARY_RATE_7,
        YEAR_POLICY_ORDINARY_BASE_1,
        YEAR_POLICY_ORDINARY_BASE_2,
        YEAR_POLICY_ORDINARY_BASE_3,
        YEAR_POLICY_ORDINARY_BASE_4,
        YEAR_POLICY_ORDINARY_BASE_5,
        YEAR_POLICY_ORDINARY_BASE_6,
        YEAR_POLICY_ORDINARY_BASE_7,
        YEAR_POLICY_GAINS_RATE_1,
        YEAR_POLICY_GAINS_RATE_2,
        YEAR_POLICY_GAINS_RATE_3,
        YEAR_POLICY_GAINS_BASE_1,
        YEAR_POLICY_GAINS_BASE_2,
        YEAR_POLICY_GAINS_BASE_3,
        YEAR_POLICY_STATE_KIND,
        YEAR_POLICY_CA_DEDUCTION,
        YEAR_POLICY_CA_FLOOR_1,
        YEAR_POLICY_CA_FLOOR_2,
        YEAR_POLICY_CA_FLOOR_3,
        YEAR_POLICY_CA_FLOOR_4,
        YEAR_POLICY_CA_FLOOR_5,
        YEAR_POLICY_CA_FLOOR_6,
        YEAR_POLICY_CA_FLOOR_7,
        YEAR_POLICY_CA_FLOOR_8,
        YEAR_POLICY_CA_FLOOR_9,
        YEAR_POLICY_CA_RATE_1,
        YEAR_POLICY_CA_RATE_2,
        YEAR_POLICY_CA_RATE_3,
        YEAR_POLICY_CA_RATE_4,
        YEAR_POLICY_CA_RATE_5,
        YEAR_POLICY_CA_RATE_6,
        YEAR_POLICY_CA_RATE_7,
        YEAR_POLICY_CA_RATE_8,
        YEAR_POLICY_CA_RATE_9,
        YEAR_POLICY_CA_BASE_1,
        YEAR_POLICY_CA_BASE_2,
        YEAR_POLICY_CA_BASE_3,
        YEAR_POLICY_CA_BASE_4,
        YEAR_POLICY_CA_BASE_5,
        YEAR_POLICY_CA_BASE_6,
        YEAR_POLICY_CA_BASE_7,
        YEAR_POLICY_CA_BASE_8,
        YEAR_POLICY_CA_BASE_9,
        YEAR_POLICY_CA_SURTAX_THRESHOLD,
        YEAR_POLICY_CA_SURTAX_RATE,
        YEAR_POLICY_CA_CREDIT,
        YEAR_POLICY_CA_CREDIT_COUNT,
        YEAR_POLICY_CA_CREDIT_THRESHOLD,
        YEAR_POLICY_CA_CREDIT_REDUCTION,
        YEAR_POLICY_CA_CREDIT_STEP,
        YEAR_POLICY_CA_HAS_SDI_RATE,
        YEAR_POLICY_CA_SDI_RATE,
        YEAR_POLICY_CA_POLICY_V1,
        YEAR_POLICY_CA_STEPS_REVIEW,
        YEAR_POLICY_STATE_YEAR,
        YEAR_POLICY_STATE_FIRST_YEAR,
        YEAR_POLICY_STATE_JOINT,
        YEAR_POLICY_STATE_PRIMARY_AGE,
        YEAR_POLICY_STATE_SPOUSE_AGE,
        YEAR_POLICY_STATE_TAX_INDEX,
        YEAR_POLICY_STATE_INFLATION,
        YEAR_POLICY_STATE_FEDERAL_DEDUCTION,
        YEAR_POLICY_STATE_WAGE_BASE,
        YEAR_POLICY_KS_DEDUCTION,
        YEAR_POLICY_KS_EXEMPTION,
        YEAR_POLICY_OR_DEDUCTION,
        YEAR_POLICY_MO_PENSION_CAP,
        YEAR_POLICY_MO_PENSION_LIMIT,
        YEAR_POLICY_MO_DEDUCTION_CAP,
        YEAR_POLICY_KS_TAX_YEAR,
        YEAR_POLICY_KS_SOURCE_YEAR,
        YEAR_POLICY_KS_PROJECTED,
        YEAR_POLICY_SCHEDULE_COUNT,
        YEAR_POLICY_FEDERAL_DEDUCTION_BASE_YEAR,
        YEAR_POLICY_AMT_EXEMPTION_BASE_YEAR,
        YEAR_POLICY_AMT_PHASEOUT_BASE_YEAR,
        YEAR_POLICY_AMT_THRESHOLD_BASE_YEAR,
        YEAR_POLICY_PAYROLL_WAGE_CAP_BASE_YEAR,
        YEAR_POLICY_ORDINARY_FLOORS_BASE_YEAR,
        YEAR_POLICY_GAINS_FLOORS_BASE_YEAR,
        YEAR_POLICY_CA_DEDUCTION_BASE_YEAR,
        YEAR_POLICY_CA_FLOORS_BASE_YEAR,
        YEAR_POLICY_CA_CREDIT_BASE_YEAR,
        YEAR_POLICY_CA_CREDIT_THRESHOLD_BASE_YEAR,
        YEAR_POLICY_DEFERRAL_LIMIT,
        YEAR_POLICY_CATCH_UP_LIMIT,
        YEAR_POLICY_CATCH_UP_60_63_LIMIT,
        YEAR_POLICY_ANNUAL_ADDITIONS_LIMIT,
        YEAR_POLICY_ROTH_CATCH_UP_WAGE_THRESHOLD,
        YEAR_POLICY_HSA_SELF_ONLY_LIMIT,
        YEAR_POLICY_HSA_FAMILY_LIMIT,
        YEAR_POLICY_HSA_CATCH_UP_LIMIT,
        YEAR_POLICY_CONTRIBUTION_LIMITS_BASE_YEAR,
        YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_1,
        YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_2,
        YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_3,
        YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_4,
        YEAR_POLICY_SURCHARGE_FLOOR_SINGLE_5,
        YEAR_POLICY_SURCHARGE_FLOOR_JOINT_1,
        YEAR_POLICY_SURCHARGE_FLOOR_JOINT_2,
        YEAR_POLICY_SURCHARGE_FLOOR_JOINT_3,
        YEAR_POLICY_SURCHARGE_FLOOR_JOINT_4,
        YEAR_POLICY_SURCHARGE_FLOOR_JOINT_5,
        YEAR_POLICY_SURCHARGE_AMOUNT_1,
        YEAR_POLICY_SURCHARGE_AMOUNT_2,
        YEAR_POLICY_SURCHARGE_AMOUNT_3,
        YEAR_POLICY_SURCHARGE_AMOUNT_4,
        YEAR_POLICY_SURCHARGE_AMOUNT_5,
        YEAR_POLICY_SURCHARGE_BASE_YEAR,
        YEAR_POLICY_EARNINGS_TEST_EXEMPT_BELOW_FRA,
        YEAR_POLICY_EARNINGS_TEST_EXEMPT_FRA_YEAR,
        YEAR_POLICY_EARNINGS_TEST_BASE_YEAR,
        YEAR_POLICY_RMD_DIVISOR,
        YEAR_POLICY_SENIOR_DEDUCTION_PER_PERSON,
        YEAR_POLICY_SENIOR_PHASEOUT_START_SINGLE,
        YEAR_POLICY_SENIOR_PHASEOUT_START_JOINT,
        YEAR_POLICY_SENIOR_PHASEOUT_RATE,
        YEAR_POLICY_SENIOR_DEDUCTION_QUALIFIED_COUNT,
    ),
    'Funding_Detail': (
        FUNDING_DETAIL_YEAR,
        FUNDING_DETAIL_AGE,
        FUNDING_DETAIL_STATUS,
        FUNDING_DETAIL_SELECTED_DRAW,
        FUNDING_DETAIL_POSTED_REQUEST,
        FUNDING_DETAIL_POSTED_LOWER_REQUEST,
        FUNDING_DETAIL_LEGAL_KIND,
        FUNDING_DETAIL_ONLY_DRAW_IS_M,
        FUNDING_DETAIL_EDGE_CENT,
        FUNDING_DETAIL_EXHAUSTION_POINT,
        FUNDING_DETAIL_PASSES,
        FUNDING_DETAIL_CONVERSION_PASS,
        FUNDING_DETAIL_SHORT,
        FUNDING_DETAIL_SHORTFALL_REASON,
        FUNDING_DETAIL_LOCAL_QUOTES_ALL_PASSES,
        FUNDING_DETAIL_PLAIN_QUOTES_ALL_PASSES,
        FUNDING_DETAIL_PIECES_ALL_PASSES,
        FUNDING_DETAIL_NEAR_TIES_ALL_PASSES,
        FUNDING_DETAIL_MOVES_DOWN_ALL_PASSES,
        FUNDING_DETAIL_BETWEEN_DOLLARS_ALL_PASSES,
        FUNDING_DETAIL_EDGES_ALL_PASSES,
        FUNDING_DETAIL_EDGES_ON_A_CENT_ALL_PASSES,
        FUNDING_DETAIL_DECLARED_JUMPS_ALL_PASSES,
        FUNDING_DETAIL_FLAT_JUMPS_ALL_PASSES,
        FUNDING_DETAIL_CONSTANT_TAX_ALL_PASSES,
        FUNDING_DETAIL_PAID_INSIDE_THE_ALLOWANCE_ALL_PASSES,
        FUNDING_DETAIL_STAIRCASE_RUNS_ALL_PASSES,
        FUNDING_DETAIL_BISECTION_STEPS_ALL_PASSES,
        FUNDING_DETAIL_CENT_SEARCHES_ALL_PASSES,
        FUNDING_DETAIL_LOCAL_QUOTES_SETTLED_PASS,
        FUNDING_DETAIL_PLAIN_QUOTES_SETTLED_PASS,
        FUNDING_DETAIL_PIECES_SETTLED_PASS,
        FUNDING_DETAIL_NEAR_TIES_SETTLED_PASS,
        FUNDING_DETAIL_MOVES_DOWN_SETTLED_PASS,
        FUNDING_DETAIL_BETWEEN_DOLLARS_SETTLED_PASS,
        FUNDING_DETAIL_EDGES_SETTLED_PASS,
        FUNDING_DETAIL_EDGES_ON_A_CENT_SETTLED_PASS,
        FUNDING_DETAIL_DECLARED_JUMPS_SETTLED_PASS,
        FUNDING_DETAIL_FLAT_JUMPS_SETTLED_PASS,
        FUNDING_DETAIL_CONSTANT_TAX_SETTLED_PASS,
        FUNDING_DETAIL_PAID_INSIDE_THE_ALLOWANCE_SETTLED_PASS,
        FUNDING_DETAIL_STAIRCASE_RUNS_SETTLED_PASS,
        FUNDING_DETAIL_BISECTION_STEPS_SETTLED_PASS,
        FUNDING_DETAIL_CENT_SEARCHES_SETTLED_PASS,
        FUNDING_DETAIL_REVIEW_RULE,
        FUNDING_DETAIL_REVIEW_PIECE,
        FUNDING_DETAIL_REVIEW_DETAIL,
    ),
}
BY_NAME: dict[str, Field] = {field.name: field for fields in COLUMNS.values() for field in fields}
# Each coded text field's texts, in code order; a code shows CODES[name][code - CODE_BASES[name]].
CODES: dict[str, tuple[str, ...]] = {
    'funding_detail.status': ('Funded', 'Unfunded', 'Needs review'),
    'funding_detail.legal_kind': ('mandatory', 'whole', 'exhaustion', 'edge_cent', 'not_checked'),
    'funding_detail.shortfall_reason': ('between whole dollars', 'shortfall under one cent'),
    'funding_detail.review_rule': ('MissedKnot', 'StepBudget', 'NoProgress', 'UnknownShape'),
    'funding_detail.review_detail': ('reprices', 'legal request below pays', 'second move down', 'listed request passed', 'no advance', 'legal request after not above', 'local quote budget', 'plain quote cannot price', 'schedules cannot describe'),
    'year_policy.state_kind': ('none', 'California', 'Kansas', 'Oregon', 'Missouri', 'Kansas candidate'),
}
# Each code table's base: the code of its first text (0 where the kernel numbers from 0).
CODE_BASES: dict[str, int] = {
    'funding_detail.status': 1,
    'funding_detail.legal_kind': 1,
    'funding_detail.shortfall_reason': 1,
    'funding_detail.review_rule': 1,
    'funding_detail.review_detail': 1,
    'year_policy.state_kind': 0,
}
# The staged fields, blank in every row, each with the task that will write it.
STAGED: dict[str, str] = {
    'projection.deferral_excess_primary': 'cp5-h4-1',
    'projection.deferral_excess_spouse': 'cp5-h4-1',
    'projection.hsa_contribution_excess': 'cp5-h4-5',
    'projection.employer_unmade_primary': 'cp5-h4-3',
    'projection.employer_unmade_spouse': 'cp5-h4-3',
    'projection.contribution_status_primary': 'cp5-h4-1',
    'projection.contribution_status_spouse': 'cp5-h4-1',
    'projection.hsa_contribution_status': 'cp5-h4-5',
    'projection.benefit_index_primary': 'cp5-h1-2',
    'projection.benefit_index_spouse': 'cp5-h1-2',
    'projection.benefit_gross_primary': 'cp5-h1-2',
    'projection.benefit_gross_spouse': 'cp5-h1-2',
    'projection.benefit_withheld_primary': 'cp5-h1-4',
    'projection.benefit_withheld_spouse': 'cp5-h1-4',
    'projection.benefit_received_primary': 'cp5-h1-4',
    'projection.benefit_received_spouse': 'cp5-h1-4',
    'projection.benefit_gross_total': 'cp5-h1-2',
    'projection.benefit_withheld_total': 'cp5-h1-4',
    'projection.benefit_timing_status_primary': 'cp5-h1-4',
    'projection.benefit_timing_status_spouse': 'cp5-h1-4',
    'projection.rmd_start_age_statutory': 'cp5-h7-a',
    'projection.rmd_start_age_used': 'cp5-h7-a',
    'projection.rmd_start_age_basis': 'cp5-h7-a',
    'projection.surcharge_magi_used': 'cp5-h5b',
    'projection.surcharge_lookback_status': 'cp5-h5b',
    'projection.surcharge_tier_primary': 'cp5-h5a',
    'projection.surcharge_tier_spouse': 'cp5-h5a',
    'projection.senior_deduction': 'cp5-m1',
    'healthcare.hsa_qualified_budget_portion': 'cp5-c1',
    'healthcare.hsa_qualified_ltc_portion': 'cp5-c1',
    'year_policy.deferral_limit': 'cp5-h4-1',
    'year_policy.catch_up_limit': 'cp5-h4-2',
    'year_policy.catch_up_60_63_limit': 'cp5-h4-2',
    'year_policy.annual_additions_limit': 'cp5-h4-3',
    'year_policy.roth_catch_up_wage_threshold': 'cp5-h4-4',
    'year_policy.hsa_self_only_limit': 'cp5-h4-5',
    'year_policy.hsa_family_limit': 'cp5-h4-5',
    'year_policy.hsa_catch_up_limit': 'cp5-h4-5',
    'year_policy.contribution_limits_base_year': 'cp5-h4-1',
    'year_policy.surcharge_floor_single_1': 'cp5-h5a',
    'year_policy.surcharge_floor_single_2': 'cp5-h5a',
    'year_policy.surcharge_floor_single_3': 'cp5-h5a',
    'year_policy.surcharge_floor_single_4': 'cp5-h5a',
    'year_policy.surcharge_floor_single_5': 'cp5-h5a',
    'year_policy.surcharge_floor_joint_1': 'cp5-h5a',
    'year_policy.surcharge_floor_joint_2': 'cp5-h5a',
    'year_policy.surcharge_floor_joint_3': 'cp5-h5a',
    'year_policy.surcharge_floor_joint_4': 'cp5-h5a',
    'year_policy.surcharge_floor_joint_5': 'cp5-h5a',
    'year_policy.surcharge_amount_1': 'cp5-h5a',
    'year_policy.surcharge_amount_2': 'cp5-h5a',
    'year_policy.surcharge_amount_3': 'cp5-h5a',
    'year_policy.surcharge_amount_4': 'cp5-h5a',
    'year_policy.surcharge_amount_5': 'cp5-h5a',
    'year_policy.surcharge_base_year': 'cp5-h5a',
    'year_policy.earnings_test_exempt_below_fra': 'cp5-h1-4',
    'year_policy.earnings_test_exempt_fra_year': 'cp5-h1-4',
    'year_policy.earnings_test_base_year': 'cp5-h1-4',
    'year_policy.rmd_divisor': 'cp5-h7-a',
    'year_policy.senior_deduction_per_person': 'cp5-m1',
    'year_policy.senior_phaseout_start_single': 'cp5-m1',
    'year_policy.senior_phaseout_start_joint': 'cp5-m1',
    'year_policy.senior_phaseout_rate': 'cp5-m1',
    'year_policy.senior_deduction_qualified_count': 'cp5-m1',
}
