"""Physical coordinates and labels shared by market pricing, exports and workbook readers.

The trial rectangle holds 1,000 fixed and 1,000 flexible outcomes plus 33 stresses.
The three funding rows store an opening and annual amounts, 38 fields per row of
history. Funding columns are addressed by zero-based position within each year.
"""

FIRST_CAPTURE_ROW = 8
ANNUAL_CAPACITY = 126
TRIAL_ANNUAL_FIRST = 34
TRIAL_RECORD_COLUMN = TRIAL_ANNUAL_FIRST + 2 * ANNUAL_CAPACITY

FUNDING_ANNUAL_FIRST = 4
FUNDING_YEAR_WIDTH = 38
FUNDING_CLOSING_OFFSET = 27
FUNDING_RECORD_COLUMN = FUNDING_ANNUAL_FIRST + ANNUAL_CAPACITY * FUNDING_YEAR_WIDTH


class trial:
    """Market outcome columns with parallel real and nominal histories."""

    SHEET = 'Risk_Trials'
    # The live assumption record and the market readiness message, both on Engine_State (cutover unit K9-3m).
    CONTEXT = 'Engine_State!$BB$3'
    READY = 'Engine_State!$AL$3'
    CAPACITY = 1000
    FIRST = FIRST_CAPTURE_ROW
    LAST = FIRST + 2 * CAPACITY + 33 - 1
    ANNUAL_FIRST = TRIAL_ANNUAL_FIRST
    ANNUAL_CAPACITY = ANNUAL_CAPACITY
    SIGNATURE_COLUMN = TRIAL_RECORD_COLUMN
    SIGNATURE = 'JZ'
    RANK = 'KA'
    FAILURE_RANK = 'KB'
    FIELDS = (
        'Assumptions used',
        'Calculation valid',
        'Paid every year’s costs',
        'First shortfall age',
        'Largest unpaid balance, today’s dollars',
        'Ending portfolio, today’s dollars',
        'Ending portfolio, future dollars',
        'Years with spending cuts',
        'Total cuts, today’s dollars',
        'First shortfall year',
        'Price index at first shortfall',
        'First unpaid balance, today’s dollars',
        'First unpaid spending, today’s dollars',
        'First unpaid tax, today’s dollars',
        'Spending due at first shortfall, today’s dollars',
        'Tax due at first shortfall, today’s dollars',
        'Income available at first shortfall, today’s dollars',
        'Income used at first shortfall, today’s dollars',
        'HSA used at first shortfall, today’s dollars',
        'HSA-eligible costs at first shortfall, today’s dollars',
        'Brokerage available at first shortfall, today’s dollars',
        'Brokerage used at first shortfall, today’s dollars',
        'Traditional available at first shortfall, today’s dollars',
        'Traditional used at first shortfall, today’s dollars',
        'Roth available at first shortfall, today’s dollars',
        'Roth used at first shortfall, today’s dollars',
        'Refresh date',
        'Ending unpaid tax, today’s dollars',
        'Ending unpaid spending, today’s dollars',
        'Ending price index',
        'First unpaid balance, future dollars',
        'Selected end age',
    )


class funding_paths:
    """Three representative histories with a final context column."""

    DATA_SHEET = 'Funding_Path_Data'
    FIRST_ROW = FIRST_CAPTURE_ROW
    LAST_ROW = FIRST_ROW + 2
    FIELD_COUNT = FUNDING_YEAR_WIDTH
    SIGNATURE_COLUMN = FUNDING_RECORD_COLUMN
    LAST_COLUMN = SIGNATURE_COLUMN - 1
    SIGNATURE = 'GBH'
    FIELDS = (
        ('Year', 0, 'year'),
        ('Age', 1, 'age'),
        ('Price index', 2, 'index'),
        ('Income available', 3, 'money'),
        ('Income used', 4, 'money'),
        ('Living costs', 5, 'money'),
        ('One-time costs', 6, 'money'),
        ('Gross healthcare', 7, 'money'),
        ('Spending due, including prior bills', 8, 'money'),
        ('Tax due, including prior tax', 9, 'money'),
        ('HSA-eligible healthcare', 10, 'money'),
        ('HSA used', 11, 'money'),
        ('Tax paid', 12, 'money'),
        ('Spending paid', 13, 'money'),
        ('Brokerage available', 14, 'money'),
        ('Traditional available under plan rules', 15, 'money'),
        ('Roth available under plan rules', 16, 'money'),
        ('Brokerage withdrawn', 17, 'money'),
        ('Traditional withdrawn', 18, 'money'),
        ('Roth withdrawn', 19, 'money'),
        ('Roth conversion', 20, 'money'),
        ('Roth IRA savings', 21, 'money'),
        ('Taxable deposit', 22, 'money'),
        ('Brokerage closing balance', 23, 'money'),
        ('Traditional closing balance', 24, 'money'),
        ('Roth closing balance', 25, 'money'),
        ('HSA closing balance', 26, 'money'),
        ('Total closing portfolio', 27, 'money'),
        ('Outstanding tax', 28, 'money'),
        ('Outstanding spending', 29, 'money'),
        ('Newly unpaid spending', 30, 'money'),
        ('Prior spending repaid', 31, 'money'),
        ('Cumulative newly unpaid spending', 32, 'money'),
        ('Temporary living-cost cut', 33, 'money'),
        ('Social Security', 34, 'money'),
        ('Pay before tax and savings', 35, 'money'),
        ('Cash residual', 36, 'money'),
        ('Current-year tax', 37, 'money'),
    )
