"""Healthcare inputs, the tax tables they read, and the frame of the annual Healthcare ledger.

The household budget switches each person’s share to the Medicare budget at 65.
Detailed coverage is an opt-in, annual US-contiguous-states model.
The engine prices each year; this module authors the inputs, the headers and blank ledger rows.
"""

from types import ModuleType

from input_order import HSA_CHECKS, SPOUSE_MARKETPLACE_START_ROW as SPOUSE_START_ROW
from input_validation import WORKBOOK_HOUSEHOLD_PROFILE_ROW
import irmaa_history

SHEET = 'Healthcare'
INPUT_STATUS = 'Inputs!$B$125'
# What the status of a year says from the year after a spouse who owned the HSA dies, while the account holds money.
TRANSFERRED_HSA = "HSA treated as the surviving spouse's"
# The statuses of a year whose healthcare is priced. Any other names a figure a person must still enter.
READY = ('OK', 'Legacy budget', TRANSFERRED_HSA)

_OWNER, _CARE_SHARE = HSA_CHECKS
CONTROL_ROWS = (
    ('Detailed healthcare model?', 0, 'Use 0 for a household budget or 1 for costs by person.', 'integer'),
    ('Primary pre-Medicare coverage', 0, '0 None, 1 Marketplace, 2 Other, 3 COBRA. See the Model guide for 4.', 'integer'),
    ('Spouse pre-Medicare coverage', 0, '0 None, 1 Marketplace, 2 Other, 3 COBRA. See the Model guide for 4.', 'integer'),
    ('Primary Medicare starts at age', 65, 'Enter the confirmed start age. Use 126 for no enrollment.', 'integer'),
    ('Spouse Medicare starts at age', 65, 'Enter the confirmed start age. Use 126 for no enrollment.', 'integer'),
    ('Primary pre-Medicare gross premium', 0, 'Enter this person’s yearly premium before credits.', 'dollar'),
    ('Spouse pre-Medicare gross premium', 0, 'Enter this person’s yearly premium before credits.', 'dollar'),
    ('Primary Medicare basic premium', 0, 'Enter yearly basic Medicare premiums. See the Model guide.', 'dollar'),
    ('Spouse Medicare basic premium', 0, 'Enter yearly basic Medicare premiums. See the Model guide.', 'dollar'),
    ('Primary Medigap and other premiums', 0, 'Enter yearly Medigap or other supplemental premiums.', 'dollar'),
    ('Spouse Medigap and other premiums', 0, 'Enter yearly Medigap or other supplemental premiums.', 'dollar'),
    ('Primary qualified out-of-pocket costs', 0, 'Enter yearly medical bills your HSA can cover after insurance.', 'dollar'),
    ('Spouse qualified out-of-pocket costs', 0, 'Enter yearly medical bills your HSA can cover after insurance.', 'dollar'),
    ('Primary other out-of-pocket costs', 0, 'Enter yearly out-of-pocket costs your HSA can’t cover.', 'dollar'),
    ('Spouse other out-of-pocket costs', 0, 'Enter yearly out-of-pocket costs your HSA can’t cover.', 'dollar'),
    ('Primary eligible for Marketplace credit?', 0, 'Use 1 if eligible or 0 otherwise. See the Model guide.', 'integer'),
    ('Spouse eligible for Marketplace credit?', 0, 'Use 1 if eligible or 0 otherwise. See the Model guide.', 'integer'),
    ('Marketplace benchmark: both eligible', 0, 'Enter the yearly benchmark quote for both eligible people.', 'dollar'),
    ('Marketplace benchmark: primary only', 0, 'Enter the yearly benchmark quote for you alone.', 'dollar'),
    ('Marketplace benchmark: spouse only', 0, 'Enter the yearly benchmark quote for your spouse alone.', 'dollar'),
    (_OWNER.label, _OWNER.carry, _OWNER.note, 'integer'),
    ('Medicare surcharge income, prior year', -1, 'Enter income for the year before row 130. Use -1 if unknown.', 'dollar'),
    ('Medicare surcharge income, opening year', -1, 'Enter income for the year in row 130. Use -1 if unknown.', 'dollar'),
    (_CARE_SHARE.label, _CARE_SHARE.carry, _CARE_SHARE.note, _CARE_SHARE.style),
)

SPOUSE_START_LABEL = 'Spouse Marketplace credit starts at age'
SPOUSE_START_NOTE = ('Leave blank or 0 if your spouse’s credit starts at retirement. '
                     'Otherwise enter your spouse’s age in the first credit year.')
SPOUSE_START_ACTIVE = (f'=IF(INDEX($D{SPOUSE_START_ROW}:$F{SPOUSE_START_ROW},1,$B$4)="",0,'
                       f'INDEX($D{SPOUSE_START_ROW}:$F{SPOUSE_START_ROW},1,$B$4))')
SPOUSE_START_CHECK = (f'ISNUMBER(B{SPOUSE_START_ROW}),B{SPOUSE_START_ROW}=INT(B{SPOUSE_START_ROW}),'
                      f'B{SPOUSE_START_ROW}>=0,B{SPOUSE_START_ROW}<=125')

HEADERS = (
    'Year', 'Primary age', 'Spouse age', 'Primary coverage', 'Spouse coverage',
    'Primary premiums', 'Spouse premiums', 'Primary qualified expenses', 'Spouse qualified expenses',
    'Other expenses', 'Long-term care', 'Medicare income surcharge', 'Eligible Marketplace premiums',
    'Eligible Marketplace benchmark', 'Applicable poverty guideline', 'Gross healthcare cost',
    'HSA-qualified healthcare', 'Marketplace tax credit', 'Net healthcare cost', 'Healthcare status',
    'Primary credit eligible', 'Spouse credit eligible', 'Primary Medicare', 'Spouse Medicare',
    'IRMAA lookback MAGI', 'IRMAA lookback filing status', 'IRMAA per beneficiary',
    'Qualified insurance premiums', 'Marketplace household MAGI', 'Marketplace MAGI / FPL',
    'HSA reimbursement', 'Healthcare paid from cash',
)


# The number format of each ledger column in the rows the engine writes.
ROW_STYLES = {**dict.fromkeys(('A', 'B', 'C', 'U', 'V', 'W', 'X'), 'whole'), **dict.fromkeys(('D', 'E', 'T', 'Z'), 'label'),
              'AD': 'percent_active'}


def _tables(m):
    s = 'Tax_Tables'
    m.put(s, 'A202', 'MARKETPLACE PREMIUM TAX CREDIT (2026 RULES)', 'band')
    m.row(s, 203, ('Band starts at', 'Band ends at', 'Initial contribution rate', 'Final contribution rate'), 'header')
    bands = ((1, 1.33, .0210, .0210), (1.33, 1.5, .0314, .0419), (1.5, 2, .0419, .0660),
             (2, 2.5, .0660, .0844), (2.5, 3, .0844, .0996), (3, 4, .0996, .0996))
    for row, band in enumerate(bands, 204):
        m.row(s, row, band, 'percent_active')
    m.put(s, 'A210', 'Source: IRS Rev. Proc. 2025-25. Applies to 2026 only.', 'note')
    m.put(s, 'A211', 'https://www.irs.gov/pub/irs-drop/rp-25-25.pdf', 'note')
    m.put(s, 'A212', 'POVERTY GUIDELINES USED FOR MARKETPLACE COVERAGE: CONTIGUOUS STATES AND DC', 'band')
    m.row(s, 213, ('Marketplace coverage year', 'One-person tax household', 'Two-person tax household'), 'header')
    m.put(s, 'A214', 2026, 'whole')
    m.put(s, 'B214', 15650, 'money')
    m.put(s, 'C214', 21150, 'money')
    m.put(s, 'A215', 2027, 'whole')
    m.put(s, 'B215', 15960, 'money')
    m.put(s, 'C215', 21640, 'money')
    m.put(s, 'A216', '2026 and 2027 coverage use the previous year’s published HHS guideline. Later years use estimated inflation through the year before coverage.', 'note')
    m.put(s, 'A217', 'https://aspe.hhs.gov/topics/poverty-economic-mobility/poverty-guidelines/prior-hhs-poverty-guidelines-federal-register-references', 'note')
    m.row(s,220,('2027 FPL band starts at','Band ends at','Initial contribution rate','Final contribution rate'),'header')
    rates2027=((.0215,.0215),(.0323,.0430),(.0430,.0678),(.0678,.0866),(.0866,.1022),(.1022,.1022))
    for row, ((left,right,_,_),rates) in enumerate(zip(bands,rates2027),221):
        m.row(s,row,(left,right,*rates),'percent_active')
    m.put(s, 'A227', 'Source: IRS Rev. Proc. 2026-26. The 2027 contribution percentages are held constant for later years.', 'note')
    m.put(s, 'A228', 'https://www.irs.gov/irb/2026-31_irb', 'note')


def _inputs(m, *, with_single_filing_profile=False, with_irmaa_history=False):
    s = 'Inputs'
    m.put(s, 'A100', 'HEALTHCARE BY PERSON (OPTIONAL)', 'band')
    for row, (label, default, note, kind) in enumerate(CONTROL_ROWS, 101):
        m.put(s, f'A{row}', label, 'label')
        active_style = 'percent_active' if kind == 'percent' else 'input_active'
        editable_style = 'percent_input' if kind == 'percent' else 'input'
        m.put(s, f'B{row}', f'=INDEX($D{row}:$F{row},1,$B$4)', active_style)
        for col in 'DEF':
            m.put(s, f'{col}{row}', default, editable_style)
        m.put(s, f'G{row}', note, 'note')
        m.put(s, f'H{row}', f'=IF(AND(D{row}=E{row},E{row}=F{row}),"","VARIES")', 'note')
    _spouse_start_input(m)

    ints = tuple((row, low, high) for row, low, high in (
        (102, 0, 4), (103, 0, 4), (104, 0, 126), (105, 0, 126),
        (116, 0, 1), (117, 0, 1), (121, 1, 2),
    ))
    # The current workbook checks the HSA's owner in a Joint plan and its share of care on their own (``HSA_CHECKS``).
    joint_ints = ints[:-1] if with_irmaa_history else ints
    share = () if with_irmaa_history else ('B124>=0', 'B124<=1')
    history_minimum = () if with_irmaa_history else ('MIN(B122:B123)>=-1',)
    numeric = ('COUNT(INDEX(D101:F120,0,B4))=20' if with_irmaa_history
               else 'COUNT(INDEX(D101:F124,0,B4))=24')
    checks = ','.join((
        numeric,
        *(f'B{row}=INT(B{row}),B{row}>={low},B{row}<={high}' for row, low, high in joint_ints),
        'MIN(B106:B115,B118:B120)>=0', *history_minimum, *share,
        'OR(B116=0,B102=1,B102=4)', 'OR(B117=0,B103=1,B103=4)', SPOUSE_START_CHECK,
    ))
    ready = f'AND(B101=1,{checks})'
    if with_single_filing_profile:
        primary_rows = (101, 102, 104, 106, 108, 110, 112, 114, 116, 119, 121, 122, 123, 124)
        if with_irmaa_history:
            primary_rows = tuple(row for row in primary_rows if row not in (122, 123, 124))
        primary_sources = ','.join(f'INDEX(D{r}:F{r},1,B4)' for r in primary_rows)
        primary_checks = ','.join((
            f'COUNT({primary_sources})={len(primary_rows)}',
            *(f'B{row}=INT(B{row}),B{row}>={low},B{row}<={high}'
              for row, low, high in ints if row in primary_rows),
            'MIN(B106,B108,B110,B112,B114,B119)>=0', *history_minimum, *share,
            'OR(B116=0,B102=1,B102=4)',
        ))
        solo = f'EXACT(B{WORKBOOK_HOUSEHOLD_PROFILE_ROW},"Single")'
        ready = f'IF({solo},AND(B101=1,{primary_checks}),{ready})'
    status = (f'=IFERROR(IF(COUNT(INDEX(D101:F101,1,B4))<>1,"Check healthcare inputs",'
              f'IF(B101=0,"OK",IF({ready},"OK","Check healthcare inputs"))),"Check healthcare inputs")')
    m.put(s, 'A125', 'Healthcare input check', 'label')
    m.put(s, 'B125', status, 'note')
    m.put(s, 'G125', 'Check Healthcare for missing quotes or Medicare income.', 'note')
    if with_irmaa_history:
        _return_history_inputs(m)


def _spouse_start_input(m: ModuleType) -> None:
    """Add the spouse's first Marketplace credit age; blank or 0 keeps the credit from retirement."""
    row = SPOUSE_START_ROW
    m.put('Inputs', f'A{row}', SPOUSE_START_LABEL, 'label')
    m.put('Inputs', f'B{row}', SPOUSE_START_ACTIVE, 'input_active')
    for column in 'DEF':
        m.put('Inputs', f'{column}{row}', 0, 'input')
    m.put('Inputs', f'G{row}', SPOUSE_START_NOTE, 'note')
    m.put('Inputs', f'H{row}', f'=IF(AND(D{row}=E{row},E{row}=F{row}),"","VARIES")', 'note')


def _return_history_inputs(m: ModuleType) -> None:
    """Add the filing status and year beside the two historical Medicare incomes."""
    sheet = 'Inputs'
    for entry in irmaa_history.HISTORY:
        m.put(sheet, f'A{entry.magi}', f'Medicare income from the {entry.name}', 'label')
        m.put(sheet, f'G{entry.magi}',
              'For a return Medicare uses, enter adjusted gross income plus tax-exempt interest.', 'note')
        for row, label, note in (
            (entry.status, f'Filing status for the {entry.name}',
             'Use the status on that return. Enter MFJ for married filing jointly or Single.'),
            (entry.year, f'Tax year of the {entry.name}',
             'Use the year on the return. If the opening year changes, check which returns the plan needs.'),
        ):
            m.put(sheet, f'A{row}', label, 'label')
            m.put(sheet, f'B{row}', irmaa_history.selector_formula(row), 'input_active')
            for column in 'DEF':
                m.put(sheet, f'{column}{row}', '', 'input')
            m.put(sheet, f'G{row}', note, 'note')
    where = irmaa_history.HISTORY_CHECK_ROW
    m.put(sheet, f'A{where}', irmaa_history.HISTORY_LABEL, 'label')
    m.put(sheet, f'B{where}', irmaa_history.workbook_status_formula(end_age='$B$53'), 'note')
    m.put(sheet, f'G{where}',
          'A plan needs these returns when someone has Medicare in its first two years, in either healthcare mode.', 'note')


def _healthcare_rows(m: ModuleType) -> None:
    """Write the ledger's title, note and headers, and a blank cell with its number format in each engine row."""
    s = SHEET
    m.put(s, 'A1', 'Healthcare by person', 'title')
    m.put(s, 'A2', 'Costs are annual. Detailed mode separates Marketplace credits, Medicare surcharges and HSA reimbursements.', 'note')
    m.row(s, 4, HEADERS, 'header')
    m.blank_rows(s, {m.L(i): ROW_STYLES.get(m.L(i), 'money') for i in range(1, len(HEADERS) + 1)})


def configure(m: ModuleType, *, with_single_filing_profile: bool = False, with_irmaa_history: bool = False) -> None:
    """Append healthcare controls, tax inputs and the ledger's frame to a plan."""
    if SHEET not in m.MODULES:
        m.MODULES.append(SHEET)
    _tables(m)
    _inputs(m, with_single_filing_profile=with_single_filing_profile, with_irmaa_history=with_irmaa_history)
    _healthcare_rows(m)
    m.put('Projection', 'BA4', 'Gross healthcare before Marketplace credit')
    m.put('Projection', 'P4', 'HSA reimbursement for eligible healthcare')
