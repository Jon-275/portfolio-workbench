"""Public text and navigation for the read-only introduction."""

from input_order import START_HERE

# The same words stand on Start Here, Fund_List, page 1 of the report, the website, the README and the getting-started guide.
EDUCATIONAL = (
    'PortfolioWorkbench is an educational planning tool, not financial, tax, investment or legal advice. '
    'Results are estimates based on the figures you enter and do not predict or guarantee what will happen. '
    'Funds are listed as examples, not recommendations. '
    'Consider speaking with a qualified professional before making decisions.'
)

CONTENT = {
    'B3': ('PortfolioWorkbench', 'report_title'),
    'B5': ('Use the example plan to see whether income and savings cover costs through the plan’s ending age.', 'report_body'),
    'B7': ('Try the example', 'report_section'),
    'B8': (START_HERE['B8'], 'report_body'),
    'B10': ('Compare retirement at 65', 'report_section'),
    'B11': (START_HERE['B11'], 'report_body'),
    'B12': (START_HERE['B12'], 'report_link'),
    'B14': ('Calculate, run market risk or print', 'report_section'),
    'B15': ('To calculate the plan, enable macros and select the Calculate plan button on the Summary tab. '
            'The number of paths used in the calculation is on the Risk_Settings tab: 100 paired paths to explore or 1,000 for a larger sample. '
            'Print the Summary after updating.', 'report_body'),
    'B16': ('Open Summary', 'report_link'),
    'B18': ('Save a private copy before entering your figures', 'report_section'),
    'B19': ('Keep the .xlsm format. Use the sheet tabs if a link is unavailable. Appendix opens the detailed schedules and explains the tab colors. '
            'The guides are at https://jon-275.github.io/portfolio-workbench/.', 'report_body'),
    'B20': ('Open Appendix', 'report_link'),
    'B22': ('For education only', 'report_section'),
    'B23': (EDUCATIONAL, 'report_body'),
}

LINKS = {'B12': 'Inputs!A1', 'B16': 'Summary!B3', 'B20': 'Appendix!B3'}
STATE_FILING_COMPARISON = (
    'Save the first Summary. Keep Example plan selected on Inputs and change its retirement age to 65 in D10.'
)
