"""Public text and navigation for the read-only introduction."""

from input_order import START_HERE

CONTENT = {
    'B3': ('Retirement planner', 'report_title'),
    'B5': ('Use the fictional plan to see whether income and savings cover costs through the plan’s end age.', 'report_body'),
    'B7': ('Try the example', 'report_section'),
    'B8': (START_HERE['B8'], 'report_body'),
    'B10': ('Compare retirement at 65', 'report_section'),
    'B11': (START_HERE['B11'], 'report_body'),
    'B12': (START_HERE['B12'], 'report_link'),
    'B14': ('Calculate, run market risk or print', 'report_section'),
    'B15': ('The download has no market results. The buttons are on the right of Summary. Calculate plan updates the plan. '
            'Run market risk needs a current plan. The number of paths is on Risk_Settings: 100 paired paths to explore or 1,000 for a larger sample. '
            'Both need macros, so follow your macro policy. Print Summary when the plan is current. '
            'It says whether market risk is current too.', 'report_body'),
    'B16': ('Open Summary', 'report_link'),
    'B18': ('Save a private copy before entering your figures', 'report_section'),
    'B19': ('Keep the .xlsm format. Use the sheet tabs if a link is unavailable. Appendix opens the detailed schedules and explains the tab colors.', 'report_body'),
    'B20': ('Open Appendix', 'report_link'),
}

LINKS = {'B12': 'Inputs!A1', 'B16': 'Summary!B3', 'B20': 'Appendix!B3'}
STATE_FILING_COMPARISON = (
    'Save the first Summary. Keep Example plan selected on Inputs and change its retirement age to 65 in D10.'
)
