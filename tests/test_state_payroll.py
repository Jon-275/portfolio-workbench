"""Employee state payroll is one rule for every state, with its rates in the shared state tax table.

The engines charge the selected state's rates: California SDI on every wage, Oregon's statewide
transit tax on every wage and the Paid Leave Oregon employee share on each earner's wages up to
the Social Security wage base, and nothing for a state with no payroll rows.
``risk_engine.state_payroll`` is the rule; these tests hold it to the Oregon reference engine
and hold the table's rows to it.
"""

from __future__ import annotations

from pathlib import Path
from unittest import TestCase

import published_tax
import state_tax_table as table
from risk_engine import state_payroll
from risk_engine.oregon_tax import _EMPLOYEE_PAYROLL_RULES, OregonEmployment, estimate_oregon_employee_payroll
from xlsx_read import Workbook


ROOT = Path(__file__).resolve().parents[1]




def _job(employee: int, wages: float) -> OregonEmployment:
    """One earner's year at one employer, paying the largest employee Paid Leave share."""
    return OregonEmployment(employee_id=employee, employer_id=1, transit_taxable_wages=wages, paid_leave_subject_wages=wages,
                            workers_benefit_assessable_hours=0, employee_paid_leave_share=.6,
                            employee_workers_benefit_share=0)


class OregonTwinTests(TestCase):
    """The twin agrees with the Oregon reference engine in its published years."""

    def test_twin_matches_the_reference_engine(self) -> None:
        """Transit plus Paid Leave, with one earner over the published wage cap."""
        for year, (cap, _) in _EMPLOYEE_PAYROLL_RULES.items():
            for primary, spouse in ((250_000, 60_000), (90_000, 0), (0, 0)):
                with self.subTest(year=year, primary=primary, spouse=spouse):
                    reference = estimate_oregon_employee_payroll(year, (_job(1, primary), _job(2, spouse)))
                    twin = state_payroll.employee_payroll(state_payroll.OREGON, primary, spouse, cap)
                    self.assertAlmostEqual(twin, reference.statewide_transit_tax + reference.paid_leave_contribution,
                                           delta=1e-9)

    def test_paid_leave_cap_is_the_social_security_wage_base(self) -> None:
        """Oregon's published caps are the wage bases the workbook indexes (Tax_Tables B51 and B240)."""
        with Workbook(ROOT / 'workbook' / 'build-template.xlsx') as book:
            self.assertEqual(book['Tax_Tables']['B51'].value, _EMPLOYEE_PAYROLL_RULES[2026][0])
        self.assertEqual(published_tax.SCALARS[240][1], _EMPLOYEE_PAYROLL_RULES[2027][0])

    def test_table_rows_come_from_the_twin(self) -> None:
        """The Oregon rows hold the twin's rates; no other state has payroll rows but California."""
        rows = {row.name: row for row in table.rows()}
        self.assertEqual(rows[table.TRANSIT].value('OR'), state_payroll.OREGON.all_wages)
        self.assertEqual(rows[table.PAID_LEAVE].value('OR'), state_payroll.OREGON.capped_wages)
        self.assertEqual(rows[table.PAID_LEAVE_CAPPED].value('OR'), 1)
        for name in (table.SDI_2026, table.SDI_2027, table.TRANSIT, table.PAID_LEAVE, table.PAID_LEAVE_CAPPED):
            for state in ('FL', 'TX', 'KS', 'MO'):
                self.assertEqual(rows[name].value(state), 0)
