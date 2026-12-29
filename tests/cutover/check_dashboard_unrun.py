"""Offline dashboard controls for the published base with no market calculation."""

from unittest import TestCase

from dashboard_acceptance import validate_dashboard
from xlsx_read import Cell, Sheet, address_parts


class Fixture(dict[str, Sheet]):
    """A two-row plan with a saved opening balance and one retirement year."""

    @property
    def parts(self) -> set[str]:
        """Expose sheet membership as the cached workbook reader does."""
        return set(self)

    def put(self, name: str, **values: str | float | None) -> None:
        """Write only fictional cached values into the in-memory sheet."""
        sheet = self.setdefault(name, Sheet(name))
        for ref, value in values.items():
            row, col = address_parts(ref)
            sheet.rows.setdefault(row, {})[col] = Cell(ref, value, 'str' if isinstance(value, str) else 'n')


class DashboardUnrun(TestCase):
    """Keep the no-run prompts coupled to the empty market and all annual checks."""

    def setUp(self) -> None:
        """Supply whole-valued floats as saved by the release cache writer."""
        self.book = book = Fixture()
        prompt = 'Market risk has not been run. Run market risk to include results.'
        book.put('Engine_State', B2='current')
        book.put('Conversion Detail')
        book.put('Planning Metrics', B25='YES')
        book.put('Inputs', B8=35., B10=36., B53=36., B70=2., B37=0., B35=0., B86=1., B89=1.)
        book.put('Risk_Settings', B7=.1, B8=.5, B10=.05)
        book.put('Risk_Data', Z1='none', Z2='retirement-risk-native-v6', Z5='incomplete', AB3=0., Z45=True)
        book.put('Risk Results', B3=prompt)
        book.put('Summary', B8='Base plan covers spending and taxes through age 36.', B12=100.,
                 F13='Run market risk', K22=prompt, B31=prompt, B68='Key plan decisions', B69=prompt,
                 B71='Retirement timing', B72='Retirement spending', B73='Roth IRA savings goal',
                 E71='36', E72=0., E73=0., B41=2027., C41=36., **dict.fromkeys(('D41','E41','F41','G41','H41','I41'), 0.))
        book.put('Report_Data', Q2=2., Q4=1., Q6=0.)
        book.put('Cash_Flow', AD4='Pay after pre-tax savings')
        for offset in (0, 1):
            year, age = 2026. + offset, 35. + offset
            row = 5 + offset
            book.put('Checks', **{f'J{row}': 'OK'})
            for name, index, columns, values in [
                ('Projection', row, 'B C BN G BA I J K N O AG', [year, age, 100., 1.] + [0.] * 7),
                ('Cash_Flow', row, 'A B C D E F M N P V AB AC AD AE AF AG', [year, age] + [0.] * 14),
                ('Annual Detail', row + 1, 'B C D E F G H I J', [year, age] + [0.] * 6 + [100.]),
                ('Report_Data', row - 3, 'A B E F G H I K L M N AE',
                 [age, 100., year] + [0.] * 8 + [100.]),
            ]:
                book.put(name, **{f'{c}{index}': v for c, v in zip(columns.split(), values, strict=True)})

    def test_first_open_and_bad_evidence(self) -> None:
        """No result, marker, explanation or annual comparison may be silently skipped."""
        validate_dashboard(self.book, .01)
        for sheet, ref, value in [('Summary', 'B31', 'stale'), ('Summary', 'K22', ''),
                                  ('Risk Results', 'B3', 'Run incomplete'), ('Summary', 'F13', 'Run incomplete'),
                                  ('Risk_Data', 'Z45', 1), ('Risk_Data', 'Z8', 'old'),
                                  ('Risk_Data', 'Z5', 'current'), ('Risk_Data', 'AB3', False),
                                  ('Summary', 'F12', 0.), ('Report_Data', 'AH127', 0.), ('Report_Data', 'C3', 100.),
                                  ('Report_Data', 'J3', 2.), ('Report_Data', 'AB3', 100.),
                                  ('Annual Detail', 'J7', 99.), ('Inputs', 'B70', 2.5),
                                  ('Inputs', 'B53', 36.1), ('Report_Data', 'Q6', .0001)]:
            saved = self.book[sheet][ref].value
            self.book.put(sheet, **{ref: value})
            with self.subTest(sheet=sheet, ref=ref), self.assertRaises(AssertionError):
                validate_dashboard(self.book, .01)
            self.book.put(sheet, **{ref: saved})

    def test_missing_partial_and_legacy(self) -> None:
        """A partial engine run needs a retry. Older formats have no empty-market helper."""
        self.book.put('Risk_Data', Z1='missing', Z45=False)
        with self.assertRaises(AssertionError):
            validate_dashboard(self.book, .01)
        retry = 'The risk run is incomplete. Run it again.'
        self.book.put('Summary', F13='Run incomplete', B31=retry, K22=retry, B69=retry)
        self.book.put('Risk Results', B3=retry)
        validate_dashboard(self.book, .01)
        self.book.put('Risk_Data', Z45=None)
        self.book.put('Summary', F13='Run market risk')
        validate_dashboard(self.book, .01)
        del self.book['Engine_State']
        self.book.put('Risk_Data', Z1='none', Z45=True)
        with self.assertRaises(AssertionError):
            validate_dashboard(self.book, .01)

    def test_invalid_settings(self) -> None:
        """Keep invalid settings distinct from an empty market."""
        self.book.put('Risk_Data', Z1='invalid')
        with self.assertRaises(AssertionError):
            validate_dashboard(self.book, .01)
        self.book.put('Summary', F13='Review risk settings')
        validate_dashboard(self.book, .01)

    def test_shortfall_controls_and_headline_use_whole_years(self) -> None:
        """The retirement and shortfall markers can coincide, even with floating-point years."""
        self.book.put('Planning Metrics', B25='NO - cash shortfall', B26=2027.)
        self.book.put('Cash_Flow', D6=1., Q6=1., O6=0., V6=1.)
        self.book.put('Summary', B8='First shortfall at age 36 (2027).', B9='$1.00 in spending', F41=1., I41=1.)
        self.book.put('Annual Detail', F7=1., I7=1.)
        self.book.put('Report_Data', I3=1., L3=1., Q6=2.)
        validate_dashboard(self.book, .01)
        self.book.put('Summary', B8='First shortfall at age 36 (2026).')
        with self.assertRaises(AssertionError):
            validate_dashboard(self.book, .01)
