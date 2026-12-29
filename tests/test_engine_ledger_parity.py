"""Compare the entire pre-cell VBA ledger, including difficult outcomes and replay controls."""

from collections import Counter
from math import copysign
import unittest

import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
from cell_numbers import is_subnormal
from parity_fields import LEDGER_FIELDS, fields_digest
from risk_engine import ledger
import test_written_rows as rows


# Center (in cents) of a 21-point neighborhood for each one-year control.
EDGES = {
    'ks-single': (37, 49498418), 'fl-single': (36, 9198502), 'tx-single': (36, 9198502),
    'ca-single': (36, 8657504), 'texas-example': (36, 9198502),
    'x-tx-single-aca': (37, 23259513), 'x-or-joint-retry': (37, 18339982),
}


class LedgerParity(rows.WrittenInCalc):
    """Retain the review, precedence, five-block, expense, path and recovery tests."""

    def test_all_base_ledgers(self) -> None:
        """Count only exact comparisons, against every distinct member of the opening cohorts."""
        plans = opening.opening_households()
        groups = opening.cohorts(tuple(plans))
        print('Overlapping cohorts:', {key: len(group) for key, group in groups.items()}, flush=True)
        population: Counter[str] = Counter()
        coverage: Counter[str] = Counter()
        reasons = ('zero gap', 'not_checked', 'subcent', 'window')
        exceptions: dict[str, dict[str, list[int]]] = {}
        for name, plan in plans.items():
            with self.subTest(name=name):
                actual = self.compare(name, plan, (None,))
                years = int(plan.values[53] - plan.values[8])
                population.update(plans=1, years=years, values=len(actual))
                exceptions[name] = {label: [] for label in reasons}
                for r in range(ledger.FIRST_ROW, ledger.FIRST_ROW + years):
                    def read(field: str, kind: int = 1) -> float:
                        return actual[1, kind, r, rows.NAMES.index(field) + 1]
                    year = int(read('funding_detail.year'))
                    if read('funding_detail.status', 2) == 2:
                        gap = actual[
                            1, 1, r + 1, rows.NAMES.index('projection.essential_funding_shortfall') + 1]
                        if gap == 0:
                            exceptions[name]['zero gap'].append(year)
                        if 0 < gap < .01:
                            exceptions[name]['subcent'].append(year)
                    if read('funding_detail.legal_kind', 2) == 5:
                        exceptions[name]['not_checked'].append(year)
                    if read('funding_detail.between_dollars_settled_pass'):
                        exceptions[name]['window'].append(year)
                for (trial, kind, r, j), value in actual.items():
                    field = rows.FIELDS[j - 1]
                    population[field.sheet] += 1
                    if value == 0 and copysign(1., value) < 0:
                        coverage['negative zeros'] += 1
                    if is_subnormal(value):
                        self.assertEqual(name, opening.SIGNED_ZERO)
                        coverage['subnormals'] += 1
                    if field.name == 'funding_detail.only_draw_is_m' and value == 1:
                        coverage['mandatory'] += 1
                        selected = rows.NAMES.index('funding_detail.selected_draw') + 1
                        posted = rows.NAMES.index('funding_detail.posted_request') + 1
                        self.assertGreater(actual[trial, 1, r, selected], 0.)
                        self.assertEqual(actual[trial, 1, r, posted], 0.)
                    if field.name == 'funding_detail.passes' and value == 2:
                        coverage['retry'] += 1
                    if field.name == 'funding_detail.status':
                        self.assertEqual(kind, 2)
                        coverage[ledger.CODES[field.name][int(value) - ledger.CODE_BASES[field.name]]] += 1
        for key, members in groups.items():
            for label in reasons:
                named = [(name, year) for name in sorted(members) for year in exceptions.get(name, {}).get(label, [])]
                print(f'{key} {label}: {len(named)} {named}', flush=True)
        self.assertEqual(set(exceptions), set(plans))
        self.assertFalse(any(occurrences for plan_counts in exceptions.values() for occurrences in plan_counts.values()))
        print('Exact ledger population:', dict(population), 'controls:', dict(coverage), flush=True)
        self.assertEqual(dict(population), {
            'plans': 71, 'years': 3070, 'values': 1424779, 'Year_Policy': 538818, 'Projection': 357602,
            'Cash_Flow': 119429, 'Funding_Detail': 132010, 'Roth_Access': 131922, 'Healthcare': 104165, 'Checks': 40833,
        })
        # The plan that claimed at 45 claims at 62 since cp5-h1-1, so 48 of its 60 years are not funded in place of 4. The senior
        # deduction of cp5-m1 funds the first four years of two Oregon plans, audit/control-smaller and audit/other-oregon.
        self.assertEqual(dict(coverage), {
            'negative zeros': 61, 'subnormals': 129, 'mandatory': 740, 'retry': 1, 'Funded': 2387, 'Unfunded': 683,
        })

    def test_one_cent_spending_steps(self) -> None:
        """Keep unrounded gaps across the complete projection, including the adjacent funded cent."""
        plans = opening.opening_households()
        counts: Counter[str] = Counter()
        for name, (index, center) in EDGES.items():
            raw = plans[name]
            witnesses = {}
            for cents in range(center - 10, center + 11):
                inputs = fixture.changed_plan(raw, name, {53: raw.values[8] + 1, index: cents / 100})
                model = rows.AnnualModel.from_facts(inputs, rows.plan_facts(inputs))
                year, = model.run(model.baseline_returns, audit=True).years
                counts['searched'] += 1
                counts['unfunded' if year.unfunded else 'funded'] += 1
                if year.walk and year.walk[-1].between_dollars:
                    counts['window'] += 1
                if year.unfunded and 0 < year.nominal_shortfall < .01:
                    counts['subcent'] += 1
                    self.assertEqual(cents, center)
                    self.assertTrue(year.short)
                    print(f'{name}: row {index}, {cents} cents, gap {year.nominal_shortfall.hex()}', flush=True)
                if cents in (center - 1, center):
                    witnesses[cents] = (inputs, year)
            low, high = witnesses[center - 1], witnesses[center]
            self.assertFalse(low[1].unfunded)
            self.assertFalse(low[1].short)
            self.assertTrue(high[1].unfunded)
            self.assertGreater(high[1].nominal_shortfall, 0.)
            self.assertLess(high[1].nominal_shortfall, .01)
            for inputs, year in (low, high):
                ledger_cells = self.compare(name, inputs, (None,))
                short = rows.NAMES.index('funding_detail.short') + 1
                why = rows.NAMES.index('funding_detail.shortfall_reason') + 1
                self.assertEqual(ledger_cells[1, 1, ledger.FIRST_ROW, short], float(year.unfunded))
                self.assertEqual(ledger_cells.get((1, 2, ledger.FIRST_ROW, why)), 2. if year.unfunded else None)
        print(f'Bounded search of {21 * len(EDGES)} plans: {dict(counts)}', flush=True)
        self.assertEqual(dict(counts), {'searched': 147, 'funded': 70, 'unfunded': 77, 'subcent': 7})

    def test_closed_window_table(self) -> None:
        """Reproduce the actual walk selection and counters independently of the planted report cases."""
        import engine_funding_export as export
        from test_engine_funding_parity import counts_in

        fields = export.WALK_FIELDS
        window = fields.index('Walk!between_dollars') + 1
        funded = fields.index('Walk!funded') + 1
        draw = fields.index('Walk!draw') + 1
        walks = tuple(w for w in export.table_walks() if dict(w.rows).get((0, window)))
        self.assertEqual([w.name for w in walks], [
            'synthetic 17', 'synthetic 39', 'synthetic 45', 'synthetic 51',
            'constructed: a window closed between dollars', 'constructed: a window open at the piece end',
        ])
        export.write_walks(self.folder, 'table', walks)
        for artifact in ('actual.txt', 'answered.txt', 'receipt.txt'):
            (self.folder / artifact).unlink(missing_ok=True)
        outcome = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                   {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                   started=self.folder / 'started.txt', limit=180)
        self.assertEqual(outcome.status, 'done', outcome)
        self.assertEqual(int((self.folder / 'answered.txt').read_text()), len(walks))
        self.assertEqual(counts_in(self.folder / 'receipt.txt'), export.walk_receipt(walks))
        actual, repeated = fixture.read_ledger(self.folder / 'actual.txt', fields)
        self.assertFalse(repeated)
        report = parity.compare_values(export.walk_ledger(walks), actual, fields)
        self.assertTrue(report.exact, report.summary() + str(report.first))
        selected = [(actual[1, 0, i, funded], actual[1, 0, i, draw], actual[1, 0, i, window])
                    for i in range(1, 7)]
        self.assertEqual(selected, [(0, 100, 1), (0, 600, 1), (0, 601, 1), (0, 1251, 1),
                                    (1, 25, 1), (1, 30, 1)])
        print(f'Table only: {report.compared} exact fields. {list(zip((w.name for w in walks), selected))}')

    def test_injected_report_reasons(self) -> None:
        """Post-settlement probes only. No baseline household reaches a sub-cent gap or a closed window."""
        name = 'ks-single'
        source = opening.opening_households()[name]
        plan = fixture.changed_plan(source, name, {53: source.values[8] + 4})
        opening.write_supplied(self.folder, opening.run_household(name, plan), (None,))
        fixture.write_manifest(self.folder, fixture.Manifest(
            'ledger', fields_digest(LEDGER_FIELDS), {'households': 1, 'years': 4}))
        clean = parity.loader_sources()
        anchor = '    cent = cent / 100'
        self.assertEqual(clean['EngineKernel'].count(anchor), 1)
        kernel = clean['EngineKernel'].replace(anchor, anchor + """
    EngineFunding_PlantCounter
    funded = (k = 3)
    gap = cent / 2
    If k = 3 Then gap = 0
    If k = 4 Then gap = cent""")
        # Plant the counts themselves, not a reader's answer: the report copies them and the reason rule asks for one.
        funding = clean['EngineFunding'] + """
Public Sub EngineFunding_PlantCounter()
    mLast(6) = 1
    mEarlier(6) = 0
    If EngineYear_State(YS_HISTORY) = 2 Then
        mLast(6) = 0
        mEarlier(6) = 1
    End If
End Sub
"""
        target = self.folder / 'actual_ledger.txt'
        target.unlink(missing_ok=True)
        parity.install_profile(self.profile, {**clean, 'EngineKernel': kernel, 'EngineFunding': funding})
        try:
            outcome = parity.run_macro(self.profile, 'Standard.ParityFunding.ParityFunding_Run',
                                       {parity.FOLDER_VARIABLE: str(self.folder)}, done=self.folder / 'done.txt',
                                       started=self.folder / 'started.txt', limit=180)
            self.assertEqual(outcome.status, 'done', outcome)
            self.assertEqual(int((self.folder / 'answered.txt').read_text()), 4)
            actual, duplicates = fixture.read_ledger(target, rows.NAMES)
            self.assertFalse(duplicates)
            for col, expected in (
                ('status', [2, 2, 1, 2]), ('short', [1, 1, 0, 1]), ('shortfall_reason', [1, 2, None, None]),
                ('between_dollars_all_passes', [1, 1, 1, 1]), ('between_dollars_settled_pass', [1, 0, 1, 1]),
            ):
                name_in_report = 'funding_detail.' + col
                j = rows.NAMES.index(name_in_report) + 1
                kind = 2 if name_in_report in ledger.CODES else 1
                found = {(trial, k, r): v for (trial, k, r, field), v in actual.items() if field == j}
                self.assertEqual(found, {(1, kind, ledger.FIRST_ROW + i): v
                                         for i, v in enumerate(expected) if v is not None}, col)
        finally:
            parity.install_profile(self.profile, clean)


if __name__ == '__main__':
    unittest.main()
