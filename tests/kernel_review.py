"""Exercise a genuine StepBudget review through the existing five-path written-ledger route."""
from __future__ import annotations

from pathlib import Path
from tempfile import TemporaryDirectory
import time

import engine_fixture as fixture
import engine_parity as parity
import engine_year_opening as opening
from parity_fields import LEDGER_FIELDS, fields_digest
import python_baseline as baseline
import review_seam
from risk_engine import ledger_view
from risk_engine.annual import AnnualModel, YearNeedsReview
from risk_engine.facts import plan_facts
from risk_engine.plan_inputs import load_plan_inputs
import test_written_rows as rows


def prepare(folder: Path) -> dict[fixture.Key, float]:
    """Read the physical workbook inputs. Supply only the household, rates and schema to VBA."""
    inputs = dict(baseline.read('ca-single')['entered']['overrides']['Plan Inputs'])
    inputs.update(B8=2150, F12=60, F14=61, F15=62, F23=6000000, B121=2152, C121=15000000)
    plan = load_plan_inputs(baseline.WORKBOOK, overrides={'Plan Inputs': inputs})
    model = AnnualModel.from_facts(plan, plan_facts(plan))
    base = opening.run_household('ca-single', plan)
    if len(model.periods) != 2 or len(base.opened) != 2:
        raise ValueError('The two-year California household changed.')
    tapes = tuple(None if rate is None else ((rate,) * 4, model.baseline_returns[1])
                  for rate in (None, -.2, .4, .1, None))
    results = {}
    posted = 0
    for path, tape in enumerate(tapes, 1):
        try:
            years = model.run(tape or model.baseline_returns, audit=True).years
        except YearNeedsReview as stop:
            if (path, stop.year, stop.rule, stop.piece, stop.convert, len(stop.written)) != (
                    3, 2152, 'StepBudget', 600, False, 1):
                raise
            values = ledger_view.kernel_values(model, stop.written, stop)
            posted += 1
        else:
            if path == 3 or len(years) != 2:
                raise ValueError(f'Unexpected review classification at path {path}.')
            values = ledger_view.kernel_values(model, years)
            posted += len(years)
        results.update(rows.encode_trial(path, values))
    if posted != 9 or any(results[5, kind, r, j].hex() != v.hex()
                          for (h, kind, r, j), v in results.items() if h == 1):
        raise ValueError('Python did not restart the original plan after review.')
    opening.write_supplied(folder, base, tapes)
    fixture.write_manifest(folder, fixture.Manifest('ledger', fields_digest(LEDGER_FIELDS),
                                                    {'households': 1, 'years': 2}))
    return results


def verify(folder: Path, wanted: dict[fixture.Key, float]) -> int:
    """Require nine posted years and exact agreement on every nonblank field and blank omission."""
    if (folder / 'answered.txt').read_text('ascii').strip() != '9':
        raise ValueError('Expected nine posted years in the five paths.')
    actual, duplicates = fixture.read_ledger(folder / 'actual_ledger.txt', rows.NAMES)
    report = parity.compare_values(wanted, actual, rows.NAMES, repeated=len(duplicates))
    if not report.exact or report.compared != len(wanted):
        raise ValueError(f'Incomplete review ledger. {report.summary()} {report.first[:2]}')
    return report.compared


class HostFailure(RuntimeError):
    """Retain the host outcome for optional and required Calc runs."""

    def __init__(self, outcome: parity.Outcome) -> None:
        super().__init__(str(outcome))
        self.outcome = outcome


def run(profile: Path, limit: float = 900.) -> int:
    """Run the unmodified loader in a fresh folder without old answers or injected failures."""
    start = time.monotonic()
    with TemporaryDirectory(prefix='natural-review-') as temp:
        folder = Path(temp).resolve()
        wanted = prepare(folder)
        remaining = limit - (time.monotonic() - start)
        if remaining <= 0:
            raise TimeoutError('Review deadline expired while preparing the inputs.')
        outcome = parity.run_macro(profile, 'Standard.ParityFunding.ParityFunding_Run',
                                   {parity.FOLDER_VARIABLE: str(folder)}, done=folder / 'done.txt',
                                   started=folder / 'started.txt', limit=remaining)
        if outcome.status != 'done':
            raise HostFailure(outcome)
        return verify(folder, wanted)


if __name__ == '__main__':
    with TemporaryDirectory(prefix='kernel-review-') as temp:
        profile = Path(temp).resolve() / 'profile'
        setup = parity.create_profile(profile)
        if setup.status != 'done':
            raise RuntimeError(setup)
        modules = parity.loader_sources()
        review_seam.assert_unarmed(modules)
        parity.install_profile(profile, modules)
        print('Natural review and restart, matched fields:', run(profile))
