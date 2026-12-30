"""Build the example PDF reference by pricing the release workbook's entered inputs.

The distributed workbook has empty market results. Rebuild the base and price the
1,000 pairs separately so the example includes a completed run.
"""

from __future__ import annotations

import argparse
from contextlib import nullcontext
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))
from example_reference import refresh


def run_release_example(release: Path, destination: Path, office: str = 'soffice', timeout: int = 600,
                        *, h2_rule_undone: bool = False) -> None:
    """Write the release with the independent market run of its own saved inputs to a new .xlsx.

    Use ``h2_rule_undone`` only for historical comparisons: it also puts back the Medicare surcharge of v1.7.0 (cp5-h5a).
    """
    if destination.suffix.lower() != '.xlsx' or destination.exists():
        raise ValueError('Use a new .xlsx output path for the example run.')
    if h2_rule_undone:
        import h2_undone  # here, not at the top: h2_undone imports python_baseline, which needs the tools path
        import v170_surcharge
        rule, surcharge = h2_undone.undone(), v170_surcharge.undone()
    else:
        rule, surcharge = nullcontext(), nullcontext()
    with rule, surcharge:
        refresh(release, destination, soffice=office, timeout=timeout)


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('release', type=Path)
    parser.add_argument('destination', type=Path)
    parser.add_argument('--soffice', default='soffice')
    parser.add_argument('--h2-undone', action='store_true',
                        help='Use the historical brokerage income rule for a before-H2 comparison')
    args = parser.parse_args()
    run_release_example(args.release, args.destination, args.soffice, h2_rule_undone=args.h2_undone)
