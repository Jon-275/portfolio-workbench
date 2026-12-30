"""Python's ``log1p`` and ``x ** .5`` put back into the path generator: the test side of stage LS undone.

Stage LS (the CP2 stage of shared host-math forms, lead ruling 2026-12-17) computes the two
path parameters VBA cannot call the way Python did with forms both engines can:

- ``paths.log_one_plus`` in place of ``math.log1p`` in ``ReturnModel._log_parameters`` (both
  return bases);
- ``sqrt(1 - persistence * persistence)`` in place of ``(1 - persistence * persistence) ** .5``
  in the varied inflation of ``NativeReturnModel.market_path``.

``undone()`` puts both back, so the engine of stage OR2 is this checkout's engine inside it
(``precision_moves.ENGINE['OR2']``). The log parameters and the priced plans are kept for
reuse, so they are forgotten on entry and on exit: nothing computed under one form is read
under the other. Nothing under ``tools/`` imports this module.
"""

from __future__ import annotations

from collections.abc import Iterator
from contextlib import contextmanager
from math import log1p
from unittest import mock

from risk_engine import market, native_paths, paths


def power_root(value: float) -> float:
    """Return ``value ** .5``, the square root as stage OR2 computed it (the host's power function)."""
    root: float = value ** .5
    return root


def forget() -> None:
    """Drop the log parameters and the priced plans kept for reuse."""
    paths.ReturnModel._log_parameters.cache_clear()
    market._last_priced.clear()


@contextmanager
def undone() -> Iterator[None]:
    """Run the engine with the path generator of stage OR2: ``math.log1p`` and the power ``** .5``."""
    forget()
    try:
        with mock.patch.object(paths, 'log_one_plus', log1p), mock.patch.object(native_paths, 'sqrt', power_root):
            yield
    finally:
        forget()
