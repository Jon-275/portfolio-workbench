"""Resolve the five retained EngineRandom.bas headers after the K9-1 module move."""
from __future__ import annotations

from collections.abc import Callable

from risk_engine import generator

# Keep the original VBA source and its recorded module identity intact.
ENGINE_RANDOM_HEADERS = {
    'native_random:_mix': generator._mix,
    'native_random:seed_state': generator.seed_state,
    'native_random:next_word': generator.next_word,
    'native_random:normal_draws': generator.normal_draws,
}


def resolve_header(reference: str) -> Callable:
    """Return only a known Python target of an EngineRandom source header."""
    try:
        return ENGINE_RANDOM_HEADERS[reference]
    except KeyError:
        raise ValueError(f'Unknown EngineRandom Python header {reference}') from None


def resolve_market_header(reference: str) -> Callable:
    """Keep the VBA source references valid while pricing is moved into the engine."""
    from risk_engine import market_batch

    module, _, name = reference.partition(':')
    if module != 'native_bootstrap' or name not in {
        'build_captures', 'planned_openings', '_trial_row', '_funding_row', '_funding_year', '_opening_year',
    }:
        raise ValueError(f'Unknown market pricing reference {reference}')
    return getattr(market_batch, name)
