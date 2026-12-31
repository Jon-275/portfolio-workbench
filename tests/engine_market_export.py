"""Write the fixtures of the market modes of the VBA parity harness (unit K-7a) and Python's answers.

Design ``r3/design-k7.md`` (refreshed 2026-12-19), unit K-7a: the generator and the paths. Four modes of
``ParityMarket`` read what this module writes, each in the exact transport:

- ``hostmath`` (M19): the host's ``Log``, ``Sqr``, ``Exp``, ``Cos`` and ``Sin`` on every operand of each class a
  1,000-pair batch of the Texas Example meets, plus a sampled class of operands near 1 for the shared ``log1p``
  form. One probe a line: the operation code, then the operand. Python's answer is ``math``'s on the same host.
- ``exact`` (M17, M18): ``EngineMath_FSum`` on adversarial lists against ``math.fsum``, and every constant the
  path code builds, by hex against Python's literal.
- ``draws`` (M7, M8, M9): for each setting, the words, normals, account returns, inflation, last age, medical
  floor and flexible flag of the codes the setting lists, or the refusal Python raises building the paths.
- ``words`` (M7): the 32-bit words of whole trials, against the committed reference
  ``tests/golden/market_draws_v170.json``.

Values that pass through the host's ``log``, ``exp``, ``sqrt``, ``cos`` or ``sin`` are computed here in the same job
as the VBA run and never committed (parity rule 1); only the words are host-free.

States of one fixture folder: written (manifest, input file, ``expected.txt``), then answered by the harness
(``actual.txt``, ``done.txt``). Invariants, each held by a test in ``tests/test_engine_market_parity.py``:

1. Every probe, setting and code Python answers is answered once by VBA; a missing or extra value is counted.
2. The manifest carries the digest of the mode's field list; the harness refuses any other.
3. A setting Python refuses carries Python's message; VBA must refuse it with the same text, before any path.
"""

from __future__ import annotations

import hashlib
import json
import math
import random
import sys
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager, nullcontext
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any
from unittest.mock import patch
from urllib.parse import unquote

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'tools'))

from engine_fixture import Key, Manifest, encode, fixture_folder, write_ledger, write_manifest  # noqa: E402
from parity_fields import (  # noqa: E402
    DRAWS_FIELDS, EXACT_FIELDS, HOST_FIELDS, WORDS_FIELDS, fields_digest,
)

from risk_engine import annual, generator, market  # noqa: E402
from risk_engine import paths as paths_module  # noqa: E402
from risk_engine.facts import assumptions  # noqa: E402
from risk_engine.native_paths import NativeReturnModel  # noqa: E402
from risk_engine.paths import RiskInputs  # noqa: E402

# --- hostmath (M19) -------------------------------------------------------------------------------------------------

# Operation codes of the host probes, as ParityMarket holds them (a test holds the two equal).
HOST_OPS: dict[str, int] = {'log': 1, 'sqr': 2, 'exp': 3, 'cos': 4, 'sin': 5, 'log1p_form': 6}
# Python's answer to each host operation on the same machine; log1p_form is the ruled shared form of log1p (lead
# ruling 2026-12-17), whose only host call is the logarithm.
HOST_ANSWERS: dict[str, Callable[[float], float]] = {
    'log': math.log, 'sqr': math.sqrt, 'exp': math.exp, 'cos': math.cos, 'sin': math.sin,
    'log1p_form': lambda x: shared_log1p(x)}
# The household and settings whose 1,000-pair batch gives the operands: the shipped Texas Example, inflation varied
# (so the inflation draw's operands are met too), the shipped seed.
HOST_HOUSEHOLD = 'texas-example'
HOST_PAIRS = 1000
HOST_SEED = 2026
# The sampled class of operands near 1 (the shared log1p form's own logarithm): relative variances of volatilities
# 0 to 60%, gross returns 0.9 to 1.2 and multipliers 0 to 3, on both return bases. A batch has only five such
# operands a setting, too few to measure a class by.
NEAR_ONE_SAMPLES = 10_000
NEAR_ONE_SEED = 7


def shared_log1p(x: float) -> float:
    """The ruled shared form of ``log1p`` (lead ruling 2026-12-17): ``u = 1 + x``; ``x`` when ``u == 1``, else
    ``log(u) * x / (u - 1)``, evaluated left to right as Python does."""
    u = 1 + x
    return x if u == 1 else math.log(u) * x / (u - 1)


@dataclass(frozen=True)
class HostProbe:
    """One host probe: the operand class it measures, the operation and its one operand."""

    check: str
    op: str
    operand: float

    @property
    def expected(self) -> float:
        """Python's answer on this host."""
        return HOST_ANSWERS[self.op](self.operand)


def run_inputs(inputs: Any, *, pairs: int, seed: int, vary: bool, **changes: Any) -> Any:
    """The plan's inputs with this market run's settings (``risk_engine.market_batch._run_inputs``'s fields)."""
    return replace(inputs, risk=replace(inputs.risk, pairs=pairs, seed=seed, vary_inflation=vary, **changes))


def return_model(inputs: Any) -> NativeReturnModel:
    """The return model ``market.path_specs`` builds from the plan's allocation."""
    mix = inputs.allocation
    return NativeReturnModel(RiskInputs(mix.means, mix.volatilities, mix.correlation, mix.working, mix.retirement))


def cholesky_operands(matrix: Sequence[Sequence[float]]) -> list[float]:
    """The operand of every square root ``paths._correlation_factor`` takes on the diagonal, in its order."""
    size = len(matrix)
    lower = [[0.0] * (i + 1) for i in range(size)]
    found = []
    for i, row in enumerate(lower):
        for j in range(i + 1):
            residual = matrix[i][j] - math.fsum(row[k] * lower[j][k] for k in range(j))
            if i == j and residual >= -1e-12:
                found.append(max(0.0, residual))
                row[j] = math.sqrt(max(0.0, residual))
            elif i > j and lower[j][j] != 0:
                row[j] = residual / lower[j][j]
    return found


def parameter_operands(model: NativeReturnModel, multiplier: float, basis: int) -> list[tuple[str, str, float]]:
    """The host operands of ``_log_parameters`` in the shared form: the square root of ``0.25 + v`` (basis 1), the
    logarithm of ``u = 1 + x`` and the square root of the log variance, by asset."""
    found = []
    for gross, volatility in zip(model._asset_gross, model.inputs.asset_volatility):
        relative_sd = volatility / gross * multiplier
        variance = relative_sd * relative_sd
        if basis == 1:
            found.append(('sqr: log parameters (0.25 + v)', 'sqr', 0.25 + variance))
            x = variance / (0.5 + math.sqrt(0.25 + variance))
        else:
            x = variance
        if 1 + x != 1:
            found.append(('log: near 1 (shared log1p, a batch)', 'log', 1 + x))
        found.append(('log1p form: a batch', 'log1p_form', x))
        found.append(('sqr: log parameters (log variance)', 'sqr', shared_log1p(x)))
    return found


def batch_operands(inputs: Any, *, pairs: int = HOST_PAIRS, seed: int = HOST_SEED) -> list[HostProbe]:
    """Every host operand of a ``pairs``-pair batch of one plan with inflation varied, by class, in draw order.

    The Box-Muller operands (the uniform's logarithm, the radius's square root, the angle's cosine and sine) of
    every random path, the exponent of every asset of every year, the Cholesky diagonal, the log parameters and
    the inflation term's ``1 - p*p``. The exponents use Python's parameters as they are today (``log1p``); the
    operand class, not its last bits, is what is measured.
    """
    run = run_inputs(inputs, pairs=pairs, seed=seed, vary=True)
    model = return_model(run)
    risk = run.risk
    ages = market.plan_ages(run)
    probes = [HostProbe('sqr: Cholesky diagonal', 'sqr', value)
              for value in cholesky_operands(run.allocation.correlation)]
    probes += [HostProbe(check, op, value) for check, op, value in
               parameter_operands(model, risk.volatility, risk.return_basis)]
    probes.append(HostProbe('sqr: inflation 1 - p*p', 'sqr', 1 - risk.persistence * risk.persistence))
    parameters = model._log_parameters(risk.volatility, risk.return_basis)
    for code in range(1, pairs + 1):
        state = generator.seed_state(seed, code)
        for _ in ages:
            normals = []
            for _ in range(3):
                first, state = generator.next_word(state)
                second, state = generator.next_word(state)
                uniform = (first + .5) / generator.MODULUS
                angle = 2 * math.pi * (second + .5) / generator.MODULUS
                radius_squared = -2 * math.log(uniform)
                probes += [HostProbe('log: Box-Muller uniforms', 'log', uniform),
                           HostProbe('sqr: Box-Muller radius', 'sqr', radius_squared),
                           HostProbe('cos: Box-Muller angle', 'cos', angle),
                           HostProbe('sin: Box-Muller angle', 'sin', angle)]
                radius = math.sqrt(radius_squared)
                normals.extend((radius * math.cos(angle), radius * math.sin(angle)))
            correlated = [math.fsum(c * normals[j] for j, c in enumerate(row)) for row in model._factor]
            probes += [HostProbe('exp: asset shocks (_apply)', 'exp', shift + scale * z)
                       for (scale, shift), z in zip(parameters, correlated, strict=True)]
    return probes


def near_one_operands(count: int = NEAR_ONE_SAMPLES, seed: int = NEAR_ONE_SEED) -> list[HostProbe]:
    """A sampled class near 1: ``Log(1 + x)`` and the whole shared form, for relative variances of volatilities 0
    to 60%, gross returns 0.9 to 1.2 and multipliers 0 to 3, half on each return basis."""
    rng = random.Random(seed)
    probes = []
    for k in range(count):
        relative_sd = rng.uniform(0, .6) / rng.uniform(.9, 1.2) * rng.uniform(0, 3)
        variance = relative_sd * relative_sd
        x = variance / (0.5 + math.sqrt(0.25 + variance)) if k % 2 == 0 else variance
        if 1 + x != 1:
            probes.append(HostProbe('log: near 1 (shared log1p, sampled)', 'log', 1 + x))
        probes.append(HostProbe('log1p form: sampled', 'log1p_form', x))
    return probes


def host_probes(households: Mapping[str, Any]) -> list[HostProbe]:
    """The M19 measurement: the Texas Example's 1,000-pair batch, the parameter operands of every other case of the
    matrix (each its own allocation and multiplier), then the sampled class near 1."""
    probes = batch_operands(households[HOST_HOUSEHOLD])
    for name, inputs in households.items():
        if name == HOST_HOUSEHOLD:
            continue
        model = return_model(inputs)
        probes += [HostProbe('sqr: Cholesky diagonal', 'sqr', value)
                   for value in cholesky_operands(inputs.allocation.correlation)]
        probes += [HostProbe(check, op, value) for check, op, value in
                   parameter_operands(model, inputs.risk.volatility, inputs.risk.return_basis)]
    return probes + near_one_operands()


def write_host_probes(out: Path, probes: Sequence[HostProbe]) -> Manifest:
    """Write the manifest, ``probes.txt`` (``count n``, then ``op`` and the operand a line) and ``expected.txt``."""
    folder = fixture_folder(out)
    manifest = Manifest('hostmath', fields_digest(HOST_FIELDS), {'probes': len(probes)})
    write_manifest(folder, manifest)
    (folder / 'probes.txt').write_text(
        f'count {len(probes)}\n' + ''.join(f'{HOST_OPS[probe.op]} {encode(probe.operand)}\n' for probe in probes),
        encoding='ascii')
    write_ledger(folder / 'expected.txt', {(0, HOST_OPS[probe.op], number, 1): probe.expected
                                           for number, probe in enumerate(probes, 1)})
    return manifest


# --- exact (M17, M18) -----------------------------------------------------------------------------------------------

# Operation codes of the exact probes, as ParityMarket holds them: EngineMath_FSum over the operands, and every
# constant of EnginePaths in its order (no operand).
EXACT_OPS: dict[str, int] = {'fsum': 1, 'constants': 2}
# The constants EnginePaths_Constant numbers 1 to 9, each from its Python source: the correlation tolerance, the
# allocation tolerance (a literal of paths._allocation), the 2205 return shift, the inflation of 2201 and 2202,
# SHORTFALL (K-7b's funding-row check), math.pi, and the medical floors of 2206 and 2207.
_STRESS = {stress.code: stress for stress in market.FIXED_STRESSES}
PATH_CONSTANTS: tuple[float, ...] = (
    paths_module._MATRIX_TOLERANCE, 0.001, float(_STRESS[2205].return_shift), float(_STRESS[2201].inflation),
    float(_STRESS[2202].inflation), annual.SHORTFALL, math.pi, float(_STRESS[2206].medical_floor),
    float(_STRESS[2207].medical_floor))
FSUM_LISTS = 10_000
FSUM_SEED = 2026


@dataclass(frozen=True)
class ExactProbe:
    """One exact probe: what it checks, the operation, its operands and Python's answers."""

    check: str
    op: str
    operands: tuple[float, ...]
    expected: tuple[float, ...]


def fsum_documented() -> list[tuple[str, list[float]]]:
    """CPython's own fsum cases (Lib/test/test_math.py, testFsum) whose terms and partial sums stay finite, the
    signed zeros and empty list, and sums near the largest double (the final correction at the top). A list whose
    partial sum passes the largest double is CPython's OverflowError and the host's overflow error: the named limit
    of EngineMath_FSum, not probed."""
    big = 2.0 ** 53
    return [
        ('empty', []), ('zero', [0.0]), ('negative zero', [-0.0]), ('negative zeros', [-0.0, -0.0]),
        ('signed zeros', [0.0, -0.0]), ('documented', [1e100, 1.0, -1e100, 1e-100, 1e50, -1.0, -1e50]),
        ('documented', [big, -0.5, -2.0 ** -54]), ('documented', [big, 1.0, 2.0 ** -100]),
        ('documented', [big + 10.0, 1.0, 2.0 ** -100]), ('documented', [big - 4.0, 0.5, 2.0 ** -54]),
        ('documented', [1.0 / n for n in range(1, 1001)]),
        ('documented', [(-1.0) ** n / n for n in range(1, 1001)]),
        ('documented', [1e16, 1.0, 1e-16]),
        ('documented', [1e16 - 2.0, 1.0 - 2.0 ** -53, -(1e16 - 2.0), -(1.0 - 2.0 ** -53)]),
        ('documented', [2.0 ** n - 2.0 ** (n + 50) + 2.0 ** (n + 52) for n in range(-1074, 972, 2)]
         + [-2.0 ** 1022]),
        ('near the largest double', [sys.float_info.max, -sys.float_info.max / 2, sys.float_info.max / 4]),
        ('near the largest double', [sys.float_info.max, -math.ulp(sys.float_info.max) / 2,
                                     -math.ulp(sys.float_info.max) / 2 ** 60]),
        ('near the largest double (correction at the top)', [
            sys.float_info.max - math.ulp(sys.float_info.max), math.ulp(sys.float_info.max) / 2,
            math.ulp(sys.float_info.max) / 2 ** 60]),
        ('near the largest double (correction at 2^1023)', [
            sys.float_info.max / 2, math.ulp(sys.float_info.max / 2) / 2, math.ulp(sys.float_info.max / 2) / 2 ** 60]),
    ]


def fsum_adversarial(count: int = FSUM_LISTS, seed: int = FSUM_SEED) -> list[tuple[str, list[float]]]:
    """Seeded lists of four kinds, a quarter each: cancelling magnitudes, half-even ties, mixed signs over a wide
    range, and signed zeros among small terms. Exponents stay within 2^-600 to 2^600, so no partial overflows and no
    result is subnormal."""
    rng = random.Random(seed)
    lists: list[tuple[str, list[float]]] = []
    for k in range(count):
        kind = k % 4
        if kind == 0:
            terms = [math.ldexp(rng.uniform(1, 2), rng.randint(-60, 60)) * rng.choice((-1, 1))
                     for _ in range(rng.randint(2, 6))]
            terms += [-term for term in terms[:rng.randint(1, len(terms))]]
            terms.append(math.ldexp(rng.uniform(1, 2), rng.randint(-120, -61)))
            rng.shuffle(terms)
            lists.append(('cancelling magnitudes', terms))
        elif kind == 1:
            x = math.ldexp(rng.randint(1 << 52, (1 << 53) - 1), rng.randint(-80, 30))
            half = math.ulp(x) / 2
            tail = math.ldexp(1.0, math.frexp(half)[1] - rng.randint(20, 60)) * rng.choice((-1, 1, 0))
            terms = [x, half * rng.choice((-1, 1))] + ([tail] if tail else [])
            rng.shuffle(terms)
            lists.append(('half-even ties', terms))
        elif kind == 2:
            terms = [math.ldexp(rng.uniform(1, 2), rng.randint(-600, 600)) * rng.choice((-1, 1))
                     for _ in range(rng.randint(1, 12))]
            lists.append(('mixed signs', terms))
        else:
            terms = [rng.choice((0.0, -0.0, math.ldexp(rng.uniform(1, 2), rng.randint(-30, 30)) * rng.choice((-1, 1))))
                     for _ in range(rng.randint(1, 8))]
            lists.append(('signed zeros', terms))
    return lists


def exact_probes() -> list[ExactProbe]:
    """The constants first, then CPython's documented cases, then the seeded adversarial lists."""
    probes = [ExactProbe('constants', 'constants', (), PATH_CONSTANTS)]
    for check, terms in fsum_documented() + fsum_adversarial():
        probes.append(ExactProbe(f'fsum: {check}', 'fsum', tuple(terms), (math.fsum(terms),)))
    return probes


def write_exact_probes(out: Path, probes: Sequence[ExactProbe]) -> Manifest:
    """Write the manifest, ``probes.txt`` (``count n``, then the operation, its operand count and each operand a
    line) and ``expected.txt`` (field 1 the status 0, field 2 each answer under output 1 and up)."""
    folder = fixture_folder(out)
    manifest = Manifest('exact', fields_digest(EXACT_FIELDS), {'probes': len(probes)})
    write_manifest(folder, manifest)
    (folder / 'probes.txt').write_text(
        f'count {len(probes)}\n' + ''.join(
            f'{EXACT_OPS[probe.op]} {len(probe.operands)}' + ''.join(f' {encode(x)}' for x in probe.operands) + '\n'
            for probe in probes), encoding='ascii')
    rows: dict[Key, float] = {}
    for number, probe in enumerate(probes, 1):
        rows[(0, 0, number, 1)] = 0.0
        for output, value in enumerate(probe.expected, 1):
            rows[(0, output, number, 2)] = value
    write_ledger(folder / 'expected.txt', rows)
    return manifest


# --- draws (M7, M8, M9) ---------------------------------------------------------------------------------------------

# The error number EnginePaths and EngineRandom raise for a refusal (EngineTypes.ENGINE_ERROR).
ENGINE_ERROR = 20810
# DRAWS_FIELDS by name: the field number of each value of a setting (code 0) or a code.
DRAW_FIELD = {name.partition('!')[2]: number for number, name in enumerate(DRAWS_FIELDS, 1)}
# The codes of a 1,000-pair setting answered in full: the first, second, middle and last streams, their flexible
# copies, the first and last return stress of each kind and every fixed stress. Codes a subset does not list are not
# specified, so a refusal only an unlisted code would meet is not checked there (named; no shipped setting has one).
SUBSET_CODES = (1, 2, 500, 999, 1000, 1001, 1002, 1500, 2000, 2001, 2013, 2101, 2113,
                *range(2201, 2201 + len(market.FIXED_STRESSES)))
DRAW_PAIRS = 5
DRAW_SEEDS = (2026, generator.MASK)


@dataclass(frozen=True)
class DrawSetting:
    """One setting of mode draws: its name, the plan's inputs with the run's settings, the pairs and the codes."""

    name: str
    inputs: Any
    pairs: int
    codes: tuple[int, ...]
    # The plan's base account returns, when the setting gives them itself; otherwise ``assumptions(inputs)``'s.
    base: Any = None
    # The assets the return stresses shock; None: the first two, as the five-class workbook has them.
    early_loss: tuple[bool, ...] | None = None


def base_of(setting: DrawSetting) -> Any:
    """The base returns a setting's paths scale: its own, or those the plan's inputs give."""
    return setting.base if setting.base is not None else assumptions(setting.inputs)


def run_codes(pairs: int) -> tuple[int, ...]:
    """Every code of a run in code order, as ``market.path_specs`` yields them."""
    stresses = market.RETURN_STRESSES
    return (*range(1, pairs + 1), *range(market.FLEXIBLE_PAIR + 1, market.FLEXIBLE_PAIR + pairs + 1),
            *range(market.RETURN_STRESS, market.RETURN_STRESS + stresses),
            *range(market.FLEXIBLE_RETURN_STRESS, market.FLEXIBLE_RETURN_STRESS + stresses),
            *(stress.code for stress in market.FIXED_STRESSES))


def setting_vector(inputs: Any, pairs: int, base: Any = None, early_loss: Sequence[bool] | None = None) -> list[float]:
    """The numbers ``EnginePaths_Setup`` reads, in its order (``PS_`` places, then the stress returns, then the
    allocation with its early-loss flags and the plan's account returns: ``base``'s when given, else ``assumptions(inputs)``'s). An entered
    value that is not a number is sent as NaN's stand-in and is outside the harness (the plan's loader refuses it
    first)."""
    risk, mix = inputs.risk, inputs.allocation
    base = assumptions(inputs) if base is None else base
    values = inputs.values
    vector = [float(pairs), float(risk.seed), float(risk.volatility), float(risk.return_basis),
              1.0 if risk.vary_inflation else 0.0, float(risk.inflation_sd), float(risk.persistence),
              float(risk.inflation_lower), float(risk.inflation_upper), float(values[market.INFLATION_ROW]),
              float(values[market.RETIREMENT_AGE_ROW]), float(values[market.OPENING_AGE_ROW]),
              float(values[market.END_AGE_ROW]), float(risk.stress_years), float(len(risk.stress_returns))]
    vector += [float(x) for x in risk.stress_returns]
    vector.append(float(len(mix.means)))
    vector += [float(x) for x in mix.means] + [float(x) for x in mix.volatilities]
    vector += [float(x) for x in market.early_loss_flags(len(mix.means), inputs.early_loss if early_loss is None else early_loss)]
    vector += [float(x) for row in mix.correlation for x in row]
    vector += [float(x) for account in mix.working for x in account]
    vector += [float(x) for account in mix.retirement for x in account]
    vector += [float(x) for x in base.returns_working] + [float(x) for x in base.returns_retired]
    return vector


def stream_of(code: int, pairs: int) -> int | None:
    """The stream a code draws from: code i and its flexible copy 1000 + i draw stream i; a stress draws none."""
    if 1 <= code <= pairs:
        return code
    if market.FLEXIBLE_PAIR < code <= market.FLEXIBLE_PAIR + pairs:
        return code - market.FLEXIBLE_PAIR
    return None


def second_seed(seed: int) -> int:
    """The seed that moves a trial's four counters on by 4,000: the second stream, of assets 6 to 10."""
    return (seed + 4000 * generator.SEED_STEP) % generator.MODULUS


def by_year(first: Sequence[Any], second: Sequence[Any]) -> list[Any]:
    """Six of the first stream, then six of the second, a year."""
    return [x for at in range(0, len(first), 6) for x in (*first[at:at + 6], *second[at:at + 6])]


def stream_words(seed: int, stream: int, years: int) -> list[int]:
    """The 32-bit words a stream draws in ``years`` years, six a year, in draw order."""
    state = generator.seed_state(seed, stream)
    words = []
    for _ in range(6 * years):
        word, state = generator.next_word(state)
        words.append(word)
    return words


@contextmanager
def ruled_forms() -> Iterator[None]:
    """Python's paths with the ruled shared form of ``log1p`` (lead ruling 2026-12-17), as the CP2 stage gives them.
    The other ruled form, ``sqrt`` for ``(1 - p*p) ** .5``, equals ``** .5`` on every persistence a setting holds
    (``sqrt_form_differs`` counts the settings where it does not). Once the CP2 stage has merged, ``paths`` no longer
    calls the host's ``log1p`` and nothing is patched: ``test_random_returns_equal_python`` then shows the stage's form
    is the ruled one."""
    with patch.object(paths_module, 'log1p', shared_log1p) if hasattr(paths_module, 'log1p') else nullcontext():
        yield


def sqrt_form_differs(settings: Sequence[DrawSetting]) -> list[str]:
    """The settings whose persistence gives ``sqrt(1 - p*p) != (1 - p*p) ** .5`` (the ruled ``sqrt`` form)."""
    return [setting.name for setting in settings if setting.inputs.risk.vary_inflation and
            math.sqrt(1 - setting.inputs.risk.persistence ** 2) != (1 - setting.inputs.risk.persistence ** 2) ** .5]


def draws_expected(number: int, setting: DrawSetting) -> tuple[dict[Key, float], str | None]:
    """Python's ledger of one setting (key trial = the setting's number, policy = the code) and its refusal: field
    status and codes under code 0; then per listed code its years, last age, medical floor and flexible flag (year
    0), its four returns a year (year slot 4 * (year - 1) + account), its inflation (year slot = year), and for a
    random code its six words and normals a year (year slot 6 * (year - 1) + draw). With more than five assets a year
    has twelve of each, the second stream's after the first's (year slot 12 * (year - 1) + draw)."""
    rows: dict[Key, float] = {}
    inputs, pairs = setting.inputs, setting.pairs
    base = base_of(setting)
    try:
        specs = {spec.code: spec for spec in market.path_specs(inputs, base, pairs=pairs,
                                                                      early_loss=setting.early_loss)}
    except ValueError as error:
        rows[(number, 0, 0, DRAW_FIELD['status'])] = float(ENGINE_ERROR)
        return rows, str(error)
    rows[(number, 0, 0, DRAW_FIELD['status'])] = 0.0
    rows[(number, 0, 0, DRAW_FIELD['codes'])] = float(len(specs))
    for code in setting.codes:
        spec = specs[code]
        years = len(spec.returns)
        rows[(number, code, 0, DRAW_FIELD['years'])] = float(years)
        rows[(number, code, 0, DRAW_FIELD['end_age'])] = float(spec.end_age)
        rows[(number, code, 0, DRAW_FIELD['medical_floor'])] = float(spec.medical_floor)
        rows[(number, code, 0, DRAW_FIELD['flexible'])] = 1.0 if spec.flexible else 0.0
        for year, (rates, rate) in enumerate(zip(spec.returns, spec.inflation, strict=True), 1):
            rows[(number, code, year, DRAW_FIELD['inflation'])] = float(rate)
            for account, value in enumerate(rates, 1):
                rows[(number, code, 4 * (year - 1) + account, DRAW_FIELD['return'])] = float(value)
        stream = stream_of(code, pairs)
        if stream is not None:
            seed = inputs.risk.seed
            words = stream_words(seed, stream, years)
            normals = [z for year in generator.normal_draws(seed, stream, years) for z in year]
            if len(inputs.allocation.means) > 5:
                other = second_seed(seed)
                words = by_year(words, stream_words(other, stream, years))
                normals = by_year(normals, [z for year in generator.normal_draws(other, stream, years) for z in year])
            for slot, word in enumerate(words, 1):
                rows[(number, code, slot, DRAW_FIELD['word'])] = float(word)
            for slot, value in enumerate(normals, 1):
                rows[(number, code, slot, DRAW_FIELD['normal'])] = value
    return rows, None


def random_return_keys(rows: Mapping[Key, float], settings: Sequence[DrawSetting]) -> set[Key]:
    """The keys of the account returns of random codes (1 to n and 1001 to 1000 + n): the values that pass through
    the shared ``log1p`` form and wait for the CP2 stage."""
    pairs = {number: setting.pairs for number, setting in enumerate(settings, 1)}
    return {key for key in rows if key[3] == DRAW_FIELD['return'] and stream_of(key[1], pairs[key[0]]) is not None}


def write_draws(out: Path, settings: Sequence[DrawSetting], *, ruled: bool = False) -> tuple[Manifest, dict[int, str]]:
    """Write the manifest, ``settings.txt`` (``count n``, then per setting a ``setting`` line: its count and its
    numbers, and a ``codes`` line: its count and the codes in code order) and ``expected.txt``; return the refusals
    Python raises, by setting number. ``ruled`` gives Python the ruled shared forms (``ruled_forms``)."""
    folder = fixture_folder(out)
    manifest = Manifest('draws', fields_digest(DRAWS_FIELDS), {'settings': len(settings)})
    write_manifest(folder, manifest)
    lines = [f'count {len(settings)}']
    rows: dict[Key, float] = {}
    refusals: dict[int, str] = {}
    with ruled_forms() if ruled else nullcontext():
        for number, setting in enumerate(settings, 1):
            vector = setting_vector(setting.inputs, setting.pairs, setting.base, setting.early_loss)
            lines.append(f'setting {len(vector)}' + ''.join(f' {encode(x)}' for x in vector))
            lines.append(f'codes {len(setting.codes)}' + ''.join(f' {code}' for code in setting.codes))
            found, refusal = draws_expected(number, setting)
            rows.update(found)
            if refusal is not None:
                refusals[number] = refusal
    (folder / 'settings.txt').write_text('\n'.join(lines) + '\n', encoding='ascii')
    write_ledger(folder / 'expected.txt', rows)
    return manifest, refusals


def read_refusals(path: Path) -> dict[int, str]:
    """``refused.txt`` as the harness writes it: ``setting error-number quoted-message`` a line, by setting."""
    found: dict[int, str] = {}
    if not path.exists():
        return found
    for line in path.read_text(encoding='ascii').splitlines():
        number, error, quoted = line.split(' ', 2)
        if int(number) in found:
            raise ValueError(f'refused.txt names setting {number} twice.')
        found[int(number)] = f'{error} {unquote(quoted)}'
    return found


def matrix_settings(households: Mapping[str, Any], *, pairs: int = DRAW_PAIRS,
                    seeds: Sequence[int] = DRAW_SEEDS) -> list[DrawSetting]:
    """Every case of the matrix with inflation varied and not, at both seeds, every code of an n-pair run."""
    return [DrawSetting(f'{name} seed {seed} vary {"on" if vary else "off"}',
                        run_inputs(inputs, pairs=pairs, seed=seed, vary=vary), pairs, run_codes(pairs))
            for name, inputs in households.items() for vary in (True, False) for seed in seeds]


def subset_setting(inputs: Any, name: str = HOST_HOUSEHOLD) -> DrawSetting:
    """The 1,000-pair setting of one plan, inflation varied, the shipped seed, the codes of ``SUBSET_CODES``."""
    return DrawSetting(f'{name} 1,000 pairs (subset of codes)',
                       run_inputs(inputs, pairs=HOST_PAIRS, seed=HOST_SEED, vary=True), HOST_PAIRS, SUBSET_CODES)


def _values(inputs: Any, **rows: float) -> Any:
    """The plan with entered rows changed, by ``row_N`` name."""
    changed = dict(inputs.values)
    changed.update({int(name[4:]): value for name, value in rows.items()})
    return replace(inputs, values=changed)


def _mix(inputs: Any, **changes: Any) -> Any:
    """The plan with its allocation changed."""
    return replace(inputs, allocation=replace(inputs.allocation, **changes))


def _risk(inputs: Any, **changes: Any) -> Any:
    """The plan with its market settings changed."""
    return replace(inputs, risk=replace(inputs.risk, **changes))


def _at(rows: Sequence[Sequence[float]], i: int, j: int, value: float) -> tuple[tuple[float, ...], ...]:
    """A matrix with one place changed."""
    return tuple(tuple(value if (r, c) == (i, j) else x for c, x in enumerate(row)) for r, row in enumerate(rows))


# A valid five-asset correlation whose Cholesky factor meets a diagonal residual of about -2.2e-16 (inside the
# tolerance of -1e-12, so Python clamps it to 0): the reviewer's near-singular matrix (K-7a council review).
NEAR_SINGULAR = ((1.0, 0.85, 0.15, 0.9801223473872855, 0.7), (0.85, 1.0, 0.15, 0.9376145263379829, 0.65),
                 (0.15, 0.15, 1.0, 0.15549217895069745, 0.3),
                 (0.9801223473872855, 0.9376145263379829, 0.15549217895069745, 1.0, 0.7067994421196888),
                 (0.7, 0.65, 0.3, 0.7067994421196888, 1.0))


def constructed_settings(inputs: Any) -> list[tuple[str, Any, int, Any]]:
    """Constructed settings of one plan (the Texas Example), each with its pairs and its own base returns (None:
    the plan's): the edges path construction takes a branch on, then one setting for each refusal of the path and
    settings part of test item 7, in the order Python checks them. Each name says what it holds."""
    base = run_inputs(inputs, pairs=2, seed=HOST_SEED, vary=True)
    risk, mix = base.risk, base.allocation
    retirement = float(base.values[market.RETIREMENT_AGE_ROW])
    opening = float(base.values[market.OPENING_AGE_ROW])
    last = float(base.values[market.END_AGE_ROW])
    means = list(mix.means)
    working = [list(account) for account in mix.working]
    weights_half = tuple(tuple(w / 2 for w in account) if a == 0 else account for a, account in enumerate(mix.working))
    # Asset 2 a copy of asset 1 in the correlation: a valid matrix whose factor has a zero (or tiny) diagonal.
    singular = tuple(tuple(mix.correlation[0 if r == 1 else r][0 if c == 1 else c] if not {r, c} <= {0, 1} else 1.0
                           for c in range(len(means))) for r in range(len(means)))
    one = ((1.0,),)
    # Asset 2 the opposite of asset 1: correlation -1 between the equities, every other place matched.
    negative = tuple(tuple(-1.0 if {r, c} == {0, 1} else -mix.correlation[0][c] if r == 1 and c > 1
                           else -mix.correlation[r][0] if c == 1 and r > 1 else x for c, x in enumerate(row))
                     for r, row in enumerate(mix.correlation))
    edges: list[tuple[str, Any, int]] = [
        ('edge: retired before the first plan year', _values(base, row_10=opening - 3), 2),
        ('edge: no shock years', _risk(base, stress_years=0), 2),
        ('edge: a stress return equal to both equity means', _risk(_mix(base, means=(means[0], means[0], *means[2:])),
                                                                   stress_returns=(*risk.stress_returns[:12], means[0])), 2),
        ('edge: last age 110 (no longevity stress lengthens)', _values(base, row_53=110.0), 2),
        ('edge: 2205 floored at -100%', _mix(base, means=(-0.99, *means[1:])), 2),
        ('edge: persistence 0', _risk(base, persistence=0.0), 2),
        ('edge: bounds tied at the rate', _risk(base, inflation_lower=float(base.values[market.INFLATION_ROW]),
                                                inflation_upper=float(base.values[market.INFLATION_ROW])), 2),
        ('edge: multiplier 0', _risk(base, volatility=0.0), 2),
        ('edge: return basis 2', _risk(base, return_basis=2), 2),
        ('edge: correlation 1 (a singular factor)', _mix(base, correlation=singular), 2),
        ('edge: wide inflation draws (clamped both ways)', _risk(base, inflation_sd=0.2, inflation_lower=-0.01,
                                                                 inflation_upper=0.06), 2),
        ('edge: one year', _values(base, row_53=opening + 1), 2),
        # The K-7a council review's edges: each tells a branch apart that the edges above do not.
        ('edge: return basis 2 at multiplier 1e152 (returns of -100%)', _risk(base, return_basis=2, volatility=1e152), 2),
        ('edge: bounds -0 and +0 at a rate of 0', _risk(_values(base, row_14=0.0), inflation_lower=-0.0,
                                                       inflation_upper=0.0), 2),
        ('edge: an asymmetry of exactly 1e-12 (0 against 1e-12)', _mix(base, correlation=_at(
            mix.correlation, 0, 3, 1e-12)), 2),
        ('edge: working weights totalling 99.95%', _mix(base, working=tuple(
            tuple(w * 0.9995 for w in account) if a == 0 else account for a, account in enumerate(mix.working))), 2),
        ('edge: a near-singular factor (diagonal residual -2.2e-16)', _mix(base, correlation=NEAR_SINGULAR), 2),
        ('edge: 125 years', _values(base, row_8=0.0, row_53=125.0), 2),
        ('edge: correlation -1', _mix(base, correlation=negative), 2),
        ('edge: seed 0', _risk(base, seed=0), 2),
        ('edge: one asset', _mix(
            base, means=(means[0],), volatilities=(mix.volatilities[0],), correlation=one,
            ordinary_yields=mix.ordinary_yields[:1], qualified_yields=mix.qualified_yields[:1],
            working=((1.0,),) * 4, retirement=((1.0,),) * 4), 2),
    ]
    # An account with no equity in retirement and a base return r with (1 + r) - 1 != r: a sequence stress leaves
    # its mix unchanged, so _apply keeps r itself (value = expected). Base returns from a plan's inputs are
    # (1 + mix) * (1 - fee) - 1 and always give (1 + r) - 1 = r, so the setting gives its own.
    cash = _mix(base, retirement=(*mix.retirement[:3], tuple(1.0 if k == 3 else 0.0 for k in range(len(means)))))
    plan = assumptions(cash)
    own = replace(plan, returns_retired=(*plan.returns_retired[:3], 0.05))
    huge = tuple(1e200 if k == 0 else v for k, v in enumerate(mix.volatilities))
    refusals: list[tuple[str, Any, int]] = [
        ('refused: pairs 0', base, 0),
        ('refused: pairs 1,001', base, 1001),
        ('refused: 12 stress returns', _risk(base, stress_returns=risk.stress_returns[:12]), 2),
        ('refused: an asset return of -100%', _mix(base, means=(-1.0, *means[1:])), 2),
        ('refused: a negative volatility', _mix(base, volatilities=(-0.01, *mix.volatilities[1:])), 2),
        # Two defects: the asset count is checked before any asset value.
        ('refused: eleven assets, one with a return of -100%', _mix(
            base, means=(*means, *means, -1.0), volatilities=(0.1,) * 11, ordinary_yields=(0.0,) * 11,
            qualified_yields=(0.0,) * 11, correlation=tuple(tuple(float(r == c) for c in range(11)) for r in range(11)),
            working=(tuple(float(k == 0) for k in range(11)),) * 4,
            retirement=(tuple(float(k == 0) for k in range(11)),) * 4), 2),
        ('refused: a correlation above 1', _mix(base, correlation=_at(mix.correlation, 0, 1, 1.5)), 2),
        ('refused: an asymmetric correlation', _mix(base, correlation=_at(mix.correlation, 0, 1, 0.3)), 2),
        ('refused: a correlation that is not positive semidefinite', _mix(base, correlation=_at(_at(_at(_at(_at(_at(
            mix.correlation, 0, 1, 0.9), 1, 0, 0.9), 0, 2, 0.9), 2, 0, 0.9), 1, 2, -0.9), 2, 1, -0.9)), 2),
        ('refused: a negative working weight', _mix(base, working=(
            (-0.1, 1.1, *working[0][2:]), *mix.working[1:])), 2),
        ('refused: working weights totalling 50%', _mix(base, working=weights_half), 2),
        ('refused: retirement weights totalling 50%', _mix(base, retirement=tuple(
            tuple(w / 2 for w in account) if a == 0 else account for a, account in enumerate(mix.retirement))), 2),
        ('refused: retirement age 60.5', _values(base, row_10=retirement + 0.5), 2),
        ('refused: last age 95.5', _values(base, row_53=last + 0.5), 2),
        ('refused: opening age 40.5', _values(base, row_8=opening + 0.5), 2),
        ('refused: last age before the first plan year', _values(base, row_53=opening), 2),
        ('refused: a negative multiplier', _risk(base, volatility=-1.0), 2),
        ('refused: return basis 3', _risk(base, return_basis=3), 2),
        ('refused: a scaled volatility past the largest double', _mix(base, volatilities=huge), 2),
        ('refused: retirement age 126', _values(base, row_10=126.0), 2),
        ('refused: last age 126', _values(base, row_53=126.0), 2),
        ('refused: a plan return below -100%', _values(base, row_131=2.5), 2),
        ('refused: inflation of -100%', _values(base, row_14=-1.0), 2),
        ('refused: persistence 1', _risk(base, persistence=1.0), 2),
        ('refused: bounds crossed', _risk(base, inflation_lower=0.05, inflation_upper=0.01), 2),
        ('refused: a negative inflation variation', _risk(base, inflation_sd=-0.01), 2),
        ('refused: the rate outside its bounds', _risk(base, inflation_upper=float(
            base.values[market.INFLATION_ROW]) - 0.001), 2),
        ('refused: seed 2^32', _risk(base, seed=generator.MASK + 1), 2),
        ('refused: 126 years', _values(base, row_8=-1.0, row_53=125.0), 2),
        ('refused: negative shock years', _risk(base, stress_years=-1), 2),
        ('refused: an equity stress below -100%', _risk(base, stress_returns=(-1.5, *risk.stress_returns[1:])), 2),
        ('refused: an account return past the largest double', _risk(_mix(
            base, means=(-0.999999, *means[1:]), retirement=(tuple(1.0 if k == 0 else 0.0 for k in range(len(means))),
                                                           *mix.retirement[1:])),
            stress_returns=(*risk.stress_returns[:12], 1e305)), 2),
        ('refused: an asymmetry one unit past 1e-12', _mix(base, correlation=_at(
            mix.correlation, 0, 3, math.nextafter(1e-12, 1))), 2),
        ('refused: return basis 2 at multiplier 1e154 (the shared form passes the largest double)', _risk(
            base, return_basis=2, volatility=1e154), 2),
        ('refused: an asset gross return past the largest double after its shock', _mix(
            base, means=(1.7e308, *means[1:]), volatilities=(1e308, *mix.volatilities[1:])), 2),
    ]
    return ([(name, changed, pairs, None) for name, changed, pairs in edges]
            + [('edge: a no-equity account whose base return r has (1 + r) - 1 != r', cash, 2, own)]
            + [(name, changed, pairs, None) for name, changed, pairs in refusals])


def constructed_draws(inputs: Any) -> list[DrawSetting]:
    """The constructed settings as draws settings: every code of the run (pairs 0 and 1,001 list none)."""
    found = []
    for name, changed, pairs, own in constructed_settings(inputs):
        codes = run_codes(pairs) if 1 <= pairs <= market.MAX_PAIRS else ()
        found.append(DrawSetting(name, changed, pairs, codes, own))
    return found


# --- words (M7) -----------------------------------------------------------------------------------------------------

GOLDEN = Path(__file__).resolve().parent / 'golden' / 'market_draws_v170.json'


def write_word_trials(out: Path, trials: Sequence[tuple[int, int, int]]) -> Manifest:
    """Write the manifest and ``trials.txt`` (``count n``, then ``seed trial years`` a line)."""
    folder = fixture_folder(out)
    manifest = Manifest('words', fields_digest(WORDS_FIELDS), {'trials': len(trials)})
    write_manifest(folder, manifest)
    (folder / 'trials.txt').write_text(
        f'count {len(trials)}\n' + ''.join(f'{seed} {trial} {years}\n' for seed, trial, years in trials),
        encoding='ascii')
    return manifest


def read_words(path: Path) -> dict[tuple[int, int], str]:
    """``words.txt`` as the harness writes it: ``seed trial`` and the words as eight hex digits each, joined."""
    found: dict[tuple[int, int], str] = {}
    for line in path.read_text(encoding='ascii').splitlines():
        seed, trial, *words = line.split(' ')
        key = (int(seed), int(trial))
        if key in found:
            raise ValueError(f'words.txt names seed {seed} trial {trial} twice.')
        found[key] = ''.join(words).lower()
    return found


def golden_words() -> tuple[dict[tuple[int, int], str], dict[int, str], int]:
    """The committed record's words by (seed, trial), the SHA-256 of every word by seed, and its years."""
    record = json.loads(GOLDEN.read_text(encoding='utf-8'))
    words = {(int(seed), int(trial)): text for seed, entry in record['seeds'].items()
             for trial, text in entry['words'].items()}
    digests = {int(seed): entry['all_words_sha256'] for seed, entry in record['seeds'].items()
               if 'all_words_sha256' in entry}
    return words, digests, int(record['years'])


def words_digest(found: Mapping[tuple[int, int], str], seed: int, trials: int = 1000) -> str:
    """SHA-256 of a seed's words, each as four big-endian bytes, trials 1 to ``trials`` in order."""
    return hashlib.sha256(b''.join(bytes.fromhex(found[(seed, trial)]) for trial in range(1, trials + 1))).hexdigest()
