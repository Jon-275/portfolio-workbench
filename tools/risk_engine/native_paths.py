"""Independent market paths using the workbook's documented integer stream."""
from collections.abc import Iterator
from dataclasses import dataclass
from math import exp,fsum,isfinite,sqrt
from .generator import MODULUS,SEED_STEP,normal_draws
from .paths import ReturnModel,RiskInputs

MAX_ASSETS=10
# The assets one stream serves. Its sixth normal of a year belongs to inflation.
STREAM_ASSETS=5
# Added to the seed, this moves a trial's four counters on by 4,000, past those of all 1,000 trials: the second stream.
SECOND_STREAM=4000*SEED_STEP


@dataclass(frozen=True,slots=True)
class MarketPath:
    returns: tuple
    inflation: tuple


def year_shocks(seed: int,trial: int,years: int,size: int) -> Iterator[tuple[float,...]]:
    """Yield a year's normal for each asset, then inflation's: assets 6 to 10 draw from the second stream."""
    first=normal_draws(seed,trial,years)
    if size<=STREAM_ASSETS:
        yield from first
        return
    second=normal_draws((seed+SECOND_STREAM)%MODULUS,trial,years)
    for normal,other in zip(first,second,strict=True):
        yield (*normal[:STREAM_ASSETS],*other[:STREAM_ASSETS],normal[STREAM_ASSETS])


class NativeReturnModel(ReturnModel):
    """Use common Box–Muller shocks for one to ten assets and optional inflation."""

    def __init__(self,inputs: RiskInputs) -> None:
        """Refuse an asset count outside 1 to 10 before any asset value is read."""
        if not 1<=len(inputs.asset_returns)<=MAX_ASSETS:
            raise ValueError('A plan needs 1 to 10 assets.')
        super().__init__(inputs)

    def market_path(self,ages,retirement_age,seed,trial,volatility_multiplier=1,
                    return_basis=1,baseline_returns=None,*,inflation=.025,
                    vary_inflation=False,inflation_sd=.015,persistence=.5,
                    lower=-.02,upper=.10):
        parameters=self._log_parameters(volatility_multiplier,return_basis)
        baseline=self.baseline_path(ages,retirement_age,baseline_returns)
        if any(not isfinite(value) for value in (inflation,inflation_sd,persistence,lower,upper)):
            raise ValueError('Inflation assumptions must be finite numbers.')
        if inflation<=-1 or inflation_sd<0 or not 0<=persistence<1 or lower<=-1 or lower>upper:
            raise ValueError('Review the inflation variation, persistence and bounds.')
        if vary_inflation and not lower<=inflation<=upper:
            raise ValueError('Expected inflation must be within its annual bounds.')
        rates=[];prices=[];last=inflation
        for age,original,normal in zip(ages,baseline,year_shocks(seed,trial+1,len(ages),len(self._factor)),strict=True):
            correlated=tuple(fsum(coefficient*normal[j] for j,coefficient in enumerate(row))
                             for row in self._factor)
            gross=tuple(mean*exp(shift+scale*z) for mean,(scale,shift),z in
                        zip(self._asset_gross,parameters,correlated,strict=True))
            rates.append(self._apply(age>=retirement_age,original,gross))
            last=(min(upper,max(lower,inflation+persistence*(last-inflation)+
                               inflation_sd*sqrt(1-persistence*persistence)*normal[-1]))
                  if vary_inflation else inflation)
            prices.append(last)
        return MarketPath(tuple(rates),tuple(prices))

    def random_path(self,ages,retirement_age,seed,trial,volatility_multiplier=1,
                    return_basis=1,baseline_returns=None):
        return self.market_path(ages,retirement_age,seed,trial,volatility_multiplier,
                                return_basis,baseline_returns).returns
