"""What a health savings account may pay in simple healthcare. Standard library only.

Shares are fractions of 1. The plan's shares apply to retired years; in a working year the
simple budget is 0 and so is the qualified cost. The spending reserve is never qualified, so
no function here takes it. Ordinary premiums before 65 do not qualify, with the exceptions of
Publication 969 (COBRA, coverage while unemployed, long-term care insurance).
"""
from __future__ import annotations

from fractions import Fraction
from typing import Sequence

from law import Law


def budget_portion(law: Law, ages: Sequence[int], before: tuple[Fraction, Fraction], with_medicare: tuple[Fraction, Fraction],
                   survivor_share: Fraction | None = None, index: Fraction = Fraction(1)) -> Fraction:
    """Return the qualified part of the simple healthcare budget.

    before and with_medicare are each (budget, qualified share). Each person living takes the pair
    of their own age, and two people are averaged. A survivor takes their pair times the survivor share.
    """
    pairs = [with_medicare if age >= law.value('hsa.medicare_premium_age') else before for age in ages]
    average = sum((budget * share for budget, share in pairs), Fraction(0)) / len(pairs)
    return average * (1 if survivor_share is None else survivor_share) * index


def qualified(law: Law, healthcare: Fraction, budget: Fraction, care: Fraction, surcharge: Fraction, owner_age: int | None) -> Fraction:
    """Return the qualified cost of a year, at most all healthcare.

    budget and care are the qualified parts. The Medicare surcharge counts only when the account
    owner is alive (owner_age is not None) and 65 or over. After a spouse-owner dies the survivor
    is the owner, so pass the survivor's age.
    """
    counts = owner_age is not None and owner_age >= law.value('hsa.medicare_premium_age')
    return min(healthcare, budget + care + (surcharge if counts else 0))


def paid(opening_hsa: Fraction, qualified_cost: Fraction) -> Fraction:
    """Return what the account pays: the qualified cost, at most the opening balance (this year's deposit comes after)."""
    return min(opening_hsa, qualified_cost)
