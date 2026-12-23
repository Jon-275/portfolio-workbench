"""The Missouri figures the state tax table records beside the amounts from ``risk_engine.missouri_tax``.

Each owner subtracts their taxable Social Security at 62 or older, and the federal tax
deduction is capped for Single and Joint returns. The engines price Missouri
(``risk_engine.missouri_tax`` and its VBA twin); the table shows the figures they use.
"""

from __future__ import annotations


SOCIAL_SECURITY_AGE = 62
_SINGLE_DEDUCTION_CAP, _JOINT_DEDUCTION_CAP = 5_000, 10_000
