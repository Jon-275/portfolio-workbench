"""What the ledger and law-table tasks of L05 (cp4-l2a, then cp4-l2b) declare to the CP4 gate.

``test_cp4_gate`` accepts exactly what is listed here and in ``cp4_declared_inputs``: a difference from the
CP3 record that no entry declares fails it, and so does an entry that is not what happened. The classes and
what each field means are in ``cp4_gate``; ``python tests/cp4_gate.py --declare TASK`` prints the entries
for what a tree differs by, each under its texts of before and after. Each entry names the task that last
wrote it. The README ("Check the CP4 no-movement gate") has an example of each.
"""

from __future__ import annotations

from cp4_gate import Cells, Look, Module, Name, ReaderField, Shift, StagedBlock

# Blocks of cells of Plan Inputs, Inputs or Engine_State that move by whole rows.
SHIFTS: tuple[Shift, ...] = ()
# Formula cells of those three sheets that are new, gone or changed once the shifts are applied.
FORMULAS: tuple[Cells, ...] = ()
# Literal cells of any sheet that are new, gone or changed; on Tax_Tables only new ones inside a block's cells.
# The staged ledger columns: "Not used yet" in row 3 and the header in row 4.
LITERALS: tuple[Cells, ...] = (
    Cells(task='cp4-l2a', sheet='Projection', cells=('CI3:DJ4',), kind='added', count=56, before=None,
          after='8316881b9a7d8b3a30daa2791c32e438ba0f128c90807707b452792737e60ead'),
    Cells(task='cp4-l2a', sheet='Healthcare', cells=('AG3:AH4',), kind='added', count=4, before=None,
          after='4b0c9dd2e437e45691cdea8cf03cc3ee8de40e2533bed4b91d32e70cb8638794'),
    Cells(task='cp4-l2a', sheet='Year_Policy', cells=('EP3:FW4',), kind='added', count=68, before=None,
          after='34fa9b3ed2e2070b79bd8b2aad5be4f2860b34b37427bcb4609ef0147c9c7850'),
)
# How a sheet other than those three looks: the elements of its part that differ.
# The staged columns again: their blank cells and markers, their widths and the used range.
LOOKS: tuple[Look, ...] = (
    Look(task='cp4-l2a', sheet='Healthcare', parts=('cols', 'dimension', 'sheetData'),
         before='8e26e5f0993566cfd0369b69d1860067f449ac422b30cb1018eff522d84916d8',
         after='c000211427b88e4362f98bb6492590a8fbbd53ed66e098838b8f3efd15997d0c'),
    Look(task='cp4-l2a', sheet='Projection', parts=('cols', 'dimension', 'sheetData'),
         before='2c939af5bf733b6ec9a237d0ea9964b2ddddc41f25ab89e7d7a7fa2af9373104',
         after='328ba10ccd2316dbcd9406bdf2eb92dacf98eb268c4d316c4247e1e8ac6e6cb2'),
    Look(task='cp4-l2a', sheet='Year_Policy', parts=('cols', 'sheetData'),
         before='164101ee07071b39c33765124b4b17c50b8c02afbb5f17a5a6c89b2efc29960a',
         after='f6008b2f386548f5f0da72580c14f888abebca115353adffda54dbdc46095b03'),
)
# Defined names that are new, gone or changed.
# The three output areas end at the last staged column.
NAMES: tuple[Name, ...] = (
    Name(task='cp4-l2a', name='Engine_Out_Healthcare', before='Healthcare!$A$5:$AF$130', after='Healthcare!$A$5:$AH$130'),
    Name(task='cp4-l2a', name='Engine_Out_Projection', before='Projection!$A$5:$CH$130', after='Projection!$A$5:$DJ$130'),
    Name(task='cp4-l2a', name='Engine_Out_Year_Policy', before='Year_Policy!$A$5:$EO$130', after='Year_Policy!$A$5:$FW$130'),
)
# VBA engine modules that differ, each with the parts that do.
# The generated columns with the staged cells, the call and two messages in EngineLedger, and the generated areas.
MODULES: tuple[Module, ...] = (
    Module(task='cp4-l2a', name='EngineLedger', parts=('ReportRatio', 'RowKinds'),
           before='148cc5b54c4c840c2df1da15b31ae455e11b1179db9e41bf91ae93d44fe6c1e4',
           after='a79bdbc689ae31b169ff80ca82c94116c865722e383733d0c20d89a4284014fe'),
    Module(task='cp4-l2a', name='EngineLedgerFields', parts=('(declarations)', '(end)', 'EngineLedgerFields_BlankStaged'),
           before='2fcc26dd54fb2d184441d747768a0734bb873cc0969b5baf13eaab0106e2e7c7',
           after='8031b266589aa9736a8efddd77156ff1e730c1e2e277f0b5c1c24f55fca25ae0'),
    Module(task='cp4-l2a', name='EngineWriter', parts=('ReportArea', 'ReportText'),
           before='f2dd32ed21e1c613c2f5a4b8563f5534bd6fd5508225f68886f41d828eff6def',
           after='fed25b93032d3391374f8faf2afe655f335055b53585605740a9c1fd8350114a'),
)
# The names of the staged ledger fields: registered, written blank in every row, used by no rule.
STAGED_FIELDS: tuple[str, ...] = (
    'projection.deferral_excess_primary', 'projection.deferral_excess_spouse', 'projection.hsa_contribution_excess',
    'projection.employer_unmade_primary', 'projection.employer_unmade_spouse',
    'projection.contribution_status_primary', 'projection.contribution_status_spouse',
    'projection.hsa_contribution_status', 'projection.benefit_index_primary', 'projection.benefit_index_spouse',
    'projection.benefit_gross_primary', 'projection.benefit_gross_spouse', 'projection.benefit_withheld_primary',
    'projection.benefit_withheld_spouse', 'projection.benefit_received_primary', 'projection.benefit_received_spouse',
    'projection.benefit_gross_total', 'projection.benefit_withheld_total', 'projection.benefit_timing_status_primary',
    'projection.benefit_timing_status_spouse', 'projection.rmd_start_age_statutory', 'projection.rmd_start_age_used',
    'projection.rmd_start_age_basis', 'projection.surcharge_magi_used', 'projection.surcharge_lookback_status',
    'projection.surcharge_tier_primary', 'projection.surcharge_tier_spouse', 'projection.senior_deduction',
    'healthcare.hsa_qualified_budget_portion', 'healthcare.hsa_qualified_ltc_portion', 'year_policy.deferral_limit',
    'year_policy.catch_up_limit', 'year_policy.catch_up_60_63_limit', 'year_policy.annual_additions_limit',
    'year_policy.roth_catch_up_wage_threshold', 'year_policy.hsa_self_only_limit', 'year_policy.hsa_family_limit',
    'year_policy.hsa_catch_up_limit', 'year_policy.contribution_limits_base_year',
    'year_policy.surcharge_floor_single_1', 'year_policy.surcharge_floor_single_2',
    'year_policy.surcharge_floor_single_3', 'year_policy.surcharge_floor_single_4',
    'year_policy.surcharge_floor_single_5', 'year_policy.surcharge_floor_joint_1',
    'year_policy.surcharge_floor_joint_2', 'year_policy.surcharge_floor_joint_3',
    'year_policy.surcharge_floor_joint_4', 'year_policy.surcharge_floor_joint_5', 'year_policy.surcharge_amount_1',
    'year_policy.surcharge_amount_2', 'year_policy.surcharge_amount_3', 'year_policy.surcharge_amount_4',
    'year_policy.surcharge_amount_5', 'year_policy.surcharge_base_year', 'year_policy.earnings_test_exempt_below_fra',
    'year_policy.earnings_test_exempt_fra_year', 'year_policy.earnings_test_base_year', 'year_policy.rmd_divisor',
    'year_policy.senior_deduction_per_person', 'year_policy.senior_phaseout_start_single',
    'year_policy.senior_phaseout_start_joint', 'year_policy.senior_phaseout_rate',
    'year_policy.senior_deduction_qualified_count',
)
# The staged law source blocks, each with its cells and one of its number cells.
STAGED_BLOCKS: tuple[StagedBlock, ...] = ()
# Parts the reader's PlanInputs gains beside the CP3 ones, each with the staged blocks it is read from.
READER_FIELDS: tuple[ReaderField, ...] = ()
