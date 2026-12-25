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
FORMULAS: tuple[Cells, ...] = (
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('F13',), kind='changed', count=1,
          before='beaf755c982c54c1d0bba3f644deef0505144d3e7edbfe45c86cc83a6cf0691c',
          after='8408482b72fe2c87d79df3327c7bc6ec38b102e0af55f153f8f14297126e5d26'),
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('G13',), kind='changed', count=1,
          before='af549febedd13be7eea789bd10bc56828fdd6d1bd5e1ef647efaf1f265848452',
          after='c6922ee4424b60142d74258ede14b4814760c95897723edfdb15bcce4879eda0'),
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('L840:L970',), kind='added', count=131, before=None,
          after='a5ab8fefaab249564d340a7168a0686a1b283981a675bced75f517fb49c69a13'),
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('M103:M689',), kind='changed', count=587,
          before='2b3391153c62c28482097b557752a740d0914884ace7bce92ba4ef94f27c8bed',
          after='ce0c38889ca779ecfa076ca8293730320b9f2cdd79993124fd75322d1b004526'),
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('M690:M798',), kind='added', count=109, before=None,
          after='966c971270c94a3d866d52b8b16cba9728273e0e680e4b764e364e4d5c5b5290'),
)
# Literal cells of any sheet that are new, gone or changed; on Tax_Tables only new ones inside a block's cells.
# The staged ledger columns: "Not used yet" in row 3 and the header in row 4.
LITERALS: tuple[Cells, ...] = (
    Cells(task='cp4-l2a', sheet='Projection', cells=('CI3:DJ4',), kind='added', count=56, before=None,
          after='8316881b9a7d8b3a30daa2791c32e438ba0f128c90807707b452792737e60ead'),
    Cells(task='cp4-l2a', sheet='Healthcare', cells=('AG3:AH4',), kind='added', count=4, before=None,
          after='4b0c9dd2e437e45691cdea8cf03cc3ee8de40e2533bed4b91d32e70cb8638794'),
    Cells(task='cp4-l2a', sheet='Year_Policy', cells=('EP3:FW4',), kind='added', count=68, before=None,
          after='34fa9b3ed2e2070b79bd8b2aad5be4f2860b34b37427bcb4609ef0147c9c7850'),
    # The source blocks of Tax_Tables, an entry each: titles, labels, figures, notes and sources.
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A410:A436', 'B411:B424', 'C412:C420', 'D412:D424'), kind='added',
          count=63, before=None,
          after='1853ea5a8c5165411d53f96b6beea4ccdf7963a5f8c8d2a00f7191f2c10bbd55'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A438:A471', 'B439:B465', 'C440:C460', 'D440:D465'), kind='added',
          count=108, before=None,
          after='1864245e6baf199e3264e27e3ccc6d585198000cc9552a37aee86d21a41cb32c'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A473:A493', 'B474:B488', 'C475:C488'), kind='added', count=50,
          before=None,
          after='9350c2b2c188b5418b1176dc00a6e439a32cd34a8b78798a4764913a7de3f303'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A495:A502', 'B496:B499', 'C497:C499'), kind='added', count=15,
          before=None,
          after='e445981d063cd708e84cd93879499cde4668ff44f5eb012dc86676e05693a15b'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A504:A516', 'B505:B512', 'C506:C512'), kind='added', count=28,
          before=None,
          after='8bd4b3631813d13c2e6a4b41e40c84bbf6c111d73b47de70e1627d11ba4b5186'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A518:A530', 'B519:B520', 'B522:B525', 'C520:C523', 'D520:D524',
          'E520:E525'), kind='added', count=34, before=None,
          after='0e80cfba1678674ad4efab9dc34c6db04fd5eb74bdb8929ae28b7ed6974d0f51'),
    Cells(task='cp4-l2b', sheet='Tax_Tables', cells=('A532:A538', 'B533:B535', 'C534:C535'), kind='added', count=12,
          before=None,
          after='064a1de1619976d91173848345d05eda80d788d6063c0e8a48e53cc326f6eaa0'),
    Cells(task='cp4-l2b', sheet='Engine_State', cells=('K840:K970',), kind='added', count=131, before=None,
          after='140db26e62661e1148e5ee61347adc8bbad6a835764d092bbea9141dd79075f0'),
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
    # The source blocks: their rows, merged notes and the used range.
    Look(task='cp4-l2b', sheet='Tax_Tables', parts=('dimension', 'mergeCells', 'sheetData'),
         before='195c5fcebf57d957127d776f0c04c6410f15ecfca617071dc5c0110880b33fa2',
         after='9c48edebb6cdc85bdd11a06c08a13cc8d0af8dd841f2412d6675499f77feb714'),
)
# Defined names that are new, gone or changed.
# The three output areas end at the last staged column.
NAMES: tuple[Name, ...] = (
    Name(task='cp4-l2a', name='Engine_Out_Healthcare', before='Healthcare!$A$5:$AF$130', after='Healthcare!$A$5:$AH$130'),
    Name(task='cp4-l2a', name='Engine_Out_Projection', before='Projection!$A$5:$CH$130', after='Projection!$A$5:$DJ$130'),
    Name(task='cp4-l2a', name='Engine_Out_Year_Policy', before='Year_Policy!$A$5:$EO$130', after='Year_Policy!$A$5:$FW$130'),
    Name(task='cp4-l2b', name='Engine_In_Sources', before=None, after='Tax_Tables!$A$410:$H$538'),
    Name(task='cp4-l2b', name='Engine_InputErrors', before='Engine_State!$M$2:$M$689', after='Engine_State!$M$2:$M$798'),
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
    Module(task='cp4-l2b', name='EngineSheetRead', parts=('ApplySingleDefaults', 'CheckEntryPrecision', 'CheckFigures',
           'CheckReportDivisors', 'CheckSources', 'EngineSheetRead_BaseInputs', 'EngineSheetRead_PrepareBase', 'ExpenseLink',
           'ExpenseSource', 'PlanBlank', 'PlanEntry', 'ReadBaseArea', 'ReadBaseAreas', 'ReadPlanEntries'),
           before='4e1750d9defbf5254d5011adfba00337169e106e5b8fffcda6c9c41be4e5d84a',
           after='b35176cbb86c48490958ee1c691f06e612bb2f21d4eb265c071426f1ce30bb43'),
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
STAGED_BLOCKS: tuple[StagedBlock, ...] = (
    StagedBlock('cp4-l2b', 'contribution_limits', 'A410:H436', 'B413', (24500, 1), 'staged'),
    StagedBlock('cp4-l2b', 'medicare_surcharge', 'A438:H471', 'B441', (109000, 1), 'staged'),
    StagedBlock('cp4-l2b', 'social_security_claim_factors', 'A473:H493', 'B476', (2520, 1), 'staged'),
    StagedBlock('cp4-l2b', 'earnings_test_exempt', 'A495:H502', 'B498', (2130, 1), 'staged'),
    StagedBlock('cp4-l2b', 'senior_deduction', 'A504:H516', 'B507', (6000, 1), 'staged'),
    StagedBlock('cp4-l2b', 'rmd_start_age', 'A518:H530', 'D521', (72, 1), 'staged'),
    StagedBlock('cp4-l2b', 'uniform_lifetime', 'A532:H538', 'B535', (27.4, 1), 'staged'),
)
# Parts the reader's PlanInputs gains beside the CP3 ones, each with the staged blocks it is read from.
READER_FIELDS: tuple[ReaderField, ...] = (
    ReaderField('cp4-l2b', 'sources', ('contribution_limits', 'medicare_surcharge', 'social_security_claim_factors',
                                       'earnings_test_exempt', 'senior_deduction', 'rmd_start_age', 'uniform_lifetime')),
)
