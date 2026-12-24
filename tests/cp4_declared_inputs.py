"""What the input tasks of L05 (cp4-l1a1, cp4-l1a2, cp4-l1b) declare to the CP4 gate.

``test_cp4_gate`` accepts exactly what is listed here and in ``cp4_declared_fields``: a difference from the
CP3 record that no entry declares fails it, and so does an entry that is not what happened. The classes and
what each field means are in ``cp4_gate``; ``python tests/cp4_gate.py --declare TASK`` prints the entries
for what a tree differs by, each under its texts of before and after. Each entry names the task that last
wrote it. The README ("Check the CP4 no-movement gate") has an example of each.
"""

from __future__ import annotations

from cp4_gate import Cells, Look, Module, Name, ReaderField, Shift, StagedInput

# Blocks of cells of Plan Inputs, Inputs or Engine_State that move by whole rows.
SHIFTS: tuple[Shift, ...] = (
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (21, 29), 6),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (30, 34), 10),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (35, 100), 18),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (101, 101), -65),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (102, 102), 17),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (103, 108), -56),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (109, 109), 20),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (110, 118), 10),
    Shift('cp4-l1a1', 'Plan Inputs', ('A', 'G'), (119, 128), 11),
)
# Formula cells of those three sheets that are new, gone or changed once the shifts are applied.
FORMULAS: tuple[Cells, ...] = (
    Cells('cp4-l1a1', 'Plan Inputs', ('B21:B26',), 'added', 6, None,
          'c5d0cc46821d46e6df91c4a557690c0b8675b252004f4734971df61f8481a1ac'),
    Cells('cp4-l1a1', 'Plan Inputs', ('B37:B39',), 'added', 3, None,
          '96ab61299435daf2f16fa4101bbe10b951757e103a3960e9a710036ccb1b1fb9'),
    Cells('cp4-l1a1', 'Plan Inputs', ('B45:B46',), 'added', 2, None,
          '1cc213a2a609b3b1ca71bc23902b6023df209545fbe6b158275bc8ed75ff2d5c'),
    Cells('cp4-l1a1', 'Inputs', ('B143:B153',), 'added', 11, None,
          '57f53a3ed9d26246ce1e6b5faef539fd2792a69c45797792b780145400551d3b'),
    Cells('cp4-l1a1', 'Inputs', ('D143:D153',), 'added', 11, None,
          'a6c5b7b48669f43bde7f85f9075875676a558d59f1bf995ce9480ede27c3bfe1'),
    Cells('cp4-l1a1', 'Inputs', ('E143:E153',), 'added', 11, None,
          '303f1f552c8cb8df99e04ee9a18e496095d22d6333243ac18a9177b97cf9cc52'),
    Cells('cp4-l1a1', 'Inputs', ('F143:F153',), 'added', 11, None,
          'a3371a69337b84444a5b1a4754b73085c80295e12dcbd46e9f6180708acefab0'),
)
# Literal cells of any sheet that are new, gone or changed once the shifts are applied.
LITERALS: tuple[Cells, ...] = (
    Cells('cp4-l1a1', 'Plan Inputs', ('A21:A26',), 'added', 6, None,
          'bb2e7ee4ab608df5b837b70af3ac716b54bc928a1c920a3d9f913aa8f5e3d603'),
    Cells('cp4-l1a1', 'Plan Inputs', ('A37:A39',), 'added', 3, None,
          'ec7bcaf0788c745f5ec3982ccecfcaf086f00982f5c11182e7aeceee9f88bff0'),
    Cells('cp4-l1a1', 'Plan Inputs', ('A45:A46',), 'added', 2, None,
          '0b22279f0168c481ba12ff0276219c346f3a0fe1d51fbbcef81dedaf44979cd7'),
    Cells('cp4-l1a1', 'Plan Inputs', ('C21:C26',), 'added', 6, None,
          '7f73de3ed9f33a66cb3d3da96f1f2376be044c20ec8debba4bbdc5664b3e470b'),
    Cells('cp4-l1a1', 'Plan Inputs', ('C37:C39',), 'added', 3, None,
          'da68df8da51c46eb906b3a763226f715742fcf6f2e23a5e11738aa398762b9f7'),
    Cells('cp4-l1a1', 'Plan Inputs', ('C45:C46',), 'added', 2, None,
          'f32506d47954d96bb189634281d540a0a1674c07958baf3798d1c4dbd75e2818'),
    Cells('cp4-l1a1', 'Plan Inputs', ('D21:D22',), 'added', 2, None,
          'e7501a9c84d65150b713ddbb3e69644795e19ed49df24033cf2c08bd9db860b0'),
    Cells('cp4-l1a1', 'Plan Inputs', ('D45:D46',), 'added', 2, None,
          'b5becf10f1dbbd5ca2889819c4bf379c89b51040089bb33e3f5302cad69c9cde'),
    Cells('cp4-l1a1', 'Plan Inputs', ('E21:E22',), 'added', 2, None,
          '5a70d9a62f56abc899bd266eeb2d1d6cb7bfca7b786d2aa466171ae10b77f73c'),
    Cells('cp4-l1a1', 'Plan Inputs', ('E45:E46',), 'added', 2, None,
          '39e764b7e5911316c91e1d0c98a90b145c11079557a5accbe1aa70e61236b9dd'),
    Cells('cp4-l1a1', 'Plan Inputs', ('F21:F22',), 'added', 2, None,
          '95ad8caf7e5d955189b27e8493dc6269e838fe7a16f5076d4e3e9c9e68fbf69e'),
    Cells('cp4-l1a1', 'Plan Inputs', ('F45:F46',), 'added', 2, None,
          '44c80c1988b1f5b949a4351ca230ee96aa6d2fab41a7a7d488927aa67a84ee87'),
    Cells('cp4-l1a1', 'Plan Inputs', ('G21:G26',), 'added', 6, None,
          '36caebd9a9586f82fbc29f70c2c116ee781d7ded2b78fc5c66ec4c0669a5b78c'),
    Cells('cp4-l1a1', 'Plan Inputs', ('G37:G39',), 'added', 3, None,
          'be2f41ac70c336502031d6c25dcbcd83b680fb54bb87d1a9e3b756dd1332153e'),
    Cells('cp4-l1a1', 'Plan Inputs', ('G45:G46',), 'added', 2, None,
          'c718dba2e9e2fd0223af45e90fd245e483e27320982a7267d44cb37ae9896530'),
    Cells('cp4-l1a1', 'Plan Inputs', ('G47:G52',), 'changed', 6,
          '9c53bd5d77e587310e365ebe7f056a71f1cd1975a73953b3fcbeea973d07148a',
          'df53c7038261c7f8e4fd8322feccce760ae9a0d8d1b8102477202e8ac2974cd5'),
    Cells('cp4-l1a1', 'Inputs', ('A143:A153',), 'added', 11, None,
          '420956e62fd8c7abc877ee43e9bd419f9c72b0a0ff63d09eef375e01802f72a3'),
    Cells('cp4-l1a1', 'Inputs', ('C143:C153',), 'added', 11, None,
          '5776c56ceea58bbec8b8ceaf33ab0f46663dba7083d0e1170fd091895eff5d50'),
    Cells('cp4-l1a1', 'Inputs', ('G143:G153',), 'added', 11, None,
          '82ac62ae5eb2b3baa1bc64d44cdebe23825107b0bbd8d6b7157eb93cbeafdbab'),
    Cells('cp4-l1a1', 'Inputs', ('J1',), 'changed', 1,
          'ae322e4b4e9d53205cce160c1ccd219088fe14a92131920814d3470f828fff9f',
          '38a8024d742bad8c6dbe1860d47961f4dd09063c3a642e6f17a08b7ecdb406b0'),
)
# How a sheet other than those three looks: the elements of its part that differ.
LOOKS: tuple[Look, ...] = (
    Look('cp4-l1a1', 'Asset_Allocation', ('hyperlinks',),
         '5f6261b78d1aafeb4c500ad4efa483f85e56ddbc739162eb09b967ae2916c033',
         'da75cf45a813f99052b3436c121f2923888642707b63b8928304f61b64200b78'),
)
# Defined names that are new, gone or changed.
NAMES: tuple[Name, ...] = ()
# VBA engine modules that differ, each with the parts that do.
MODULES: tuple[Module, ...] = (
    Module('cp4-l1a1', 'EngineSheetRead', ('CheckEntryPrecision', 'CheckReportDivisors', 'EngineSheetRead_PrepareBase', 'ExpenseLink', 'ExpenseSource'),
           '4e1750d9defbf5254d5011adfba00337169e106e5b8fffcda6c9c41be4e5d84a',
           'dfb4ac655b5b866bd90e32075bdab600565d215748596f49eb5268b51bf6be3a'),
)
# The staged inputs, every one the layout map holds: placed from cp4-l1a1, staged from cp4-l1b.
STAGED_INPUTS: tuple[StagedInput, ...] = (
    StagedInput('cp4-l1a1', 'hsa_coverage', 143, (None, 1, 2), 'placed'),
    StagedInput('cp4-l1a1', 'hsa_share_before_medicare', 144, (0, 0.35, 1), 'placed'),
    StagedInput('cp4-l1a1', 'hsa_share_with_medicare', 145, (0, 0.35, 1), 'placed'),
    StagedInput('cp4-l1a1', 'spouse_benefit_amount', 146, (0, 24000, 1e12), 'placed', joint_only=True),
    StagedInput('cp4-l1a1', 'spouse_claim_age', 147, (62, 67, 70), 'placed', joint_only=True),
    StagedInput('cp4-l1a1', 'primary_benefit_basis', 148, (None, 1, 2), 'placed'),
    StagedInput('cp4-l1a1', 'spouse_benefit_basis', 149, (None, 1, 2), 'placed', joint_only=True),
    StagedInput('cp4-l1a1', 'primary_birth_month', 150, (None, 1, 12), 'placed'),
    StagedInput('cp4-l1a1', 'spouse_birth_month', 151, (None, 1, 12), 'placed', joint_only=True),
    StagedInput('cp4-l1a1', 'primary_prior_sponsor_wages', 152, (None, 0, 50000, 1e12), 'placed'),
    StagedInput('cp4-l1a1', 'spouse_prior_sponsor_wages', 153, (None, 0, 50000, 1e12), 'placed', joint_only=True),
)
# Parts the reader's PlanInputs gains beside the CP3 ones, each with the staged inputs it is read from.
READER_FIELDS: tuple[ReaderField, ...] = ()
# The digest schema of a new build: v6 at CP3, v7 once cp4-l1b lands, v8 once cp4-l2b does.
FINGERPRINT: str = 'risk-scenario-v6'
