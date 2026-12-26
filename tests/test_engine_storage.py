"""The engine's Public storage: who holds it, when it is cleared, and what a reader gets then.

The annual loop reads some module arrays directly, with the module in front, because a call costs
more than the read. A direct read has no guard of its own. So the owner erases the storage where it
clears its ready flag, the kernel asks once a year that the year's stores are ready, and the guarded
readers stay for every other caller. The lint (rule 25) holds that only the owner writes.
"""
from __future__ import annotations

from dataclasses import replace
from functools import cache
import re
import sys
import unittest

from pyopenvba.exceptions import VBARuntimeError
from pyopenvba.interpreter import Interpreter, VBAArray

import engine_funding_export as export
import engine_parity as parity
from engine_policy_fixture import state_law
import engine_year_opening as opening
import vba_modules

# Every Public variable of the engine, with the module that owns it. A new one needs a line here and a rule below.
CLEARED = {
    'EngineFacts': ('mFact', 'mSavedCells'),
    'EnginePolicy': ('mPolicy', 'mSurcharge'),
    'EngineStatePolicy': ('mValue', 'mRows'),
    'EnginePlan': ('mLawHeld', 'mLaw'),
    'EngineYear': ('mState', 'mOpened', 'mAccess', 'mVector'),
    'EngineQuote': ('mF', 'mOut', 'mStateKind'),
}
# These had no guard before they were Public, or are set again before each use.
NEVER_GUARDED = {
    'EngineWalk': ('mCounters',),
    'EngineLegal': ('mPoints', 'mCount'),
    'EngineSchedule': ('mV', 'mS', 'mQ', 'mPlain', 'mStatus', 'mT0', 'mNear', 'mChTotal', 'mChDistance', 'mChRule',
                       'mChJump', 'mChOwner'),
    'EngineState': ('mPlainTax', 'mPlainPayroll', 'mPlainAgi', 'mPlainTaxable', 'mPlainCredit', 'mPlainCapital'),
    'EngineSettle': ('EngineSettle_FaultYear', 'EngineSettle_FaultGap'),
}
YEARS = 2
# One direct read of each cleared array, and the guarded reader with its message.
DIRECT = {
    'mFact': 'EngineFacts.mFact(1, 1)', 'mSavedCells': 'EngineFacts.mSavedCells(1, 1)',
    'mPolicy': 'EnginePolicy.mPolicy(1, 1)', 'mSurcharge': 'EnginePolicy.mSurcharge(1, 1)',
    'mValue': 'EngineStatePolicy.mValue(1, 1)', 'mRows': 'EngineStatePolicy.mRows(1)',
    'mState': 'EngineYear.mState(1)', 'mOpened': 'EngineYear.mOpened(1)', 'mAccess': 'EngineYear.mAccess(1)',
    'mVector': 'EngineYear.mVector(1)', 'mF': 'EngineQuote.mF(1)', 'mOut': 'EngineQuote.mOut(1)',
}
GUARDED = {
    'mFact': ('EngineFacts_Year', [1, 1], 'Rebuild projection inputs.'),
    'mSavedCells': ('EngineFacts_Saved', [1, 1], 'No saved fact cell.'),
    'mPolicy': ('EnginePolicy_Value', [1, 1], 'No such plan year.'),
    'mSurcharge': ('EnginePolicy_Surcharge', [1, 1], 'No such plan year.'),
    'mValue': ('EngineStatePolicy_Value', [1, 1], 'No such plan year.'),
    'mRows': ('EngineStatePolicy_Row', [1], 'No such number in the schedule.'),
    'mState': ('EngineYear_State', [1], 'No valid annual state.'),
    'mOpened': ('EngineYear_Opened', [1], 'No annual opening.'),
    'mAccess': ('EngineYear_Access', [1], 'No annual opening.'),
    'mVector': ('EngineYear_Vector', [1], 'No annual opening.'),
    'mF': ('EngineQuote_Fact', [1], "No year's facts are loaded."),
    'mOut': ('EngineQuote_Out', [1], "No year's facts are loaded."),
}
PROBE = 'Option Explicit\n' + ''.join(
    f'Public Function Read_{name}() As Double\n    Read_{name} = {read}\nEnd Function\n' for name, read in DIRECT.items()
) + '''Public Function Read_mStateKind() As Double
    Read_mStateKind = EngineQuote.mStateKind
End Function
Public Function LawsHeld() As Long
    Dim r As Long
    Dim c As Long
    For r = 1 To 265
        For c = 1 To 8
            If EnginePlan.mLawHeld(r, c) Then LawsHeld = LawsHeld + 1
        Next c
    Next r
End Function
Public Function SlopesHeld() As Long
    Dim k As Long
    For k = 1 To EngineSchedule_Used()
        If EngineSchedule.mS(k) <> 0 Or EngineSchedule.mQ(k) <> 0 Then SlopesHeld = SlopesHeld + 1
    Next k
End Function
Public Function PostedFigure(ByVal k As Long) As Double
    Dim place As Long
    Dim value As Double
    For place = 1 To 98
        If EngineSettle_Read(k, place, value) Then PostedFigure = PostedFigure + Abs(value)
    Next place
End Function
Public Sub PostedRow(ByVal k As Long)
    Dim entries() As Double
    Dim present() As Boolean
    ReDim entries(1 To k, 1 To 105)
    ReDim present(1 To k, 1 To 105)
    EngineSettle_CopyYear k, entries, present
End Sub
'''


def numbers(values: list[float]) -> VBAArray:
    """Give the engine a list as an array from 1."""
    return VBAArray([(1, len(values))], element_type='Double', items=[float(x) for x in values])


def sources() -> dict[str, str]:
    """The kernel sources, with each array size constant visible to the interpreter, and one reader of the slot count."""
    found: dict[str, str] = {}
    for name, text in parity.kernel_sources().items():
        for size in set(re.findall(r'\bTo ([A-Z_0-9]+)\b', text)):
            text = text.replace(f'Private Const {size} As', f'Public Const {size} As')
        if name == 'EngineSchedule':
            text += '\nPublic Function EngineSchedule_Used() As Long\n    EngineSchedule_Used = mUsed\nEnd Function\n'
        if name in ('EngineFacts', 'EnginePolicy', 'EngineStatePolicy'):
            text += f'\nPublic Sub Unready_{name}()\n    mPrepared = False\nEnd Sub\n'
        found[name] = text
    return {**found, 'StorageProbe': PROBE}


@cache
def household(name: str) -> opening.Household:
    """A fictional plan of the opening fixture, cut to two years."""
    inputs = opening.opening_households()[name]
    short = replace(inputs, values={**inputs.values, 53: inputs.values[8] + YEARS})
    return opening.run_household(name, short)


def engine(name: str, changed: dict[str, str] | None = None) -> Interpreter:
    """Load one plan as the harness does: the law, the constants, the blocks, then facts and both policies."""
    vm = Interpreter()
    for module, text in {**sources(), **(changed or {})}.items():
        vm.add_module(text, name=module)
    vm.initialise()
    plan = household(name)
    law = [value for _, value in state_law()]
    vm.run('EngineStatePolicy_SetLaw', [numbers(law), len(law)])
    constants = [export.CLOSENESS, *opening.transported()]
    vm.run('EngineLegal_SetConstants', [constants[0]])
    vm.run('EngineYear_SetConstants', [numbers(constants), 2])
    vm.run('EngineWalk_UseTable', [False])
    policy = plan.inputs.state_policy
    code = vm.run('EngineStatePolicy_Resolve', [policy.jurisdiction, policy.version])
    vm.run('EngineInputs_Clear')
    for title, rows in opening._blocks(plan).items():
        block = vm.run('EngineInputs_AddBlock', [title, len(rows), len(rows[0]) if rows else 0])
        for r, row in enumerate(rows, 1):
            for c, x in enumerate(row, 1):
                if x is not None:
                    kind = 'Flag' if isinstance(x, bool) else 'Text' if isinstance(x, str) else 'Number'
                    vm.run(f'EngineInputs_Put{kind}', [block, r, c, float(x) if kind == 'Number' else x])
    vm.run('EnginePlan_Load')
    vm.run('EngineStatePolicy_Select', [code])
    vm.run('EngineFacts_Build', [False])
    vm.run('EnginePolicy_Build')
    vm.run('EngineStatePolicy_Build')
    return vm


def project(vm: Interpreter) -> int:
    """Run the plan's years at the plan's own returns."""
    return int(vm.run('EngineKernel_Project', [YEARS, False, numbers([0.])]))


class PublicStorage(unittest.TestCase):
    """The list of Public variables is complete, so a new one cannot come without a rule."""

    def test_every_public_variable_is_listed_with_its_owner(self) -> None:
        found = {listed.name: tuple(re.findall(r'^Public (?!Const|Sub|Function|Type|Enum)(\w+)(?:\([^)]*\))? As',
                                               listed.path.read_text(encoding='ascii'), re.M))
                 for listed in vba_modules.ENGINE}
        expected = {**CLEARED, **NEVER_GUARDED}
        self.assertEqual({name: set(names) for name, names in found.items() if names},
                         {name: set(names) for name, names in expected.items()})


class ClearedStorage(unittest.TestCase):
    """A direct reader stops the run, and a guarded one gives its reason, whenever the owner is not ready."""

    @classmethod
    def setUpClass(cls) -> None:
        cls.vm = engine('ks-single')

    def setUp(self) -> None:
        run = self.vm.run
        run('EngineFacts_Build', [False])
        run('EnginePolicy_Build')
        run('EngineStatePolicy_Build')
        run('EngineYear_Start')
        run('EngineYear_Open', [1])
        self.assertEqual(run('EngineYear_Select'), 0)

    def assert_held(self, *names: str) -> None:
        """Both readers give the same number."""
        for name in names:
            method, args, _ = GUARDED[name]
            self.assertEqual(self.vm.run(f'Read_{name}'), self.vm.run(method, args), name)

    def assert_cleared(self, *names: str) -> None:
        """The direct reader raises error 9 and the guarded one its own message."""
        for name in names:
            with self.subTest(name=name):
                with self.assertRaisesRegex(VBARuntimeError, 'run-time error 9:'):
                    self.vm.run(f'Read_{name}')
                method, args, message = GUARDED[name]
                with self.assertRaisesRegex(VBARuntimeError, re.escape(message)):
                    self.vm.run(method, args)

    def test_a_reset_of_the_facts_clears_the_facts_and_both_policies(self) -> None:
        names = ('mFact', 'mSavedCells', 'mPolicy', 'mSurcharge', 'mValue', 'mRows')
        self.assert_held(*names)
        self.vm.run('EngineFacts_Reset')
        self.assert_cleared(*names)

    def test_a_reset_of_one_policy_leaves_the_facts(self) -> None:
        self.vm.run('EngineStatePolicy_Reset')
        self.assert_cleared('mValue', 'mRows')
        self.assert_held('mFact', 'mPolicy')
        self.vm.run('EnginePolicy_Reset')
        self.assert_cleared('mPolicy', 'mSurcharge')
        self.assert_held('mFact')

    def test_a_refused_state_clears_the_state_and_the_opening(self) -> None:
        self.assert_held('mState', 'mOpened', 'mAccess', 'mVector')
        with self.assertRaises(VBARuntimeError):
            self.vm.run('EngineYear_SetState', [numbers([1.]), 1])
        self.assert_cleared('mState', 'mOpened', 'mAccess', 'mVector')

    def test_an_opening_that_ends_clears_the_opening_and_leaves_the_state(self) -> None:
        self.vm.run('EngineYear_Cancel')
        self.assert_cleared('mOpened', 'mAccess', 'mVector')
        self.assert_held('mState')

    def test_a_refused_load_clears_the_quote(self) -> None:
        self.assert_held('mF', 'mOut')
        self.assertGreaterEqual(self.vm.run('Read_mStateKind'), 0)
        with self.assertRaises(VBARuntimeError):
            self.vm.run('EngineQuote_Load', [numbers([1.]), 1])
        self.assert_cleared('mF', 'mOut')
        self.assertEqual(self.vm.run('Read_mStateKind'), -1)
        with self.assertRaisesRegex(VBARuntimeError, "No year's facts are loaded."):
            self.vm.run('EngineQuote_StateKind')

    def test_a_new_load_leaves_no_result_of_the_quote_before_it(self) -> None:
        self.assertNotEqual(self.vm.run('Read_mOut'), None)
        total = int(self.vm.run('EngineYear_VectorTotal'))
        facts = [self.vm.run('EngineYear_Vector', [k]) for k in range(1, total + 1)]
        self.vm.run('EngineQuote_Load', [numbers(facts), total])
        self.assertEqual({self.vm.run('EngineQuote_Out', [k]) for k in range(1, 20)}, {0.})

    def test_a_reset_of_the_plan_drops_the_law_cells(self) -> None:
        self.assertGreater(self.vm.run('LawsHeld'), 0)
        try:
            self.vm.run('EnginePlan_Reset')
            self.assertEqual(self.vm.run('LawsHeld'), 0)
            with self.assertRaises(VBARuntimeError):
                self.vm.run('EnginePlan_Law', [135, 2])
        finally:
            type(self).vm = engine('ks-single')


class YearLoop(unittest.TestCase):
    """The kernel asks before each year, not only before the first."""

    CALL = '        EngineLedger_PolicyRow k, mPolicies\n'

    def test_a_store_that_is_not_ready_stops_the_next_year(self) -> None:
        kernel = sources()['EngineKernel']
        self.assertEqual(kernel.count(self.CALL), 1)
        for store in ('EngineFacts', 'EnginePolicy', 'EngineStatePolicy'):
            with self.subTest(store=store):
                vm = engine('ks-single', {'EngineKernel': kernel.replace(
                    self.CALL, f'{self.CALL}        If k = 1 Then Unready_{store}\n')})
                with self.assertRaisesRegex(VBARuntimeError, r'EngineKernel(?s:.*)Rebuild projection inputs\.'):
                    project(vm)
                self.assertEqual(vm.module('EngineKernel').variables['mposted'].get(), 1)


class PostedYear(unittest.TestCase):
    """The two readers of the year just posted compare it with the state's own count of years."""

    def test_a_cleared_state_gives_its_reason_and_no_bare_error(self) -> None:
        vm = engine('ks-single')
        self.assertEqual(project(vm), 0)
        self.assertGreater(vm.run('PostedFigure', [YEARS]), 0)
        with self.assertRaises(VBARuntimeError):
            vm.run('EngineYear_SetState', [numbers([1.]), 1])
        for reader in ('PostedFigure', 'PostedRow'):
            with self.subTest(reader=reader), self.assertRaisesRegex(VBARuntimeError, r'No valid annual state\.'):
                vm.run(reader, [YEARS])


# A probe of each new helper, added to its own module: how many figures differ from the guarded reader of the same figures.
HELPER_PROBES = {
    'EngineFunding': """
Public Function Probe_Largest() As Double
    SetLargest
    Probe_Largest = mLargest
End Function
Public Function Probe_Counters() As Long
    Dim detail(1 To 1, 1 To 44) As Double
    Dim j As Long
    EngineFunding_CopyCounters 1, detail
    For j = 1 To 15
        If detail(1, 14 + j) <> EngineFunding_Counter(j, True) Then Probe_Counters = Probe_Counters + 1
        If detail(1, 29 + j) <> EngineFunding_Counter(j, False) Then Probe_Counters = Probe_Counters + 1
    Next j
End Function
""",
    'EngineKernel': """
Public Function Probe_Amounts() As Long
    Dim amounts(1 To 2, 1 To 96) As Double
    Dim k As Long
    Dim j As Long
    Dim value As Double
    EngineKernel_CopyAmounts 2, 96, amounts
    For k = 1 To 2
        For j = 1 To 96
            If Not EngineKernel_Entry(k, j, value) Then Probe_Amounts = Probe_Amounts + 1
            If amounts(k, j) <> value Then Probe_Amounts = Probe_Amounts + 1
        Next j
    Next k
End Function
""",
    'EngineSchedule': """
Public Function Probe_Full() As Long
    mUsed = SLOT_LIMIT
    Probe_Full = LConst(1)
End Function
""",
    'EngineSettle': """
Public Function Probe_Sign(ByVal amount As Double) As Long
    mTolerance = 0.5
    Probe_Sign = mBalanceChecks
    CheckSign 1, "S2", amount
    Probe_Sign = mBalanceChecks - Probe_Sign
End Function
Public Function Probe_Year() As Long
    Dim entries(1 To 2, 1 To 105) As Double
    Dim present(1 To 2, 1 To 105) As Boolean
    Dim j As Long
    Dim value As Double
    EngineSettle_CopyYear 2, entries, present
    For j = 1 To 105
        If EngineSettle_Read(2, j, value) <> present(2, j) Then Probe_Year = Probe_Year + 1
        If present(2, j) Then
            If entries(2, j) <> value Then Probe_Year = Probe_Year + 1
        End If
    Next j
End Function
""",
}


def carried(vm: Interpreter) -> dict[str, float]:
    """The policy amounts of year 2 that a year with the same filing status takes from the year before, by name."""
    text = vba_modules.sources(vba_modules.ENGINE)
    names = re.findall(r'mPolicy\(k, (POLICY_\w+)\) = mPolicy\(k - 1, ', text['EnginePolicy'])
    place = {name: int(number) for name, number in re.findall(r'Const (POLICY_\w+) As Long = (\d+)', '\n'.join(text.values()))}
    first = place['POLICY_ACA_BAND_1_START']
    places = {**{name: place[name] for name in names}, **{f'credit band place {j}': first + j for j in range(24)}}
    return {name: vm.run('EnginePolicy_Value', [2, j]) - vm.run('EnginePolicy_Value', [1, j]) for name, j in places.items()}


class NewHelpers(unittest.TestCase):
    """Each helper this change added and no other mutant reaches: right as it is, and seen to be wrong after one change."""

    # Helper: its module, the text a mutant replaces, and the text put in its place.
    MUTANTS = {
        'SetLargest': ('EngineFunding', '    For k = 1 To 52\n        unit = unit / 2', '    For k = 1 To 51\n        unit = unit / 2'),
        'EngineFunding_CopyCounters': ('EngineFunding', '        detail(k, 14 + j) = mLast(j) + mEarlier(j)', '        detail(k, 14 + j) = mLast(j) + 1'),
        'EngineKernel_CopyAmounts': ('EngineKernel', '            amounts(k, j) = mEntries(k, j)', '            amounts(k, j) = mEntries(1, j)'),
        'FixedAmounts': ('EnginePolicy', 'mPolicy(k, POLICY_SS_HIGH) = mPolicy(k - 1, POLICY_SS_HIGH)',
                         'mPolicy(k, POLICY_SS_HIGH) = mPolicy(k - 1, POLICY_SS_LOW)'),
        'CreditBands': ('EnginePolicy', '                mPolicy(k, j) = mPolicy(k - 1, j)', '                mPolicy(k, j) = mPolicy(k - 1, j - 1)'),
        'SlotsFull': ('EngineSchedule', '    Fault "A quote used more local slots than the kernel holds."', '    mUsed = mUsed'),
        'CheckSign': ('EngineSettle', '    If amount < 0 Then\n        CheckGap k, identity, amount', '    If amount > 0 Then\n        CheckGap k, identity, amount'),
        'EngineSettle_CopyYear': ('EngineSettle', '            entries(k, j) = mAnnual(j)', '            entries(k, j) = mAnnual(1)'),
    }

    def probed(self, changed: dict[str, str] | None = None) -> Interpreter:
        """The engine after two years of a plan, with the probes in place."""
        texts = {**sources(), **(changed or {})}
        vm = engine('ks-single', {**(changed or {}), **{name: texts[name] + probe for name, probe in HELPER_PROBES.items()}})
        self.assertEqual(project(vm), 0)
        return vm

    def check(self, vm: Interpreter, helper: str) -> None:
        """Hold one helper to the figures it must give."""
        if helper == 'SetLargest':
            self.assertEqual(vm.run('Probe_Largest'), sys.float_info.max)
        elif helper == 'EngineFunding_CopyCounters':
            self.assertEqual(vm.run('Probe_Counters'), 0)
        elif helper == 'EngineKernel_CopyAmounts':
            self.assertEqual(vm.run('Probe_Amounts'), 0)
        elif helper in ('FixedAmounts', 'CreditBands'):
            moved = carried(vm)
            self.assertEqual(len(moved), 14 + 24)
            self.assertEqual({name: gap for name, gap in moved.items() if gap}, {})
        elif helper == 'SlotsFull':
            with self.assertRaisesRegex(VBARuntimeError, 'more local slots than the kernel holds'):
                vm.run('Probe_Full')
        elif helper == 'CheckSign':
            self.assertEqual([vm.run('Probe_Sign', [amount]) for amount in (1., 0., -.25)], [1, 1, 1])
            with self.assertRaisesRegex(VBARuntimeError, 'S2'):
                vm.run('Probe_Sign', [-1.])
        else:
            self.assertEqual(vm.run('Probe_Year'), 0)

    def test_each_helper_is_right_and_its_mutant_is_not(self) -> None:
        clean = self.probed()
        for helper, (module, old, new) in self.MUTANTS.items():
            with self.subTest(helper=helper):
                self.check(clean, helper)
                text = sources()[module]
                self.assertEqual(text.count(old), 1)
                with self.assertRaises((AssertionError, VBARuntimeError)):
                    self.check(self.probed({module: text.replace(old, new)}), helper)


class PlainSlots(unittest.TestCase):
    """A plain maximum may return one of its slots, because a plain slot is flat and is never written again."""

    def test_every_slot_of_a_plain_quote_is_flat(self) -> None:
        # Missouri multiplies, divides and looks up a share; Oregon looks its credit up on another amount than its tax.
        for name in ('ks-single', 'ca-single', 'mo-joint', 'or-single'):
            with self.subTest(plan=name):
                vm = engine(name)
                self.assertEqual(project(vm), 0)
                self.assertEqual(vm.run('EngineQuote_Plain', [0., False]), 0)
                self.assertGreater(vm.run('EngineSchedule_Used'), 2)
                self.assertEqual(vm.run('SlopesHeld'), 0)

    def test_a_slot_is_written_only_where_it_is_made(self) -> None:
        text = parity.kernel_sources()['EngineSchedule']
        code = '\n'.join(line.split("'")[0] for line in text.splitlines())
        written = set(re.findall(r'^\s*(?:If .* Then )?m[VSQ]\(([^=]*?)\) = ', code, re.M))
        self.assertLessEqual(written, {'mUsed', 'mUsed + k', 'SLOT_ZERO', 'SLOT_ONE'})
        self.assertIn('mUsed', written)
        # The used count only grows, except at the reset that starts a quote.
        self.assertEqual(set(re.findall(r'^\s*mUsed = (.*?)\s*$', code, re.M)) - {'mUsed + 1', 'mUsed + count', 'SLOT_ONE'},
                         set())


if __name__ == '__main__':
    unittest.main()
