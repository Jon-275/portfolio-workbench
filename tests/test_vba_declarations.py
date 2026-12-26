"""Hold every VBA procedure to the header fields of port rule 21 (docs/decisions/engine-architecture.md).

``WAITING`` names the procedures that do not pass yet. Plan unit D-2b writes their headers. The list can
only shrink: a listed procedure that passes or is gone fails the test, and so does an unlisted one that
does not pass. ``FIELD_FIRST_MOST`` is how many headers do not say first what the procedure does. After the
modules change, one command writes ``WAITING``, both numbers, the counts in the engine record and the new
steps of the register:

    PYTHONPATH=tools:tests .venv/bin/python tests/test_vba_declarations.py --write

It only takes names off ``WAITING`` and only lowers the numbers. It prints each new procedure that needs a
header and each new step. It never changes or removes a registered step.
"""
from __future__ import annotations

from collections.abc import Callable
from contextlib import redirect_stdout
from io import StringIO
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
from textwrap import fill
import unittest
from unittest.mock import patch

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'tools'))

import law_sources
from test_docs_and_glossary import _anchors_in_markdown
from test_engine_step_names import REGISTER, names_a_function, registered_steps
from vba_declarations import HEADER_FIELDS, QUALNAME, header_fields, header_findings, procedure_headers
import vba_modules

RECORD = ROOT / 'docs' / 'decisions' / 'engine-architecture.md'
# The file that holds the lists and numbers below.
LISTS = Path(__file__)
COUNTS = re.compile(r'^- Counts: .*$', re.MULTILINE)
WAITING_MOST = 528
FIELD_FIRST_MOST = 227
# Each module, then its procedures.
WAITING = """
EngineInputs: CellAt EngineInputs_AddBlock EngineInputs_BlockLabel EngineInputs_BlockTotal EngineInputs_Clear
    EngineInputs_ColumnTotal EngineInputs_Flag EngineInputs_Kind EngineInputs_Number EngineInputs_PutFlag
    EngineInputs_PutNumber EngineInputs_PutText EngineInputs_RowTotal EngineInputs_Text Refuse
EnginePlan: Admitted BlockAt EnginePlan_AssetTotal EnginePlan_Count EnginePlan_Has EnginePlan_IsText EnginePlan_Law
    EnginePlan_LawHas EnginePlan_Mix EnginePlan_Number EnginePlan_OneOff EnginePlan_PayrollFlag EnginePlan_PayrollHas
    EnginePlan_PayrollIsText EnginePlan_PayrollTotal EnginePlan_PayrollWhole EnginePlan_Reset EnginePlan_Rule
    EnginePlan_Sample EnginePlan_SampleTotal EnginePlan_SetLaw EnginePlan_Source EnginePlan_Whole IsMoneyRow LoadLaw
    LoadMix LoadOneOffs LoadPayroll LoadPlan LoadRules LoadSamples LoadSources NeedLoaded PayrollWholeAt PlanRow
    Refuse RefuseAboveCap
EngineFacts: Assumptions BindPayroll Budget Calendar Care Coverage Dollars EngineFacts_Assume EngineFacts_Build
    EngineFacts_Compound EngineFacts_Opening EngineFacts_Pay EngineFacts_PayConfirmed EngineFacts_Year
    EngineFacts_YearTotal Entered HealthCells InputRows IsFiniteNumber LargestNumber MaxOf MinOf MonthsInYear
    OlderSingle OneIf OpeningPosition OwnerCents OwnerColumn OwnerHas PersonBudget Phase Premium ProjectedSingle
    ReceivedCells Refuse SumProduct WageCents YearCells YearFacts YearPay
EnginePolicy: EnginePolicy_Build EnginePolicy_Law EnginePolicy_LawCells EnginePolicy_SelectKansas EnginePolicy_Senior
    EnginePolicy_Surcharge EnginePolicy_SurchargeAmount EnginePolicy_Value Floors Indexed Literal RateSteps Refuse
    RowFor YearPolicy
EngineStatePolicy: AddRow BeginRows CaAmount CaliforniaPolicy CaliforniaRows ChartRows EngineStatePolicy_Admitted
    EngineStatePolicy_Build EngineStatePolicy_Resolve EngineStatePolicy_Row EngineStatePolicy_Schedule
    EngineStatePolicy_Select EngineStatePolicy_SetLaw EngineStatePolicy_Status EngineStatePolicy_Value Fault
    FloorMultiple FromSlopes IsClose IsFiniteNumber KansasRows KansasYear LawCell MaxOf MinOf MissouriRows
    NearestDollar OregonFloor OregonRows Refuse RowFor ScheduleTotal SharedState WholeDollars YearState
EngineKernel: EngineKernel_FillLedger EngineKernel_PathTotal EngineKernel_RunPath EngineKernel_Seed
    EngineKernel_ViewPath WholeInput
EngineSchedule: ChoosePiece EngineSchedule_Big EngineSchedule_ChangeDistance EngineSchedule_ChangeJump
    EngineSchedule_ChangeOwner EngineSchedule_ChangeRule EngineSchedule_ChangeTotal EngineSchedule_ClearSchedules
    EngineSchedule_FirstRootAfter EngineSchedule_IsNear EngineSchedule_Nearest EngineSchedule_Plain
    EngineSchedule_Quadratic EngineSchedule_Refuse EngineSchedule_Reset EngineSchedule_Seal
    EngineSchedule_SetConstants EngineSchedule_SetPlain EngineSchedule_SetQuadratic EngineSchedule_Side
    EngineSchedule_Status EngineSchedule_T0 EngineSchedule_Unchanged Extreme Fault FirstRootAfter LAdd LConst LDiv
    LMul LNew LQ LS LScale LSub LV Lookup Max2 Min2 NoteChange RatioLookup SchAnchor SchBegin SchJumps SchKnot
    SchKnotAt SchKnotCount SchPiece SchPieceAt SchPieceValue SchRule SchValueAt SignOf Standing
EngineDecimal: BAddTo BCmp BCopy BIsZero BMulPow10 BMulPow2 BMulSmall BSubFrom BWhole BZero EngineDecimal_DigitLimb
    EngineDecimal_OwnerPercent EngineDecimal_Shortest Fault HighReached Pow2 ReadAmount Shortest SignedAdd TimesAbove
EngineState: Compose EngineState_Agi EngineState_Bind EngineState_Capital EngineState_ClosingLoss EngineState_Credit
    EngineState_IncomeTax EngineState_Local EngineState_Measures EngineState_Payroll EngineState_PayrollCharge
    EngineState_PricePoint EngineState_Taxable FormulaCredit IsFiniteNumber IsShared KeptSlot MissouriOwner NoteLine
    OwnerTax PriceCalifornia PriceKansas PriceMissouri PriceOregon RefuseRequest SlotFinite ZeroSlot
EngineQuote: AccountSchedules AllocationFacts AmtRates Candidate ChartSchedule ChartTax CheckThreshold ClosingLoss
    EngineQuote_ChangeDistance EngineQuote_ChangeJump EngineQuote_ChangeOwner EngineQuote_ChangeRule
    EngineQuote_Conversion EngineQuote_Fact EngineQuote_Load EngineQuote_Local EngineQuote_LocalChanges
    EngineQuote_LocalDistance EngineQuote_LocalPiece EngineQuote_LocalQuadratic EngineQuote_LocalValue EngineQuote_Out
    EngineQuote_Plain EngineQuote_Pure EngineQuote_SelfCheck EngineQuote_StateKind Fault GainsChartTax KnotAhead
    LocalAt LocalCredit LocalDraws LocalFederal LocalQuote MarketplaceSchedules OrdinaryChartTax PlainDraws PlainQuote
    PooledSale PremiumCredit PyMax PyMin ReadChart ReadDenseCredit ReadSchedule SplitKnots SplitValues Valued WholeAt
EngineLegal: EngineLegal_Add EngineLegal_Below EngineLegal_CentOf EngineLegal_EdgePair EngineLegal_Exhaustion
    EngineLegal_Next EngineLegal_RefuseLarge EngineLegal_Reset
EngineWalk: EngineWalk_RepriceThreshold EngineWalk_YearScale
EngineFunding: EngineFunding_Settle Finite FiniteBound NonNegative
EngineYear: EngineYear_PolicyPlaces EngineYear_SetState Row
EngineSheetRead: AddExpense ApplySingleDefaults BlockTitle CatalogPolicy CheckEntries CheckEntryPrecision
    CheckInputErrors CheckMarketTargets ClaimAgePlace EngineSheetRead_Alone EngineSheetRead_Area
    EngineSheetRead_BaseInputs EngineSheetRead_CheckMarket EngineSheetRead_DirectArea EngineSheetRead_IsFixture
    EngineSheetRead_LiveContext EngineSheetRead_Load EngineSheetRead_MarketArea EngineSheetRead_MarketStamp
    EngineSheetRead_Matches EngineSheetRead_Owns EngineSheetRead_PrepareBase EngineSheetRead_PrepareMarket
    EngineSheetRead_Refresh EngineSheetRead_RefreshMarket EngineSheetRead_RequireChunks EngineSheetRead_StateEnabled
    EngineSheetRead_Status EngineSheetRead_Text EngineSheetRead_ValidateContext ExpenseBlank ExpenseLink ExpenseSource
    FormulaEntry LoadBlock LoadCell MarketIdentity MarketRows PlanBlank PlanEntry PolicyRatio ProjectionConstants
    ReadBaseArea ReadBaseAreas ReadLiterals ReadMarketValues RefreshReports RefreshSheet Refuse RequireMarker
    ReturnRefusal StartAgePlace ValidateExpenseLinks
EngineCompare: DirectArea EngineCompare_Destination EngineCompare_RequireCurrent EngineCompare_Stored ReadSetting
    Refuse RowStatus
EngineViewRead: EngineViewRead_Area EngineViewRead_Check EngineViewRead_Load EngineViewRead_Refresh
    EngineViewRead_Status IsExpression Refuse RequireSame SavedCells
EngineRunner: Announce AsBlock CalculateMarket CalculatePlan CancelCalculate CheckCancelled Claim ComputeFixture
    ComputeMarket ComputeView EngineRunner_CompareCheckpoint EngineRunner_ComparisonRows EngineRunner_LastOutcome
    EngineRunner_LastPhases EngineRunner_MarketYields EngineRunner_YieldSeconds EngineTest_Run HoldCalculation Refuse
    RequireReady RestoreExcelState RunComparison RunEngine RunProductMarket RunProductView SaveExcelState
    SecondRequest ViewPath YieldMarket
EngineWriter: ApplyProtection CheckReport ClearContext ContextArea EngineWriter_BaseBlocks EngineWriter_BaseCurrent
    EngineWriter_Close EngineWriter_ColumnTotal EngineWriter_Commit EngineWriter_MarketBlocks EngineWriter_Number
    EngineWriter_Open EngineWriter_RowTotal HasContext LedgerArea LedgerLabel MarketLabel MarketPlace MarketSheet
    NamedContext PrepareSheet PrepareSheets ReadDetail Refuse ReportArea ReportBits ReportBlock ReportMetadata
    ReportNumber ReportPlace ReportSnapshot ReportText RequireBlock RequireCurrentMarket RequireDestinations
    RequireDirectContext RequireMarketCleared RequirePrior RequireRankIDs RequireReportArea RequireStateCell
    RequireStateNames RequireValuesOnly RequireViewCleared RequireViewSelection RestorePrior RestoreSheets SameCell
    SheetOf StateArea ViewBlock WriteFailureText ZeroNotice
ParityCodec: ParityCodec_Begin ParityCodec_Decode ParityCodec_Encode ParityCodec_End ParityCodec_FromTokens
    ParityCodec_LedgerLine ParityCodec_PieceLines ParityCodec_Quote ParityCodec_ReadLines ParityCodec_ReadValues
    ParityCodec_Unquote ParityCodec_Whole Prepare Refuse TopBits
ParityHarness: Parity_ReadMode Parity_Run Parity_RunIn Parity_WriteText RunCodec RunMode RunTransform
ParityLoader: LoadToken ParityLoader_ReadBlocks ParityLoader_Run ParityLoader_RunIn RunLoader StoreToken
ParityFacts: FromBits ParityFacts_Run ParityFacts_RunIn RefusalTotal RunFacts RunHousehold RunRefusals Tried
    TryHousehold WritePath
ParityQuote: Answer ChainVector DigitText ManifestCount ParityQuote_Run ParityQuote_RunIn RunCases RunChained
    RunChainedHousehold RunDigits RunPercents RunPolicy RunPolicyHousehold WriteAnswer WritePolicyPath
ParityConversion: CheckActive DecimalProbe Example ExpectRetired Household MatrixSlice ParityConversion_Run Refuse
    Replay
"""


def waiting() -> set[str]:
    """Return the procedures of ``WAITING`` as ``Module.Procedure``."""
    names: set[str] = set()
    module = ''
    for word in WAITING.split():
        if word.endswith(':'):
            module = word[:-1]
        else:
            names.add(f'{module}.{word}')
    return names


def source_resolver() -> Callable[[str], bool]:
    """Return the check that one item of a ``Source:`` line names something that exists."""
    fixtures = json.loads((ROOT / 'tests' / 'reference' / 'law.json').read_text(encoding='utf-8'))['fixtures']
    known: dict[str, set[str]] = {'law': {item['id'] for item in fixtures}, 'table': set(law_sources.BLOCKS),
                                  'record': _anchors_in_markdown(RECORD)}

    def resolves(item: str) -> bool:
        """Say whether one source has a known kind and an id or anchor of that kind."""
        kind, _, target = item.partition(':')
        if kind != 'doc':
            return target in known.get(kind, set())
        path, _, anchor = target.partition('#')
        file = (ROOT / path).resolve()
        return file.is_relative_to(ROOT / 'docs') and file.is_file() and anchor in _anchors_in_markdown(file)

    return resolves


def tree_sources() -> dict[str, str]:
    """Return the text of every engine and harness module."""
    return vba_modules.sources((*vba_modules.ENGINE, *vba_modules.HARNESS))


def field_first(sources: dict[str, str]) -> list[str]:
    """Name the procedures whose header starts with a field, so no line says what they do."""
    return [f'{module}.{name}' for module, source in sources.items() for name, header in procedure_headers(source)
            if header and header[0].partition(':')[0] in HEADER_FIELDS]


def counts(steps: dict[str, str]) -> str:
    """Return the line of the engine record that counts the headers."""
    sources = tree_sources()
    findings = header_findings(sources, steps, source_resolver())
    headers = {f'{module}.{name}': header for module, source in sources.items()
               for name, header in procedure_headers(source)}
    fields = {name: header_fields(header) for name, header in headers.items()}
    have = {field: sum(bool(found[field]) for found in fields.values()) for field in HEADER_FIELDS}
    bare = sum(not (found['Rule'] and found['Source']) for found in fields.values())
    return (f'- Counts: the {len(sources)} linted modules hold {len(headers)} procedures: {have["Rule"]} have a `Rule:` '
            f'line, {have["Source"]} a `Source:` line and {have["Python"]} a `Python:` line. {len(steps)} are registered '
            f'steps. {len(findings)} wait for plan unit D-2b: {bare} lack a `Rule:` or `Source:` line, and '
            f'{len(findings) - bare} have both but break another part of the rule, such as a `Python:` line in free text '
            f'or one that names no function that exists. {len(field_first(sources))} headers start with a field, so no line says what the '
            'procedure does: that number can only fall.')


def write() -> None:
    """Register the new steps, then write the shorter ``WAITING``, the lower numbers and the counts from the tree."""
    record = RECORD.read_text(encoding='utf-8')
    if len(COUNTS.findall(record)) != 1:
        raise ValueError(f'The record needs one "- Counts:" line, found {len(COUNTS.findall(record))}.')
    sources, steps = tree_sources(), registered_steps()
    for module, source in sources.items():
        for name, header in procedure_headers(source):
            fields, step = header_fields(header), f'{module}.{name}'
            named = fields['Python']
            if (step not in steps and fields['Rule'] and fields['Source'] and len(named) == 1
                    and QUALNAME.fullmatch(named[0]) and names_a_function(named[0])):
                steps[step] = named[0]
                print(f'new step: {step} = {named[0]}')
    REGISTER.write_text(json.dumps(steps, indent=2, sort_keys=True) + '\n', encoding='ascii')
    findings = set(header_findings(sources, steps, source_resolver()))
    for name in sorted(findings - waiting()):
        print(f'needs a header: {name}')
    # A registered step never waits: its fault stays a failure.
    names = (findings & waiting()) - set(steps)
    block = ''.join(fill(f'{module}: ' + ' '.join(name.partition('.')[2] for name in sorted(names)
                                                  if name.startswith(f'{module}.')), 118, subsequent_indent='    ') + '\n'
                    for module in sources if any(name.startswith(f'{module}.') for name in names))
    first = min(FIELD_FIRST_MOST, len(field_first(sources)))
    text = LISTS.read_text(encoding='ascii')
    for pattern, value in ((r'(?<=^WAITING = """\n).*?(?=^""")', block), (r'(?<=^WAITING_MOST = )\d+$', str(len(names))),
                           (r'(?<=^FIELD_FIRST_MOST = )\d+$', str(first))):
        text = re.sub(pattern, value, text, count=1, flags=re.MULTILINE | re.DOTALL)
    LISTS.write_text(text, encoding='ascii')
    RECORD.write_text(COUNTS.sub(lambda match: counts(steps), record), encoding='utf-8')
    print(f'{len(names)} wait, {first} headers start with a field, {len(steps)} steps')


GOOD = """' Adds two amounts.
' Rule: a total is the plain sum.
' Source: record:parity-contract, table:medicare_surcharge
Public Function Total() As Double
End Function
"""


class HeaderFindingTests(unittest.TestCase):
    """The field check on small fictional snippets, each with one fault."""

    def findings(self, source: str, steps: dict[str, str] | None = None) -> dict[str, list[str]]:
        """Check one fictional module against a register."""
        return header_findings({'Sample': source}, steps or {}, source_resolver())

    def test_a_full_header_passes_with_and_without_a_step(self) -> None:
        self.assertEqual(self.findings(GOOD), {})
        step = GOOD.replace('Public', "' Python: risk_engine.facts:plan_facts\nPublic")
        self.assertEqual(self.findings(step, {'Sample.Total': 'risk_engine.facts:plan_facts'}), {})

    def test_each_fault_is_found_in_public_and_private_procedures(self) -> None:
        python = "' Python: risk_engine.facts:plan_facts\n"
        faults: dict[str, tuple[str, str, dict[str, str]]] = {
            'no rule': (GOOD.replace("' Rule: a total is the plain sum.\n", ''), '`Rule:`', {}),
            'empty rule': (GOOD.replace(' a total is the plain sum.', ''), '`Rule:`', {}),
            'two rules': (GOOD.replace("' Source", "' Rule: another.\n' Source"), '`Rule:`', {}),
            'no source': (re.sub("' Source.*\n", '', GOOD), '`Source:`', {}),
            'no header': (GOOD.partition('medicare_surcharge\n')[2], '`Source:`', {}),
            'header cut off': (GOOD.replace('Public', '\nPublic'), '`Source:`', {}),
            'unknown anchor': (GOOD.replace('parity-contract', 'no-such-section'), 'no-such-section', {}),
            'plain address': (GOOD.replace('record:parity-contract', 'https://www.irs.gov'), 'irs.gov', {}),
            'source cut by a comma': (GOOD.replace('surcharge\n', 'surcharge,\n'), "''", {}),
            'unregistered step': (GOOD.replace('Public', f'{python}Public'), 'register', {}),
            'step with another name': (GOOD.replace('Public', f'{python}Public'), 'register',
                                       {'Sample.Total': 'risk_engine.facts:assumptions'}),
            'step without its line': (GOOD, 'register', {'Sample.Total': 'risk_engine.facts:plan_facts'}),
        }
        for fault, (source, said, steps) in faults.items():
            for text in (source, source.replace('Public', 'Private')):
                with self.subTest(fault=fault):
                    found = self.findings(text, steps)
                    self.assertEqual(list(found), ['Sample.Total'])
                    self.assertIn(said, ' '.join(found['Sample.Total']))

    def test_a_comment_that_hides_its_next_line_is_found(self) -> None:
        # VBA reads the line after a comment that ends in a space and an underscore as more comment.
        for text in (GOOD.replace('plain sum.', 'plain sum _'), GOOD.replace('amounts.', 'amounts _'),
                     GOOD.replace('a total is the plain sum.', '_'), GOOD.replace('surcharge\n', 'surcharge _\n'),
                     GOOD.replace("' Rule", "' Another line _ \n' Rule")):
            with self.subTest(text=text):
                self.assertIn('Sample', self.findings(text))

    def test_a_registered_step_with_no_procedure_is_found(self) -> None:
        found = self.findings(GOOD, {'Sample.Gone': 'risk_engine.facts:plan_facts'})
        self.assertEqual(list(found), ['Sample.Gone'])

    def test_procedure_headers_reads_comments_as_the_lint_does(self) -> None:
        source = ("Option Explicit\n' Not a header.\nDim kept As Long\n"
                  "' Keeps a value.\nRem Rule: keep it.\n'\n' Source: record:parity-contract\n"
                  "Public Function Kept() As Long\nEnd Function\n\nPrivate Sub Bare()\nEnd Sub\n")
        self.assertEqual(procedure_headers(source),
                         [('Kept', ['Keeps a value.', 'Rule: keep it.', '', 'Source: record:parity-contract']),
                          ('Bare', [])])
        self.assertTrue(QUALNAME.fullmatch('risk_engine.tax:TaxTables.for_year'))
        self.assertIsNone(QUALNAME.fullmatch('the ValueError facts raises'))

    def test_each_kind_of_source_resolves_only_when_it_exists(self) -> None:
        resolves = source_resolver()
        for item in ('law:ss.delayed.rate', 'table:senior_deduction', 'record:parity-contract',
                     'doc:docs/decisions/engine-architecture.md#parity-contract'):
            self.assertTrue(resolves(item), item)
            self.assertFalse(resolves(f'{item}-gone'), item)
        for item in ('', 'senior_deduction', 'record:', 'doc:tests/README.md#commands', 'doc:docs/no-such-file.md#x'):
            self.assertFalse(resolves(item), item)


class WriteTests(unittest.TestCase):
    """The command on a fictional module, with every file it writes in a temporary folder."""

    def run_write(self, record: str) -> tuple[dict[str, str], str]:
        """Run the command where one listed procedure is finished and one new one has no header."""
        bare = "\n' {0}.\nPrivate Sub {0}()\nEnd Sub\n"
        source = (GOOD.replace('Total', 'Done') + bare.format('Old') + bare.format('Fresh')
                  + GOOD.replace('Total', 'Ported').replace('Public', "' Python: risk_engine.facts:plan_facts\nPublic"))
        with TemporaryDirectory() as folder:
            files = {name: Path(folder) / name for name in ('lists', 'register', 'record')}
            texts = ('WAITING_MOST = 2\nFIELD_FIRST_MOST = 0\nWAITING = """\nSample: Done Old\n"""\n', '{}\n', record)
            for path, text in zip(files.values(), texts, strict=True):
                path.write_text(text, encoding='utf-8')
            printed = StringIO()
            with (patch.multiple(sys.modules[__name__], LISTS=files['lists'], RECORD=files['record'],
                                 REGISTER=files['register'], WAITING='Sample: Done Old', FIELD_FIRST_MOST=0,
                                 tree_sources=lambda: {'Sample': source}, source_resolver=lambda: lambda item: True),
                  patch('test_engine_step_names.REGISTER', files['register']), redirect_stdout(printed)):
                try:
                    write()
                except ValueError as error:
                    print(error)
            return {name: path.read_text(encoding='utf-8') for name, path in files.items()}, printed.getvalue()

    def test_the_command_only_takes_names_off_the_list(self) -> None:
        files, printed = self.run_write('- Counts: none.\n')
        self.assertEqual(files['lists'], 'WAITING_MOST = 1\nFIELD_FIRST_MOST = 0\nWAITING = """\nSample: Old\n"""\n')
        self.assertIn('needs a header: Sample.Fresh\n', printed)
        self.assertEqual(json.loads(files['register']), {'Sample.Ported': 'risk_engine.facts:plan_facts'})
        self.assertIn('new step: Sample.Ported = risk_engine.facts:plan_facts\n', printed)
        self.assertIn('4 procedures', files['record'])

    def test_the_command_writes_nothing_when_the_record_has_no_count_line(self) -> None:
        for record in ('No line.\n', '- Counts: one.\n- Counts: two.\n'):
            files, printed = self.run_write(record)
            self.assertIn('one "- Counts:" line', printed)
            self.assertEqual((files['register'], files['record']), ('{}\n', record))
            self.assertIn('Sample: Done Old', files['lists'])


class RepositoryHeaderTests(unittest.TestCase):
    """The headers of the engine and harness modules."""

    def test_only_the_listed_procedures_wait_for_a_header(self) -> None:
        findings = header_findings(tree_sources(), registered_steps(), source_resolver())
        listed = waiting()
        self.assertEqual({name: said for name, said in findings.items() if name not in listed}, {},
                         'these need a full header')
        self.assertEqual(sorted(listed - set(findings)), [], 'these pass or are gone: take them out of WAITING')
        self.assertEqual(len(listed), WAITING_MOST, 'WAITING can only shrink, and its number with it')

    def test_fewer_headers_start_with_a_field(self) -> None:
        self.assertEqual(len(field_first(tree_sources())), FIELD_FIRST_MOST,
                         'each header starts with what the procedure does; lower the number when one is mended')

    def test_the_record_counts_the_headers(self) -> None:
        self.assertEqual(COUNTS.findall(RECORD.read_text(encoding='utf-8')), [counts(registered_steps())])


if __name__ == '__main__':
    if sys.argv[1:] == ['--write']:
        write()
    else:
        unittest.main()
