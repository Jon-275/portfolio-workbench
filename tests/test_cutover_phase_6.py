"""Phase 6 of the cutover (unit K9-6): no formula of the workbook is longer than 800 characters.

Seventeen formulas were longer: the six input checks on ``Inputs``, the two mix checks on
``Asset_Allocation``, the first unpaid amount and three market sentences on ``Summary``, the market sentence
on ``Risk Results``, and the readiness checks ``B4``, ``AL4``, ``AL5`` and ``AL6`` on ``Engine_State``. The
build now moves whole arguments of each to helper cells in one hidden column of the same sheet
(``formula_split``, the last pass of ``engine_candidate.build``). No generator changed, and no formula
between 501 and 800 characters is touched.

- L1. No cell formula, defined name, conditional format or validation is over 800 characters.
- L2. The split is a substitution: putting each helper's text back where it is read gives the text of
  before, character for character.
  Task cp5-h7-a added an eighteenth, the notice of the start age of required withdrawals on ``Inputs``, and task
  cp5-h1-2 a nineteenth, the line of ``Summary`` that says when Social Security starts for each person.
- L3. The texts of before are frozen: ``FROZEN`` holds the length and SHA-256 of each of the 17 as the build
  of unit K9-5 held them, and the texts put back are held to those.
- L4. An argument moves only where a reference to a cell that holds its value reads as the value
  (``formula_split`` lists the rules, and ``refusals`` names the rule that stops each argument).
- L5. Helpers are private: each is read by one cell, its owner or another helper of its owner. They lie in a
  hidden, locked column right of everything on the sheet, outside every defined name, print area,
  conditional format, validation and the market identity block.
- L6. Nothing stored moves: the 17 cells, the market identity, the live context and the readiness cells
  hold the values of the K9-5 build, and a completed run is ``current``.
- L7. Order and engine untouched: helpers are on their owner's sheet, so the engine's refresh visits settle
  them, and no engine module changed.

``Splitter`` and ``Sources`` need no workbook, ``Built`` reads the fresh build, ``Corpus`` recalculates
copies of it in one LibreOffice session and ``CompletedRun`` a copy of a completed run. In both, a twin cell
beside each of the 17 holds the text of before, and twin and split cell must agree in type and value.
Without ``ENGINE_PARITY_REQUIRE_CALC=1`` the two are skipped by name; with it a missing Calc fails.

The Python reader holds ``AL4``, ``AL5`` and ``AL6`` to their authored text. It reads them with their
helpers put back, and a helper goes back only where the build could have cut it: a cell of the sheet's
helper column, read once, as a whole argument that the hard rules let move. ``Built`` holds that the reader
takes the build and a workbook whose checks are not split, and refuses an edited helper, a helper that is
part of an argument, one read twice, one outside the column and a text it cannot read.

Not held here, and said so: a helper is calculated in every state, and its owner calculated the argument
only in the states that needed it. A helper can therefore hold an error where its owner shows none. The
owner reads the helper only where it read the argument, so it shows the same. No helper holds an error in
the shipped example (the build refuses one, and ``Built`` holds it); ``Corpus`` prints and holds how many do
in each of its states, by sheet: 210 in six states, on ``Inputs`` and on ``Engine_State``. Calc stands in
for Excel here; the Excel walkthrough is the authority.
"""

from __future__ import annotations

from collections import Counter, defaultdict
from collections.abc import Callable, Mapping, Sequence
from contextlib import redirect_stderr
from hashlib import sha256
from io import StringIO
from pathlib import Path
import re
import shutil
import subprocess
import time
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
import openpyxl
from openpyxl.formula.tokenizer import Token, Tokenizer

import base_calculation_order as order
import check_workbook_commit
import cp4_gate
from cutover import dispositions
import engine_candidate
import engine_candidate_workbook
import engine_context
import engine_market_layout
import engine_parity as parity
import example_pdf_acceptance
import formula_split
import fresh_risk_fixture
import phase_readiness_acceptance as readiness
from risk_engine.plan_inputs import load_plan_inputs
from risk_engine.scenario import ScenarioError, workbook_has_explicit_state_policy
from shared_state_baseline import zero_returns
from state_policy import WORKBOOK_JURISDICTION_ROW
from test_cutover_phase_3 import known_tests
from test_cutover_phase_4 import MODULES, digest
import workbook_budget
from workbook_formulas import Area, FormulaError, FormulaView, X, address_of, area, column_letter, references
import workbook_protection
import workbook_protection_acceptance
from xlsx_acceptance import prepare_xlsx
from xlsx_read import Workbook

ROOT = Path(__file__).resolve().parents[1]
LIMIT = engine_context.MAX_FORMULA
# The 17 formulas over the limit in the build of unit K9-5: the length and the SHA-256 of each text.
# The four that name cells or rows of Plan Inputs (Inputs!B71 and B142, Engine_State!AL5 and AL6) follow the layout
# of cp4-l1a1. With each such row number blanked, the last three are the texts of K9-5; Inputs!B71 also names the
# opening year and the two birth years where it named the two ages, and since cp5-h7-a the ages a person may enter as
# the start of required withdrawals. Inputs!B155, the notice of that start age, is an eighteenth, added by cp5-h7-a.
# Task cp5-c1 took the HSA's owner in a Joint plan and its share of care out of Inputs!B125: each has a check of its own.
# Since cp5-h5b the three past-return checks (Inputs!B142, Engine_State!AL5 and AL6) also ask with yearly budgets, and name
# the row a person sees. Since cp5-h1-1 Inputs!B71 asks for a Social Security claim age from 62 to 70 by its row, and since
# cp5-h1-2 for the survivor's share of Social Security. Summary!B58 is a nineteenth, added by cp5-h1-2: it names both people.
# Since cp6-freshness Risk Results!B3 ends with the banner where it ended with a blank.
# The funds took the place of the asset classes: the two mix checks are short, the ten checks of the funds are long,
# Inputs!B71 asks for a mix that is in the list where it asked for 1, 2 or 3, and Engine_State!AL4 asks for up to ten funds.
# With 35 listed funds the ten checks of the funds read the longer list and table: each has its length of before and new cells.
FROZEN = {
    ('Inputs', 'B71'): (5756, '9b6bad7d85c5796cd055ec47723dcfbe2440d638ce2d4a9b3a38e4f3b97f63f2'),
    ('Inputs', 'B84'): (1744, '94aff8c35553aea0f78b70c150b25b8e8d3a689d82fbe844f0e3ba41e53d3f7a'),
    ('Inputs', 'B99'): (1105, '80f26831fd56b15d41ff55f8b7419fba471ac08d839d929d1fbad4a3ee00ff26'),
    ('Inputs', 'B125'): (980, '81cdfba7726c4288f07f5a51cee997a3ba57955ad1629b36d888dcb08e849cf4'),
    ('Inputs', 'B129'): (2239, '47ed02ac7e6e12cdf64337319b0470e137f82e6fdd1b762804cc2ed6b92256d7'),
    ('Inputs', 'B142'): (4382, '4e2a5f46a266dc01a8e4c32fc36a5c06790804963229b916f4eb0226414017f6'),
    ('Inputs', 'B155'): (1263, '183d76d3e593093c4c47ba28a5c745f0a6597897c3fc57ed782afaa04a2f6be3'),
    ('Summary', 'B9'): (923, '12e98b2ba12a381120b5e097793ca3e639a10ed55883c1b57bccb2445e055730'),
    ('Summary', 'B31'): (835, 'a99eeb59f7cfd9de8e83ee48116ec0d7f1700422cfe2397e6299adfd0957ab4c'),
    ('Summary', 'B58'): (1307, 'f082d13fe65e39c357742ccc3769418a7ee745d22f0742c3067e2d5e8f80f4dd'),
    ('Summary', 'B69'): (945, '8d6d9ad506d6d8892c858f2fce91d13f007bab06c9ea5f9e6c34b1de1ff8011f'),
    ('Summary', 'B100'): (1018, 'c7d9464999733c187bb4d6d6055f9301b4be924cef24642ecbbc4a0a9731d089'),
    ('Asset_Allocation', 'AP6'): (902, '07205ae6edf835b4b2cb6c15a87dde6351ef023070e74082ef1b5de2cba3d9fe'),
    ('Asset_Allocation', 'AP7'): (964, 'db98270cf789e9cadcd5ca9b5b071257b7eb39737de50d51622f639807109b6d'),
    ('Asset_Allocation', 'AP8'): (964, '2b0c2d907b2f0f76c2929dde81c6055287c6ec676e82568c35f4bba8c0c24ca7'),
    ('Asset_Allocation', 'AP9'): (964, '9becdb11b8bb4ca4370cbe67b888ddf5718298c73646a6846b9ef6d80f8b43ea'),
    ('Asset_Allocation', 'AP10'): (982, 'a5fe6205752cf46ef0aad21ecd39ed43bed346cc9c94bc5c78d23b3f8fc16a8c'),
    ('Asset_Allocation', 'AP11'): (985, 'cb62a6e9fc781613a2b389b5ec86c02e8bf61feb433cc8a86e77caedba5abc52'),
    ('Asset_Allocation', 'AP12'): (985, 'd41ea06c28dc8b2dc72edc00a98559684ba2fbbcbfea939f2155873247ff38f4'),
    ('Asset_Allocation', 'AP13'): (985, '38a2430dc5b9f7e7d5043f29f2adf45763e25c8e53a521757e96e38b8ea8c440'),
    ('Asset_Allocation', 'AP14'): (985, '21fb20d4cca85e39c7c2c629ca0c9b5ceefd0935ea720b389d24cdab8d31b73e'),
    ('Asset_Allocation', 'AP15'): (985, 'f5c65b1440d5b4c7daf3e55a4291f6cf275e8407b4335d2cf25bd630569a955e'),
    ('Risk Results', 'B3'): (819, 'd271e6977a387bcc536cc3e8dce65f729836156aa209caf1f6f7ca3f9e9c2e60'),
    ('Engine_State', 'B4'): (2724, 'e7531fe72c36cdf3e598489eb8c34a9a2a63ff7dc7ed254a1af0fc05cb248c96'),
    ('Engine_State', 'AL4'): (2060, '266730dedcc84b015c28e11d016378cb7d220a377025c1c29baa66465008844b'),
    ('Engine_State', 'AL5'): (5261, 'd688b7a72dd007e32427a4793739ca5d5bbf84f8947c5f6728c60f1da884cf42'),
    ('Engine_State', 'AL6'): (5312, '8536489b4751c217899c0ffa34d021eec3b8fde3f019dab1e901ac00ab5ceab8'),
}
# The long formulas of the build that does not tell an unrun market run from an incomplete one: two more,
# and the market sentence of Risk Results is within the limit there.
PLAIN = sorted({*FROZEN, ('Risk_Data', 'Z5'), ('Path_Ledger', 'H3')} - {('Risk Results', 'B3')})
# What the 17 show in the shipped example, as the K9-5 build saved them.
UNRUN = 'Market risk has not been run. Run market risk to include results.'
SHOWN = {**dict.fromkeys(FROZEN, 'OK'), ('Inputs', 'B155'): None,
         **{('Asset_Allocation', f'AP{row}'): None for row in range(6, 16)}, ('Summary', 'B9'): 'Based on the assumptions in this scenario.',
         ('Summary', 'B58'): 'Cash income and accessible savings must cover retirement costs until Social Security starts at age 67.',
         ('Summary', 'B31'): UNRUN, ('Summary', 'B69'): UNRUN, ('Summary', 'B100'): UNRUN,
         ('Risk Results', 'B3'): UNRUN, ('Engine_State', 'B4'): 61}
# The SHA-256 of the market identity (Engine_State!BB3) and of the chunks of the live context
# (six then, B13:G13, one a line) in the K9-5 build. In the context, the five entries that were ages are birth years since
# cp4-l1a1, and the opening year they are read with comes before them. Task cp4-l1b added the 33 entry cells of the
# inputs no rule uses yet, one segment each, and cp4-l2b the 98 law figures no rule uses yet. Neither moved another.
# Since cp5-h7-a the start age of the example is blank, not 75: one entry of the identity and three of the context.
# Task cp5-h5a corrected Tax_Tables!C93 to 446.30: two entries of the identity, C93 and its yearly sum E93, and one of the context.
# Task cp5-h1-3 put a 1 beside the example's own benefit (D25:F25 of Plan Inputs): three entries of the context, blank before.
# The tab cleanup took 45 law figures out of the identity and 39 out of the context, and changed no other entry (they were e87656fc...
# and a0d81146...).
# The market list then took the 11 entry rows and 98 law figures of v1.8.0. The identity gained those 109 entries, before the household
# and state entries, and no other moved (it was 3cddc37e...).
# The funds then took the place of the five asset classes in both, and gave the context two more chunks, B13:I13 (they were d0c67b18...
# and aff49b8a...). test_cp6_scope and test_engine_context hold every other entry.
# The 40 Treasury answers then joined both (they were 90dcab67... and f25c8059...).
# The context then held the new names of scenarios 2 and 3, and nothing else of it moved (it was 276fd5ef...).
# VXF, BNDX and VGIT then joined both, with the texts of the listed figures joined seven funds to a cell (they were 6ce3c734...
# and b011612b...).
IDENTITY = 'ab6669823e0b1a9699177885e52637f446322b54805ac7d93d65ddb4d449db62'
# The context holds the version, now 1.9.0 (it was 20bdfb58...).
CONTEXT = '4f88a25841f59264f669d4d5576b826e722ff200f90a0a5a3ce7036f5e19562c'
# The last row of Inputs that a unit placed: every helper lies below it. Task cp4-l1a1 took 143 to 153
# cp4-l1a2 took 154, cp5-h7-a took 155, cp5-c1 took 158, cp5-h4-4 took 157, cp5-h4-5 took 156 and 160 and cp5-h1-4
# took 159, so no row between them is left.
LAST_PLACED_ROW = 160
PASTED = 'pasted text'
HOME = engine_context.STATE_SHEET


def reads(text: str, parts: Mapping[str, str]) -> list[str]:
    """The helper cells a formula text reads directly, in reading order."""
    return [token.value for token in Tokenizer('=' + text).items
            if token.type == Token.OPERAND and token.value in parts]


def blind(text: str, parts: Mapping[str, str]) -> str:
    """A text with every helper it names put back wherever it stands, by this module's own reading."""
    return ''.join(blind(parts[token.value], parts) if token.type == Token.OPERAND and token.value in parts else token.value
                   for token in Tokenizer('=' + text).items)


def split_cells(view: FormulaView) -> dict[tuple[str, str], list[str]]:
    """Each formula outside the helper columns that reads a helper, with every helper it reads through others."""
    found: dict[tuple[str, str], list[str]] = {}
    for sheet in formula_split.HELPER_CELLS:
        parts = engine_candidate.formula_parts(view, sheet) if sheet in view.sheetnames else {}
        if not parts:
            continue
        marker = next(iter(parts)).rsplit('$', 1)[0] + '$'
        for address, cell in view.sheet(sheet).items():
            if cell.formula is None or marker not in cell.formula or absolute(address) in parts:
                continue
            pending, helpers = reads(cell.formula, parts), []
            while pending:
                helper = pending.pop(0)
                helpers.append(helper)
                pending[:0] = reads(parts[helper], parts)
            if helpers:
                found[sheet, address] = helpers
    return found


def absolute(address: str) -> str:
    """A cell address with both dollar signs, as a helper is named."""
    column, row = address_of(address)
    return f'${column_letter(column)}${row}'


def blocks(view: FormulaView) -> dict[str, Area]:
    """The helper cells of each sheet that has any, as one area."""
    found = {}
    for sheet in formula_split.HELPER_CELLS:
        parts = engine_candidate.formula_parts(view, sheet) if sheet in view.sheetnames else {}
        if parts:
            rows = [address_of(reference)[1] for reference in parts]
            column = address_of(next(iter(parts)))[0]
            found[sheet] = Area(sheet, column, min(rows), column, max(rows))
    return found


def meets(item: Area, block: Area) -> bool:
    """Whether a reference covers any cell of a helper block."""
    return (item.sheet == block.sheet and item.min_col <= block.max_col and block.min_col <= item.max_col
            and item.min_row <= block.max_row and block.min_row <= item.max_row)


def long_texts(path: Path) -> list[str]:
    """Where a workbook holds a formula text over the limit: cells, defined names, formats and validations."""
    found = []
    with FormulaView(path) as view:
        for sheet in view.sheetnames:
            found += [f'{sheet}!{address}' for address, cell in view.sheet(sheet).items()
                      if cell.formula is not None and len(cell.formula) > LIMIT]
            root = etree.fromstring(view.archive.read(view.parts[sheet]))
            for kind, tag, texts in (('format', 'conditionalFormatting', ('formula',)),
                                     ('validation', 'dataValidation', ('formula1', 'formula2'))):
                for node in root.iter(X + tag):
                    if any(len(text.text or '') > LIMIT for name in texts for text in node.iter(X + name)):
                        found.append(f'{sheet} {kind} {node.get("sqref")}')
        found += [f'name {name}' for name, text in view.names.items() if len(text) > LIMIT]
        found += [f'name {sheet}!{name}' for (sheet, name), text in view.local_names.items() if len(text) > LIMIT]
    return found


def rewrite(source: Path, destination: Path, edits: Mapping[str, bytes]) -> None:
    """Copy a workbook package with some parts replaced."""
    with ZipFile(source) as original, ZipFile(destination, 'x', ZIP_DEFLATED, compresslevel=3) as output:
        for info in original.infolist():
            output.writestr(info, edits.get(info.filename) or original.read(info.filename))


def plant(root: etree._Element, address: str, text: str) -> None:
    """Add a formula cell at the right end of a row that the sheet holds."""
    row = next(node for node in root.iter(X + 'row') if node.get('r') == str(address_of(address)[1]))
    if any(address_of(cell.get('r'))[0] >= address_of(address)[0] for cell in row):
        raise ValueError(f'{address} is not right of its row.')
    etree.SubElement(etree.SubElement(row, X + 'c', r=address), X + 'f').text = text


def twinned(source: Path, destination: Path) -> dict[tuple[str, str], str]:
    """Copy a split workbook with the text of before in a twin cell beside each of the 17, and say where.

    A twin sits in its owner's row, two columns right of the sheet's helpers, or three when the row has a
    second owner.
    """
    twins: dict[tuple[str, str], str] = {}
    edits: dict[str, bytes] = {}
    with FormulaView(source) as view:
        taken: Counter[tuple[str, int]] = Counter()
        for sheet in dict.fromkeys(sheet for sheet, _ in FROZEN):
            root = etree.fromstring(view.archive.read(view.parts[sheet]))
            cells = {node.get('r'): node for node in root.iter(X + 'c')}
            first = address_of(formula_split.HELPER_CELLS[sheet])[0]
            for address in (address for owner, address in FROZEN if owner == sheet):
                row = address_of(address)[1]
                twin = f'{column_letter(first + 2 + taken[sheet, row])}{row}'
                taken[sheet, row] += 1
                engine_candidate._set_formula(root, cells, twin, engine_candidate.whole_formula(view, sheet, address))
                twins[sheet, address] = twin
            edits[view.parts[sheet]] = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
    rewrite(source, destination, edits)
    return twins


# Seconds the one LibreOffice session that recalculates the 54 states may take. A quiet Mac took 40.6 s for 42 states
# on 23 December 2026, so 53 s is expected. That times 2.55, rounded up to ten and never under 60, is the guide's rule
# for a Calc limit. The limit of the completed run, 60 s, would not fit this many workbooks on a hosted runner.
EXPECTED_STATES_SECONDS = 53
STATES_TIMEOUT = 140


def recalculate_all(sources: Sequence[Path], folder: Path, office: str, timeout: int) -> list[Path]:
    """Recalculate several workbooks in one LibreOffice session, and return the saved copies in order."""
    saved = folder / 'calculated'
    saved.mkdir()
    done = subprocess.run([office, f'-env:UserInstallation={(folder / "profile").resolve().as_uri()}', '--headless',
                           '--convert-to', 'xlsx', '--outdir', str(saved.resolve()), *(str(path.resolve()) for path in sources)],
                          capture_output=True, timeout=timeout, check=False)
    results = [saved / path.with_suffix('.xlsx').name for path in sources]
    missing = [path.name for path in results if not path.is_file()]
    if done.returncode or missing:
        raise AssertionError(f'LibreOffice did not recalculate {missing or "the workbooks"} (exit {done.returncode}).')
    return results


def helper_errors(result: Path, helpers: Mapping[str, Sequence[str]]) -> list[str]:
    """The helper cells of a recalculated copy that hold an error."""
    with Workbook(result) as book:
        return [f'{sheet}!{address}' for sheet, addresses in helpers.items() for address in addresses
                if book[sheet][address].data_type == 'e']


def compared(result: Path, twins: Mapping[tuple[str, str], str]) -> dict[tuple[str, str], tuple[tuple, tuple]]:
    """What each of the 17 and its twin show in a recalculated copy: the type and the value of each."""
    with Workbook(result) as book:
        return {(sheet, address): ((book[sheet][address].data_type, book[sheet][address].value),
                                   (book[sheet][twin].data_type, book[sheet][twin].value))
                for (sheet, address), twin in twins.items()}


class Splitter(unittest.TestCase):
    """L2 and L4 on written examples: what a split gives, and which arguments may not move."""

    CHAIN = 'IF(A1=1,"one",IF(A1=2,"two",IF(A1=3,"three",IF(A1=4,"four",IF(A1=5,"five","more")))))'
    FLAT = 'IF(AND(A1>0,B1>0,C1>0,D1>0,E1>0,F1>0,G1>0,H1>0),"ready","wait")'

    def test_inline_restores_the_text(self) -> None:
        """Every text of a split fits the limit, and putting the helpers back gives the formula of before."""
        for text, limit, target in ((self.CHAIN, 40, None), (self.FLAT, 45, None), (self.FLAT, 60, 30), (self.CHAIN, 60, 25)):
            with self.subTest(text=text[:20], limit=limit, target=target):
                short, helpers = formula_split.split(text, limit, 'L', 7, target=target)
                self.assertTrue(helpers)
                self.assertLessEqual(max(map(len, (short, *helpers.values()))), limit)
                self.assertEqual(formula_split.inline(short, helpers), text)
                self.assertEqual(list(helpers), [f'$L${7 + number}' for number in range(len(helpers))])
                # Reading order: the formula reads the first helper, and a helper reads only later ones.
                self.assertIn('$L$7', reads(short, helpers))
                for number, (name, helper) in enumerate(helpers.items()):
                    self.assertEqual([other for other in reads(helper, helpers) if other <= name and len(other) == len(name)], [])
                    self.assertTrue(set(reads(helper, helpers)) <= set(list(helpers)[number + 1:]))
        # A formula within the limit is left alone, and the target alone splits nothing.
        self.assertEqual(formula_split.split(self.CHAIN, len(self.CHAIN), 'L', 1, target=10), (self.CHAIN, {}))
        # The target makes more and shorter helpers than the limit alone.
        self.assertGreater(len(formula_split.split(self.FLAT, 60, 'L', 1, target=30)[1]),
                           len(formula_split.split(self.FLAT, 60, 'L', 1)[1]))
        # A planted wrong cut: one helper's text differs, and the texts put back are no longer the formula.
        short, helpers = formula_split.split(self.CHAIN, 40, 'L', 1)
        planted = {**helpers, '$L$1': helpers['$L$1'].replace('=', '<>', 1)}
        self.assertNotEqual(formula_split.inline(short, planted), self.CHAIN)
        with self.assertRaises(formula_split.SplitError):
            formula_split.inline(short, {**helpers, '$L$1': 'IF(A1=2,"two",$L$1)'})
        # Another sheet's cell at the same address is not a helper.
        self.assertEqual(formula_split.inline('IF(A1,Other!$L$1,$L$1)', {'$L$1': 'B1>0'}), 'IF(A1,Other!$L$1,B1>0)')

    def test_helpers_go_back_only_where_they_may_stand(self) -> None:
        """A helper is put back only as a whole argument that may move, once, from the sheet's helper column."""
        self.assertEqual(formula_split.inline('IF(A1>0,$L$1,"none")', {'$L$1': '"a"&B1'}), 'IF(A1>0,"a"&B1,"none")')
        for text, helpers in (
            ('IF(A1>0,B1+$L$1,FALSE)', {'$L$1': '1>=C1'}),              # part of an argument: B1+(1>=C1), not B1+1>=C1
            ('IF(A1>0,($L$1),FALSE)', {'$L$1': 'B1>0'}),                # in brackets
            ('IF(A1>0, $L$1,FALSE)', {'$L$1': 'B1>0'}),                 # beside a space
            ('$L$1', {'$L$1': 'IF(A1>0,"a","b")'}),                     # the whole formula
            ('AND($L$1,$L$1)', {'$L$1': 'B1>0'}),                       # read twice
            ('AND($L$1,$L$2)', {'$L$1': 'AND(B1>0,$L$3)', '$L$2': 'AND(C1>0,$L$3)', '$L$3': 'D1>0'}),
            ('AND($L$1,B1>0)', {'$L$1': '"a"&A1'}),                     # refused by the rule logical
            ('LEN($L$1)', {'$L$1': '"a"&A1'}),                          # function
            ('IF(A1>0,$L$1,"none")', {'$L$1': 'B1'}),                   # value
            ('IF(A1>0,$L$1,"none")', {'$L$1': 'IF(C1>0,"x",B1)'}),      # value: B1 is not known to hold a formula
            ('SUMPRODUCT(--IF(A1:A9>0,$L$1,FALSE))', {'$L$1': 'B1>0'}),  # inside
            ('AND($L$1,B1>0)', {'$L$1': 'A1:A9>0'}),                    # range
            ('AND($L$1,B1>0)', {'$L$1': 'NOW()>C1'}),                   # volatile
            ('AND($L$1,B1>0)', {'$L$1': 'C1>0,D1>0'}),                  # two arguments in one helper
            ('AND($L$1,B1>0)', {'$L$1': 'C1>0)'}),                      # a text that cannot be read
        ):
            with self.subTest(text=text, helpers=helpers), self.assertRaises(formula_split.SplitError):
                formula_split.inline(text, helpers)
        self.assertEqual(formula_split.inline('IF(A1>0,$L$1,"none")', {'$L$1': 'IF(C1>0,"x",B1)'},
                                              is_formula=lambda reference: reference == 'B1'),
                         'IF(A1>0,IF(C1>0,"x",B1),"none")')
        # whole() asks only for the cells of the sheet's helper column, from its first helper cell down.
        asked: list[str] = []

        def cells(held: Mapping[str, str]) -> Callable[[str], str | None]:
            """A sheet's formulas by address, noting each one asked for."""
            return lambda address: (asked.append(address), held.get(address))[1]

        first = formula_split.HELPER_CELLS['Inputs']
        self.assertEqual(first, 'L161')
        split = 'AND($L$161,B1>0,$L$162)'
        self.assertEqual(formula_split.whole(split, 'Inputs', cells({'L161': 'C1>0', 'L162': 'OR(D1>0,$L$163)', 'L163': 'E1>0'})),
                         'AND(C1>0,B1>0,OR(D1>0,E1>0))')
        self.assertEqual(asked, ['L161', 'L162', 'L163'])
        asked.clear()
        for text, held in (
            ('AND($L$160,B1>0)', {'L160': 'C1>0'}),                     # above the first helper cell
            ('AND($K$161,B1>0)', {'K161': 'C1>0'}),                     # another column
            ('AND(Inputs!$L$161,B1>0)', {'L161': 'C1>0'}),              # named with its sheet
            ('AND(L161,B1>0)', {'L161': 'C1>0'}),                       # not named absolutely
            ('AND($L$161,B1>0)', {}),                                   # a helper cell that holds no formula
            ('AND(C1>0,B1>0)', {}),                                     # a formula that was never split
        ):
            with self.subTest(text=text):
                self.assertEqual(formula_split.whole(text, 'Inputs', cells(held)), text)
        self.assertEqual(asked, ['L161'])
        self.assertEqual(formula_split.whole(split, 'Checks', cells({'L161': 'C1>0'})), split)
        for text, held in (
            ('AND($L$161,$L$161)', {'L161': 'C1>0'}),
            ('AND(B1+$L$161,C1>0)', {'L161': '1>=D1'}),
            ('AND($L$161,B1>0)', {'L161': '"a"&A1'}),
            ('AND($L$161,B1>0))', {'L161': 'C1>0'}),
        ):
            with self.subTest(text=text), self.assertRaises(formula_split.SplitError):
                formula_split.whole(text, 'Inputs', cells(held))
        # A text that cannot be read is refused by the module's own error, whatever its reader meets.
        for text in ('IF(A1>0,"a"&B1,"b"&C1))', 'IF(A1>0,"a","b"', 'IF(A1>0,"a","b")&"', '"a"&B1)&C1'):
            with self.subTest(text=text):
                with self.assertRaises(formula_split.SplitError):
                    formula_split.refusals(text)
                with self.assertRaises(formula_split.SplitError):
                    formula_split.inline(text, {'$L$1': 'B1>0'})
                with self.assertRaises(formula_split.SplitError):
                    formula_split.split(text, 5, 'L', 1)

    def test_cut_rules(self) -> None:
        """Each argument that may not move is refused by the name of its rule, and a formula with none is refused whole."""
        def rules(text: str, formulas: Sequence[str] = ()) -> dict[str, str]:
            """The rule that stops each argument of a formula, by the argument's text."""
            return dict(formula_split.refusals(text, lambda reference: reference in formulas))

        for text, argument, rule in (
            ('AND("a"&A1,B1>0)', '"a"&A1', 'logical'),                 # a text under AND
            ('AND("a"&A1,B1>0)', 'B1>0', ''),
            ('AND(IF(A1>0,"a"&B1,TRUE))', '"a"&B1', 'logical'),        # a text that reaches AND through IF
            ('IF(A1+1,"yes","no")', 'A1+1', 'logical'),                # a number as a condition
            ('IF(A1>0,B1,"none")', 'B1', 'value'),                     # a bare reference as a branch
            ('IF(A1>0,IF(C1>0,"x",B1),"none")', 'IF(C1>0,"x",B1)', 'value'),   # a branch that can give an empty cell
            ('IF(A1>0,B1+1,"none")', 'B1+1', 'value'),                 # a number that is not a literal
            ('IF(A1>0,"a"&B1,"none")', '"a"&B1', ''),
            ('IF(A1>0,TEXT(B1,"0"),"none")', 'TEXT(B1,"0")', 'guarded'),      # may move, but can give an error
            ('IFERROR(TEXT(B1,"0"),"none")', 'TEXT(B1,"0")', ''),              # always calculated
            ('IF(A1>0,"a"&LEFT(B1,LEN("abc")),"none")', '"a"&LEFT(B1,LEN("abc"))', ''),
            ('IF(A1=0,"none","$"&INDEX(B1:B9,A1))', '"$"&INDEX(B1:B9,A1)', 'guarded'),
            ('IF(A1=0,FALSE,COUNT(INDEX(B1:C9,0,A1))=9)', 'COUNT(INDEX(B1:C9,0,A1))=9', 'guarded'),
            ('IF(A1=0,FALSE,B1/A1>2)', 'B1/A1>2', 'guarded'),
            ('AND(A1<>0,B1/A1>2)', 'B1/A1>2', ''),                             # AND calculates every argument
            ('IFERROR(A1/B1>0,C1/D1>0)', 'C1/D1>0', 'guarded'),
            ('AND(CHOOSE(A1,B1+1>0,C1>0))', 'B1+1>0', 'guarded'),
            ('SUMPRODUCT(--IF(A1:A9>0,B1>0,FALSE))', 'B1>0', 'inside'),    # a cut inside SUMPRODUCT
            ('INDEX(A1:C9,IF(A1>0,B1>0,FALSE),1)', 'B1>0', 'inside'),
            ('ISNUMBER(COUNT(IF(A1>0,B1>0,FALSE)))', 'B1>0', 'inside'),
            ('AND(SUMPRODUCT(--(A1:A9>0))=9,B1>0)', 'SUMPRODUCT(--(A1:A9>0))=9', ''),  # SUMPRODUCT may move whole
            ('LEN(IF(A1>0,"a"&B1,"b"))', '"a"&B1', 'reader'),           # another function reads the branch
            ('CHOOSE(IF(A1>0,B1>0,FALSE),"a","b")', 'IF(A1>0,B1>0,FALSE)', 'function'),
            ('CHOOSE(A1,B1>0,C1>0)', 'A1', 'function'),                # the index of CHOOSE
            ('AND(CHOOSE(A1,B1>0,C1>0))', 'B1>0', ''),
            ('AND(CHOOSE(A1,B1>0,"a"&C1))', '"a"&C1', 'logical'),
            ('LEN(A1)', 'A1', 'function'),
            ('IF(A1>0,NOW()>B1,FALSE)', 'NOW()>B1', 'volatile'),
            ('IF(A1>0,ROW()>3,FALSE)', 'ROW()>3', 'volatile'),
            ('IF(ROW(B3)>3,"a","b")', 'ROW(B3)>3', ''),
            ('AND(A1:A9>0,B1>0)', 'A1:A9>0', 'range'),                 # a range read at the cell's own row
            ('AND(LEN(A1:A9)>0,B1>0)', 'LEN(A1:A9)>0', 'range'),
            ('AND(Named>0,B1>0)', 'Named>0', 'range'),                 # a name may be a range
            ('AND(COUNT(A1:A9)=9,B1>0)', 'COUNT(A1:A9)=9', ''),
            ('AND(COUNT(A1:INDEX(A1:C9,2,3))=6,B1>0)', 'COUNT(A1:INDEX(A1:C9,2,3))=6', ''),
            ('AND(SUM(A1:A9*2)>0,B1>0)', 'SUM(A1:A9*2)>0', 'range'),
            ('IFERROR(A1/B1>0,FALSE())', 'A1/B1>0', ''),
            ('IF(A1>0,"a"&B1,"b")&"c"', '"a"&B1', ''),                 # an operator reads the branch
            ('IF((A1>0),"a","b")', '(A1>0)', ''),
            ('AND((A1="x")&"y",B1>0)', '(A1="x")&"y"', 'logical'),     # a text: the comparison is in brackets
            ('AND((A1="x"),B1>0)', '(A1="x")', ''),
            ('AND(-(A1>0),B1>0)', '-(A1>0)', 'logical'),               # a number
            ('AND(A1="x"&"y",B1>0)', 'A1="x"&"y"', ''),                # a comparison with a joined text
            ('IF(A1>0,(B1>0)*(C1-D1),"none")', '(B1>0)*(C1-D1)', 'value'),   # a computed number
            ('IFERROR((B1>0)*(C1-D1),"none")', '(B1>0)*(C1-D1)', 'value'),
            ('IFERROR("a"&(B1-C1),"none")', '"a"&(B1-C1)', ''),        # a text joined from a number
            ('IFERROR((B1-C1)>0,"none")', '(B1-C1)>0', ''),
            ('IF(A1=0,FALSE,INDEX(B1:C9,0,1)=5)', 'INDEX(B1:C9,0,1)=5', 'range'),   # INDEX gives a column, read at the cell's row
            ('IF(A1=0,"",INDEX(B1:B9,0)&"")', 'INDEX(B1:B9,0)&""', 'range'),
            ('AND(INDEX(B1:C9,3)>0,D1>0)', 'INDEX(B1:C9,3)>0', 'range'),            # a row of a block
            ('AND(INDEX(B1:C9,3,)>0,D1>0)', 'INDEX(B1:C9,3,)>0', 'range'),
            ('AND(INDEX(B1:C9,,2)>0,D1>0)', 'INDEX(B1:C9,,2)>0', 'range'),
            ('AND(INDEX(Named,0,2)>0,D1>0)', 'INDEX(Named,0,2)>0', 'range'),
            ('AND(INDEX(B1:C9)>0,D1>0)', 'INDEX(B1:C9)>0', 'range'),
            ('AND(INDEX(B1:C9,3,2)>0,D1>0)', 'INDEX(B1:C9,3,2)>0', ''),             # one cell
            ('AND(INDEX(B1:B9,3)>0,D1>0)', 'INDEX(B1:B9,3)>0', ''),
            ('AND(INDEX(B5:D5,0,2)>0,D1>0)', 'INDEX(B5:D5,0,2)>0', ''),             # the one row there is
            ('AND(INDEX(B1:C9,MATCH(A1,A1:A9,0),2)>0,D1>0)', 'INDEX(B1:C9,MATCH(A1,A1:A9,0),2)>0', ''),
            ('AND(COUNT(INDEX(B1:C9,0,1))=9,D1>0)', 'COUNT(INDEX(B1:C9,0,1))=9', ''),   # COUNT reads the column whole
            ('AND(SUMPRODUCT(--(INDEX(B1:C9,0,1)>0))=9,D1>0)', 'SUMPRODUCT(--(INDEX(B1:C9,0,1)>0))=9', ''),
        ):
            with self.subTest(text=text, argument=argument):
                self.assertEqual(rules(text)[argument], rule)
        # A reference may be a branch's result only when it names a cell that holds a formula.
        nested = 'IF(A1>0,IF(C1>0,"x",B1),"none")'
        self.assertEqual(rules(nested, ('B1',))['IF(C1>0,"x",B1)'], '')
        self.assertEqual(rules(nested, ('B1',))['B1'], 'value')
        # A guarded argument stays where it is when the split needs no more helpers without it, and moves
        # when the formula cannot be brought within the limit otherwise.
        amount = 'IF(A1=0,"No year is unpaid in this plan.","$"&TEXT(INDEX(B1:B9,A1)/C1,"0.00")&" is unpaid.")'
        short, helpers = formula_split.split(amount, 64, 'L', 1)
        self.assertEqual((short, helpers), ('IF(A1=0,$L$1,"$"&TEXT(INDEX(B1:B9,A1)/C1,"0.00")&" is unpaid.")',
                                            {'$L$1': '"No year is unpaid in this plan."'}))
        short, helpers = formula_split.split(amount, 50, 'L', 1)
        self.assertEqual(helpers, {'$L$1': '"$"&TEXT(INDEX(B1:B9,A1)/C1,"0.00")&" is unpaid."'})
        # Cuts that do not get a text to the target are not made: three arguments reach 66 characters, none 60.
        sums = 'AND(A1+B1>10,C1+D1>10,E1+F1>10,IF(G1>0,H1+I1+J1+K1+L1+M1,N1+O1+P1+Q1+R1+S1))'
        self.assertEqual([len(formula_split.split(sums, 72, 'L', 1, target=target)[1]) for target in (None, 66, 60)], [1, 3, 1])
        # No argument may move: the formula is refused, not passed over the limit.
        for text in ('SUMPRODUCT(--(A1:A9>0))+SUMPRODUCT(--(B1:B9>0))', 'IF(A1>0,B1,C1)+LEN(REPT("x",20))'):
            with self.subTest(text=text), self.assertRaises(formula_split.SplitError):
                formula_split.split(text, 30, 'L', 1)
        with self.assertRaises(formula_split.SplitError):
            formula_split.split('IF(A1>0,"a","b"', 5, 'L', 1)


class Sources(unittest.TestCase):
    """L1, L2, L3 and L7 without Calc: both builds from the authored draft, and the engine's source."""

    @staticmethod
    def splits(text: str) -> bool:
        """Whether a formula can be brought within the limit by the rules in force."""
        try:
            formula_split.split(text, LIMIT, 'L', 1)
        except formula_split.SplitError:
            return False
        return True

    def test_both_builds_are_split(self) -> None:
        """Each build of the draft has no formula over the limit, and its split cells are the ones named."""
        with TemporaryDirectory(prefix='phase-6-') as folder:
            work = Path(folder)
            draft = engine_candidate_workbook.author(work)
            for distinguish, expected in ((True, sorted(FROZEN)), (False, PLAIN)):
                with self.subTest(distinguish_unrun=distinguish):
                    built = work / f'engine-{distinguish}.xlsx'
                    report = engine_candidate.build(draft, built, distinguish_unrun=distinguish)
                    self.assertEqual(long_texts(built), [])
                    with FormulaView(built) as view:
                        found = split_cells(view)
                        self.assertEqual(sorted(found), expected)
                        self.assertEqual({f'{sheet}!{address}': [absolute(helper) for helper in helpers]
                                          for (sheet, address), helpers in found.items()},
                                         {cell: [absolute(helper) for helper in helpers] for cell, helpers in report.parts.items()})
                        whole = {key: engine_candidate.whole_formula(view, *key) for key in found}
                    self.assertEqual([key for key, text in whole.items() if len(text) <= LIMIT], [])
                    if distinguish:
                        self.assertEqual({key: (len(text), sha256(text.encode()).hexdigest()) for key, text in whole.items()}, FROZEN)
                        # Arguments of CHOOSE may move since the two mix checks of the asset classes could not be split
                        # otherwise. The funds took their place, and no formula needs it now.
                        with (patch.object(formula_split, 'BRANCHES', ('IF', 'IFERROR')),
                              patch.object(formula_split, 'READS_REFERENCES', (*formula_split.READS_REFERENCES, 'CHOOSE'))):
                            self.assertEqual([key for key, text in whole.items() if not self.splits(text)],
                                             [])
                    self.assertIn(f'long formulas split: {len(expected)} into {sum(map(len, found.values()))} helper cells',
                                  '\n'.join(report.lines()))
            # A build whose long formula cannot be split leaves no file behind.
            refused = work / 'engine-refused.xlsx'
            with (patch.object(formula_split, 'split', side_effect=formula_split.SplitError('No argument may move.')),
                  self.assertRaisesRegex(formula_split.SplitError, 'No argument may move')):
                engine_candidate.build(draft, refused)
            self.assertEqual(sorted(path.name for path in work.glob('engine-refused*')), [])

    def test_no_other_test_is_gone(self) -> None:
        """This unit retired no test: the tests of before and its own, with those of the later units, are the tests of now."""
        current = known_tests()
        counts = dispositions.LONG_FORMULA_COUNTS
        own = {test for test in current if test.startswith('test_cutover_phase_6.')}
        self.assertEqual((counts['tests'], len(own)), (0, counts['added']))
        # Unit K9-7 then added tests of its own, and the closeout retired and added some, which their records
        # count the same way.
        after, closeout = dispositions.IFERROR_COUNTS, dispositions.CLOSEOUT_COUNTS
        self.assertEqual(after['before'], counts['before'] + counts['added'])
        self.assertEqual(closeout['before'], after['before'] - after['tests'] + after['added'])
        # The records after the closeout carry the count to now (dispositions.tests_now).
        self.assertEqual(len(current), dispositions.tests_now())

    def test_engine_is_untouched(self) -> None:
        """No engine module changed with this unit: the CP3 record has the digest of phase 4. test_cp6_scope holds the code since."""
        lines = cp4_gate.recorded_engine()
        self.assertEqual((len(lines), digest(lines)), MODULES)
        self.assertEqual(MODULES, (31, '771509e3794c52776e22db0cce503680b606a9bea3aa28b6bfbcb0a56812420f'))
        self.assertEqual(LIMIT, 800)


class Built(unittest.TestCase):
    """L1, L2, L3, L5, L6 and L7 on the fresh build, read without recalculating it."""

    book: Path
    view: FormulaView

    @classmethod
    def setUpClass(cls) -> None:
        """Open the fresh build."""
        cls.book = fresh_risk_fixture.fresh_risk_workbook()
        cls.view = FormulaView(cls.book)
        cls.addClassCleanup(cls.view.close)

    def test_no_formula_over_800(self) -> None:
        """No cell, name, format or validation holds a text over the limit, and a planted one of each is found."""
        self.assertEqual(long_texts(self.book), [])
        measured = workbook_budget.measure(self.book)
        budget = workbook_budget.load_budget(ROOT / 'tests' / 'workbook_budget.json', 'build')
        print('build: ' + ', '.join(f'{name} {value}' for name, value in measured.totals.items()))
        self.assertLessEqual(measured.totals['longest_formula'], LIMIT)
        self.assertEqual(workbook_budget.findings(measured, budget, exempt=('file_bytes',)), [])
        self.assertLessEqual(budget['longest_formula'], LIMIT)
        # The formulas between 501 and 800 characters that no helper column holds are the 1,051 of before, and the last
        # two chunks of the context (Engine_State F13 and G13), which the entry cells of cp4-l1b lengthened to 534.
        columns = {sheet: address_of(first)[0] for sheet, first in formula_split.HELPER_CELLS.items()}
        middle = [(sheet, address) for sheet in self.view.sheetnames for address, cell in self.view.sheet(sheet).items()
                  if cell.formula is not None and len(cell.formula) > workbook_budget.LONG_FORMULA
                  and address_of(address)[0] != columns.get(sheet) and (sheet, address) not in FROZEN]
        # Task cp5-h1-2 took out two: Engine_State N43 is shorter, and Summary B58 is now a split formula.
        # Task cp5-h1-4 added one: Summary B36 says why a year has no benefit, in 775 characters.
        # The funds added nine: the notes of six listed funds, two chunks of the context, and the note of a test that changes nothing.
        # The Treasury answers added 34: the notes of the other 26 listed funds and of the eight own rows.
        # VXF, BNDX and VGIT added three: their notes.
        self.assertEqual(len(middle), 1051 + 2 - 2 + 1 + 9 + 26 + 8 + 3)
        long = 'LEN("' + 'x' * (LIMIT - 6) + '")'
        self.assertEqual(len(long), LIMIT + 1)
        part = self.view.parts['Summary']
        sheet = etree.fromstring(self.view.archive.read(part))
        next(node for node in sheet.iter(X + 'c') if node.get('r') == 'B5').find(X + 'f').text = long
        next(sheet.iter(X + 'cfRule')).find(X + 'formula').text = long + '>0'
        next(sheet.iter(X + 'dataValidation')).find(X + 'formula1').text = long
        workbook = etree.fromstring(self.view.archive.read('xl/workbook.xml'))
        etree.SubElement(workbook.find(X + 'definedNames'), X + 'definedName', name='Planted').text = long
        with TemporaryDirectory(prefix='phase-6-') as folder:
            planted = Path(folder) / 'planted.xlsm'
            rewrite(self.book, planted, {part: etree.tostring(sheet), 'xl/workbook.xml': etree.tostring(workbook)})
            found = long_texts(planted)
        self.assertEqual(len(found), 4, found)
        self.assertEqual([re.sub(r' [A-Z][A-Z0-9: ]*$', '', item) for item in found],
                         ['Summary!B5', 'Summary format', 'Summary validation', 'name Planted'])

    def test_split_cells_inline_to_the_frozen_text(self) -> None:
        """The 17 are the split cells, each reads its helpers, and the texts put back are the frozen ones."""
        found = split_cells(self.view)
        self.assertEqual(sorted(found), sorted(FROZEN))
        for (sheet, address), (length, text_digest) in FROZEN.items():
            with self.subTest(cell=f'{sheet}!{address}'):
                own = self.view.cell(sheet, address).formula
                whole = engine_candidate.whole_formula(self.view, sheet, address)
                self.assertLessEqual(len(own), LIMIT)
                self.assertEqual((len(whole), sha256(whole.encode()).hexdigest()), (length, text_digest))
                parts = engine_candidate.formula_parts(self.view, sheet)
                texts = [own, *(parts[helper] for helper in found[sheet, address])]
                print(f'{sheet}!{address}: {length} characters in {len(texts)} cells, {len(texts) - 1} helpers '
                      f'({found[sheet, address][0]} to {found[sheet, address][-1]}), longest {max(map(len, texts))}')
                self.assertLessEqual(max(map(len, texts)), LIMIT)
        # What the guarded preference comes to here, as formula_split says: the helpers that are guarded
        # cuts, the checks with one, and the checks that no choice without them brings within the limit.
        cuts: Counter[tuple[str, str]] = Counter()
        stuck, dearer = [], {}
        plain = formula_split.refusal

        def careful(part: object, is_formula: Callable[[str], bool]) -> str:
            """The rule that stops an argument when a guarded one may not move either."""
            return plain(part, is_formula) or ('guarded' if formula_split.guarded(part) else '')

        for (sheet, address), helpers in found.items():
            parts = engine_candidate.formula_parts(self.view, sheet)
            holds = engine_candidate.holds_formula(self.view, sheet)
            whole = engine_candidate.whole_formula(self.view, sheet, address)
            self.assertEqual(blind(self.view.cell(sheet, address).formula, parts), whole)
            rules = formula_split.refusals(whole, holds)
            for helper in helpers:
                found_rules = {rule for text, rule in rules if text == blind(parts[helper], parts)}
                self.assertLessEqual(found_rules, {'', 'guarded'}, (sheet, helper))
                self.assertEqual(len(found_rules), 1, (sheet, helper))
                cuts[sheet, address] += found_rules == {'guarded'}
            column, row = helpers[0].strip('$').split('$')
            again = formula_split.split(whole, LIMIT, column, int(row), target=workbook_budget.LONG_FORMULA, is_formula=holds)
            self.assertEqual(again, (self.view.cell(sheet, address).formula, {helper: parts[helper] for helper in helpers}))
            with patch.object(formula_split, 'refusal', careful):
                try:
                    count = len(formula_split.split(whole, LIMIT, column, int(row), target=workbook_budget.LONG_FORMULA,
                                                    is_formula=holds)[1])
                except formula_split.SplitError:
                    stuck.append(f'{sheet}!{address}')
                else:
                    if count != len(helpers):
                        dearer[f'{sheet}!{address}'] = (len(helpers), count)
        print(f'guarded cuts: {sum(cuts.values())} of {sum(map(len, found.values()))} helpers, in {sum(map(bool, cuts.values()))} '
              f'of {len(found)} formulas; no split without one: {len(stuck)}; more helpers without one: {dearer}')
        self.assertEqual((sum(cuts.values()), sum(map(bool, cuts.values())), len(stuck)), (74, 10, 7))
        # Since task cp5-c1 Inputs!B125 is short enough to split without a guarded cut, with 25 helpers in place of 2.
        self.assertEqual(dearer, {'Inputs!B125': (2, 25), 'Inputs!B129': (18, 26), 'Inputs!B84': (3, 50)})
        # Every helper has one owner, and no other formula of the workbook changes when helpers are put back.
        helpers = [(sheet, helper) for (sheet, _), items in found.items() for helper in items]
        held = [(sheet, helper) for sheet in blocks(self.view) for helper in engine_candidate.formula_parts(self.view, sheet)]
        self.assertEqual((len(helpers), len(set(helpers)), sorted(helpers)), (len(held), len(held), sorted(held)))
        print(f'helpers: {len(held)} in all, ' + ', '.join(f'{sheet} {count}' for sheet, count in Counter(s for s, _ in held).items()))

    def test_helpers_are_private(self) -> None:
        """Each helper is read once, by its owner or one of its owner's helpers, and nothing else reaches the column."""
        found = split_cells(self.view)
        areas = blocks(self.view)
        owner = {(sheet, helper): (sheet, address) for (sheet, address), helpers in found.items() for helper in helpers}
        readers: dict[tuple[str, str], list[tuple[str, str]]] = defaultdict(list)
        wide, unread = [], []
        for sheet in self.view.sheetnames:
            for address, cell in self.view.sheet(sheet).items():
                if cell.formula is None:
                    continue
                try:
                    items = references(cell.formula, sheet, self.view)
                except FormulaError:
                    unread.append(f'{sheet}!{address}')
                    continue
                for item in items:
                    if item.sheet in areas and meets(item, areas[item.sheet]):
                        if item.size != 1:
                            wide.append(f'{sheet}!{address}')
                        readers[item.sheet, absolute(next(item.cells()))].append((sheet, address))
        self.assertEqual((wide, unread), ([], []))
        self.assertEqual(sorted(readers), sorted(owner))
        for helper, cells in readers.items():
            self.assertEqual(len(cells), 1, helper)
            sheet, address = cells[0]
            self.assertEqual(sheet, helper[0])
            self.assertIn(owner.get((sheet, absolute(address)), (sheet, address)), [owner[helper]])
        # No defined name, print area, format, validation or part of the market identity block covers a helper.
        names = [*self.view.names.items(), *((name, text) for (_, name), text in self.view.local_names.items())]
        covered = []
        for name, text in names:
            home = next((sheet for (sheet, local) in self.view.local_names if local == name), self.view.sheetnames[0])
            covered += [name for item in references(text, home, self.view) if any(meets(item, block) for block in areas.values())]
        self.assertEqual(covered, [])
        self.assertTrue({'Engine_In_Plan', 'Engine_In_OneOffs', 'Engine_InputErrors', 'Engine_Out_Cash_Flow'} <= set(self.view.names))
        self.assertEqual([part for part in engine_market_layout.BLOCK
                          if meets(area(part, engine_market_layout.HOME), areas[engine_market_layout.HOME])], [])
        styles = etree.fromstring(self.view.archive.read('xl/styles.xml'))
        for sheet, block in areas.items():
            with self.subTest(sheet=sheet):
                root = etree.fromstring(self.view.archive.read(self.view.parts[sheet]))
                ranges = [reference for tag in ('conditionalFormatting', 'dataValidation') for node in root.iter(X + tag)
                          for reference in node.get('sqref').split()]
                self.assertEqual([reference for reference in ranges if meets(area(reference, sheet), block)], [])
                # The helpers run down one column from the sheet's first helper cell with no gap.
                first = address_of(formula_split.HELPER_CELLS[sheet])
                self.assertEqual((block.min_col, block.min_row), first)
                column = [address for address in self.view.sheet(sheet) if address_of(address)[0] >= block.min_col]
                self.assertEqual(sorted(column, key=lambda address: address_of(address)[1]),
                                 [f'{column_letter(block.min_col)}{row}' for row in range(block.min_row, block.max_row + 1)])
                self.assertTrue(all(self.view.cell(sheet, address).is_formula for address in column))
                # The column is hidden, and its cells take the locked default format of a protected sheet.
                hidden = [(node.get('min'), node.get('max')) for node in root.iter(X + 'col') if node.get('hidden') == '1'
                          and int(node.get('min')) <= block.min_col <= int(node.get('max'))]
                self.assertEqual(hidden, [(str(block.min_col),) * 2])
                cells = {node.get('r'): node for node in root.iter(X + 'c')}
                self.assertEqual([address for address in column if cells[address].get('s', '0') != '0'], [])
                self.assertEqual(root.find(X + 'sheetProtection').get('sheet'), '1')
        workbook_protection.require_locked_default_format(styles)
        with ZipFile(self.book) as archive:
            workbook_protection_acceptance.check(archive)
        # Each row up to the last one placed is in use, and the Inputs helpers lie below it.
        self.assertLessEqual(set(range(143, LAST_PLACED_ROW + 1)), {address_of(address)[1] for address in self.view.sheet('Inputs')})
        self.assertGreater(areas['Inputs'].min_row, LAST_PLACED_ROW)
        self.assertEqual(sorted(areas), sorted({sheet for sheet, _ in FROZEN}))

    def test_reader_reads_long_formulas_whole(self) -> None:
        """The Python reader takes the build, and refuses it once a helper of a readiness check is edited or overwritten."""
        self.assertEqual(load_plan_inputs(self.book).risk.pairs, 1000)
        found = split_cells(self.view)
        part = self.view.parts[HOME]
        with TemporaryDirectory(prefix='phase-6-') as folder:
            for address in ('AL4', 'AL5', 'AL6'):
                helper = found[HOME, address][-1].replace('$', '')
                for kind in ('edited', 'overwritten'):
                    root = etree.fromstring(self.view.archive.read(part))
                    cell = next(node for node in root.iter(X + 'c') if node.get('r') == helper)
                    formula = cell.find(X + 'f')
                    if kind == 'edited':
                        formula.text = f'NOT({formula.text})'
                    else:
                        cell.remove(formula)
                    damaged = Path(folder) / f'{address}-{kind}.xlsm'
                    rewrite(self.book, damaged, {part: etree.tostring(root)})
                    with self.subTest(address=address, kind=kind), self.assertRaises(ScenarioError) as caught:
                        load_plan_inputs(damaged)
                    self.assertIn(f'{HOME}!{address}: expected the authored', str(caught.exception))
        # The check of the public PDF finds the cells that read the market run through their helper cells.
        market = {address for sheet, address in example_pdf_acceptance.market_cells(self.book) if sheet == 'Summary'}
        self.assertLessEqual({'B31', 'B69', 'B100'}, market)
        self.assertEqual([address for address in ('B31', 'B69', 'B100')
                          if 'Risk_Data!' in self.view.cell('Summary', address).formula], ['B31', 'B100'])
        # The tax check names the state's row through a helper; the reader still finds the row in its text.
        book = openpyxl.Workbook()
        inputs = book.active
        inputs.title = 'Inputs'
        inputs['B129'] = '=IFERROR($L$161,"Check state tax jurisdiction")'
        inputs['L161'] = f'=AND(D{WORKBOOK_JURISDICTION_ROW}="CA")'
        self.assertTrue(workbook_has_explicit_state_policy(book))
        inputs['L161'] = '=AND(D1="CA")'
        self.assertFalse(workbook_has_explicit_state_policy(book))
        # A helper that is only part of an argument is not put back, so the row it names is not found.
        inputs['B129'] = '=IFERROR(LEN($L$161)>0,"Check state tax jurisdiction")'
        inputs['L161'] = f'=D{WORKBOOK_JURISDICTION_ROW}&""'
        self.assertFalse(workbook_has_explicit_state_policy(book))

    def test_reader_refuses_a_helper_out_of_place(self) -> None:
        """The reader takes a readiness check only when its helpers stand where the build could have cut them."""
        found = split_cells(self.view)
        parts = engine_candidate.formula_parts(self.view, HOME)
        part = self.view.parts[HOME]
        whole = {address: engine_candidate.whole_formula(self.view, HOME, address) for address in ('AL4', 'AL5', 'AL6')}
        owner = {helper: address for address in whole for helper in found[HOME, address]}
        column = formula_split.HELPER_CELLS[HOME].rstrip('0123456789')
        free = f'{column}{len(parts) + 9}'
        self.assertNotIn(absolute(free), parts)
        # A comparison whose left side stays and whose right side moves: B9+1>=start read as B9+(1>=start).
        start = 'IF(Inputs!$B$101=1,Inputs!$B$105,65)'
        compared = f'Inputs!$B$9+1>={start}'
        regrouped = next(helper for helper in found[HOME, 'AL5'] if compared in parts[helper])
        # Two helpers of one check that hold the same text: the second read replaced by the first.
        twice = next((first, second) for first in found[HOME, 'AL5'] for second in found[HOME, 'AL5']
                     if first < second and parts[first] == parts[second])
        reader = next(helper for helper in found[HOME, 'AL5'] if twice[1] in reads(parts[helper], parts))
        last = found[HOME, 'AL4'][-1]
        holder = next(helper for helper in found[HOME, 'AL4'] if last in reads(parts[helper], parts))
        beside = f'{column_letter(address_of(free)[0] + 1)}{address_of(last.replace("$", ""))[1]}'

        def text(cells: Mapping[str, etree._Element], address: str) -> etree._Element:
            """The formula node of a cell."""
            return cells[address.replace('$', '')].find(X + 'f')

        def regroup(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            text(cells, regrouped).text = parts[regrouped].replace(compared, f'Inputs!$B$9+{absolute(free)}', 1)
            plant(root, free, f'1>={start}')

        def read_twice(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            text(cells, reader).text = parts[reader].replace(twice[1], twice[0], 1)

        def outside(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            text(cells, holder).text = parts[holder].replace(last, absolute(beside), 1)
            plant(root, beside, parts[last])

        def bare(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            plant(root, free, text(cells, 'AL4').text)
            text(cells, 'AL4').text = absolute(free)

        def bracket(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            text(cells, 'AL4').text += ')'

        def quote(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            text(cells, 'AL4').text += '&"'

        def unsplit(root: etree._Element, cells: Mapping[str, etree._Element]) -> None:
            for address, authored in whole.items():
                text(cells, address).text = authored

        with TemporaryDirectory(prefix='phase-6-') as folder:
            for name, edit, refused in (
                ('part of an argument', regroup, owner[regrouped]), ('read twice', read_twice, 'AL5'),
                ('outside the helper column', outside, 'AL4'), ('the whole check in a helper', bare, 'AL4'),
                ('one bracket too many', bracket, 'AL4'), ('an open quote', quote, 'AL4'), ('not split', unsplit, None),
            ):
                root = etree.fromstring(self.view.archive.read(part))
                edit(root, {node.get('r'): node for node in root.iter(X + 'c')})
                changed = Path(folder) / f'{name}.xlsm'
                rewrite(self.book, changed, {part: etree.tostring(root)})
                with self.subTest(name=name):
                    if refused is None:
                        # The layout of before this unit: each check whole in its own cell, no helper read.
                        self.assertEqual(load_plan_inputs(changed).risk.pairs, 1000)
                        continue
                    with self.assertRaises(ScenarioError) as caught:
                        load_plan_inputs(changed)
                    self.assertIn(f'{HOME}!{refused}: expected the authored', str(caught.exception))
        # The tampered texts are the authored ones once every helper is put back blindly: only the place
        # of a helper tells them apart.
        moved = dict(parts) | {absolute(free): f'1>={start}',
                               regrouped: parts[regrouped].replace(compared, f'Inputs!$B$9+{absolute(free)}', 1)}
        self.assertEqual(blind(self.view.cell(HOME, owner[regrouped]).formula, moved), whole[owner[regrouped]])
        self.assertEqual(blind(parts[reader].replace(twice[1], twice[0], 1), parts), blind(parts[reader], parts))

    def test_formula_audits_do_not_reach_an_engine_build(self) -> None:
        """The release audits of the formula model read the tax check's own text, and stop before it here."""
        for mode in ('florida_candidate', 'state_filing_candidate', 'state_catalog_candidate'):
            with self.subTest(mode=mode), patch.object(check_workbook_commit, '_audit_multi_state_candidate') as audit:
                with patch.object(check_workbook_commit, 'audit_sample_workbook') as sample, redirect_stderr(StringIO()):
                    self.assertEqual(check_workbook_commit.audit_candidate_file(self.book, **{mode: True}), 1)
                sample.assert_not_called()
                with self.assertRaises(ValueError):
                    check_workbook_commit.audit_sample_workbook(self.book, **{mode: True})
                audit.assert_not_called()
        with self.assertRaisesRegex(ValueError, 'Only the engine candidate may carry engine parts'):
            check_workbook_commit.refuse_engine_parts(self.book)

    def test_identity_and_order_hold(self) -> None:
        """The 17, the market identity and the context hold the K9-5 values, and the engine's visits settle the helpers."""
        with Workbook(self.book) as book:
            home, data = book[engine_context.STATE_SHEET], book['Risk_Data']
            self.assertEqual({key: book[key[0]][key[1]].value for key in FROZEN}, SHOWN)
            self.assertEqual(sha256(home['BB3'].value.encode()).hexdigest(), IDENTITY)
            context = [home[f'{column}13'].value for column in 'BCDEFGHI']
            self.assertEqual(sha256('\n'.join(context).encode()).hexdigest(), CONTEXT)
            self.assertEqual([home[f'{column}14'].value for column in 'BCDEFGHI'], context)
            self.assertEqual([home[f'AL{row}'].value for row in (3, 4, 5, 6)], ['OK'] * 4)
            self.assertEqual((home['B2'].value, data['Z1'].value, data['Z5'].value), ('current', 'none', 'incomplete'))
            errors = [f'{sheet}!{helper}' for sheet in blocks(self.view)
                      for helper in engine_candidate.formula_parts(self.view, sheet)
                      if book[sheet][helper.replace('$', '')].data_type == 'e']
            blank = [f'{sheet}!{helper}' for sheet in blocks(self.view)
                     for helper in engine_candidate.formula_parts(self.view, sheet)
                     if book[sheet][helper.replace('$', '')].value is None]
        # The build refuses a formula of the shipped example that holds an error, and a helper is a formula.
        self.assertEqual((errors, blank), ([], []))
        # The engine's refresh visits, read from its source, settle every helper with its owner.
        source = (ROOT / 'tools' / 'vba' / 'engine' / 'EngineSheetRead.bas').read_text('ascii')
        first = re.findall(r'^    RefreshSheet "([^"]+)"$', source.split('Public Sub EngineSheetRead_Refresh(', 1)[1].split('End Sub', 1)[0], re.M)
        later = re.findall(r'^    RefreshSheet "([^"]+)", refresh$', source.split('Private Sub RefreshReports(', 1)[1].split('End Sub', 1)[0], re.M)
        self.assertEqual(first, ['Inputs', 'Fund_List', 'Asset_Allocation', 'Tax_Tables', 'Inputs', 'Engine_State'])
        helpers = {(sheet, helper.replace('$', '')) for sheet in blocks(self.view)
                   for helper in engine_candidate.formula_parts(self.view, sheet)}
        graph, controls = order.precedents(self.view), order.market_controls(self.view)
        reports, _ = order.report_precedents(self.view)
        self.assertEqual((order.unresolved(graph, first), order.unresolved(controls, first),
                          order.unresolved(reports, first + later)), (set(), set(), set()))
        self.assertEqual(sorted(helpers - set(graph) - set(reports)), [])
        # Only the reports read the notice of the start age, Inputs!B155. The base graph holds every other helper.
        notice = {node for node in helpers if node[0] in order.SHEETS} - set(graph)
        self.assertEqual({node for node, sources in reports.items() if notice & set(sources)} - notice, {('Inputs', 'B155')})
        # A helper never lies on another sheet than the formula that reads it, so no visit is added.
        self.assertEqual([(node, source) for node, sources in {**reports, **graph}.items() for source in sources
                          if source in helpers and source[0] != node[0]], [])


# What each state of the corpus enters. An Inputs address is routed to its entry cell on Plan Inputs.
def states(book: Path) -> dict[str, dict[str, dict[str, object]]]:
    """The states the corpus recalculates: the shipped example, invalid entries, market states and readiness cases."""
    with Workbook(book) as saved:
        record = saved[engine_context.STATE_SHEET]['BB3'].value
        pairs, seed = (saved['Risk_Settings'][address].value for address in ('B29', 'B30'))
    complete = {'Z6': 'complete', 'Z8': record, 'Z10': pairs, 'Z11': seed}
    # Funding_Detail row 20 is the year 2042, which is row 21 of Cash_Flow and Projection.
    shortfall = {'Funding_Detail': {'M20': 1}, 'Cash_Flow': {'O21': 300, 'Q21': 200}}
    # On Medicare in the first plan year, so the plan needs both past returns.
    born_1959 = {'D8': 2026 - 1959, **zero_returns('D', joint=False, opening=2026)}
    found: dict[str, dict[str, dict[str, object]]] = {
        'the shipped example': {},
        # One pasted text for each status cell.
        'current age is text': {'Inputs': {'D8': PASTED}},
        'one-time expense year is text': {'Inputs': {'B75': PASTED}},
        'first Roth year is text': {'Inputs': {'D29': PASTED}},
        'healthcare coverage is text': {'Inputs': {'D101': 1, 'D102': PASTED}},
        'cost basis is text': {'Inputs': {'D51': PASTED}},
        'Medicare filing status is text': {'Inputs': {'D101': 1, 'D10': 36, 'D104': 36, 'D138': PASTED}},
        'mix weights are text': {'Asset_Allocation': {'B24': PASTED, 'B42': PASTED}},
        # A ticker that is not in the list, in each fund row in turn, and one the person entered twice, in the first and the last.
        **{f'fund row {row} is not in the list': {'Asset_Allocation': {f'A{row}': PASTED}} for row in range(6, 16)},
        **{f'fund row {row} is entered twice': {'Asset_Allocation': {f'A{row}': 'OWN'}, 'Fund_List': {'A40': 'OWN', 'A41': 'OWN'}}
           for row in (6, 15)},
        # The scenario selector.
        'selector 4': {'Inputs': {'B4': 4}},
        'selector blank': {'Inputs': {'B4': None}},
        'selector text': {'Inputs': {'B4': PASTED}},
        'second scenario': {'Inputs': {'B4': 2}},
        'third scenario': {'Inputs': {'B4': 3}},
        # Each part of the start age notice.
        'start age after the law': {'Inputs': {'D67': 80}},
        'start age a year before the law': {'Inputs': {'D67': 74}},
        'born in 1959': {'Inputs': born_1959},
        'born in 1959, another start age': {'Inputs': {**born_1959, 'D67': 75}},
        'born in 1959, no year of withdrawals': {'Inputs': {**born_1959, 'D53': 70}},
        # Plans at an edge.
        'no balances': {'Inputs': {'D25': 0, 'D26': 0, 'D27': 0}},
        'no spending': {'Inputs': {'D36': 0, 'D37': 0}},
        'retired in the first year': {'Inputs': {'D10': 35}},
        'joint household with Medicare history': {'Inputs': {'D137': 'Joint', 'D101': 1, 'D10': 36, 'D104': 36, 'D105': 34,
                                                             'D138': 'MFJ', 'D139': 'MFJ', 'D122': 90000, 'D123': 91000,
                                                             'D140': 2025, 'D141': 2026}},
        # What the run record says, with the plan current.
        'run running': {'Risk_Data': {'Z6': 'running'}},
        'run cancelled': {'Risk_Data': {'Z6': 'cancelled'}},
        'run failed': {'Risk_Data': {'Z6': 'failed'}},
        'run complete with no rows': {'Risk_Data': complete},
        'run of other assumptions': {'Risk_Data': {**complete, 'Z8': 'native-risk-v6|other'}},
        'run of another seed': {'Risk_Data': {**complete, 'Z11': seed + 1}},
        'run record in part': {'Risk_Data': {'Z9': 'Updated'}},
        'another market schema': {'Risk_Data': {'Z2': 'another-schema'}},
        'invalid risk setting': {'Risk_Settings': {'B29': 0}},
        # What the base result says, with the plan current: the ledgers are values, not inputs.
        'unpaid spending and taxes': shortfall,
        'unpaid spending in future dollars': {'Funding_Detail': {'M20': 1}, 'Cash_Flow': {'Q21': 200},
                                              'Summary': {'K18': 'Future dollars'}},
        'unpaid taxes under a cent': {'Funding_Detail': {'M20': 1}, 'Cash_Flow': {'O21': 0.004}},
        'a year the funding check flags': {'Checks': {'J20': 'Check'}},
        'a stored plan of one year': {engine_context.STATE_SHEET: {'B8': 1},
                                      'Checks': {f'J{row}': None for row in range(6, 131)}},
    }
    for case in readiness.CASES:
        found[f'readiness: {case[0]}'] = readiness.case_entries(book, case)[1]
    return found


class Corpus(unittest.TestCase):
    """L4's assumptions in Calc: over the corpus, each split cell shows what its formula of before shows."""

    @classmethod
    def setUpClass(cls) -> None:
        """Take the fresh build; recalculating copies of it needs Calc."""
        if not parity.calc_required():
            raise unittest.SkipTest('The corpus recalculates the build: it requires ENGINE_PARITY_REQUIRE_CALC=1')

    def test_split_shows_what_the_unsplit_formula_shows(self) -> None:
        """In each state, twin and split cell agree in type and value, and every one of them changes somewhere."""
        book = fresh_risk_fixture.fresh_risk_workbook()
        corpus = states(book)
        self.assertEqual(len(corpus), 54)
        with TemporaryDirectory(prefix='phase-6-') as folder:
            work = Path(folder)
            twins = twinned(book, work / ('twinned' + book.suffix))
            self.assertEqual(sorted(twins), sorted(FROZEN))
            entered = []
            for number, changes in enumerate(corpus.values()):
                entered.append(work / f'state-{number:02d}{book.suffix}')
                prepare_xlsx(work / ('twinned' + book.suffix), entered[-1], changes)
            self.assertEqual(STATES_TIMEOUT, max(60, -(-(EXPECTED_STATES_SECONDS * 255) // 1000) * 10))
            started = time.monotonic()
            results = recalculate_all(entered, work, parity.SOFFICE or 'soffice', STATES_TIMEOUT)
            print(f'{len(entered)} states recalculated in {time.monotonic() - started:.0f} s '
                  f'(limit {STATES_TIMEOUT} s, expected on a quiet Mac: {EXPECTED_STATES_SECONDS} s)')
            shown = {name: compared(result, twins) for name, result in zip(corpus, results, strict=True)}
            with FormulaView(book) as view:
                helpers = {sheet: [reference.replace('$', '') for reference in engine_candidate.formula_parts(view, sheet)]
                           for sheet in blocks(view)}
            errors = {name: helper_errors(result, helpers) for name, result in zip(corpus, results, strict=True)}
        differing = [f'{name}: {sheet}!{address} shows {own!r}, the formula of before {twin!r}'
                     for name, cells in shown.items() for (sheet, address), (own, twin) in cells.items() if own != twin]
        comparisons = sum(map(len, shown.values()))
        print(f'corpus: {len(shown)} states, {comparisons} comparisons, {len(differing)} differing')
        # A helper is calculated in every state, so it can hold an error its owner never reads. Not a
        # failure: the owner agrees with its twin below. The counts are printed and held so that they are seen.
        print(f'helper cells that hold an error: {sum(map(len, errors.values()))} in {sum(1 for found in errors.values() if found)} '
              f'of {len(errors)} states')
        by_sheet = {name: dict(Counter(cell.split('!')[0] for cell in found)) for name, found in errors.items() if found}
        for name, counts in by_sheet.items():
            print(f'  {name}: {sum(counts.values())} (' + ', '.join(f'{sheet} {count}' for sheet, count in counts.items()) + ')')
        self.assertEqual(errors['the shipped example'], [])
        # Where they are: an entry that is text leaves errors in the helpers of the checks that read it, and
        # a scenario selector that is not 1, 2 or 3 in those of every check that reads the selected scenario,
        # on Engine_State as on Inputs.
        # Since unit K9-7 the active state, Inputs!B136, is an error in the selector states, and so is the one
        # helper of the tax check that reads it before anything else (Inputs!L194): 35 on Inputs, where 34.
        # With cp4-l1a1 Inputs!B142 names lower rows of Plan Inputs, is 27 characters shorter and needs one helper
        # fewer, one that held an error in those states: 34 on Inputs again.
        # The start age notice (task cp5-h7-a) is blank in these states, and seven of its eight helpers hold an error. The
        # task also moved a cut of Inputs!B71: 42 on Inputs with a wrong selector, 17 where 10 with a text as the current age.
        # Inputs!B125 is shorter since task cp5-c1, and one helper fewer holds an error with a wrong selector: 41.
        # Since cp5-h5b the past-return checks count a condition that is an error as a missing entry, inside the helper. So fewer
        # of their helpers hold one: with a wrong selector 34 on Inputs and 10 on Engine_State, and 14 on Inputs with that text.
        # Since cp5-h1-2 three helpers of Summary!B58 read the benefits and claim ages of the selected scenario.
        # Since the funds the core checks, Inputs!B71, need two helpers fewer, and one of those held an error: 33 on Inputs.
        selector = {'Inputs': 33, 'Summary': 3, 'Engine_State': 10}
        self.assertEqual(by_sheet, {'current age is text': {'Inputs': 14, 'Engine_State': 10},
                                    'first Roth year is text': {'Inputs': 2}, 'healthcare coverage is text': {'Inputs': 2},
                                    'selector 4': selector, 'selector blank': selector, 'selector text': selector})
        for key in FROZEN:
            values = Counter(shown[name][key][0] for name in shown)
            print(f'  {key[0]}!{key[1]}: {len(values)} results: ' + '; '.join(f'{value!r} x{count}' for (_, value), count in values.most_common()))
            self.assertGreaterEqual(len(values), 2, key)
        self.assertEqual(differing, [])
        self.assertEqual(comparisons, 54 * len(FROZEN))
        self.assertEqual({key: value for key, (_, value) in ((key, pair[0]) for key, pair in shown['the shipped example'].items())}, SHOWN)
        notice = {name: shown[name]['Inputs', 'B155'][0][1] for name in shown}
        self.assertEqual({name: text for name, text in notice.items() if text}, {
            'start age after the law': 'You entered RMD start age 80. The law gives 75 for you (born 1991). '
                                       'This plan skips required withdrawals in 2066-2070.',
            'start age a year before the law': 'You entered RMD start age 74. The law gives 75 for you (born 1991). '
                                               'This plan starts withdrawals 1 year early.',
            'born in 1959': 'Your RMD start age is an estimate. Final IRS rules do not yet cover people born in 1959. '
                            'This plan uses 73, from 2032.',
            'born in 1959, another start age': 'You entered RMD start age 75. The law gives 73 for you (born 1959). '
                                               'The 73 is an estimate: final IRS rules do not yet cover 1959. '
                                               'This plan skips required withdrawals in 2032-2033.'})
        # A fund row shows its own problem, and a row below it the first one above.
        for name, problem in {**{f'fund row {row} is not in the list': (row, f'{PASTED} is not in Fund_List. Check its spelling and capital letters.')
                                 for row in range(6, 16)},
                              **{f'fund row {row} is entered twice': (row, 'OWN is entered twice in Your own funds. Rename one.')
                                 for row in (6, 15)}}.items():
            self.assertEqual({row: shown[name]['Asset_Allocation', f'AP{row}'][0][1] for row in range(6, 16)},
                             {row: problem[1] if row >= problem[0] else None for row in range(6, 16)}, name)
        # The states reach what they are for: each market sentence, the unpaid amount and the checks.
        market = {name: shown[name]['Summary', 'B31'][0][1] for name in shown}
        self.assertEqual({name: market[name] for name in ('run running', 'run cancelled', 'run failed', 'run complete with no rows',
                                                            'run of other assumptions', 'run of another seed', 'run record in part',
                                                            'invalid risk setting', 'a stored plan of one year')},
                         {'run running': 'Market risk is running. Wait for the completed run.',
                          'run cancelled': 'Run cancelled. Choose Run market risk to try again.',
                          'run failed': 'Run failed. Review the message on Risk Settings.',
                          'run complete with no rows': 'The risk run is incomplete. Run it again.',
                          'run of other assumptions': 'Risk results are out of date. Run market risk to update them.',
                          'run of another seed': 'Risk results are out of date. Run market risk to update them.',
                          'run record in part': 'The risk run is incomplete. Run it again.',
                          'invalid risk setting': 'Risk results are unavailable. Review the plan and risk assumptions.',
                          'a stored plan of one year': 'Extend the plan on Plan Inputs to run market risk.'})
        unpaid = {name: shown[name]['Summary', 'B9'][0][1] for name in shown}
        self.assertEqual((unpaid['unpaid taxes under a cent'], unpaid['a year the funding check flags']),
                         ('Less than $0.01 in taxes goes unpaid in that year.', 'Review the year flagged on Checks.'))
        self.assertRegex(unpaid['unpaid spending and taxes'], r'^\$[0-9,.]+ in spending and taxes goes unpaid in that year\.$')
        self.assertEqual(unpaid['unpaid spending in future dollars'], '$200.00 in spending goes unpaid in that year.')
        self.assertEqual(shown['another market schema']['Summary', 'B100'][0][1], 'These tests require the macro-enabled workbook release.')
        self.assertEqual(shown['a year the funding check flags']['Summary', 'B69'][0][1],
                         'Resolve the plan item on page 1 to see funding results.')


class CompletedRun(unittest.TestCase):
    """L6 on a completed 1,000-pair run of the build: the run is current, and the 17 show what they showed."""

    @classmethod
    def setUpClass(cls) -> None:
        """Take the completed run of the fresh build."""
        if not parity.calc_required():
            raise unittest.SkipTest('The completed run requires ENGINE_PARITY_REQUIRE_CALC=1')

    def test_market_sentences(self) -> None:
        """Recalculated with twins, the completed run stays current, and goes out of date when its seed changes."""
        completed = fresh_risk_fixture.fresh_risk_run()
        with Workbook(completed) as book:
            run, seed = book['Risk_Data']['BB2'].value, book['Risk_Settings']['B30'].value
            saved = {key: book[key[0]][key[1]].value for key in FROZEN}
            self.assertEqual((book['Risk_Data']['Z1'].value, book['Risk_Data']['Z6'].value), ('current', 'complete'))
        sentences = {('Summary', 'B31'): f'Risk results are current. Run {run} • Conditional on these assumptions.',
                     ('Summary', 'B69'): 'Three fixed-spending paths near the 10th, 50th and 90th percentiles of ending '
                                         'balances in today’s dollars.',
                     ('Summary', 'B100'): 'Each test uses fixed spending. Unpaid costs are in today’s dollars.',
                     ('Risk Results', 'B3'): f'Scenario Example plan • Through age 95 • Run {run}'}
        self.assertRegex(run, r'^\d{4}-\d\d-\d\d \d\d:\d\d$')
        self.assertEqual(saved, {**SHOWN, **sentences})
        with TemporaryDirectory(prefix='phase-6-') as folder:
            work = Path(folder)
            # The result rows keep a set height in the workbook itself since the closeout (test_engine_cutover
            # holds it); before that this test set one in its copy, since laying those rows out took Calc minutes.
            twins = twinned(completed, work / 'twinned.xlsx')
            prepare_xlsx(work / 'twinned.xlsx', work / 'completed.xlsx', {})
            # The same run after its seed is changed, which shows that the copies are calculated and not read.
            prepare_xlsx(work / 'twinned.xlsx', work / 'changed.xlsx', {'Risk_Settings': {'B30': seed + 1}})
            started = time.monotonic()
            result, changed = recalculate_all([work / 'completed.xlsx', work / 'changed.xlsx'], work,
                                              parity.SOFFICE or 'soffice', fresh_risk_fixture.RUN_TIMEOUT)
            print(f'completed run: two copies recalculated in {time.monotonic() - started:.0f} s')
            shown, later = compared(result, twins), compared(changed, twins)
            with Workbook(result) as book, Workbook(changed) as other:
                self.assertEqual((book['Risk_Data']['Z1'].value, book['Risk_Data']['Z5'].value), ('current', 'current'))
                self.assertEqual((other['Risk_Data']['Z1'].value, other['Risk_Data']['Z5'].value), ('stale', 'incomplete'))
        self.assertEqual({key: pair for key, pair in {**shown, **{(*key, 'changed'): pair for key, pair in later.items()}}.items()
                          if pair[0] != pair[1]}, {})
        self.assertEqual({key: own[1] for key, (own, _) in shown.items()}, saved)
        self.assertEqual({key: own[1] for key, (own, _) in later.items() if own[1] != saved[key]},
                         {('Summary', 'B31'): 'Risk results are out of date. Run market risk to update them.',
                          ('Summary', 'B69'): 'Risk results are out of date. Run market risk to update them.',
                          ('Summary', 'B100'): 'Risk results are out of date. Run market risk to update them.',
                          ('Risk Results', 'B3'): 'Risk results are out of date. Run market risk to update them.'})


if __name__ == '__main__':
    unittest.main()
