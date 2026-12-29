"""Static pre-run C0 support cells. Reject this population after the market migration."""
from collections import Counter
from hashlib import sha256
import json
import re

from openpyxl.formula.tokenizer import Tokenizer, TokenizerError

from workbook_formulas import FormulaView, area, column_letter, split_reference


# c0-bodies-guarded/current-01/catalog.json (canonical digest 921c4bb8577b2650f76b16d70783e6090c01a367b32a3f5aef419e1bc9f19404)
# projected onto purpose, formula and depends. Cache and style are separate package observations.
CATALOG_SHA256 = '1ef86830de8ea7bd91659267ff522e5a205ace8e8947b467050f3f58b914af98'
NAMES = {
    'Engine_Banner': 'Engine_State!$B$3', 'Engine_BaseStatus': 'Engine_State!$B$2',
    'Engine_ConversionBanner': 'Engine_State!$B$102', 'Engine_ConversionStatus': 'Engine_State!$B$101',
    'Engine_FirstAge': 'Engine_State!$B$9', 'Engine_LiveMarketContext': 'Engine_State!$BB$3',
    'Engine_MarketStatus': 'Risk_Data!$Z$1', 'Engine_Out_MarketIDs': 'Risk_Trials!$A$8:$A$2040',
    'Engine_Out_MarketTrials': 'Risk_Trials!$B$8:$JZ$2040',
}
FUNCTIONS = frozenset('IF MIN AND COUNTIF MAX INDEX SUM TODAY SUMPRODUCT INT ISNUMBER IFERROR '
                      'COUNTA EXACT ISTEXT LEFT SIGN OR COUNT MATCH'.split())
ABSOLUTE = r'\$[A-Z]{1,3}\$[1-9][0-9]*'


def _positions() -> dict[str, dict[str, str]]:
    """Define the entire permitted population independently of the workbook under review."""
    positions = {sheet: {'B1': 'base status banner'} for sheet in (
        'Projection', 'Cash_Flow', 'Roth_Access', 'Healthcare', 'Checks', 'Year_Policy', 'Funding_Detail')}
    positions['Conversion Detail'] = {'A2': 'comparison status and costs caption',
                                      'D3': 'retirement selection guidance'}
    positions['Path_Ledger'] = {'E3': 'committed path code', 'H3': 'view validity',
                                'A4': 'view guidance', 'K4': 'path count limit'}
    trials = {f'{column_letter(i)}7': 'trial result template' for i in range(1, 287)}
    trials.update(A7='trial selector template', B7='trial start signature',
                  AB7='trial date template', JZ7='trial end signature')
    for row in range(8, 1008):
        trials[f'KA{row}'] = 'financial ordering'
        trials[f'KB{row}'] = 'rank tie key'
    paths = {f'{column_letter(i)}7': 'funding audit template' for i in range(2, 4793)}
    paths.update(B7='funding start signature', C7='trial completion template', GBH7='funding end signature')
    positions['Risk_Trials'] = trials
    positions['Funding_Path_Data'] = paths
    return positions


POSITIONS = _positions()


def dependencies(view: FormulaView, sheet: str, formula: str) -> list[str]:
    """Resolve direct references, retaining both endpoints and full INDEX source rectangles."""
    found = set()
    tokens = Tokenizer('=' + formula).items
    for index, token in enumerate(tokens):
        if token.subtype == 'ERROR':
            raise ValueError(f'Formula error {token.value}')
        if token.type == 'FUNC' and token.subtype == 'OPEN':
            # The tokenizer folds the start of a range like $A$7:INDEX(...) into the function.
            prefix, colon, function = token.value[:-1].rpartition(':')
            if function not in FUNCTIONS:
                raise ValueError(f'Unexpected ledger function {function}')
            if colon:
                if not (function == 'INDEX' and re.fullmatch(ABSOLUTE, prefix)
                        and index + 2 < len(tokens) and tokens[index + 1].subtype == 'RANGE'
                        and re.fullmatch(re.escape(prefix) + ':' + ABSOLUTE, tokens[index + 1].value)
                        and tokens[index + 2].value == ','):
                    raise ValueError(f'Unbound INDEX prefix {prefix}')
                found.add(f'{sheet}!{prefix.replace("$", "")}')
        if token.subtype != 'RANGE':
            continue
        ref = token.value
        if ref in NAMES:
            if (sheet, ref) in view.local_names or view.names.get(ref) != NAMES[ref]:
                raise ValueError(f'Unexpected binding for {ref}')
            ref = NAMES[ref]
        owner, address = split_reference(ref, sheet)
        plain = address.replace('$', '')
        if owner not in view.sheetnames or not re.fullmatch(r'[A-Z]{1,3}[1-9]\d*(?::[A-Z]{1,3}[1-9]\d*)?', plain):
            raise ValueError(f'Unsupported ledger dependency {ref}')
        area(ref, sheet)  # Reject off-sheet and reversed bounds.
        found.add(f'{owner}!{plain}')
    return sorted(found)


def inventory(view: FormulaView) -> dict:
    """Admit exactly the reviewed 7,090 C0 support formulas and resolved direct dependencies."""
    catalog = {}
    prefixes = 0
    for sheet, positions in POSITIONS.items():
        formulas = {address: cell.formula for address, cell in view.sheet(sheet).items()
                    if cell.formula is not None}
        if formulas.keys() != positions.keys():
            raise ValueError(f'{sheet} support formulas missing {sorted(positions.keys() - formulas.keys())}, '
                             f'unexpected {sorted(formulas.keys() - positions.keys())}')
        for address, formula in formulas.items():
            label = f'{sheet}!{address}'
            try:
                depends = dependencies(view, sheet, formula)
            except (ValueError, TokenizerError, IndexError) as error:
                raise ValueError(f'{label} invalid support formula: {error}') from error
            catalog[label] = dict(formula=formula, purpose=positions[address], depends=depends)
            prefixes += formula.count(':INDEX(')
    digest = sha256(json.dumps(catalog, sort_keys=True, separators=(',', ':')).encode()).hexdigest()
    if digest != CATALOG_SHA256 or len(catalog) != 7090 or prefixes != 8001:
        raise ValueError(f'C0 support formula catalog drift ({digest}, {len(catalog)} cells, {prefixes} prefixes)')
    counts = Counter(item['purpose'] for item in catalog.values())
    return dict(formula_count=len(catalog), total_by_purpose=dict(counts), index_prefixes=prefixes,
                catalog_sha256=digest, catalog=catalog)
