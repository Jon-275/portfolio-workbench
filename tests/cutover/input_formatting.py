"""Retain C0 formatting targets and check the active plan on the visible editor."""
from __future__ import annotations

from lxml import etree
from openpyxl.utils import cols_from_range

from workbook_formulas import FormulaView, X


def _targets(areas: str) -> set[str]:
    """Expand each address once so an overlap cannot conceal a missing field."""
    targets = [ref for area in areas.split() for col in cols_from_range(area) for ref in col]
    if not targets or len(targets) != len(set(targets)):
        raise ValueError('Empty or repeated formatting target.')
    return set(targets)


def check_editor(rules: list[dict], editable: set[str]) -> dict[int, dict]:
    """Check Excel relative anchoring and precedence against actual editable fields."""
    required = {f'{col}{row}' for col in 'DEF' for row in (12, 14, 15)}
    if len(rules) != 2:
        raise ValueError('Expected the required warning and active plan highlight.')
    warning, active = sorted(rules, key=lambda r: r['priority'])
    if (warning['priority'] >= active['priority'] or warning['color'] != 'FFFAE7E3'
            or warning['formula'] != 'AND($B$4=COLUMN()-3,ISBLANK(D12))'
            or not warning['areas'].startswith('D12:') or _targets(warning['areas']) != required):
        raise ValueError('Required warnings must follow each blank in the active plan.')
    targets = _targets(active['areas'])
    if (targets != editable or not required <= targets or active['color'] != 'FFDCEAF5'
            or active['formula'] != '$B$4=COLUMN()-3'):
        raise ValueError('The active fill must cover every editable scenario field exactly once.')
    # Both expressions now have the same absolute selector and relative column.
    return {index: dict(active=sorted(ref for ref in targets if ref[0] == col),
                        warnings=sorted(ref for ref in required if ref[0] == col))
            for index, col in enumerate('DEF', 1)}


def inventory(view: FormulaView, *, baseline: bool = False) -> dict:
    """Retain the old empty rule at C0. Require a visible warning in the new workbook."""
    def xml(part: str) -> etree._Element:
        """Read actual sheet, protection and style metadata from the package."""
        return etree.fromstring(view.archive.read(part))

    visibility = {s.get('name'): s.get('state', 'visible') for s in xml('xl/workbook.xml').iter(X + 'sheet')}
    styles = xml('xl/styles.xml')
    formats = styles.find(X + 'cellXfs')
    fills = styles.find(X + 'dxfs')
    rules: dict[str, list[dict]] = {}
    editable = set()
    for name in ('Plan Inputs', 'Inputs'):
        sheet = xml(view.parts[name])
        rules[name] = []
        for block in sheet.findall(X + 'conditionalFormatting'):
            for rule in block.findall(X + 'cfRule'):
                fill = fills[int(rule.get('dxfId'))].find('.//' + X + 'bgColor')
                expressions = rule.findall(X + 'formula')
                if rule.get('type') != 'expression' or len(expressions) != 1:
                    raise ValueError(f'Unexpected input formatting on {name}.')
                rules[name].append(dict(areas=block.get('sqref', ''), priority=int(rule.get('priority')),
                                        formula=expressions[0].text, color=fill.get('rgb') if fill is not None else None))
        if name == 'Plan Inputs':
            for cell in sheet.iter(X + 'c'):
                ref = cell.get('r')
                protection = formats[int(cell.get('s', '0'))].find(X + 'protection')
                if ref[0] in 'DEF' and protection is not None and protection.get('locked') == '0':
                    if cell.find(X + 'f') is not None:
                        raise ValueError(f'Editable formula at {ref}.')
                    editable.add(ref)
    report = dict(rules=rules, editable=sorted(editable), visibility={name: visibility[name] for name in rules})
    if baseline:
        return report
    if visibility['Plan Inputs'] != 'visible' or visibility['Inputs'] == 'visible':
        raise ValueError('Expose only the ordered editor.')
    if any(rule['areas'] != 'A3' or rule['formula'] != 'NOT(Engine_BaseStatus="current")'
           for rule in rules['Inputs']):
        raise ValueError('Unexpected conditional formatting on a hidden input relay.')
    scenarios = check_editor(rules['Plan Inputs'], editable)
    if any(len(item['active']) != 109 for item in scenarios.values()):
        raise ValueError('Expected 109 editable fields per scenario.')
    return dict(report, scenarios=scenarios)
