"""Use the workbook's shared design for the market settings and the saved market result sheets."""
from lxml import etree as E
from openpyxl.utils.cell import get_column_letter as L,column_index_from_string as C
from report_layout import X,_columns,_rows,_merges,_stripe,_link
from native_risk import TRIAL
from native_capture import ASSUMPTION_STYLE,COLUMN_STYLES,LAST,SIGNATURE_COLUMN,StyleKey
import native_results
import native_funding_paths


def _column_styles(root: E._Element, styles: dict[StyleKey, str], overrides: dict[int, StyleKey]) -> None:
    """Give each column its number format, money unless listed."""
    for column in root.find(X+'cols'):
        number=int(column.get('min'))
        column.set('style',styles[overrides.get(number,'report_money')])


def apply(name: str, root: E._Element, styles: dict[StyleKey, str], numbers: dict[str, int], active_fill: int) -> None:
    """Lay out one market sheet: widths, merges, row heights, stripes and frozen panes."""
    if name==native_results.SHEET:
        widths=[20]*C('BN')
        for address,width in {'A':11,'B':10,'K':29,'Z':28,'AA':38,'AB':30,'AD':4,'AE':4,
                              'AF':14,'BA':34,'BB':32,'BC':4,'BD':4,'BE':4,'BF':4,'BG':4,'BH':4}.items():
            widths[C(address)-1]=width
        for number in range(C('S'),C('Y')+1):widths[number-1]=4
        _columns(root,widths)
        _merges(root,['A1:I1','A2:I2','A3:C3','D3:E3','F3:G3','H3:I3',
                      'K1:Q1','K20:R20','AF1:AZ1','AA4:AD4'])
        for block in root.findall(X+'conditionalFormatting'):root.remove(block)
        for area,key in (('A5:I130','$A5'),('K5:Q17','$K5'),('K23:R29','$K23'),
                         ('AF5:AZ7','$AF5'),('BI5:BN130','$A5')):
            _stripe(root,area,key,active_fill+2)
        _rows(root,4,21,{1:33,2:30,3:24,4:70,20:30,22:60})
        # The annual source tables use conditional formatting, so rows after
        # the selected end age remain blank and unshaded.
        links=root.find(X+'hyperlinks')
        for link in links:
            if link.get('ref')=='F3':link.set('location',TRIAL+'!A1')
        return
    if name=='Risk_Settings':
        merged=root.find(X+'mergeCells')
        areas=[item.get('ref') for item in merged] if merged is not None else []
        for row in (28,38,39,40,42,43,44):
            area=f'A{row}:C{row}'
            if area not in areas:areas.append(area)
        _merges(root,areas)
        _rows(root,44,24,{1:33,2:36,4:35,13:36,28:29,38:29,39:36,40:36,42:29,43:29,44:55})
        return
    if name==native_funding_paths.SHEET:
        _columns(root,[15,12,12,10,18,*([21]*(native_funding_paths.FIELD_COUNT-3)),*([4]*(C('AS')-native_funding_paths.FIELD_COUNT-3)),27])
        _merges(root,['A1:O1','A2:O2','A3:O3'])
        _rows(root,5,22,{1:33,2:30,3:34,5:70})
        _stripe(root,f'A6:{L(native_funding_paths.FIELD_COUNT+2)}{5+3*126}','$A6',active_fill+2)
        _link(root,{'AS1':'Summary!B3','AS2':TRIAL+'!A1'})
        view=root.find(f'{X}sheetViews/{X}sheetView')
        for item in view.findall(X+'pane')+view.findall(X+'selection'):view.remove(item)
        E.SubElement(view,X+'pane',xSplit='4',ySplit='5',topLeftCell='E6',activePane='bottomRight',state='frozen')
        E.SubElement(view,X+'selection',pane='bottomRight',activeCell='E6',sqref='E6')
        return
    if name==native_funding_paths.DATA_SHEET:
        _columns(root,[12,28,14,*([20]*(native_funding_paths.SIGNATURE_COLUMN-3))])
        _column_styles(root,styles,{1:'whole',2:ASSUMPTION_STYLE,3:'whole',
                                   native_funding_paths.SIGNATURE_COLUMN:ASSUMPTION_STYLE})
        for elapsed in range(126):
            for offset,(_,_,unit) in enumerate(native_funding_paths.FIELDS):
                if unit=='money':continue
                root.find(X+'cols')[3+elapsed*native_funding_paths.FIELD_COUNT+offset].set(
                    'style',styles['decimal' if unit=='index' else 'whole'])
        _merges(root,['A1:L1','A2:L2','A3:L3'])
        _rows(root,10,22,{1:33,2:36,6:85,7:26})
        _stripe(root,f'A8:{native_funding_paths.SIGNATURE}10','$A8',active_fill+2)
        view=root.find(f'{X}sheetViews/{X}sheetView')
        for item in view.findall(X+'pane')+view.findall(X+'selection'):view.remove(item)
        E.SubElement(view,X+'pane',ySplit='7',topLeftCell='A8',activePane='bottomLeft',state='frozen')
        E.SubElement(view,X+'selection',pane='bottomLeft',activeCell='A8',sqref='A8')
        return
    if name!=TRIAL:return
    # The staging sheet of the market identity block takes no layout: the engine build drops it.
    view=root.find(f'{X}sheetViews/{X}sheetView')
    for item in view.findall(X+'pane')+view.findall(X+'selection'):view.remove(item)
    E.SubElement(view,X+'pane',ySplit='7',topLeftCell='A8',activePane='bottomLeft',state='frozen')
    E.SubElement(view,X+'selection',pane='bottomLeft',activeCell='A8',sqref='A8')
    _columns(root,[12,28,*([20]*SIGNATURE_COLUMN)])
    _rows(root,7,22,{1:32,2:36,4:32,6:85,7:30})
    # Every result row keeps the sheet's default height, set on the row. A completed run stores its assumption
    # record, some 15,000 characters, twice in each of these rows, and Calc lays out the text
    # of a row with no set height to choose one when it opens the file: 971 seconds on a Mac for the 2,033 rows.
    _rows(root,LAST,16,{},first=8)
    # The packager stated the sheet's range before these rows were added: it ends at the last result row now.
    size=root.find(X+'dimension')
    size.set('ref',f"{size.get('ref').rstrip('0123456789')}{LAST}")
    _merges(root,['A1:L1','A2:L2','A3:L3','A4:L4'])
    _stripe(root,f'A8:{L(SIGNATURE_COLUMN)}{LAST}',
            'IF($A8>0,$A8,"")',active_fill+2)
    _column_styles(root,styles,COLUMN_STYLES)
