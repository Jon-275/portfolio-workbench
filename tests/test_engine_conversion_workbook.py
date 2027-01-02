"""The isolated K8b context, reader and 55-by-22 conversion result contract."""

from __future__ import annotations

from dataclasses import replace
import unittest

from lxml import etree

import engine_candidate as candidate
import engine_context as base
from vba_modules import ENGINE, sources


class ComparisonContext(unittest.TestCase):
    def setUp(self) -> None:
        """Keep base identity, cell positions and closure fixed across the comparison addition."""
        closure = base.Closure((), frozenset(), (), (), {}, {})
        self.layout = base.StateLayout({'B1': 'test', 'B13': '=B1', 'H16': 'market'},
            {'Engine_LiveContext': 'Engine_State!$B$13:$I$13', 'Engine_BaseContext': 'Engine_State!$B$14:$I$14'},
            closure, 8, 992)

    def test_typed_context_extends_the_base_without_changing_it(self) -> None:
        """The comparison gets an append-only copy of the base identity. Base and market stay independent."""
        import conversion_context

        layout = conversion_context.extend(self.layout)
        self.assertEqual((layout.chunks, layout.segments, layout.closure), (8, 992, self.layout.closure))
        self.assertEqual(self.layout.cells, {'B1': 'test', 'B13': '=B1', 'H16': 'market'})
        self.assertEqual({k: layout.cells[k] for k in self.layout.cells}, self.layout.cells)
        self.assertEqual({k: v for k, v in layout.names.items() if k not in self.layout.names}, {
            'Engine_ConversionStatus': 'Engine_State!$B$101',
            'Engine_ConversionBanner': 'Engine_State!$B$102',
            'Engine_ConversionLiveContext': 'Engine_State!$B$104:$J$104',
            'Engine_ConversionContext': 'Engine_State!$B$105:$J$105',
            'Engine_Out_Conversion_Detail': "'Conversion Detail'!$A$5:$V$59",
        })
        for col, address in zip('BCD', ('B5', 'B21', 'B36'), strict=True):
            formula = layout.cells[f'{col}103']
            self.assertEqual(formula, '=' + base.segment_formula(base.ref('Income_Targeting', address)))
            self.assertIn('SIGN(', formula)
            self.assertIn(address, layout.cells['B102'])
        self.assertLessEqual(max(len(s) - 1 for s in layout.cells.values() if isinstance(s, str)), base.MAX_FORMULA)
        for col in 'BCDEFGHI':
            self.assertEqual(layout.cells[f'{col}104'], f'=${col}$13')
        self.assertEqual(layout.cells['J104'], '=$B$103&$C$103&$D$103')
        for col in 'BCDEFGHIJ':
            self.assertIsNone(layout.cells.get(f'{col}105'))
        root = etree.fromstring(candidate.state_sheet(layout))
        self.assertEqual(root.find(".//" + candidate.x('c') + "[@r='B101']/" + candidate.x('f')).text,
                         layout.cells['B101'][1:])
        status = layout.cells['B101']
        order = ['"invalid"', '"none"', 'Engine_BaseStatus<>"current"', 'EXACT(', '"stale"', '"current"']
        positions = [status.index(token) for token in order[:-1]] + [status.rindex(order[-1])]
        self.assertEqual(positions, sorted(positions))
        self.assertIn('SUMPRODUCT(--EXACT(Engine_ConversionLiveContext,Engine_ConversionContext))<>9', status)

    def test_an_alias_a_reserved_destination_or_a_changed_base_shape_refuses(self) -> None:
        """The writer must not clear a row claimed by another feature."""
        import conversion_context

        for layout in (
            replace(self.layout, names={**self.layout.names, 'engine_conversionSTATUS': 'Engine_State!$B$2'}),
            replace(self.layout, cells={**self.layout.cells, 'J105': '=1'}),
            replace(self.layout, cells={**self.layout.cells, 'C103': None}),
            replace(self.layout, chunks=7),
            replace(self.layout, names={**self.layout.names, 'Engine_LiveContext': 'Engine_State!$B$14:$G$14'}),
        ):
            with self.assertRaises(ValueError):
                conversion_context.extend(layout)


class ComparisonBlock(unittest.TestCase):
    def test_the_runner_can_stop_between_rows_without_exposing_a_partial_block(self) -> None:
        """Both callers run the same setup, single step and finalization with only the product yielding."""
        modules = sources(ENGINE)
        kernel = modules['EngineConversion']
        self.assertNotRegex(kernel, r'(?i)EngineRunner_|EngineCompare_|DoEvents|Application[.]|ThisWorkbook')
        product = modules['EngineCompare'].split('Public Function EngineCompare_Block(', 1)[1].split('End Function')[0]
        pure = kernel.split('Public Sub EngineConversion_Run(', 1)[1].split('End Sub')[0]
        for caller in (product, pure):
            for operation in ('EngineConversion_Prepare', 'EngineConversion_PriceRow', 'EngineConversion_Finish'):
                self.assertEqual(caller.count(operation), 1)
            self.assertLess(caller.index('EngineConversion_Prepare'), caller.index('For r = 1 To gridCount'))
            self.assertLess(caller.index('For r = 1 To gridCount'), caller.index('EngineConversion_PriceRow'))
            self.assertLess(caller.index('EngineConversion_PriceRow'), caller.index('Next r'))
            self.assertLess(caller.index('Next r'), caller.index('EngineConversion_Finish'))
        self.assertEqual(modules['EngineCompare'].count('EngineRunner_CompareCheckpoint'), 1)
        self.assertLess(product.index('ledgers(8) = Empty'), product.index('EngineConversion_Prepare'))
        self.assertLess(product.index('EngineConversion_PriceRow'), product.index('EngineRunner_CompareCheckpoint r'))
        self.assertLess(product.index('EngineRunner_CompareCheckpoint r'), product.index('EngineConversion_RequireOpening'))
        self.assertLess(product.index('EngineConversion_RequireOpening'), product.index('Next r'))
        self.assertLess(product.index('EngineConversion_Finish'), product.index('ledgers(8) = block'))
        self.assertEqual(product.count('ledgers(8) ='), 2)
        self.assertNotIn('On Error Resume Next', product)
        for output in ('results', 'present', 'costs'):
            self.assertLess(pure.index('Erase ' + output), pure.index('EngineConversion_Prepare'))
            self.assertLess(pure.index('EngineConversion_Finish'), pure.index(output + ' = '))

    def test_base_invalidation_is_detected_after_the_last_yield_too(self) -> None:
        kernel = sources(ENGINE)['EngineConversion']
        guard = kernel.split('Public Sub EngineConversion_RequireOpening(', 1)[1].split('End Sub')[0]
        self.assertIn('EngineKernel_ConversionOpening', guard)
        self.assertIn('question(j) <>', guard)
        self.assertIn('active(j) <>', guard)
        setup = kernel.split('Public Function EngineConversion_Prepare(', 1)[1].split('End Function')[0]
        self.assertIn('request, CV_CUSTOM', setup)
        self.assertIn('UBound(requests) + 1', setup)
        row = kernel.split('Public Sub EngineConversion_PriceRow(', 1)[1].split('End Sub')[0]
        self.assertIn('requests(r - 1), r, cvRows, flags, stats', row)
        self.assertLess(row.index('EngineConversion_SolveOne'), row.index('Derive r'))
        self.assertNotIn('CV_CUSTOM', row)

    def test_no_store_mutation_or_stored_context_name_in_the_excel_reader(self) -> None:
        """The reader may use only the current base and three independent inputs."""
        module = sources(ENGINE)['EngineCompare']
        self.assertEqual([m.kind for m in ENGINE if m.name == 'EngineCompare'], ['excel'])
        for token in ('EngineCompare_Read', 'EngineCompare_Block', 'EngineCompare_Destination',
                      'EngineCompare_RequireCurrent', 'EngineCompare_Stored', 'EngineSheetRead_RequireChunks',
                      'EngineSheetRead_Matches', 'EngineWriter_Number', 'EngineConversion_Prepare', '.RefersTo',
                      'EngineSheetRead_Owns', '$A$5:$V$59', '$B$104:$J$104', '$B$105:$J$105'):
            self.assertIn(token, module)
        for token in ('EngineInputs_', 'EngineKernel_Project', 'EnginePlan_Load', 'Engine_ConversionContext',
                      'Application.', '.Calculate', 'DoEvents', 'IsNumeric('):
            self.assertNotIn(token, module)
        for kind in ('BLANK', 'TEXT', 'NUMBER', 'FLAG'):
            self.assertIn('ENGINE_CELL_' + kind, module)
        self.assertLess(module.index('EngineConversion_Prepare'), module.index('ledgers(8) = block'))
        for word in ('Funded', 'Cash shortfall', 'Request not fully funded', 'Check funding calculation'):
            self.assertIn('"' + word + '"', module)


class ComparisonLayout(unittest.TestCase):
    """Only the candidate loses its trial formulas. Leave the draft, input cells and navigation alone."""

    @staticmethod
    def sheet(detail: bool) -> etree._Element:
        """A protected, styled workbook sheet with cached formula values and an existing row stripe."""
        x = candidate.x
        root = etree.Element(x('worksheet'))
        etree.SubElement(root, x('dimension'), ref='A1:V55' if detail else 'A1:H41')
        data = etree.SubElement(root, x('sheetData'))
        for r in range(1, 56 if detail else 42):
            row = etree.SubElement(data, x('row'), r=str(r))
            for col in 'ABCDEFGHIJKLMNOPQRSTUV' if detail else 'ABCD':
                addr = f'{col}{r}'
                cell = etree.SubElement(row, x('c'), r=addr, s='7')
                if r < 5:
                    if addr == 'D3' and detail:
                        etree.SubElement(cell, x('f')).text = 'Income_Targeting!$B$6'
                    else:
                        etree.SubElement(cell, x('v')).text = '1'
                else:
                    if detail or addr not in ('B5', 'B21', 'B36'):
                        etree.SubElement(cell, x('f')).text = 'Targeting_Calc!$A$1' if detail or addr == 'C24' else '1'
                    etree.SubElement(cell, x('v')).text = '100'
        etree.SubElement(root, x('sheetProtection'), sheet='1')
        if detail:
            rule = etree.SubElement(root, x('conditionalFormatting'), sqref='A5:V55')
            etree.SubElement(rule, x('cfRule'), type='expression', priority='1', dxfId='2')
        etree.SubElement(root, x('pageMargins'), left='0.5')
        return root

    def test_no_old_prices_hidden_setup_rows_and_a_stale_banner(self) -> None:
        """Preserve the header, filter settings, existing formats and print behavior."""
        import conversion_layout as layout

        report = candidate.CandidateReport()
        report.gated['Conversion Detail'] = ['A5', 'B5']
        detail = self.sheet(True)
        x = candidate.x
        original = {node.get('r'): etree.tostring(node) for node in detail.iter(x('c'))}
        layout.apply(detail, 'Conversion Detail', report)
        self.assertEqual(detail.find(x('dimension')).get('ref'), 'A1:V59')
        self.assertEqual([int(row.get('r')) for row in detail.iter(x('row')) if row.get('hidden') == '1'],
                         [56, 57, 58, 59])
        cells = {node.get('r'): node for node in detail.iter(x('c'))}
        for col in 'ABCDEFGHIJKLMNOPQRSTUV':
            self.assertEqual(etree.tostring(cells[f'{col}4']), original[f'{col}4'])
            for r in range(5, 60):
                self.assertEqual(len(cells[f'{col}{r}']), 0)
                if r < 56:
                    self.assertEqual(cells[f'{col}{r}'].get('s'), '7')
        self.assertEqual(etree.tostring(cells['D3']), original['D3'])
        self.assertIn('Engine_ConversionBanner', cells['A2'].find(x('f')).text)
        rules = sorted(detail.iter(x('cfRule')), key=lambda e: int(e.get('priority')))
        self.assertEqual([rule.get('dxfId') for rule in rules], ['3', '2'])
        self.assertEqual(rules[0].getparent().get('sqref'), 'A5:V59')
        self.assertIn('Engine_ConversionStatus<>"current"', rules[0].find(x('formula')).text)
        self.assertEqual(rules[0].get('stopIfTrue'), '1')
        self.assertNotIn('Conversion Detail', report.gated)
        self.assertEqual(detail.find(x('pageMargins')).get('left'), '0.5')

    def test_no_arithmetic_or_blank_to_zero_on_the_summaries(self) -> None:
        """Every summary and difference comes from a guarded numeric cell written by the engine."""
        import conversion_layout as layout

        view = self.sheet(False)
        x = candidate.x
        cells = {node.get('r'): node for node in view.iter(x('c'))}
        unchanged = {k: etree.tostring(cells[k]) for k in ('B5', 'B6', 'B21', 'B36', 'B38', 'B39', 'B40')}
        layout.apply(view, 'Income_Targeting', candidate.CandidateReport())
        for k, old in unchanged.items():
            self.assertEqual(etree.tostring(cells[k]), old)
        for col, letters in zip('BCD', ('ABCDEF', 'GHIJKL', 'MNOPQR'), strict=True):
            for i, source in enumerate(letters, 24):
                target = cells[f'{col}{i}']
                formula = target.find(x('f')).text
                self.assertIn('Engine_ConversionStatus="current"', formula)
                self.assertIn(f"ISNUMBER('Conversion Detail'!${source}$59)", formula)
                self.assertNotRegex(formula, r'[-+*/]')
                self.assertIsNone(target.find(x('v')))
        for cell, letter in (('B34', 'D'), ('B35', 'E'), ('B37', 'F')):
            self.assertIn(f'${letter}$58', cells[cell].find(x('f')).text)
        self.assertIn('B21', cells['C31'].find(x('f')).text)
        self.assertIn('Engine_ConversionBanner', cells['A2'].find(x('f')).text)
        self.assertNotIn(b'Targeting_Calc', etree.tostring(view))

    def test_reject_an_unexpected_consumer_or_data_outside_the_registered_grid(self) -> None:
        """Removing only some trial formulas is unsafe, as is overwriting an unexpected value."""
        import conversion_layout as layout

        for detail, address in ((False, 'D11'), (True, 'C57')):
            root = self.sheet(detail)
            candidate._set_formula(root, {node.get('r'): node for node in root.iter(candidate.x('c'))},
                                   address, 'Targeting_Calc!B1')
            with self.assertRaises(ValueError):
                layout.apply(root, 'Conversion Detail' if detail else 'Income_Targeting', candidate.CandidateReport())

    def test_stale_number_format_does_not_replace_the_base_grey(self) -> None:
        """Preserve the final grey index used by the base's own conditional formatting pass."""
        import conversion_layout as layout

        x = candidate.x
        raw = ('<styleSheet xmlns="' + candidate.X + '"><dxfs count="3"><dxf/><dxf/><dxf/></dxfs></styleSheet>').encode()
        data = layout.styles(candidate._styles(raw))
        styles = etree.fromstring(data).find(x('dxfs'))
        self.assertEqual(styles.get('count'), '5')
        self.assertEqual(styles[3].find(x('numFmt')).get('formatCode'), ';;;')
        self.assertEqual(styles[-1].find('.//' + x('color')).get('rgb'), 'FF7F7F7F')
        with self.assertRaises(ValueError):
            layout.styles(data)
