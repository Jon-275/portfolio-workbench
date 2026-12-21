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
            {'Engine_LiveContext': 'Engine_State!$B$13:$G$13', 'Engine_BaseContext': 'Engine_State!$B$14:$G$14'},
            closure, 6, 992)

    def test_typed_context_extends_the_base_without_changing_it(self) -> None:
        """The comparison gets an append-only copy of the base identity. Base and market stay independent."""
        import conversion_context

        layout = conversion_context.extend(self.layout)
        self.assertEqual((layout.chunks, layout.segments, layout.closure), (6, 992, self.layout.closure))
        self.assertEqual(self.layout.cells, {'B1': 'test', 'B13': '=B1', 'H16': 'market'})
        self.assertEqual({k: layout.cells[k] for k in self.layout.cells}, self.layout.cells)
        self.assertEqual({k: v for k, v in layout.names.items() if k not in self.layout.names}, {
            'Engine_ConversionStatus': 'Engine_State!$B$101',
            'Engine_ConversionBanner': 'Engine_State!$B$102',
            'Engine_ConversionLiveContext': 'Engine_State!$B$104:$H$104',
            'Engine_ConversionContext': 'Engine_State!$B$105:$H$105',
            'Engine_Out_Conversion_Detail': "'Conversion Detail'!$A$5:$V$59",
        })
        for col, address in zip('BCD', ('B5', 'B21', 'B36'), strict=True):
            formula = layout.cells[f'{col}103']
            self.assertEqual(formula, '=' + base.segment_formula(base.ref('Income_Targeting', address)))
            self.assertIn('SIGN(', formula)
            self.assertIn(address, layout.cells['B102'])
        self.assertLessEqual(max(len(s) - 1 for s in layout.cells.values() if isinstance(s, str)), base.MAX_FORMULA)
        for col in 'BCDEFG':
            self.assertEqual(layout.cells[f'{col}104'], f'=${col}$13')
        self.assertEqual(layout.cells['H104'], '=$B$103&$C$103&$D$103')
        for col in 'BCDEFGH':
            self.assertIsNone(layout.cells.get(f'{col}105'))
        root = etree.fromstring(candidate.state_sheet(layout))
        self.assertEqual(root.find(".//" + candidate.x('c') + "[@r='B101']/" + candidate.x('f')).text,
                         layout.cells['B101'][1:])
        status = layout.cells['B101']
        order = ['"invalid"', '"none"', 'Engine_BaseStatus<>"current"', 'EXACT(', '"stale"', '"current"']
        positions = [status.index(token) for token in order[:-1]] + [status.rindex(order[-1])]
        self.assertEqual(positions, sorted(positions))
        self.assertIn('SUMPRODUCT(--EXACT(Engine_ConversionLiveContext,Engine_ConversionContext))<>7', status)

    def test_an_alias_a_reserved_destination_or_a_changed_base_shape_refuses(self) -> None:
        """The writer must not clear a row claimed by another feature."""
        import conversion_context

        for layout in (
            replace(self.layout, names={**self.layout.names, 'engine_conversionSTATUS': 'Engine_State!$B$2'}),
            replace(self.layout, cells={**self.layout.cells, 'H105': '=1'}),
            replace(self.layout, cells={**self.layout.cells, 'C103': None}),
            replace(self.layout, chunks=7),
            replace(self.layout, names={**self.layout.names, 'Engine_LiveContext': 'Engine_State!$B$14:$G$14'}),
        ):
            with self.assertRaises(ValueError):
                conversion_context.extend(layout)


class ComparisonBlock(unittest.TestCase):
    def test_no_store_mutation_or_stored_context_name_in_the_excel_reader(self) -> None:
        """The reader may use only the current base and three independent inputs."""
        module = sources(ENGINE)['EngineCompare']
        self.assertEqual([m.kind for m in ENGINE if m.name == 'EngineCompare'], ['excel'])
        for token in ('EngineCompare_Read', 'EngineCompare_Block', 'EngineCompare_Destination',
                      'EngineCompare_RequireCurrent', 'EngineCompare_Stored', 'EngineSheetRead_RequireChunks',
                      'EngineSheetRead_Matches', 'EngineWriter_Number', 'EngineConversion_Run', '.RefersTo',
                      'EngineSheetRead_Owns', '$A$5:$V$59', '$B$104:$H$104', '$B$105:$H$105'):
            self.assertIn(token, module)
        for token in ('EngineInputs_', 'EngineKernel_Project', 'EnginePlan_Load', 'Engine_ConversionContext',
                      'Application.', '.Calculate', 'DoEvents', 'IsNumeric('):
            self.assertNotIn(token, module)
        for kind in ('BLANK', 'TEXT', 'NUMBER', 'FLAG'):
            self.assertIn('ENGINE_CELL_' + kind, module)
        self.assertLess(module.index('EngineConversion_Run'), module.index('ledgers(8) = block'))
        for word in ('Funded', 'Cash shortfall', 'Request not fully funded', 'Check funding calculation'):
            self.assertIn('"' + word + '"', module)
