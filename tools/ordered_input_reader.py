"""Read the active literals at the visible positions of the workbook's own layout version."""

from collections.abc import Iterator
from dataclasses import dataclass

from openpyxl.cell.read_only import EmptyCell, ReadOnlyCell
from openpyxl.utils.cell import coordinate_from_string, get_column_letter
from openpyxl.workbook.workbook import Workbook
from openpyxl.worksheet._read_only import ReadOnlyWorksheet

from fund_layout import MIX_NAMES
import input_order


@dataclass(frozen=True)
class Age:
    """The age a birth year gives in the opening year, read as an entered number."""

    value: int | float
    data_type: str = 'n'


@dataclass(frozen=True)
class MixChoice:
    """The number of the mix a person chose by name, read as an entered number."""

    value: int
    data_type: str = 'n'


Cell = ReadOnlyCell | EmptyCell | Age | MixChoice


class OrderedInputs:
    """Expose verified editor entries at their logical model addresses."""

    def __init__(self, model: ReadOnlyWorksheet, editor: ReadOnlyWorksheet, version: str) -> None:
        """Read the editor once and confirm the model uses every entry of this layout version."""
        self.model = model
        self.entries: dict[str, Cell] = {}
        entries = input_order.LAYOUTS[version]
        # The visible address of each logical one, to name a wrong entry as a person sees it.
        self.places = entries
        visible = self._cells(editor, rows=max(coordinate_from_string(target)[1] for target in entries.values()), columns=6)
        canonical = self._cells(model, rows=max(coordinate_from_string(source)[1] for source in entries), columns=6)
        for source, target in entries.items():
            link = canonical.get(source)
            if link is None or link.value != input_order.relay(source, version):
                raise ValueError(f'The calculation link to {target} has changed.')
            self.entries[source] = visible[target]
        # The visible address and cell of each birth year. The entry at its logical address is the age.
        self.birth_years = {source: (entries[source], self.entries[source]) for source in input_order.BIRTH_YEARS[version]}
        opening = self.entries['B130']
        for source, (_, cell) in self.birth_years.items():
            if cell.data_type == opening.data_type == 'n':
                age = input_order.age_or_birth_year(cell.value, opening.value)
                if isinstance(age, (int, float)):
                    self.entries[source] = Age(age)
        for source in input_order.MIX_CHOICES[version]:
            name = self.entries[source].value
            if isinstance(name, str) and name in MIX_NAMES:
                self.entries[source] = MixChoice(MIX_NAMES.index(name) + 1)

    @staticmethod
    def _cells(sheet: ReadOnlyWorksheet, *, rows: int, columns: int) -> dict[str, Cell]:
        """Index by row and column so blank input cells still have addresses."""
        return {
            f'{get_column_letter(column)}{row}': cell
            for row, values in enumerate(sheet.iter_rows(min_row=1, max_row=rows, max_col=columns), 1)
            for column, cell in enumerate(values, 1)
        }

    def __getitem__(self, address: str) -> Cell:
        """Read a literal from the editable sheet or the unchanged model cell."""
        if address in self.entries:
            return self.entries[address]
        return self.model[address]

    def iter_rows(self, *, min_row: int, max_row: int, max_col: int) -> Iterator[tuple[Cell, ...]]:
        """Walk canonical rows, substituting their corresponding editable entries."""
        for row, values in enumerate(
            self.model.iter_rows(min_row=min_row, max_row=max_row, max_col=max_col), min_row,
        ):
            yield tuple(
                self.entries.get(f'{get_column_letter(column)}{row}', cell)
                for column, cell in enumerate(values, 1)
            )


class OrderedInputWorkbook:
    """Provide the logical Inputs sheet to the independent scenario reader."""

    def __init__(self, workbook: Workbook) -> None:
        """Require the marker of a known layout before admitting an ordered workbook."""
        self.workbook = workbook
        self.sheetnames = workbook.sheetnames
        model = workbook['Inputs']
        self.version = model[input_order.MARKER].value
        if self.version not in input_order.LAYOUTS:
            raise ValueError('Missing the ordered input layout version.')
        self.inputs = OrderedInputs(model, workbook[input_order.SHEET], self.version)

    def __getitem__(self, sheet: str) -> ReadOnlyWorksheet | OrderedInputs:
        """Resolve canonical Inputs and delegate other workbook sheets."""
        return self.inputs if sheet == 'Inputs' else self.workbook[sheet]
