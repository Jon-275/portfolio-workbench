"""Read and write the files used to compare native workbook results."""
from hashlib import file_digest
import json
from pathlib import Path
import re
from typing import Any

from pyopenvba import ExcelFile


VBA_LITERAL = re.compile(r'("(?:[^"]|"")*")')
EXCEL_SHEET_BASE = re.compile(r'Attribute VB_Base = "0\{000208(?:19|20)-0000-0000-C000-000000000046\}"')
LIBRARY_ID = re.compile(r'\{[0-9a-f-]+\}#[^#]+', re.IGNORECASE)


def digest(path: Path) -> str:
    """Hash exact artifact bytes."""
    with path.open('rb') as stream:
        return file_digest(stream, 'sha256').hexdigest()


def read_json(path: Path) -> dict[str, Any]:
    """Read a manifest object."""
    value = json.loads(path.read_text(encoding='utf-8'))
    if not isinstance(value, dict):
        raise ValueError(f'{path.name} must contain a JSON object.')
    return value


def write_json(path: Path, value: dict[str, Any]) -> None:
    """Write a new manifest without overwriting an existing record."""
    with path.open('x', encoding='utf-8') as stream:
        stream.write(json.dumps(value, indent=2, sort_keys=True, allow_nan=False) + '\n')


def vba_identity(path: Path) -> tuple[dict[str, tuple[str, ...]], tuple[tuple[str, str], ...]]:
    """Read executable source and stable library IDs across native Excel saves."""
    with ExcelFile(path) as workbook:
        if workbook.forms():
            raise ValueError('The benchmark runner must not contain VBA forms.')
        libraries = []
        for reference in workbook.references():
            library_id = LIBRARY_ID.search(reference.libid)
            if library_id is None:
                raise ValueError('The benchmark runner has an unsupported VBA library reference.')
            libraries.append((reference.name.casefold(), library_id[0].casefold()))
        modules = {}
        for name, source in workbook.vba_modules().items():
            lines = source.splitlines()
            if (re.fullmatch(r'Sheet[0-9]+', name)
                    and all(not line.strip() or line.startswith('Attribute VB_') for line in lines)):
                # Desktop Excel can substitute the default host class for an empty sheet module.
                lines = [line for line in lines if not EXCEL_SHEET_BASE.fullmatch(line)]
            # Excel can recase identifiers on save. String literals retain their exact text.
            modules[name] = tuple(''.join(part if index % 2 else part.casefold()
                                          for index, part in enumerate(VBA_LITERAL.split(line))) for line in lines)
    return modules, tuple(sorted(libraries))
