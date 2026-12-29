"""Generate the engine version used by the workbook and the Excel modules."""

import re
from pathlib import Path

PRODUCT_VERSION = '1.8.0'


def generated_source(source: str) -> str:
    """Replace exactly one VBA declaration and leave the rest of EngineTypes untouched."""
    declaration = 'Public Const ENGINE_VERSION As String = '
    result, count = re.subn(rf'^{declaration}"[^"\n]*"$', f'{declaration}"{PRODUCT_VERSION}"',
                            source, flags=re.MULTILINE)
    if count != 1:
        raise ValueError('Expected one engine version declaration.')
    return result


if __name__ == '__main__':
    module = Path(__file__).parent / 'vba' / 'engine' / 'EngineTypes.bas'
    module.write_text(generated_source(module.read_text(encoding='ascii')), encoding='ascii')
