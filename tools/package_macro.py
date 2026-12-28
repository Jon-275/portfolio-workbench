"""Build the workbook's VBA project from the reviewed text of the engine modules."""

from argparse import ArgumentParser
from collections.abc import Mapping, Sequence
from os import link
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree
from pyopenvba import ExcelFile
from pyopenvba.cfb import CFB
from pyopenvba.vba import decompress

from vba_declarations import audit_vba_declarations
from vba_lint import lint_module, lint_project
import vba_modules
from vba_modules import VbaModule
from xlsx_values import X, sheet_parts
from vba_installation import MACRO_TYPE, WORKBOOK_TYPE


MFS_DIAGNOSTIC_SHEETS = {'mfs diagnostic', 'mfs inputs', 'mfs returns', 'mfs audit'}
MFS_DIAGNOSTIC_MARKER = '_mfs_diagnostic_v1'


def _reject_mfs_diagnostic(book: etree._Element) -> None:
    """Keep the separate-return source workbook out of the package."""
    sheets = {sheet.get('name', '').casefold() for sheet in book.findall('{*}sheets/{*}sheet')}
    markers = {name.get('name', '').casefold() for name in book.findall('{*}definedNames/{*}definedName')}
    if MFS_DIAGNOSTIC_SHEETS.intersection(sheets) or MFS_DIAGNOSTIC_MARKER in markers:
        raise ValueError('The one-year MFS diagnostic cannot take the PortfolioWorkbench macros.')


def audit_project_metadata(payload: bytes, module_names: set[str], *, excel_saved: bool = False) -> None:
    """Check the build's project layout and local-profile text in its binary records."""
    project = CFB.from_bytes(payload)
    streams = set(project.list_streams_at(('VBA',)))
    required = module_names | {'dir', '_VBA_PROJECT'}
    extras = streams - required
    if (set(project.list_storages_at()) != {'VBA'}
            or set(project.list_streams_at()) != {'PROJECT', 'PROJECTwm'}
            or project.list_storages_at(('VBA',))
            or not required <= streams
            or any(not excel_saved or not re.fullmatch(r'__SRP_[0-9a-f]+', name) for name in extras)):
        raise ValueError('The source-built VBA project contains unexpected records.')
    # The directory is compressed. Excel also stores library paths as UTF-16.
    directory = decompress(project.get_stream_at(('VBA',), 'dir'))
    for record in (payload, directory):
        for location in ('/users/', '/home/', '\\users\\', 'macintosh hd:users:'):
            for encoding in ('ascii', 'utf-16le', 'utf-16be'):
                if location.encode(encoding) in record.lower():
                    raise ValueError('The VBA project contains a local profile path.')


def _engine_sources(engine: Sequence[VbaModule]) -> dict[str, str]:
    """Read the engine sources and require each to carry its own module name."""
    sources = vba_modules.sources(engine)
    for name, source in sources.items():
        if source.splitlines()[:1] != [f'Attribute VB_Name = "{name}"']:
            raise ValueError(f'Engine module {name} must start with its own Attribute VB_Name line.')
    return sources


def _findings_text(findings: Sequence[object]) -> str:
    """Count the findings and show the first few in an error message."""
    shown = '; '.join(str(finding) for finding in findings[:5])
    return f'{len(findings)} findings: {shown}' + ('; ...' if len(findings) > 5 else '')


def _audit_modules(path: str | Path, document_modules: set[str], expected: Mapping[str, str],
                   *, engine: Sequence[VbaModule] = ()) -> None:
    """Check each reviewed VBA module against its own source, and all empty Excel document modules.

    `expected` maps each standard module to its source text. `engine` lists the expected
    modules that are engine modules: each must also pass the port-rule lint, and all
    packaged modules together must pass the project checks.
    """
    with ExcelFile(path) as workbook:
        modules = workbook.vba_modules()
        if (set(modules) != document_modules | expected.keys() or document_modules & expected.keys()
                or workbook.forms()):
            raise ValueError('The VBA project contains unexpected modules or forms.')
        embedded = {name: modules.pop(name) for name in expected}
        for name, source in expected.items():
            if embedded[name].splitlines() != source.splitlines():
                raise ValueError(f'The embedded module {name} differs from its source.')
            audit_vba_declarations(embedded[name])
        for module in engine:
            if findings := lint_module(module, embedded[module.name]):
                raise ValueError(f'Engine module {module.name} breaks the VBA port rules. {_findings_text(findings)}')
        if engine:
            if findings := lint_project(embedded):
                raise ValueError(f'The VBA modules cannot be packaged together. {_findings_text(findings)}')
        for source in modules.values():
            if any(line.strip() and not line.startswith('Attribute VB_') for line in source.splitlines()):
                raise ValueError('Unexpected code in a workbook or worksheet module.')
        refs = workbook.references()
        if {ref.name for ref in refs} != {'Office', 'stdole'} or len(refs) != 2:
            raise ValueError('Unexpected library reference in the VBA project.')
        for ref in refs:
            location = (ref.libid + ref.libid_secondary).replace('\\', '/').lower()
            if '/users/' in location or '/home/' in location or '@' in location:
                raise ValueError('A VBA reference contains a local profile path.')


def _vba_codenames(archive: ZipFile) -> dict[str, str]:
    """Read the workbook and worksheet code names linked to the VBA document modules."""
    book = etree.fromstring(archive.read('xl/workbook.xml'))
    properties = book.find(X + 'workbookPr')
    if properties is None or properties.get('codeName') != 'ThisWorkbook':
        raise ValueError('The workbook has an unexpected VBA workbook codename.')
    sheets = book.find(X + 'sheets')
    parts = sheet_parts(archive)
    if sheets is None or not len(sheets) or len(parts) != len(sheets):
        raise ValueError('The approved workbook must have one VBA link for each calculation sheet.')
    codenames = {'': 'ThisWorkbook'}
    for position, (name, part) in enumerate(parts.items(), 1):
        with archive.open(part) as stream:
            children = etree.iterparse(stream, events=('start',), tag=X + 'sheetPr',
                                       resolve_entities=False, load_dtd=False, no_network=True)
            node = next(children, (None, None))[1]
        codename = node.get('codeName') if node is not None else None
        if codename != f'Sheet{position}':
            raise ValueError(f'The workbook lost the VBA document link for {name}.')
        codenames[name] = codename
    return codenames


ENGINE_SHEET = 'Engine_State'


def verify_engine_candidate(path: str | Path, *, excel_saved: bool = False) -> None:
    """Require the engine candidate's project: the engine modules, each equal to its source, and nothing else.

    Any other standard module is refused, and a workbook without the ``Engine_State`` sheet is
    not an engine workbook. ``excel_saved`` admits the compiled copies that Excel adds to the project
    when it saves; the modules are held to their sources as before.
    """
    engine_sources = _engine_sources(vba_modules.ENGINE)
    with ZipFile(path) as archive:
        book = etree.fromstring(archive.read('xl/workbook.xml'))
        _reject_mfs_diagnostic(book)
        if book.find(f"{{*}}sheets/{{*}}sheet[@name='{ENGINE_SHEET}']") is None:
            raise ValueError(f'The engine candidate must have its {ENGINE_SHEET} sheet.')
        document_modules = set(_vba_codenames(archive).values())
        audit_project_metadata(archive.read('xl/vbaProject.bin'), document_modules | set(engine_sources),
                               excel_saved=excel_saved)
    _audit_modules(path, document_modules, engine_sources, engine=vba_modules.ENGINE)


def package_engine_candidate(source: str | Path, destination: str | Path) -> None:
    """Package the engine workbook: the engine modules only, with no harness module."""
    source, destination = Path(source), Path(destination)
    if source.suffix.lower() != '.xlsx' or destination.suffix.lower() != '.xlsm':
        raise ValueError('Use an .xlsx calculation workbook and a new .xlsm destination.')
    if destination.exists():
        raise FileExistsError(destination)
    with ZipFile(source) as original:
        _reject_mfs_diagnostic(etree.fromstring(original.read('xl/workbook.xml')))
    destination.parent.mkdir(parents=True, exist_ok=True)
    with TemporaryDirectory(dir=destination.parent) as directory:
        build = Path(directory) / 'portfolioworkbench-model.xlsm'
        with ZipFile(source) as original, ZipFile(build, 'x', ZIP_DEFLATED, compresslevel=5) as output:
            if 'xl/vbaProject.bin' in original.namelist():
                raise ValueError('Expected a calculation workbook without an embedded project.')
            for part in original.namelist():
                content = original.read(part)
                if part == '[Content_Types].xml':
                    root = etree.fromstring(content)
                    main = root.find("{*}Override[@PartName='/xl/workbook.xml']")
                    if main is None or main.get('ContentType') != WORKBOOK_TYPE:
                        raise ValueError('Expected an ordinary Excel workbook.')
                    main.set('ContentType', MACRO_TYPE)
                    content = etree.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)
                output.writestr(part, content)
        with ExcelFile(build) as workbook:
            project = workbook.add_vba_project()
            for name, text in _engine_sources(vba_modules.ENGINE).items():
                project.add_module(name, text.replace('\n', '\r\n'))
            workbook.save()
        verify_engine_candidate(build)
        link(build, destination)


if __name__ == '__main__':
    parser = ArgumentParser(description=__doc__)
    parser.add_argument('source', type=Path)
    parser.add_argument('destination', type=Path)
    args = parser.parse_args()
    package_engine_candidate(args.source, args.destination)
