"""Excel for Mac session and file operations shared by the workbook drivers."""
from pathlib import Path
import platform
import plistlib
import re
from shutil import copyfileobj, rmtree
from subprocess import check_output, run
from tempfile import mkdtemp
from typing import Any


# Excel for Mac is sandboxed: opening a file outside its own container asks for file access
# for every new path, while its own Documents folder never asks.
EXCEL_DOCUMENTS = Path.home() / 'Library' / 'Containers' / 'com.microsoft.Excel' / 'Data' / 'Documents'
RUNS = 'financial-model-runs'


class MacExcel:
    """Send fixed operations to the exact workbook via the native object model."""

    def pid(self) -> str | None:
        """Return the sole Excel process ID or fail when it is ambiguous."""
        found = run(['/usr/bin/pgrep', '-x', 'Microsoft Excel'], capture_output=True, text=True, timeout=5)
        process = found.stdout.strip()
        if found.returncode == 1 and not process:
            return None
        if found.returncode != 0 or not re.fullmatch(r'[1-9][0-9]*', process):
            raise ValueError('Expected at most one Microsoft Excel process.')
        return process

    def environment(self, bundle: Path, machine: str, channel: str) -> dict[str, Any]:
        """Record the installed build and configured session metadata for the current session."""
        with (bundle / 'Contents' / 'Info.plist').open('rb') as stream:
            app = plistlib.load(stream)
        if app.get('CFBundleIdentifier') != 'com.microsoft.Excel':
            raise ValueError('The open API did not identify the Microsoft Excel application bundle.')
        version, build = (check_output(['/usr/bin/sw_vers', option], text=True).strip()
                          for option in ('-productVersion', '-buildVersion'))
        return {'platform': 'mac', 'excel_bitness': 64, 'excel_build': app['CFBundleVersion'],
                'excel_channel': channel, 'os_build': f'macOS {version} ({build})',
                'architecture': platform.machine(), 'machine': machine,
                'distribution': 'local engine workbook',
                'macro_policy': 'existing Excel automation security', 'timing_method': 'synchronous CalculateMarket dispatch through return'}


def excel_working_copy(name: str) -> Path:
    """Return a path in a new folder inside Excel's container for the one workbook Excel opens."""
    runs = EXCEL_DOCUMENTS / RUNS
    runs.mkdir(parents=True, exist_ok=True)
    return Path(mkdtemp(prefix='session-', dir=runs)).resolve(strict=True) / name


def discard_working_copy(working: Path) -> None:
    """Remove a finished working copy's folder, and only a folder this harness made."""
    folder = working.parent
    if folder.parent != (EXCEL_DOCUMENTS / RUNS).resolve() or not folder.name.startswith('session-'):
        raise ValueError("Only a harness session folder in Excel's container can be removed.")
    rmtree(folder)


def copy_new(source: Path, destination: Path) -> None:
    """Copy without overwriting an existing input, capture, or session."""
    with source.open('rb') as original, destination.open('xb') as copy:
        copyfileobj(original, copy)


def same_process(excel: MacExcel, pid: str) -> None:
    """Require every native operation to stay in the original cold Excel process."""
    if excel.pid() != pid:
        raise ValueError('The workbook session changed Excel processes.')
