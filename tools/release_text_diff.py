"""Verify the two release text edits against the stamped source without executing it."""
import ast
import re


_DIGEST = re.compile(r'[0-9a-f]{64}')
_CATALOG_RECEIPT = ast.dump(ast.parse(
    'ReleaseWorkbookReceipt(False, state_catalog_preflight=True)', mode='eval').body)
_ENGINE_RECEIPT = ast.dump(ast.parse("EngineReleaseReceipt('v1.9.0')", mode='eval').body)
# The engine release before this one keeps its own receipt under its own digest.
_PUBLISHED = {'90dc581e2d9555e710aea30e059aa4d196000fc6e449caa623fd59d9289b6b12': ast.dump(ast.parse(
    "EngineReleaseReceipt('v1.8.0')", mode='eval').body)}
_RELEASE = re.compile(
    r'^## (?:v?1\.9\.0|\[v?1\.9\.0\])(?: - \d{4}-\d{2}-\d{2})?[ \t]*\r?$',
    re.MULTILINE)
_BOUNDARY = re.compile(r'^ {0,3}#{1,2}(?:[ \t]|\r?$)', re.MULTILINE)


def _registry(data: bytes, engine_digest: str | None = None
              ) -> tuple[set[str], int, str, bytes, bytes]:
    """Extract literal approvals, the surrounding syntax and the exact external bytes."""
    source = data.decode('utf-8')
    try:
        module = ast.parse(source)
    except (SyntaxError, RecursionError) as error:
        raise ValueError('Cannot parse release_workbook.py') from error
    matches = [(index, item) for index, item in enumerate(module.body)
               if isinstance(item, ast.Assign)
               and any(isinstance(t, ast.Name) and t.id == 'APPROVED_WORKBOOKS'
                       for t in item.targets)]
    if len(matches) != 1:
        raise ValueError('Expected one APPROVED_WORKBOOKS assignment')
    index, assignment = matches[0]
    registry = assignment.value
    if len(assignment.targets) != 1 or not isinstance(registry, ast.Dict):
        raise ValueError('APPROVED_WORKBOOKS must be a standalone literal dictionary')
    digests = set()
    for key, receipt in zip(registry.keys, registry.values, strict=True):
        if not (isinstance(key, ast.Constant) and isinstance(key.value, str)
                and _DIGEST.fullmatch(key.value)
                and ast.get_source_segment(source, key) in {repr(key.value), f'"{key.value}"'}):
            raise ValueError('Expected a literal workbook SHA-256')
        expected = _ENGINE_RECEIPT if key.value == engine_digest else _PUBLISHED.get(key.value, _CATALOG_RECEIPT)
        if key.value in digests or ast.dump(receipt) != expected:
            raise ValueError('Duplicate workbook or unexpected release receipt')
        digests.add(key.value)
    del module.body[index]
    # AST columns are byte offsets in the UTF-8 source. Preserve comments and whitespace too.
    lines = data.splitlines(keepends=True)
    start = sum(map(len, lines[:registry.lineno - 1])) + registry.col_offset
    end = sum(map(len, lines[:registry.end_lineno - 1])) + registry.end_col_offset
    return digests, index, ast.dump(module), data[:start], data[end:]


def validate_approval(before: bytes, after: bytes, digest: str) -> None:
    """Require exactly one new v1.9.0 engine receipt for the qualified workbook."""
    if not isinstance(digest, str) or not _DIGEST.fullmatch(digest):
        raise ValueError('Expected a lowercase workbook SHA-256')
    old, *original = _registry(before)
    new, *edited = _registry(after, digest)
    if original != edited:
        raise ValueError('Change outside APPROVED_WORKBOOKS in release_workbook.py')
    if digest in old or new != old | {digest}:
        raise ValueError('Only the qualified workbook may be added to APPROVED_WORKBOOKS')


def validate_changelog(before: bytes, after: bytes) -> None:
    """Remove the new 1.9.0 section and require the original changelog byte for byte."""
    old = before.decode('utf-8')
    new = after.decode('utf-8')
    headings = list(_RELEASE.finditer(new))
    if len(headings) != 1 or _RELEASE.search(old) or '\0' in new:
        raise ValueError('Expected one new 1.9.0 changelog section')
    heading = headings[0]
    following = _BOUNDARY.search(new, heading.end())
    end = following.start() if following else len(new)
    if not new[heading.end():end].strip():
        raise ValueError('Missing 1.9.0 release notes')
    prefix, suffix = new[:heading.start()], new[end:]
    # An appended section may introduce a separating newline after the final old line.
    if old != prefix + suffix and not (
            not suffix and prefix in (old + '\n', old + '\r\n')):
        raise ValueError('Change outside the 1.9.0 changelog section')
