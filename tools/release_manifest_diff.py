"""Constrain the manifest delta between the stamped build and the v1.8 release."""

from hashlib import sha256
import json
from typing import Any

from build_site import DOWNLOAD_SOURCES, MAC_FIELDS, read_manifest


def _unique(fields: list[tuple[str, Any]]) -> dict[str, Any]:
    """Reject duplicate keys before either version can conceal a field change."""
    result = {}
    for name, value in fields:
        if name in result:
            raise ValueError(f'Duplicate release manifest field {name}')
        result[name] = value
    return result


def _document(raw: bytes) -> dict[str, Any]:
    """Apply the same version, commit, evidence and digest checks used by the site."""
    read_manifest(raw)
    return json.loads(raw, object_pairs_hook=_unique)


def validate_manifest(before: bytes, after: bytes, digest: str, artifacts: dict[str, bytes]) -> None:
    """Reconstruct the permitted changes from the prior manifest and final repository bytes."""
    expected = _document(before)
    actual = _document(after)
    if actual['version'] != 'v1.8.0':
        raise ValueError('Expected version v1.8.0 in site/release-manifest.json')
    for key in ('version', 'source_commit', 'guides_revision'):
        expected[key] = actual[key]

    old_evidence = expected['compatibility']['mac']['evidence']
    new_evidence = actual['compatibility']['mac']['evidence']
    for key in (*MAC_FIELDS, 'reconciled_runs', 'total_runs'):
        old_evidence[key] = new_evidence[key]

    workbook = 'portfolioworkbench-model.xlsm'
    if actual['downloads'][workbook] != digest:
        raise ValueError(f'SHA-256 mismatch for {DOWNLOAD_SOURCES[workbook]}')
    expected['downloads'][workbook] = digest

    # LICENSE.txt and social-preview.png stay pinned to their earlier bytes.
    pdf = 'retirement-plan-example.pdf'
    for name in (pdf, 'input-decisions.png', 'market-risk.png', 'summary.png'):
        group = 'downloads' if name == pdf else 'previews'
        path = DOWNLOAD_SOURCES[pdf] if name == pdf else f'docs/images/{name}'
        data = artifacts.get(path)
        if not isinstance(data, bytes) or sha256(data).hexdigest() != actual[group][name]:
            raise ValueError(f'Missing artifact or SHA-256 mismatch for {path}')
        expected[group][name] = actual[group][name]

    if json.dumps(expected, sort_keys=True, allow_nan=False) != json.dumps(actual, sort_keys=True, allow_nan=False):
        raise ValueError('Undocumented change in site/release-manifest.json')
