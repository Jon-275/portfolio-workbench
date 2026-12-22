"""Synthetic I12 controls for the site handoff. No release evidence is produced."""
from dataclasses import replace
from hashlib import sha256
import json
from unittest import TestCase

import build_site as site


def synthetic_rows(identity: site.MacIdentity) -> list[site.MacRun]:
    """Build the thirteen fictional site comparisons for an isolated test release."""
    cases = ['shipped-base', *(f'{state}-{filing}' for state in ('ca', 'fl', 'tx', 'ks', 'or', 'mo')
                               for filing in ('single', 'joint'))]
    rows = []
    for name in cases:
        sizes = dict(base=52164)
        if name == 'shipped-base':
            sizes.update(comparison_blanks=1210)
        else:
            sizes.update(years=43, pairs=1000, stresses=33, outcomes=2033, histories=3, positions=595820,
                         rank_ids=3, contexts=4073, returns=2033, inflation=2033)
        checks = {}
        for key, count in sizes.items():
            digest = sha256(f'{name}/{key}'.encode()).hexdigest()
            checks[key] = (count, digest, digest)
        rows.append(site.MacRun(name, identity, sha256(name.encode()).hexdigest(), True, checks))
    return rows


def check_site_runs(test: TestCase) -> None:
    """Refuse partial comparisons, changed tapes, mixed builds and duplicate or unordered sessions."""
    mac = dict(date='2026-12-20', architecture='Apple Silicon', chip='Fixture', macos='Fixture',
               excel_build='Fixture', excel_update_channel='unobserved', record='fixture-only')
    doc = dict(schema_version=1, version='v1.8.0', source_commit='1' * 40, guides_revision='2' * 40,
               compatibility=dict(mac=dict(status='supported', label='Mac',
                                           evidence=dict(mac, reconciled_runs=13, total_runs=13)),
                                  windows=dict(status='unverified', label='Windows')),
               downloads={name: 'a' * 64 for name in site.DOWNLOAD_SOURCES},
               previews={name: 'b' * 64 for name in site.PREVIEWS})
    evidence = doc['compatibility']['mac']['evidence']
    for wrong in (1, 12, 14, 13.0, True):
        evidence.update(reconciled_runs=wrong, total_runs=wrong)
        with test.assertRaisesRegex(ValueError, 'run counts'):
            site.read_manifest(json.dumps(doc).encode())
    evidence.update(reconciled_runs=13, total_runs=13)
    identity = site.MacIdentity('3' * 40, '4' * 40, 'a' * 64, 'b' * 64)
    rows = synthetic_rows(identity)
    release = site.MacRelease(doc['source_commit'], doc['guides_revision'], identity, mac, site.mac_run_digest(rows))
    raw = json.dumps(doc).encode()
    test.assertEqual(site.verify_mac_runs(raw, release=release, rows=rows), (13, 13))
    sample = rows[1]
    for changed in (rows[:-1], [rows[0], rows[2], rows[1], *rows[3:]], [rows[0], rows[0], *rows[2:]]):
        with test.assertRaises(ValueError):
            site.verify_mac_runs(raw, release=replace(release, rows_sha256=site.mac_run_digest(changed)), rows=changed)
    for bad in (replace(sample, identity=replace(identity, build_tree='c' * 40)),
                replace(sample, identity=replace(identity, host_sha256='c' * 64)),
                replace(sample, session_sha256=rows[0].session_sha256),
                replace(sample, verified=1),
                replace(sample, comparisons={'base': sample.comparisons['base']}),
                replace(sample, comparisons=dict(sample.comparisons, returns=(2033, 'a' * 64, 'b' * 64))),
                replace(sample, comparisons=dict(sample.comparisons, positions=(595819, 'a' * 64, 'a' * 64)))):
        # Rebind each synthetic row set so the semantic checks must detect the defect.
        changed = [rows[0], bad, *rows[2:]]
        with test.assertRaises(ValueError):
            site.verify_mac_runs(raw, release=replace(release, rows_sha256=site.mac_run_digest(changed)), rows=changed)
    for stale in (replace(release, source_commit='e' * 40), replace(release, guides_revision='d' * 40),
                  replace(release, identity=replace(identity, workbook_sha256='d' * 64)),
                  replace(release, evidence=dict(mac, excel_build='other')), replace(release, rows_sha256='d' * 64)):
        with test.assertRaises(ValueError):
            site.verify_mac_runs(raw, release=stale, rows=rows)
