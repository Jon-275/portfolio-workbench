"""Build the dependency-free GitHub Pages site from tracked release artifacts."""
import argparse
from collections.abc import Sequence
from dataclasses import asdict, dataclass
import hashlib
import json
import os
from pathlib import Path
import re
import shutil
from html.parser import HTMLParser
from urllib.parse import unquote, urlsplit

ROOT = Path(__file__).resolve().parents[1]
DOWNLOAD_SOURCES = {
    "LICENSE.txt": "LICENSE",
    "portfolioworkbench-model.xlsm": "workbook/portfolioworkbench-model.xlsm",
    "retirement-plan-example.pdf": "docs/examples/retirement-plan-example.pdf",
}
PREVIEWS = {"input-decisions.png", "market-risk.png", "social-preview.png", "summary.png"}
GUIDE_REPO = "https://github.com/Jon-275/portfolio-workbench/blob/"
GUIDE_PLACEHOLDER = f"{GUIDE_REPO}main/docs/"


MAC_CASES = ("shipped-base", *(f"{state}-{filing}" for state in ("ca", "fl", "tx", "ks", "or", "mo")
                               for filing in ("single", "joint")))
MAC_FIELDS = ("date", "architecture", "chip", "macos", "excel_build", "excel_update_channel", "record")


@dataclass(frozen=True)
class MacIdentity:
    """The independently checked build, unedited workbook and full qualification host key."""

    build_commit: str
    build_tree: str
    workbook_sha256: str
    host_sha256: str


@dataclass(frozen=True)
class MacRun:
    """One audited session with (population, Excel digest, Python digest) per exact comparison."""

    case: str
    identity: MacIdentity
    session_sha256: str
    verified: bool
    comparisons: dict[str, tuple[int, str, str]]


@dataclass(frozen=True)
class MacRelease:
    """Reviewed release identities, public evidence fields and separately retained audit digest."""

    source_commit: str
    guides_revision: str
    identity: MacIdentity
    evidence: dict[str, str]
    rows_sha256: str


def mac_counts(case: str) -> dict[str, int]:
    """Return what one Mac run must compare, by kind: the base plan for all, the market for the twelve cases."""
    if case == "shipped-base":
        return dict(base=58_968, comparison_blanks=1_210)
    return dict(base=58_968, years=43, pairs=1_000, stresses=33, outcomes=2_033, histories=3, positions=595_820,
                rank_ids=3, contexts=4_073, returns=2_033, inflation=2_033)


def mac_run_digest(rows: Sequence[MacRun]) -> str:
    """Encode the ordered auditor projection consistently for retention outside the manifest."""
    raw = json.dumps([asdict(row) for row in rows], sort_keys=True, separators=(",", ":"), allow_nan=False)
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()


def read_manifest(manifest_bytes: bytes) -> tuple[str, str, dict[str, str], dict[str, str]]:
    """Check public metadata, leaving raw evidence outside the site build.

    From v1.8 the two run counts represent the shipped Excel base plus twelve
    market runs checked against Python by hex. The release auditor must also
    call verify_mac_runs with the independently checked records before staging.
    """
    manifest = json.loads(manifest_bytes)
    if not isinstance(manifest, dict):
        raise ValueError("Invalid release manifest object")
    schema_version = manifest.get("schema_version")
    if type(schema_version) is not int or schema_version != 1:
        raise ValueError("Invalid release manifest schema_version")
    fields = (
        ("version", r"v[0-9]+\.[0-9]+\.[0-9]+"),
        ("source_commit", r"[0-9a-f]{40}"),
        ("guides_revision", r"[0-9a-f]{40}"),
    )
    for field, pattern in fields:
        value = manifest.get(field)
        if not isinstance(value, str) or not re.fullmatch(pattern, value):
            raise ValueError(f"Invalid release manifest {field}")

    compatibility = manifest.get("compatibility")
    if not isinstance(compatibility, dict):
        raise ValueError("Invalid release manifest compatibility")
    for platform, status in (("mac", "supported"), ("windows", "unverified")):
        entry = compatibility.get(platform)
        if not isinstance(entry, dict) or entry.get("status") != status:
            raise ValueError(f"Invalid release manifest compatibility for {platform}")
        label = entry.get("label")
        if not isinstance(label, str) or not label.strip():
            raise ValueError(f"Invalid release manifest compatibility for {platform}")
    evidence = compatibility["mac"].get("evidence")
    if not isinstance(evidence, dict) or any(
        not isinstance(evidence.get(field), str) or not evidence[field].strip() for field in MAC_FIELDS
    ):
        raise ValueError("Invalid release manifest compatibility evidence for Mac")
    reconciled = evidence.get("reconciled_runs")
    total = evidence.get("total_runs")
    if type(reconciled) is not int or type(total) is not int or reconciled <= 0 or reconciled != total:
        raise ValueError("Invalid release manifest compatibility evidence run counts")

    if tuple(map(int, manifest["version"][1:].split("."))) >= (1, 8, 0) and total != len(MAC_CASES):
        raise ValueError("Invalid Mac run counts for the engine release")

    for field, names in (("downloads", set(DOWNLOAD_SOURCES)), ("previews", PREVIEWS)):
        digests = manifest.get(field)
        if not isinstance(digests, dict) or set(digests) != names:
            raise ValueError(f"Invalid release manifest {field}; expected {', '.join(sorted(names))}")
        for name, digest in digests.items():
            if not isinstance(digest, str) or not re.fullmatch(r"[0-9a-f]{64}", digest):
                raise ValueError(f"Invalid SHA-256 in release manifest {field}: {name}")
    return manifest["version"], manifest["guides_revision"], manifest["downloads"], manifest["previews"]


def verify_mac_runs(manifest_bytes: bytes, *, release: MacRelease, rows: Sequence[MacRun]) -> tuple[int, int]:
    """Bind the public counts to the release auditor's ordered, independently checked comparisons.

    The auditor supplies the reviewed identity and row pin separately from the candidate.
    It owns proof of the edit cycles, and of the raw, saved and reopened observations. Excel saves no market tape:
    ``returns`` and ``inflation`` compare the balances and price indexes the tapes lead to.
    This handoff neither creates receipts nor approves publication.
    """
    version, guides, downloads, _ = read_manifest(manifest_bytes)
    doc = json.loads(manifest_bytes)
    public = doc["compatibility"]["mac"]["evidence"]
    if type(release) is not MacRelease or type(release.identity) is not MacIdentity:
        raise ValueError("Missing reviewed Mac release")
    identity = release.identity
    if (tuple(map(int, version[1:].split("."))) < (1, 8, 0)
            or doc["source_commit"] != release.source_commit or guides != release.guides_revision
            or downloads["portfolioworkbench-model.xlsm"] != identity.workbook_sha256
            or release.evidence != {k: public[k] for k in MAC_FIELDS}
            or public["architecture"] != "Apple Silicon"):
        raise ValueError("Manifest does not match the reviewed Mac release")
    for digest, length in ((identity.build_commit, 40), (identity.build_tree, 40), (identity.host_sha256, 64)):
        if type(digest) is not str or len(digest) != length or not re.fullmatch("[0-9a-f]+", digest):
            raise ValueError("Invalid Mac build or host identity")
    if (not isinstance(rows, (tuple, list)) or len(rows) != len(MAC_CASES)
            or any(type(row) is not MacRun for row in rows)):
        raise ValueError("Incomplete Mac audit")
    sessions = set()
    for name, row in zip(MAC_CASES, rows, strict=True):
        if (row.case != name or row.verified is not True or row.identity != identity
                or not isinstance(row.session_sha256, str) or not re.fullmatch("[0-9a-f]{64}", row.session_sha256)
                or row.session_sha256 in sessions):
            raise ValueError(f"Missing, repeated or unverified Mac run for {name}")
        sessions.add(row.session_sha256)
        sizes = mac_counts(name)
        if type(row.comparisons) is not dict or row.comparisons.keys() != sizes.keys():
            raise ValueError(f"Incomplete Mac comparisons for {name}")
        for kind, count in sizes.items():
            item = row.comparisons[kind]
            if (type(item) is not tuple or len(item) != 3 or type(item[0]) is not int or item[0] != count
                    or type(item[1]) is not str or not re.fullmatch("[0-9a-f]{64}", item[1]) or item[1] != item[2]):
                raise ValueError(f"Mac comparison failed for {name} {kind}")
    counts = len(sessions), len(rows)
    if (counts != (public["reconciled_runs"], public["total_runs"])
            or mac_run_digest(rows) != release.rows_sha256):
        raise ValueError("Mac counts or evidence changed since independent review")
    return counts


def checksum_bytes(download_digests: dict[str, str]) -> bytes:
    """Format the public SHA-256 list in stable filename order."""
    return "".join(f"{digest}  {name}\n" for name, digest in sorted(download_digests.items())).encode("ascii")


def verify_digest(path: Path, expected: str) -> None:
    """Reject bytes that differ from the approved release artifact."""
    with path.open("rb") as stream:
        actual = hashlib.file_digest(stream, "sha256").hexdigest()
    if actual != expected:
        raise ValueError(f"SHA-256 mismatch for {path}: expected {expected}, got {actual}")


def build(output: Path) -> None:
    """Build the site after verifying the approved release inputs."""
    output = output.resolve()
    marker = output / ".retirement-planner-site"
    if output.exists() and any(output.iterdir()):
        if not marker.is_file():
            raise ValueError("Choose an empty directory or an existing generated site directory")

    manifest_bytes = (ROOT / "site/release-manifest.json").read_bytes()
    version, guides_revision, download_digests, preview_digests = read_manifest(manifest_bytes)
    artifacts = {
        **{f"downloads/{name}": (ROOT / source, download_digests[name]) for name, source in DOWNLOAD_SOURCES.items()},
        **{f"assets/{name}": (ROOT / "docs/images" / name, digest) for name, digest in preview_digests.items()},
    }
    for source, digest in artifacts.values():
        verify_digest(source, digest)

    if marker.is_file():
        shutil.rmtree(output)
    output.mkdir(parents=True, exist_ok=True)
    marker.touch()
    index = (ROOT / "site/index.html").read_text(encoding="utf-8")
    index = index.replace("{{release_tag}}", version).replace("{{release_version}}", version[1:])
    index = re.sub(
        r"""(\shref\s*=\s*['"])""" + re.escape(GUIDE_PLACEHOLDER),
        rf"\g<1>{GUIDE_REPO}{guides_revision}/docs/",
        index,
        flags=re.IGNORECASE,
    )
    (output / "index.html").write_bytes(index.encode("utf-8"))
    shutil.copy2(ROOT / "site/styles.css", output / "styles.css")
    assets = output / "assets"
    assets.mkdir(exist_ok=True)
    shutil.copy2(ROOT / "site/favicon.svg", assets / "favicon.svg")
    downloads = output / "downloads"
    downloads.mkdir(exist_ok=True)
    for target, (source, digest) in artifacts.items():
        shutil.copy2(source, output / target)
        verify_digest(output / target, digest)

    (downloads / "release-manifest.json").write_bytes(manifest_bytes)
    (downloads / "SHA256SUMS.txt").write_bytes(checksum_bytes(download_digests))
    (output / ".nojekyll").touch()

    class Links(HTMLParser):
        def __init__(self) -> None:
            """Collect same-page link fragments and IDs for a complete-document check."""
            super().__init__()
            self.ids: set[str] = set()
            self.fragments: set[str] = set()

        def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
            """Check local paths and collect same-page link fragments."""
            for key, value in attrs:
                if key == "id" and value:
                    self.ids.add(value)
                if key not in ("href", "src") or not value:
                    continue
                if key == "href" and value.lower().startswith(GUIDE_PLACEHOLDER.lower()):
                    raise ValueError(f"Use a quoted guide link so it can be pinned: {value}")
                url = urlsplit(value)
                if url.scheme or url.netloc:
                    continue
                target = (output / unquote(url.path)).resolve()
                if not target.is_relative_to(output) or not target.exists():
                    raise ValueError(f"Missing or unsafe site target: {value}")
                if key == "href" and url.fragment and target in (output, output / "index.html"):
                    self.fragments.add(unquote(url.fragment))

    links = Links()
    links.feed(index)
    links.close()
    missing = sorted(links.fragments - links.ids)
    if missing:
        raise ValueError("Missing site fragment: " + ", ".join(f"#{fragment}" for fragment in missing))
    print(f"Built site and verified local links and release artifact hashes: {output}")


def is_active(manifest_bytes: bytes) -> bool:
    """Say whether site/activation.json names exactly this release. A missing or unusable file means no."""
    manifest = json.loads(manifest_bytes)
    try:
        activation = json.loads((ROOT / "site/activation.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return False
    return activation == {name: manifest[name] for name in ("version", "source_commit")}


def main(arguments: Sequence[str] | None = None) -> None:
    """Build and check the site, then tell the workflow whether this release may go live."""
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--output", type=Path, default=ROOT / "scratch/site")
    build(parser.parse_args(arguments).output)
    active = is_active((ROOT / "site/release-manifest.json").read_bytes())
    print("site/activation.json names this release." if active
          else "Not for deployment: site/activation.json does not name this release.")
    if step_output := os.environ.get("GITHUB_OUTPUT"):
        with open(step_output, "a", encoding="utf-8") as stream:
            stream.write(f"active={str(active).lower()}\n")


if __name__ == "__main__":
    main()
