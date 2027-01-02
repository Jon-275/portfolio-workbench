# Publish a release

**Goal:** a verified workbook, example report and website under a new version, each traced to one commit.

[Maintainer tasks](../tests/README.md)

## Before you start

- Every planned change is merged, and `devloop changelog build --dry-run` prints the notes you expect.
- The owner has approved this release. Merging to `main` and publishing each need their own approval.
- Choose the version: patch for a correction, minor for a compatible feature, major for an incompatible change.
- Set the version in each of these files and commit them before the build. A file left on the earlier version stops the release check.

  | File | What to set |
  | --- | --- |
  | `tools/product_version.py` | The version. Then run the file |
  | `tools/release_workbook.py` | The release notes and Mac records in `RELEASE_ARTIFACTS` |
  | `tools/release_text_diff.py` | The approval and the changelog heading. Add the last release's workbook to `_PUBLISHED` |
  | `tools/release_manifest_diff.py` | The expected version |
  | `tests/mac_release_rows.py` | `RELEASE` |
  | `tests/test_rc_identity.py` | `OLD`, `NEW` and `OLD_WORKBOOK` |
  | `tests/test_california_release_audit.py` | The approved workbooks of each release |

- Keep the release notes and the Mac records out of Git until step 2. The build stops if one of them is already committed.
- Use an Apple silicon Mac with Excel. Close Excel's workbooks and other LibreOffice jobs.

```mermaid
flowchart TD
  A["Build commit: source only"] --> B["Build and capture in Excel"]
  B --> C["Artifact commit: workbook, PDF, previews and records"]
  C --> D["Manifest commit: points to the artifact commit"]
  D --> E["Merge to main and qualify"]
  E --> F["Publish on GitHub"]
  F --> G["Activate the website"]
```

## Steps

1. Build the release, [capture it in Excel](#capture-the-release-in-excel), [audit the workbook](#audit-the-workbook) and [prepare the example PDF](#prepare-the-example-pdf).
2. Commit the release files together: the workbook, its approval in `tools/release_workbook.py`, the PDF, three previews, the changelog, the release notes and the Mac records. Change nothing else in this commit. In `CHANGELOG.md`, add only this version's section, from `devloop changelog build --dry-run`. Do not run `devloop changelog build` here: it also deletes the files in `changes/`, and the release check refuses that.
3. Update `site/release-manifest.json` in the next commit, alone. Set `source_commit` and `guides_revision` to the full ID of the commit in step 2. Enter the version, each file's SHA-256 and the Mac evidence. Count the first open once and the twelve state cases once each. All 13 must match the Python values exactly. Leave out previews, retries and timing runs.
4. Check both commits, then build the site and check its downloads. `evidence` is the committed Mac evidence. `base_sha256` and `rows_sha256` are the digests you kept from the [capture](#capture-the-release-in-excel).

   ```sh
   python - "$(git rev-parse HEAD)" "$folder/base.json" "$base_sha256" "$evidence" "$rows_sha256" <<'PY'
   import json, sys
   from pathlib import Path
   import build_site, mac_release_rows, release_workbook
   commit, base, base_sha256, evidence, rows_sha256 = sys.argv[1:]
   manifest = json.loads(Path(release_workbook.MANIFEST).read_text())
   rows = mac_release_rows.rows(json.loads(Path(evidence).read_text()))
   mac = manifest['compatibility']['mac']['evidence']
   review = build_site.MacRelease(
       manifest['source_commit'], manifest['guides_revision'], rows[0].identity,
       {name: mac[name] for name in build_site.MAC_FIELDS}, rows_sha256)
   print(release_workbook.validate_release(
       Path.cwd(), commit, Path(base).read_bytes(), base_sha256, review, rows))
   PY
   python tools/build_site.py
   (cd scratch/site/downloads && shasum -a 256 -c SHA256SUMS.txt)
   ```

5. Open one pull request into `main`. Merge it when every required check passes and the owner approves.
6. [Qualify the source](#qualify-the-source) from `main`.
7. Draft the GitHub release for the commit in step 2. Attach `portfolioworkbench-model.xlsm`, `retirement-plan-example.pdf`, `LICENSE.txt` and `SHA256SUMS.txt` from the site build. List the changes, the limits, the checks, the Excel version and every open check.
8. Publish the release when the owner approves. Compare its files with the site build.

   ```sh
   python tools/check_public_release.py
   ```

9. Set the version and source commit in `site/activation.json` through a pull request. The website deploys after the merge. Then compare the public site.

   ```sh
   python tools/check_public_release.py --pages
   ```

## What you should see

The release tag, the manifest and the website name one version and one source commit. Every public file matches its checksum.

## If it differs

| Finding | What to do |
| --- | --- |
| The release check names an unexpected file | The commit of step 2 or 3 holds another change. Move that change before the build and build again |
| The site builds but does not deploy | `site/activation.json` does not match the manifest |
| A published file differs from its checksum | Stop and remove the draft or [recover the earlier release](maintain/recover-a-release.md) |
| A released file needs a correction | Publish a new patch version. Do not replace a published file |
| Only a guide needs a correction | Merge the guide, then point `guides_revision` at that commit. Keep `source_commit` and every digest |

## Next

Open the live site and follow each download and guide link. Then start the next [annual tax review](annual-tax-review.md) when its figures are published.

## Capture the release in Excel

Set each path outside the repository. `pin` is a reviewed JSON file with the machine type, Python version, macOS version and macOS build of the Mac that builds the release.

1. Build from a clean commit. The command writes the build's identity, digest and module digests to `approved`.

   ```sh
   python tools/example_values.py workbook/build-template.xlsx "$book" --owner-mac "$pin" "$approved"
   ```

2. Capture the first open. `excel_build` is Excel's `CFBundleVersion`. The driver opens a copy, calculates through age 93, restores age 95, saves and reopens it. Keep the SHA-256 of `base.json` in `folder` as `base_sha256`.

   ```sh
   python tests/mac_qualification.py capture "$book" "$folder" "$approved" "$excel_build"
   ```

3. Prepare the twelve state cases: Single and Joint in California, Florida, Texas, Kansas, Oregon and Missouri.

   ```sh
   python tests/six_state_release_matrix.py spec "$book" "$spec"
   python tests/six_state_release_matrix.py stage "$book" "$spec" "$bundle"
   ```

4. Run and audit California Single first. A common error then stops the work early.

   ```sh
   python tests/shared_state_mac.py "$bundle" ca-single
   python tests/six_state_release_matrix.py audit "$bundle" ca-single
   ```

5. Run the other eleven cases, then audit them. Stop at the first failure and keep its files.

   ```sh
   (
     set -e
     set -- ca-joint fl-single fl-joint tx-single tx-joint \
            ks-single ks-joint or-single or-joint mo-single mo-joint
     for plan in "$@"; do python tests/shared_state_mac.py "$bundle" "$plan"; done
     for plan in "$@"; do python tests/six_state_release_matrix.py audit "$bundle" "$plan"; done
     python tests/six_state_release_matrix.py verify-matrix "$bundle"
   )
   ```

6. Time the repeat runs by hand, in seconds from the button press to the result. **Texas Example** needs one cold run, the first after Excel starts, and three warm runs. The slowest state case, and any case over 27 seconds, needs three warm runs in total. The capture already holds one cold and one warm run of each state case. Write the runs you timed to the file `times`:

   ```json
   {"texas-example": {"cold": 29.1, "warm": [28.6, 28.9, 29.4]}, "mo-joint": {"warm": [107.8, 108.1]}}
   ```

   For a state case, give warm runs only.

7. Write the public Mac records. Keep the SHA-256 that the command prints as `rows_sha256`.

   ```sh
   python tests/mac_release_rows.py write "$book" "$folder" "$approved" "$times" "$bundle" "$evidence" "$public_spec"
   ```

Each case runs 1,000 pairs and 33 stress tests. Excel must mark the result out of date after an edit, calculate again and show the same result after a reopen. The audit compares every saved outcome with Python. The time limit is 35 seconds for Texas Single and 120 seconds for the slowest state.

## Audit the workbook

```sh
python -S -B tools/check_workbook_commit.py --engine-candidate "$book"
python -c "import sys; from package_macro import verify_engine_candidate; verify_engine_candidate(sys.argv[1])" "$book"
```

The first command checks privacy and protection. The second compares each VBA module with its source. Record the workbook's SHA-256 in `tools/release_workbook.py`, stage the files and run `python -S -B tools/check_workbook_commit.py --tracked`.

## Prepare the example PDF

Set `book` to the release build, `mac_capture` to the Excel save of **Example plan** with 1,000 pairs and seed 2026, and `scratch` to a new folder outside the repository.

```sh
(
  set -e
  mkdir "$scratch"
  python tests/release_example_run.py "$book" "$scratch/release-run.xlsx"
  python tests/prepare_report_print.py "$mac_capture" "$scratch/summary.xlsx" \
    --fictional-footer --calc-export --state-catalog-desktop "$scratch/release-run.xlsx" --release "$book"
  soffice "-env:UserInstallation=file://$scratch/calc" --headless \
    --convert-to 'pdf:calc_pdf_Export:{"UseTaggedPDF":{"type":"boolean","value":"true"},"ExportBookmarks":{"type":"boolean","value":"true"}}' \
    --outdir "$scratch" "$scratch/summary.xlsx"
  python tests/prepare_example_pdf.py "$mac_capture" "$scratch/summary.pdf" "$scratch/retirement-plan-example.pdf" \
    --state-catalog-desktop "$scratch/release-run.xlsx" --release "$book"
  python tests/release_example_run.py "$book" "$scratch/release-run-h2-undone.xlsx" --h2-undone
  python tests/example_pdf_acceptance.py "$book" "$scratch/retirement-plan-example.pdf" \
    --run "$scratch/release-run.xlsx" --run-h2-undone "$scratch/release-run-h2-undone.xlsx"
)
```

Read all six pages and their reading order. Copy the PDF to `docs/examples/`, then make the previews of pages 1, 3 and 5.

```sh
pdftoppm -f 1 -l 1 -scale-to 1500 -singlefile -png docs/examples/retirement-plan-example.pdf docs/images/summary
pdftoppm -f 3 -l 3 -scale-to 1500 -singlefile -png docs/examples/retirement-plan-example.pdf docs/images/market-risk
pdftoppm -f 5 -l 5 -scale-to 1500 -singlefile -png docs/examples/retirement-plan-example.pdf docs/images/input-decisions
```

## Qualify the source

Set `source_sha` to the manifest's source commit. Start the run from `main`, and take `run_id` from GitHub.

```sh
gh workflow run workbook-checks.yml --repo Jon-275/portfolio-workbench --ref main -f source_sha="$source_sha"
gh run watch "$run_id" --repo Jon-275/portfolio-workbench --exit-status
python tools/workbook_ci_receipt.py "$run_id" --release
```

The last command matches the tested commit, tree and download digests with the manifest. Keep the run number in the release evidence, with these results for the same tree:

- the [nightly parity](maintain/ci.md#nightly-parity) receipts of the Mac and of the hosted run
- the [Excel for Mac receipts](maintain/check-in-excel.md)

The hosted jobs run on x86-64. No result of the v1.7 model was recorded there, so no comparison with it exists on that platform. Say so in the release notes.

## Work on the website

The [website](https://jon-275.github.io/portfolio-workbench/) is plain HTML and CSS in `site/`. It has no JavaScript, external fonts or analytics.

```sh
python tools/build_site.py
python -m http.server 8000 --directory scratch/site
```

Open `http://localhost:8000`. The builder replaces `scratch/site` each time, so keep no other file there. It stops with "SHA-256 mismatch" on a branch that changes the workbook or the example PDF before the manifest lists them. Work on the website from `main`.

- Link a guide with its GitHub address under `/blob/main/docs/`. The builder pins it to `guides_revision`.
- The builder checks local links and anchors, and takes the version from the manifest.
- The **Website** workflow builds each pull request into `main` and deploys from `main`. In **Settings > Pages**, the source is **GitHub Actions**.
- `docs/images/social-preview.png` is also the repository's social preview in **Settings > General**.
- Use fictional figures in every image, and label a report page as a report.
