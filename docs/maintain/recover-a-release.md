# Recover a release

**Goal:** the website and downloads show the last verified version again.

[Maintainer tasks](../../tests/README.md)

## Before you start

- Find the last verified version, its tag and its entry in `site/release-manifest.json`.
- Leave every published tag, file and checksum as it is. People may already have them.
- Decide whether to return to the earlier version or to correct the present one. A correction is a [new patch version](../publishing.md).

## Steps

1. Create a branch from `main`.
2. Restore these files together from the last verified version:
   - `site/release-manifest.json` and `site/activation.json`
   - the workbook, the example PDF and the images in `docs/images/`
   - the guides that the website links to
3. Check that `site/activation.json` names the version and the source commit of the restored manifest.
4. Build the site and check the downloads.

   ```sh
   python tools/build_site.py
   (cd scratch/site/downloads && shasum -a 256 -c SHA256SUMS.txt)
   ```

5. Open a pull request into `main` and merge it when its checks pass.
6. After the website deploys, compare the public files with the build.

   ```sh
   python tools/check_public_release.py --pages
   ```

## What you should see

The website names the restored version. Each download matches its checksum.

## If it differs

| Finding | What to do |
| --- | --- |
| The site builds but does not deploy | The activation file does not match the manifest. Correct the version and commit |
| A checksum differs | Restore the file from the tag again. Do not change the checksum |
| A guide link fails | Point `guides_revision` at a commit that holds the page |

## Next

[Publish a correction](../publishing.md) under a new version.

## Return to v1.7.0 or earlier

Those versions have another file name and website address. Restore the file name in the build and check tools, the download links and the workbook path in the same pull request.

## Restore the source

If a calculation is also withdrawn, restore its source, tests and workbook together. [Check a change](check-a-change.md) applies as for any other change.
