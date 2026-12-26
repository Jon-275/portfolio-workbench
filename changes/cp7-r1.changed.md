**No change for users.** The website keeps offering v1.7.0 until v1.8.0 has been checked and released.

For maintainers:
- `site/activation.json` names the version and source commit that may be live. The site is still built and checked on every push to `main`, but it is deployed only when this file and `site/release-manifest.json` name the same release. A missing or unusable file stops the deployment. While the site is held, corrections to the guides do not reach it either.
- `tests/test_rc_identity.py` checks that the workbook, its approval, its build stamp, its records and the manifest name the same bytes, and that only release files changed after the build, from S on. It prints which release state it checked.
