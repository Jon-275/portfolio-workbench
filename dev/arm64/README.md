# Native Linux development on Apple silicon

Start Rancher Desktop with its local Docker engine. The reusable image is `financial-model-dev:arm64`.
From the repository root, use the project Python environment with PyYAML 6.0.4 for the build.
The first build requires the Ubuntu and Python packages and the official Node archive.
Subsequent builds reuse the cached layers and verified Node archive. Rebuild when the test lock changes.

```sh
PYTHON=.venv/bin/python dev/arm64/build
dev/arm64/check
dev/arm64/run python -m unittest test_conversion_matrix.OfflineSlices
dev/arm64/run
```

The last command opens a shell in `/work`. Run several tests there to share one snapshot.
Exit and run again to pick up edits. The helper copies the current commit and edits to
tracked files, including files staged for addition. It leaves untracked files out. Use
fictional inputs. Each run starts offline with a private writable copy. Files created inside
the container disappear when it exits. Keep durable edits and results on the Mac.

The runner requires a local ARM64 engine. It checks the test dependency lock before
executing a command. The image includes Git, Python, LibreOffice Calc and Node.
Use `/usr/bin/python3 -I` for scripts that import LibreOffice's `uno` module.
Run the project's other Python commands with `python` from its virtual environment.
The development copy has one commit of history and the v1.7.0 release commit, whose workbook
many tests read. Use the independent full-history
qualification runner for release evidence and Excel for Mac for native workbook checks.
