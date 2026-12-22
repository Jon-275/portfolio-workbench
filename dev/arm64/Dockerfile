# Use dev/arm64/build. Its context contains only the lock, tools and this recipe.
ARG BASE=ubuntu@sha256:168a88cc61bdd95c8f871e3903d4e0a525e340c2b28a70dadd6d1503ecc7c391
FROM ${BASE}
ARG CALC_PACKAGE=4:24.2.7-0ubuntu0.24.04.7
RUN set -eu; test "$(dpkg --print-architecture)" = arm64; \
    if test -x /venv/bin/python; then \
      test "$(dpkg-query -W -f='${Version}' libreoffice-calc)" = "$CALC_PACKAGE"; \
      set -- "python3-uno=$CALC_PACKAGE"; \
    else \
      set -- ca-certificates git procps python3 python3-venv "libreoffice-calc=$CALC_PACKAGE" "python3-uno=$CALC_PACKAGE"; \
    fi; \
    export DEBIAN_FRONTEND=noninteractive; \
    nice -n 15 apt-get update --error-on=any; \
    nice -n 15 apt-get install -y --no-install-recommends "$@"; \
    test -x /venv/bin/python || python3 -m venv /venv; \
    /usr/bin/python3 -I -c 'import uno'; \
    apt-get clean; rm -rf /var/lib/apt/lists/*
ENV PATH="/venv/bin:/usr/local/bin:/usr/bin:/bin" PYTHONDONTWRITEBYTECODE=1 PIP_DISABLE_PIP_VERSION_CHECK=1
COPY requirements-test.txt /opt/fm/requirements-test.txt
RUN --mount=type=cache,target=/root/.cache/pip python -m pip install --require-hashes --only-binary=:all: \
    -r /opt/fm/requirements-test.txt && python -m pip check
COPY --chmod=755 node /usr/local/bin/node
COPY yaml /opt/fm/yaml
ENV PYTHONPATH="/opt/fm:/work/tools:/work/tests" PIP_NO_INDEX=1 GIT_ALLOW_PROTOCOL=file \
    ENGINE_PARITY_REQUIRE_CALC=1 NIGHTLY_IMAGE=financial-model-dev-arm64
RUN python -c 'import openpyxl, yaml, pyopenvba' && git --version && soffice --version && \
    test "$(node -p 'process.arch')" = arm64
WORKDIR /work
CMD ["/bin/bash"]
