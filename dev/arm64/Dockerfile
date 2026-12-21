# Use dev/arm64/build. Its context contains only the lock, tools and this recipe.
ARG BASE=ubuntu@sha256:168a88cc61bdd95c8f871e3903d4e0a525e340c2b28a70dadd6d1503ecc7c391
FROM ${BASE}
RUN test "$(dpkg --print-architecture)" = arm64 && \
    if ! test -x /venv/bin/python; then \
      export DEBIAN_FRONTEND=noninteractive && apt-get update --error-on=any && \
      apt-get install -y --no-install-recommends ca-certificates git procps python3 python3-venv libreoffice-calc && \
      python3 -m venv /venv && apt-get clean && rm -rf /var/lib/apt/lists/*; \
    fi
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
