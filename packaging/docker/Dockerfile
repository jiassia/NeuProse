
FROM debian:bookworm-slim

ARG NEUPROSE_VERSION=0.11.0
ARG NEUPROSE_DEB_SHA256=""
ARG NEUPROSE_DEB_URL=""

RUN test -n "${NEUPROSE_DEB_URL}" && test -n "${NEUPROSE_DEB_SHA256}" \
  && apt-get update \
  && apt-get install -y --no-install-recommends curl ca-certificates \
  && curl -fsSL -o /tmp/neuprose.deb "${NEUPROSE_DEB_URL}" \
  && echo "${NEUPROSE_DEB_SHA256}  /tmp/neuprose.deb" | sha256sum -c - \
  && apt-get install -y --no-install-recommends /tmp/neuprose.deb \
  && rm -f /tmp/neuprose.deb \
  && apt-get purge -y curl \
  && apt-get autoremove -y \
  && rm -rf /var/lib/apt/lists/*

RUN apt-get update \
  && apt-get install -y --no-install-recommends \
       xvfb \
       fonts-noto-cjk \
       fonts-noto-core \
       fonts-noto-color-emoji \
       libgbm1 \
       libasound2 \
       libxkbcommon0 \
  && rm -rf /var/lib/apt/lists/*

RUN rm -f /opt/Neuprose/resources/app-update.yml

RUN useradd -u 1000 -m neuprose \
  && mkdir -p /data /output \
  && chown neuprose:neuprose /data /output
USER neuprose

COPY --chmod=755 batch-convert /usr/local/bin/batch-convert

ENTRYPOINT ["/usr/local/bin/batch-convert"]
