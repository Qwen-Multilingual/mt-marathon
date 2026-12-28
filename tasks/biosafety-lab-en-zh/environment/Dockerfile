FROM python:3.12-slim-trixie
ARG APT_MIRROR=deb.debian.org
ARG PIP_INDEX_URL=https://pypi.org/simple
HEALTHCHECK CMD true
RUN sed -i "s|deb.debian.org|${APT_MIRROR}|g" /etc/apt/sources.list.d/debian.sources \
    && apt-get update && apt-get install -y --no-install-recommends ca-certificates curl git poppler-utils \
    && rm -rf /var/lib/apt/lists/*
RUN python3 -m pip install --no-cache-dir --index-url "${PIP_INDEX_URL}" markdown-it-py==4.2.0 numpy==2.5.0 \
    openpyxl==3.1.5 pandas==3.0.3 pymupdf==1.28.0 python-docx==1.2.0 python-pptx==1.0.2 pyyaml==6.0.3 \
    requests==2.34.2
WORKDIR /workspace
COPY assets/ /workspace/input/
RUN chmod -R a-w /workspace/input && mkdir -p /workspace/output
