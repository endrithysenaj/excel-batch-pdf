FROM python:3.12-slim-bookworm

LABEL org.opencontainers.image.title="Excel Batch PDF" \
      org.opencontainers.image.description="Local configuration-driven Excel editing and PDF export" \
      org.opencontainers.image.licenses="MIT"

ENV PYTHONUNBUFFERED=1 \
    PYTHONUTF8=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    HOME=/tmp \
    XDG_CACHE_HOME=/tmp/excel-batch-cache

RUN apt-get update && apt-get install -y --no-install-recommends \
      libreoffice-calc fonts-dejavu-core fonts-liberation \
      fonts-crosextra-carlito fonts-crosextra-caladea \
      fontconfig poppler-utils qpdf passwd \
    && rm -rf /var/lib/apt/lists/* \
    && groupadd --gid 1000 batch \
    && useradd --uid 1000 --gid 1000 --no-create-home --no-log-init --shell /usr/sbin/nologin batch \
    && mkdir -p /usr/local/share/fonts/excel-batch

WORKDIR /app
COPY pyproject.toml requirements.txt README.md LICENSE ./
COPY excel_batch/ excel_batch/
RUN pip install --no-cache-dir .

WORKDIR /data
USER batch
ENTRYPOINT ["python", "-m", "excel_batch"]
