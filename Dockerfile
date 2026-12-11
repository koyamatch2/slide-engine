# Multi-stage build for slide-engine
FROM python:3.12-slim-bookworm AS builder

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    PIP_NO_CACHE_DIR=1 \
    PIP_DISABLE_PIP_VERSION_CHECK=1

WORKDIR /build

COPY requirements.lock /build/
RUN pip install --no-cache-dir --prefix=/install -r requirements.lock

COPY README.md pyproject.toml /build/
COPY artifacts/ai_slide_rules.json /build/artifacts/
COPY src/ /build/src/
RUN pip install --no-cache-dir --prefix=/install --no-deps .

# Runtime stage
FROM python:3.12-slim-bookworm AS runtime

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1

RUN groupadd -g 1000 appuser && \
    useradd -u 1000 -g appuser -s /bin/bash -m appuser

WORKDIR /app

# Create output and examples directories with proper permissions
RUN mkdir -p /app/output /app/examples && \
    chown -R appuser:appuser /app

COPY --from=builder /install/lib/python3.12/site-packages /usr/local/lib/python3.12/site-packages
COPY --from=builder /install/bin/slide-engine /usr/local/bin/slide-engine
COPY --from=builder /install/bin/slide-engine-devtools /usr/local/bin/slide-engine-devtools

COPY --chown=appuser:appuser examples/ /app/examples/

USER appuser

VOLUME ["/app/output", "/app/examples"]

ENTRYPOINT ["slide-engine"]
CMD ["--help"]
