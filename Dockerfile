FROM python:3.11-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    MEMOFORMAT_JOBS_DIR=/data/jobs

WORKDIR /app

# Utilisateur non-root pour la sécurité en production
RUN useradd --create-home --shell /bin/bash appuser \
    && mkdir -p /data/jobs \
    && chown -R appuser:appuser /data/jobs /app

COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY --chown=appuser:appuser memoformat_engine.py .
COPY --chown=appuser:appuser engine ./engine
COPY --chown=appuser:appuser api ./api

USER appuser

EXPOSE 8000

HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
    CMD python -c "import urllib.request; urllib.request.urlopen('http://127.0.0.1:8000/health', timeout=3)" || exit 1

CMD ["uvicorn", "api.main:app", "--host", "0.0.0.0", "--port", "8000"]
