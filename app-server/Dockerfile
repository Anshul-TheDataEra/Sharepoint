# StorageIQ — Server-side app (intelligence + archival-decision brain).
# Deploys ONLY to OUR Azure. Holds the protected IP; never ships to a customer.
#
# Every route is one-shot/stateless, so this runs on the SMALLEST always-on
# tier: no cold start, small predictable monthly bill. Always-on (not a
# Consumption Function) because the archival-decision calls must respond
# instantly and we keep full control of specs/cost on our side.
FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .

EXPOSE 8000

# 2 workers is plenty: calls are tiny and one-shot. No --timeout 0 here — these
# are fast responses, so the default worker timeout is a useful safety net.
CMD ["gunicorn", "-w", "2", "-k", "uvicorn.workers.UvicornWorker", \
     "main:app", "--bind", "0.0.0.0:8000"]
