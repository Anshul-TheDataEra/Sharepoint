# StorageIQ — Client-side app (scanner + dashboard). Deploys to the CUSTOMER's
# Azure (App Service for Containers, Container Apps, or any Docker host).
#
# Long scans need always-on + no request timeout, which is why this is a
# container on an always-on plan, NOT a Consumption Function App (10-min cap).
# gunicorn runs with --timeout 0 so a multi-hour scan driver is never killed.
FROM python:3.11-slim

ENV PYTHONUNBUFFERED=1 \
    PYTHONDONTWRITEBYTECODE=1 \
    OUT_DIR=/data

WORKDIR /app

# deps first for layer caching
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

COPY . .

# scan output lives on a volume so it survives restarts and can be a mounted
# Azure File share / blob in production (keeps the customer's data in their tenant)
RUN mkdir -p /data
VOLUME ["/data"]

EXPOSE 8000

# 1 worker: scan state is in-process and one scan runs at a time. Threads inside
# the scan handle Graph parallelism. --timeout 0 => no worker kill mid-scan.
CMD ["gunicorn", "-w", "1", "-k", "uvicorn.workers.UvicornWorker", \
     "main:app", "--bind", "0.0.0.0:8000", "--timeout", "0"]
