# StorageIQ Durable scanner — container image for easy deploy.
#
# Uses Microsoft's official Azure Functions Python base image so the same
# image runs identically on Azure Functions (Premium/Container), Azure
# Container Apps, or a plain Docker host.
#
# Build:  docker build -t storageiq-durable:latest .
# Run:    docker run -p 8080:80 \
#           -e AzureWebJobsStorage="<storage-connection-string>" \
#           -e TENANT_ID=... -e CLIENT_ID=... -e CLIENT_SECRET=... \
#           storageiq-durable:latest
#
# Notes:
#   * AzureWebJobsStorage is REQUIRED — Durable Functions stores its
#     checkpoint/queue/history state there. This is what makes the scan
#     survive cold starts and restarts.
#   * Do NOT bake TENANT_ID/CLIENT_SECRET into the image; pass them at run
#     time (or via Key Vault references in Azure).

FROM mcr.microsoft.com/azure-functions/python:4-python3.11

ENV AzureWebJobsScriptRoot=/home/site/wwwroot \
    AzureFunctionsJobHost__Logging__Console__IsEnabled=true

COPY requirements.txt /
RUN pip install --no-cache-dir -r /requirements.txt

COPY . /home/site/wwwroot
