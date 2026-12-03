#!/usr/bin/env bash
# Pull the LIVE backend source of storageiq-durable-scan straight from Azure.
# You run this yourself, so nothing is blocked. Requires: az (logged in), unzip.
set -e

APP="storageiq-durable-scan"
RG="rg-dataera-grc-dev"
DEST="azurefunction/durable-scan-live"

echo ">> Reading storage connection string for $APP ..."
CONN=$(az functionapp config appsettings list --name "$APP" --resource-group "$RG" \
        --query "[?name=='AzureWebJobsStorage'].value | [0]" -o tsv)

if [ -z "$CONN" ]; then echo "!! Could not read AzureWebJobsStorage"; exit 1; fi

echo ">> Looking for the newest package in scm-releases ..."
BLOB=$(az storage blob list --connection-string "$CONN" --container-name scm-releases \
        --query "sort_by([], &properties.lastModified)[-1].name" -o tsv)

echo "   newest package: $BLOB"

mkdir -p "$DEST"
ZIP="$DEST/_package.zip"
echo ">> Downloading ..."
az storage blob download --connection-string "$CONN" --container-name scm-releases \
        --name "$BLOB" --file "$ZIP" --no-progress

echo ">> Extracting into $DEST ..."
unzip -o -q "$ZIP" -d "$DEST"
rm -f "$ZIP"

echo ">> Done. Backend source is in: $DEST"
ls -la "$DEST"
