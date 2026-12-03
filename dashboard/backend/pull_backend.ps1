# Pull the LIVE backend source of storageiq-durable-scan straight from Azure.
# You run this yourself, so nothing is blocked. Requires: az (logged in).
$ErrorActionPreference = "Stop"

$APP  = "storageiq-durable-scan"
$RG   = "rg-dataera-grc-dev"
$DEST = "azurefunction/durable-scan-live"

Write-Host ">> Reading storage connection string for $APP ..."
$CONN = az functionapp config appsettings list --name $APP --resource-group $RG `
          --query "[?name=='AzureWebJobsStorage'].value | [0]" -o tsv
if ([string]::IsNullOrWhiteSpace($CONN)) { Write-Host "!! Could not read AzureWebJobsStorage"; exit 1 }

Write-Host ">> Looking for the newest package in scm-releases ..."
$BLOB = az storage blob list --connection-string $CONN --container-name scm-releases `
          --query "sort_by([], &properties.lastModified)[-1].name" -o tsv
Write-Host "   newest package: $BLOB"

New-Item -ItemType Directory -Force -Path $DEST | Out-Null
$ZIP = Join-Path $DEST "_package.zip"

Write-Host ">> Downloading ..."
az storage blob download --connection-string $CONN --container-name scm-releases `
   --name $BLOB --file $ZIP --no-progress | Out-Null

Write-Host ">> Extracting into $DEST ..."
Expand-Archive -Path $ZIP -DestinationPath $DEST -Force
Remove-Item $ZIP -Force

Write-Host ">> Done. Backend source is in: $DEST"
Get-ChildItem $DEST | Select-Object Name, Length
