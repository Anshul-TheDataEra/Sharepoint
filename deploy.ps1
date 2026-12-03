# ============================================================================
#  StorageIQ - one-file Docker deploy to Azure App Service (containers)
# ----------------------------------------------------------------------------
#  Ek hi file. Docker se hi deploy (image ACR mein cloud-build hoti hai - local
#  Docker install ki zaroorat NAHI). Login hone ke baad bas chalao:
#
#     ./deploy.ps1 -App server              # aapka intelligence app (DataEra)
#     ./deploy.ps1 -App client              # scanner + dashboard
#     ./deploy.ps1 -App both                # dono
#
#  Dobara chalao to wahi app update ho jaata hai (idempotent) - naye resource
#  nahi bante, nayi image push ho ke web app restart ho jaata hai.
# ============================================================================
param(
    [ValidateSet("server", "client", "both")]
    [string]$App = "server",

    # --- shared Azure targets (sab defaults DataeraGRC pe set hain) -----------
    [string]$Subscription = "8251398d-9e91-4d4a-9e3f-00a82ac719a6",   # DataeraGRC
    [string]$ResourceGroup = "storageiq-india-rg",
    [string]$Location = "centralindia",
    [string]$Acr = "dataeragrc",                                      # existing ACR
    [string]$PlanName = "storageiq-plan",
    [string]$PlanSku = "B1",                                          # always-on

    # --- server app settings -------------------------------------------------
    [string]$ServerAppName = "storageiq-intel-in",
    [string]$LicenceKeys = "DEMO-LICENCE",

    # --- client app settings (fill when you deploy the client) ---------------
    [string]$ClientAppName = "storageiq-client",
    [string]$TenantId = "",
    [string]$ClientId = "",
    [string]$ClientSecret = "",
    [string]$SiteUrls = "",
    [string]$AdlsConn = "",                 # ADLS connection string (scan data store)
    [string]$AdlsContainer = "scan-data"
)

# az writes harmless warnings to stderr; don't let them abort the script.
# We check real failures via $LASTEXITCODE after each az call instead.
$ErrorActionPreference = "Continue"
$root = $PSScriptRoot

# Azure CLI streams ACR build logs through colorama, which crashes on this
# console's cp1252 codec (UnicodeEncodeError). Force UTF-8 + disable CLI colour
# so the log stream has nothing non-encodable to write.
$env:PYTHONIOENCODING = "utf-8"
$env:PYTHONUTF8 = "1"
$env:AZURE_CORE_NO_COLOR = "true"
$env:AZURE_CORE_ONLY_SHOW_ERRORS = "true"
$env:NO_COLOR = "1"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8

function Invoke-Az {
    param([Parameter(ValueFromRemainingArguments = $true)][string[]]$AzArgs)
    $out = & az @AzArgs 2>&1
    if ($LASTEXITCODE -ne 0) {
        $out | ForEach-Object { Write-Host $_ -ForegroundColor Red }
        throw "az $($AzArgs -join ' ') -> exit $LASTEXITCODE"
    }
    return $out
}

function Say($m) { Write-Host "`n>>> $m" -ForegroundColor Cyan }
function Ok($m)  { Write-Host "    OK  $m" -ForegroundColor Green }

# ---------------------------------------------------------------------------
# 0. Preconditions: logged in, right subscription, providers registered
# ---------------------------------------------------------------------------
Say "Checking Azure login + subscription"
$acct = az account show --output json 2>$null | ConvertFrom-Json
if (-not $acct) { throw "Not logged in. Run: az login --tenant <your-tenant> --scope https://management.core.windows.net//.default" }
az account set --subscription $Subscription
$acct = az account show --output json | ConvertFrom-Json
Ok "subscription = $($acct.name)  user = $($acct.user.name)"

Say "Ensuring resource group '$ResourceGroup'"
$existingLoc = (& az group show -n $ResourceGroup --query location --output tsv 2>$null)
if ($existingLoc) {
    # RG already exists: use ITS location (cannot be changed once created)
    $Location = $existingLoc
    Ok "resource group already exists in '$Location'"
} else {
    Invoke-Az group create -n $ResourceGroup -l $Location --output none | Out-Null
    Ok "resource group created in '$Location'"
}

Say "Ensuring App Service plan '$PlanName' ($PlanSku, Linux, always-on capable)"
$planExists = (& az appservice plan show -n $PlanName -g $ResourceGroup --output json 2>$null)
if (-not $planExists) {
    Invoke-Az appservice plan create -n $PlanName -g $ResourceGroup --is-linux --sku $PlanSku -l $Location --output none | Out-Null
    Ok "plan created"
} else { Ok "plan already exists" }

# ACR admin creds (so App Service can pull the image). Use the Invoke-Az wrapper and
# take the LAST output line so a stderr warning never pollutes the value.
Invoke-Az acr update -n $Acr --admin-enabled true --output none | Out-Null
$acrServer = (Invoke-Az acr show -n $Acr --query loginServer --output tsv | Select-Object -Last 1).Trim()
$acrUser   = (Invoke-Az acr credential show -n $Acr --query username --output tsv | Select-Object -Last 1).Trim()
$acrPass   = (Invoke-Az acr credential show -n $Acr --query "passwords[0].value" --output tsv | Select-Object -Last 1).Trim()
Ok "ACR = $acrServer (user $acrUser)"

# ---------------------------------------------------------------------------
#  Reusable deploy routine for one app
# ---------------------------------------------------------------------------
function Deploy-One {
    param($Name, $Context, $Image, $Settings)

    Say "Building image '$Image' from ./$Context  (cloud build in ACR - no local Docker)"
    # KNOWN Azure CLI bug (all versions on this console): 'az acr build' streams
    # remote logs through colorama, which opens CONOUT$ directly and crashes on
    # the cp1252 codec - no redirect catches it. Fix: don't stream. Queue the
    # build with '--no-wait' (returns a run id immediately, zero log output),
    # then poll its status. The build runs identically in ACR.
    # --no-wait returns immediately with NO log stream (the ID is printed on a
    # WARNING line: "Queued a build with ID: xxN"). Capture all output, pull the
    # id out of that line, then poll the run's status until it finishes.
    $queueOut = (& az acr build -r $Acr -t "${Image}:latest" "$root/$Context" --no-wait 2>&1 | Out-String)
    $runId = ([regex]::Match($queueOut, "Queued a build with ID:\s*(\S+)")).Groups[1].Value
    if (-not $runId) {
        Write-Host $queueOut -ForegroundColor Red
        throw "could not queue ACR build for $Image"
    }
    Ok "build queued: run $runId - polling status (no log stream)"

    $deadline = (Get-Date).AddMinutes(20)
    do {
        Start-Sleep -Seconds 8
        $status = (& az acr task list-runs -r $Acr --query "[?runId=='$runId'].status | [0]" --output tsv 2>$null | Select-Object -Last 1)
        Write-Host "    ... $status" -ForegroundColor DarkGray
        if ((Get-Date) -gt $deadline) { throw "ACR build $runId timed out" }
    } while ($status -in @("Queued", "Running", "Started", $null, ""))

    if ($status -ne "Succeeded") {
        throw "ACR build failed for $Image (run $runId status: $status). See: az acr task logs -r $Acr --run-id $runId"
    }
    Ok "image pushed: $acrServer/${Image}:latest  (run $runId Succeeded)"

    $exists = (& az webapp show -n $Name -g $ResourceGroup --output json 2>$null)
    if (-not $exists) {
        Say "Creating web app '$Name'"
        az webapp create -n $Name -g $ResourceGroup --plan $PlanName `
            --deployment-container-image-name "$acrServer/${Image}:latest" --output none
        Ok "web app created"
    } else {
        Say "Updating web app '$Name' to new image"
        az webapp config container set -n $Name -g $ResourceGroup `
            --docker-custom-image-name "$acrServer/${Image}:latest" `
            --docker-registry-server-url "https://$acrServer" `
            --docker-registry-server-user $acrUser `
            --docker-registry-server-password $acrPass --output none
        Ok "image updated"
    }

    # registry creds + port + always-on
    az webapp config container set -n $Name -g $ResourceGroup `
        --docker-registry-server-url "https://$acrServer" `
        --docker-registry-server-user $acrUser `
        --docker-registry-server-password $acrPass --output none
    az webapp config set -n $Name -g $ResourceGroup --always-on true --output none

    # app settings (WEBSITES_PORT lets App Service know the container listens on 8000)
    $Settings["WEBSITES_PORT"] = "8000"
    $kv = ($Settings.GetEnumerator() | ForEach-Object { "$($_.Key)=$($_.Value)" })
    az webapp config appsettings set -n $Name -g $ResourceGroup --settings $kv --output none
    Ok "settings + always-on applied"

    az webapp restart -n $Name -g $ResourceGroup --output none
    $url = "https://$(az webapp show -n $Name -g $ResourceGroup --query defaultHostName --output tsv)"
    Ok "deployed: $url"
    return $url
}

# ---------------------------------------------------------------------------
#  SERVER app  (intelligence - our IP, licence-gated)
# ---------------------------------------------------------------------------
if ($App -in @("server", "both")) {
    $url = Deploy-One -Name $ServerAppName -Context "app-server" -Image "storageiq-server" `
        -Settings @{ LICENCE_KEYS = $LicenceKeys }

    Say "Verifying server /health"
    Start-Sleep -Seconds 10
    try {
        $h = Invoke-RestMethod "$url/health" -TimeoutSec 60
        Ok "health: $($h | ConvertTo-Json -Compress)"
    } catch { Write-Host "    (health not up yet - container may still be starting; check $url/health in a minute)" -ForegroundColor Yellow }
    Write-Host "`nSERVER READY -> $url/intelligence  (needs licence_key)" -ForegroundColor Green
}

# ---------------------------------------------------------------------------
#  CLIENT app  (scanner + dashboard)
# ---------------------------------------------------------------------------
if ($App -in @("client", "both")) {
    if (-not $TenantId -or -not $ClientId -or -not $ClientSecret -or -not $SiteUrls) {
        Write-Host "`nCLIENT needs creds. Re-run with:" -ForegroundColor Yellow
        Write-Host '  ./deploy.ps1 -App client -TenantId <..> -ClientId <..> -ClientSecret <..> -SiteUrls "https://.../sites/X"' -ForegroundColor Yellow
    } else {
        $clientSettings = @{ TENANT_ID = $TenantId; CLIENT_ID = $ClientId;
            CLIENT_SECRET = $ClientSecret; SITE_URLS = $SiteUrls; OUT_DIR = "/home/data" }
        if ($AdlsConn) {
            $clientSettings["ADLS_CONN_STRING"] = $AdlsConn
            $clientSettings["ADLS_SCAN_CONTAINER"] = $AdlsContainer
        }
        $url = Deploy-One -Name $ClientAppName -Context "app-client" -Image "storageiq-client" `
            -Settings $clientSettings

        Say "Verifying client /health"
        Start-Sleep -Seconds 10
        try {
            $h = Invoke-RestMethod "$url/health" -TimeoutSec 60
            Ok "health: $($h | ConvertTo-Json -Compress)"
        } catch { Write-Host "    (starting up - check $url in a minute)" -ForegroundColor Yellow }
        Write-Host "`nCLIENT READY -> $url   (dashboard). POST $url/scan/start to scan." -ForegroundColor Green
    }
}

Say "Done."
