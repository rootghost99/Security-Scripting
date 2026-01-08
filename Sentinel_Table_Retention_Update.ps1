<#
.TITLE
    Bulk update Log Analytics table total retention (totalRetentionInDays)

.DESCRIPTION
    Applies totalRetentionInDays across all tables in a Log Analytics workspace.
    Uses Azure CLI (az) for auth and REST calls (az rest).
    Supports exclusions, safe pagination, skip-if-already-set, CSV report, and WhatIf.

.REQUIREMENTS
    - PowerShell 7+
    - Azure CLI (az)
    - Azure Commercial (AzureCloud)
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string] $SubscriptionId,
    [string] $ResourceGroup,
    [string] $WorkspaceName,
    [ValidateRange(1, 3650)]
    [int] $TotalRetentionInDays,
    [string[]] $ExcludeTables = @(),
    [switch] $SkipLogin,
    [string] $ApiVersion = "2021-12-01-preview"
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Assert-AzCliPresent {
    if (-not (Get-Command az -ErrorAction SilentlyContinue)) {
        throw "Azure CLI (az) not found in PATH."
    }
}

function Ensure-AzureCommercialCloud {
    az cloud set --name AzureCloud | Out-Null
    $cloud = az cloud show --query name -o tsv 2>$null
    if ($cloud -ne "AzureCloud") { throw "Azure CLI cloud is not AzureCloud. Current: '$cloud'." }
}

function Ensure-AzLoginBrowser {
    $acctRaw = az account show -o json 2>$null
    if ($acctRaw) { return }
    Write-Host "Azure CLI not logged in. Launching browser sign-in (az login)..." -ForegroundColor Cyan
    az login | Out-Null
    $acctRaw2 = az account show -o json 2>$null
    if (-not $acctRaw2) { throw "Azure CLI login failed. Run 'az login' manually." }
}

function Ensure-SubscriptionContext {
    param([Parameter(Mandatory)] [string] $SubId)
    az account set --subscription $SubId | Out-Null
    $acct = (az account show -o json 2>$null) | ConvertFrom-Json
    if (-not $acct -or -not $acct.id) { throw "Azure CLI is not authenticated. Run: az login" }
    if ($acct.id -ne $SubId) { throw "Azure CLI cannot access subscription '$SubId'. Check: az account list -o table" }
}

function New-CaseInsensitiveSet {
    param([string[]] $Values)
    if ($null -eq $Values) { $Values = @() }
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($v in $Values) {
        if ($null -ne $v -and $v.Trim().Length -gt 0) { [void]$set.Add($v.Trim()) }
    }
    $set
}

function Get-OptionalPropertyValue {
    param([Parameter(Mandatory)] [object] $Object, [Parameter(Mandatory)] [string] $PropertyName)
    $p = $Object.PSObject.Properties[$PropertyName]
    if ($null -eq $p) { return $null }
    $p.Value
}

function Convert-AzCliOutputToJson {
    param([Parameter(Mandatory)] [string] $Raw)

    # Strip WARNING lines or other noise before JSON begins
    $idxObj = $Raw.IndexOf("{")
    $idxArr = $Raw.IndexOf("[")
    $idx = -1

    if ($idxObj -ge 0 -and $idxArr -ge 0) { $idx = [Math]::Min($idxObj, $idxArr) }
    elseif ($idxObj -ge 0) { $idx = $idxObj }
    elseif ($idxArr -ge 0) { $idx = $idxArr }

    if ($idx -gt 0) { $Raw = $Raw.Substring($idx) }

    try {
        return $Raw | ConvertFrom-Json -ErrorAction Stop
    } catch {
        throw "ConvertFrom-Json failed. Raw output (first 500 chars): $($Raw.Substring(0, [Math]::Min(500, $Raw.Length)))"
    }
}

function Invoke-AzRestJson {
    param(
        [Parameter(Mandatory)] [string] $Method,
        [Parameter(Mandatory)] [string] $Url,
        [Parameter(Mandatory = $false)] [string] $BodyJson
    )

    $args = @("rest", "--only-show-errors", "--output", "json", "--method", $Method, "--url", $Url)
    if ($BodyJson) { $args += @("--headers", "Content-Type=application/json", "--body", $BodyJson) }

    $rawLines = & az @args 2>&1
    $raw = ($rawLines | Out-String).Trim()

    if ($LASTEXITCODE -ne 0) { throw "az rest failed. Output: $raw" }
    if (-not $raw) { return $null }

    Convert-AzCliOutputToJson -Raw $raw
}

function Get-AllTables {
    param([Parameter(Mandatory)] [string] $ListUrl)

    $all = New-Object System.Collections.Generic.List[object]
    $url = $ListUrl

    while ($url) {
        $resp = Invoke-AzRestJson -Method "GET" -Url $url

        $vals = Get-OptionalPropertyValue -Object $resp -PropertyName "value"
        if ($vals) { foreach ($v in $vals) { $all.Add($v) } }

        $url = Get-OptionalPropertyValue -Object $resp -PropertyName "nextLink"
    }

    $all
}

# ----- Start -----
Assert-AzCliPresent
Ensure-AzureCommercialCloud
if (-not $SkipLogin) { Ensure-AzLoginBrowser }

if (-not $SubscriptionId) { $SubscriptionId = Read-Host "Enter your Subscription ID" }
if (-not $ResourceGroup)  { $ResourceGroup  = Read-Host "Enter your Resource Group Name" }
if (-not $WorkspaceName)  { $WorkspaceName  = Read-Host "Enter your Log Analytics Workspace Name" }
if (-not $TotalRetentionInDays) {
    $tmp = Read-Host "Enter total retention in days"
    if (-not ($tmp -as [int])) { throw "Total retention must be an integer." }
    $TotalRetentionInDays = [int]$tmp
}

if ($null -eq $ExcludeTables -or $ExcludeTables.Count -eq 0) {
    $excludeChoice = Read-Host "Do you want to exclude specific tables? (yes/no)"
    if ($excludeChoice -match '^(y|yes)$') {
        $excludeInput = Read-Host "Enter table names to exclude (comma-separated)"
        $ExcludeTables = $excludeInput.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    }
}
$excludeSet = New-CaseInsensitiveSet -Values $ExcludeTables

Ensure-SubscriptionContext -SubId $SubscriptionId

Write-Host "Fetching tables from workspace '$WorkspaceName'..." -ForegroundColor Cyan
$listUrl = ("https://management.azure.com/subscriptions/{0}/resourceGroups/{1}/providers/Microsoft.OperationalInsights/workspaces/{2}/tables?api-version={3}" -f $SubscriptionId, $ResourceGroup, $WorkspaceName, $ApiVersion)

$tables = Get-AllTables -ListUrl $listUrl

Write-Host "$($tables.Count) tables found." -ForegroundColor Green
Write-Host "Applying totalRetentionInDays = $TotalRetentionInDays" -ForegroundColor Cyan

$results = New-Object System.Collections.Generic.List[object]

foreach ($t in $tables) {
    $tableName = $null
    try { $tableName = $t.name } catch { $tableName = $null }

    if (-not $tableName) {
        $results.Add([pscustomobject]@{ Table="(null)"; Status="Skipped"; Reason="Missing table name"; Previous=$null; New=$TotalRetentionInDays })
        continue
    }

    if ($excludeSet -and $excludeSet.Contains($tableName)) {
        $prev = $null
        try { $prev = $t.properties.totalRetentionInDays } catch { }
        Write-Host "Skipping excluded table '$tableName'." -ForegroundColor DarkYellow
        $results.Add([pscustomobject]@{ Table=$tableName; Status="Skipped"; Reason="Excluded"; Previous=$prev; New=$null })
        continue
    }

    $prev = $null
    try { $prev = $t.properties.totalRetentionInDays } catch { $prev = $null }

    if ($prev -eq $TotalRetentionInDays) {
        Write-Verbose "No change needed for '$tableName' (already $TotalRetentionInDays)."
        $results.Add([pscustomobject]@{ Table=$tableName; Status="NoChange"; Reason="Already set"; Previous=$prev; New=$TotalRetentionInDays })
        continue
    }

    $updateUrl = ("https://management.azure.com/subscriptions/{0}/resourceGroups/{1}/providers/Microsoft.OperationalInsights/workspaces/{2}/tables/{3}?api-version={4}" -f $SubscriptionId, $ResourceGroup, $WorkspaceName, $tableName, $ApiVersion)

    $body = @{ properties = @{ totalRetentionInDays = [int]$TotalRetentionInDays } } | ConvertTo-Json -Depth 4 -Compress

    if ($PSCmdlet.ShouldProcess($tableName, "Set totalRetentionInDays to $TotalRetentionInDays")) {
        try {
            Invoke-AzRestJson -Method "PUT" -Url $updateUrl -BodyJson $body | Out-Null
            Write-Host "Updated '$tableName' to $TotalRetentionInDays days." -ForegroundColor Green
            $results.Add([pscustomobject]@{ Table=$tableName; Status="Updated"; Reason=""; Previous=$prev; New=$TotalRetentionInDays })
        } catch {
            $msg = $_.Exception.Message
            Write-Host "Failed to update '$tableName'." -ForegroundColor Red
            Write-Host $msg -ForegroundColor DarkRed
            $results.Add([pscustomobject]@{ Table=$tableName; Status="Failed"; Reason=$msg; Previous=$prev; New=$TotalRetentionInDays })
        }
    } else {
        $results.Add([pscustomobject]@{ Table=$tableName; Status="WhatIf"; Reason="ShouldProcess declined"; Previous=$prev; New=$TotalRetentionInDays })
    }
}

$timestamp = Get-Date -Format "yyyyMMdd-HHmmss"
$reportPath = Join-Path $PWD "law-totalretention-results-$timestamp.csv"
$results | Export-Csv -NoTypeInformation -Path $reportPath

Write-Host ""
Write-Host "Completed. Report saved to: $reportPath" -ForegroundColor Cyan