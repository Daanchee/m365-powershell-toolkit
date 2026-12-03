#Requires -Version 7.0
#Requires -Modules Microsoft.Graph.Identity.DirectoryManagement

<#
.SYNOPSIS
    Reports Microsoft 365 license consumption and flags SKUs that are about to run out.

.DESCRIPTION
    The problem this solves: you find out you are out of licenses at the worst possible moment, which is
    the morning someone new starts. This gives you the number before that happens.

    Also reports SKUs in warning or suspended state, which is usually a billing problem nobody noticed.

.PARAMETER WarnBelow
    Flag any SKU with fewer than this many seats available. Default 5.

.PARAMETER ExportCsv
    Optional path to write the report as CSV.

.EXAMPLE
    ./Get-LicenseReport.ps1 -WarnBelow 10 -ExportCsv ./licenses.csv
#>

[CmdletBinding()]
param(
    [int]    $WarnBelow = 5,
    [string] $ExportCsv
)

$ErrorActionPreference = 'Stop'

if (-not (Get-MgContext)) {
    Connect-MgGraph -Scopes 'Organization.Read.All' -NoWelcome
}

# Friendly names for the SKUs that come up most often. Anything not listed falls back to the
# SKU part number, which is ugly but unambiguous.
$friendlyNames = @{
    'SPE_E3'                      = 'Microsoft 365 E3'
    'SPE_E5'                      = 'Microsoft 365 E5'
    'SPB'                         = 'Microsoft 365 Business Premium'
    'O365_BUSINESS_PREMIUM'       = 'Microsoft 365 Business Standard'
    'O365_BUSINESS_ESSENTIALS'    = 'Microsoft 365 Business Basic'
    'ENTERPRISEPACK'              = 'Office 365 E3'
    'ENTERPRISEPREMIUM'           = 'Office 365 E5'
    'EXCHANGESTANDARD'            = 'Exchange Online Plan 1'
    'EXCHANGEENTERPRISE'          = 'Exchange Online Plan 2'
    'POWER_BI_PRO'                = 'Power BI Pro'
    'PROJECTPROFESSIONAL'         = 'Project Plan 3'
    'VISIOCLIENT'                 = 'Visio Plan 2'
    'AAD_PREMIUM'                 = 'Entra ID P1'
    'AAD_PREMIUM_P2'              = 'Entra ID P2'
}

$skus = Get-MgSubscribedSku -All

$report = foreach ($sku in $skus) {
    $total     = $sku.PrepaidUnits.Enabled
    $used      = $sku.ConsumedUnits
    $available = $total - $used
    $percent   = if ($total -gt 0) { [math]::Round(($used / $total) * 100, 1) } else { 0 }

    [pscustomobject]@{
        Product        = if ($friendlyNames.ContainsKey($sku.SkuPartNumber)) { $friendlyNames[$sku.SkuPartNumber] } else { $sku.SkuPartNumber }
        SkuPartNumber  = $sku.SkuPartNumber
        Total          = $total
        Used           = $used
        Available      = $available
        PercentUsed    = $percent
        Warning        = $sku.PrepaidUnits.Warning
        Suspended      = $sku.PrepaidUnits.Suspended
        Status         = if ($available -lt 0)           { 'OVER-ASSIGNED' }
                         elseif ($available -le $WarnBelow) { 'LOW' }
                         else                            { 'OK' }
    }
}

$report = $report | Sort-Object Available

$report | Format-Table Product, Total, Used, Available, PercentUsed, Status -AutoSize

# --- Call out the problems explicitly rather than hoping someone reads the table ---

$problems = $report | Where-Object Status -ne 'OK'
if ($problems) {
    Write-Host ""
    Write-Host "Attention:" -ForegroundColor Yellow
    foreach ($p in $problems) {
        $color = if ($p.Status -eq 'OVER-ASSIGNED') { 'Red' } else { 'Yellow' }
        Write-Host "  $($p.Product): $($p.Available) seat(s) available of $($p.Total)" -ForegroundColor $color
    }
}

$inWarning = $report | Where-Object { $_.Warning -gt 0 -or $_.Suspended -gt 0 }
if ($inWarning) {
    Write-Host ""
    Write-Host "Subscriptions in warning or suspended state (usually a billing issue):" -ForegroundColor Red
    $inWarning | ForEach-Object {
        Write-Host "  $($_.Product): $($_.Warning) in warning, $($_.Suspended) suspended" -ForegroundColor Red
    }
}

if ($ExportCsv) {
    $report | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
    Write-Host ""
    Write-Host "Report written to $ExportCsv" -ForegroundColor Green
}
