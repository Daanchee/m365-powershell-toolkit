#Requires -Version 7.0
#Requires -Modules ExchangeOnlineManagement

<#
.SYNOPSIS
    Reports Exchange Online mailbox sizes and quota usage, flagging mailboxes close to their limit.

.DESCRIPTION
    A mailbox that hits its quota stops receiving mail, and the first anyone hears about it is an angry
    user. This finds them a week earlier.

    Mailbox statistics come back as display strings like "12.4 GB (13,314,398,208 bytes)", so the byte
    count is parsed out of the parentheses rather than trusting the unit prefix.

.PARAMETER WarnAbovePercent
    Flag mailboxes using more than this percentage of their quota. Default 85.

.PARAMETER IncludeShared
    Include shared mailboxes in the report. Off by default, since they are usually archives.

.PARAMETER ExportCsv
    Optional path to write the report as CSV.

.EXAMPLE
    ./Get-MailboxReport.ps1 -WarnAbovePercent 90 -IncludeShared -ExportCsv ./mailboxes.csv
#>

[CmdletBinding()]
param(
    [ValidateRange(1,100)]
    [int]    $WarnAbovePercent = 85,
    [switch] $IncludeShared,
    [string] $ExportCsv
)

$ErrorActionPreference = 'Stop'

function ConvertTo-Bytes {
    <#
        Exchange returns sizes as "12.4 GB (13,314,398,208 bytes)". The exact byte count inside the
        parentheses is the only part worth trusting, so pull that out.
    #>
    param([string]$SizeString)

    if ([string]::IsNullOrWhiteSpace($SizeString)) { return 0 }
    if ($SizeString -match '\(([\d,\.]+)\s*bytes\)') {
        return [double](($Matches[1] -replace '[,\.]', ''))
    }
    return 0
}

if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
    Connect-ExchangeOnline -ShowBanner:$false
}

$types = if ($IncludeShared) { @('UserMailbox','SharedMailbox') } else { @('UserMailbox') }

Write-Host "Collecting mailboxes..." -ForegroundColor Cyan
$mailboxes = Get-ExoMailbox -ResultSize Unlimited -RecipientTypeDetails $types `
                            -Properties ProhibitSendReceiveQuota, RecipientTypeDetails

Write-Host "Reading statistics for $($mailboxes.Count) mailbox(es)..." -ForegroundColor Cyan

$report = foreach ($mb in $mailboxes) {
    try {
        $stats = Get-ExoMailboxStatistics -Identity $mb.PrimarySmtpAddress -Properties TotalItemSize, ItemCount, LastLogonTime -ErrorAction Stop

        $usedBytes  = ConvertTo-Bytes $stats.TotalItemSize.ToString()
        $quotaBytes = ConvertTo-Bytes $mb.ProhibitSendReceiveQuota.ToString()
        $percent    = if ($quotaBytes -gt 0) { [math]::Round(($usedBytes / $quotaBytes) * 100, 1) } else { $null }

        [pscustomobject]@{
            DisplayName   = $mb.DisplayName
            Address       = $mb.PrimarySmtpAddress
            Type          = $mb.RecipientTypeDetails
            UsedGB        = [math]::Round($usedBytes  / 1GB, 2)
            QuotaGB       = if ($quotaBytes -gt 0) { [math]::Round($quotaBytes / 1GB, 2) } else { 'unlimited' }
            PercentUsed   = $percent
            ItemCount     = $stats.ItemCount
            LastLogon     = $stats.LastLogonTime
            Status        = if ($null -ne $percent -and $percent -ge $WarnAbovePercent) { 'NEAR QUOTA' } else { 'OK' }
        }
    }
    catch {
        Write-Warning "Could not read statistics for $($mb.PrimarySmtpAddress): $($_.Exception.Message)"
    }
}

$report = $report | Sort-Object -Property UsedGB -Descending

$report | Format-Table DisplayName, Address, UsedGB, QuotaGB, PercentUsed, ItemCount, Status -AutoSize

$atRisk = $report | Where-Object Status -eq 'NEAR QUOTA'
if ($atRisk) {
    Write-Host ""
    Write-Host "Mailboxes above $WarnAbovePercent% of quota:" -ForegroundColor Yellow
    $atRisk | ForEach-Object {
        Write-Host "  $($_.DisplayName) <$($_.Address)> - $($_.PercentUsed)% ($($_.UsedGB) GB of $($_.QuotaGB) GB)" -ForegroundColor Yellow
    }
}
else {
    Write-Host ""
    Write-Host "No mailboxes above $WarnAbovePercent% of quota." -ForegroundColor Green
}

# Mailboxes nobody has signed into for a long time are often licenses that can be reclaimed.
$stale = $report | Where-Object { $_.LastLogon -and $_.LastLogon -lt (Get-Date).AddDays(-90) }
if ($stale) {
    Write-Host ""
    Write-Host "No sign-in for 90+ days (possible licenses to reclaim):" -ForegroundColor Cyan
    $stale | ForEach-Object { Write-Host "  $($_.Address) - last logon $($_.LastLogon.ToString('yyyy-MM-dd'))" -ForegroundColor Cyan }
}

if ($ExportCsv) {
    $report | Export-Csv -Path $ExportCsv -NoTypeInformation -Encoding UTF8
    Write-Host ""
    Write-Host "Report written to $ExportCsv" -ForegroundColor Green
}
