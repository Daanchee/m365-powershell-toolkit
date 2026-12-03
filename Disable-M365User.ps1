#Requires -Version 7.0
#Requires -Modules Microsoft.Graph.Users, Microsoft.Graph.Groups

<#
.SYNOPSIS
    Offboards a Microsoft 365 user: blocks sign-in, revokes sessions, removes licenses and groups,
    and optionally converts the mailbox to shared.

.DESCRIPTION
    Deliberately non-destructive. The account is blocked and stripped, never deleted, so the data stays
    recoverable while the offboarding is reviewed and any legal hold period runs out.

    Order matters here. Sign-in is blocked and sessions are revoked FIRST, before anything else, so the
    user cannot keep working from an already-authenticated session while the rest of the steps run.
    The mailbox is converted to shared BEFORE the license is removed, because conversion needs the
    license to still be attached.

.PARAMETER UserPrincipalName
    UPN of the departing user.

.PARAMETER ConvertToShared
    Convert the mailbox to a shared mailbox so colleagues keep access without consuming a license.
    Requires the ExchangeOnlineManagement module.

.PARAMETER GrantMailboxAccessTo
    UPN of a colleague who should receive FullAccess to the mailbox (typically the manager).

.PARAMETER KeepGroups
    Group display names to leave untouched (for example distribution lists that must keep the address).

.EXAMPLE
    ./Disable-M365User.ps1 -UserPrincipalName "jane.doe@contoso.com" -ConvertToShared `
        -GrantMailboxAccessTo "controller@contoso.com" -WhatIf
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string] $UserPrincipalName,
    [switch]                       $ConvertToShared,
    [string]                       $GrantMailboxAccessTo,
    [string[]]                     $KeepGroups = @()
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Message) Write-Host "  -> $Message" -ForegroundColor Cyan }
function Write-Ok   { param($Message) Write-Host "  OK $Message" -ForegroundColor Green }
function Write-Warn { param($Message) Write-Host "  !! $Message" -ForegroundColor Yellow }

$requiredScopes = @('User.ReadWrite.All','Group.ReadWrite.All','Directory.ReadWrite.All')

if (-not (Get-MgContext)) {
    Write-Step "Connecting to Microsoft Graph"
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}

$user = Get-MgUser -UserId $UserPrincipalName -Property Id,DisplayName,UserPrincipalName,AssignedLicenses -ErrorAction SilentlyContinue
if (-not $user) { throw "User '$UserPrincipalName' not found." }

Write-Host ""
Write-Host "Offboarding $($user.DisplayName) <$($user.UserPrincipalName)>" -ForegroundColor White
Write-Host ""

if (-not $PSCmdlet.ShouldProcess($UserPrincipalName, "Offboard Microsoft 365 user")) { return }

# --- 1. Block sign-in and revoke sessions (always first) ---------------------

Update-MgUser -UserId $user.Id -AccountEnabled:$false
Write-Ok "Sign-in blocked"

try {
    Revoke-MgUserSignInSession -UserId $user.Id | Out-Null
    Write-Ok "Active sessions and refresh tokens revoked"
}
catch { Write-Warn "Could not revoke sessions: $($_.Exception.Message)" }

# --- 2. Mailbox handling (before license removal) ----------------------------

if ($ConvertToShared -or $GrantMailboxAccessTo) {
    if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
        Write-Warn "ExchangeOnlineManagement module not installed - mailbox steps skipped"
    }
    else {
        try {
            Import-Module ExchangeOnlineManagement -ErrorAction Stop
            if (-not (Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
                Connect-ExchangeOnline -ShowBanner:$false
            }

            if ($ConvertToShared) {
                Set-Mailbox -Identity $UserPrincipalName -Type Shared
                Write-Ok "Mailbox converted to shared"
            }

            if ($GrantMailboxAccessTo) {
                Add-MailboxPermission -Identity $UserPrincipalName `
                                      -User $GrantMailboxAccessTo `
                                      -AccessRights FullAccess `
                                      -InheritanceType All `
                                      -AutoMapping:$true | Out-Null
                Write-Ok "FullAccess granted to $GrantMailboxAccessTo"
            }
        }
        catch { Write-Warn "Mailbox step failed: $($_.Exception.Message)" }
    }
}

# --- 3. Remove licenses ------------------------------------------------------

if ($user.AssignedLicenses.Count -gt 0) {
    try {
        $skuIds = $user.AssignedLicenses.SkuId
        Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $skuIds | Out-Null
        Write-Ok "Removed $($skuIds.Count) license(s)"
    }
    catch { Write-Warn "Could not remove licenses: $($_.Exception.Message)" }
}
else {
    Write-Step "No licenses assigned"
}

# --- 4. Strip group memberships ---------------------------------------------

$removed = 0
$kept    = 0

try {
    $memberships = Get-MgUserMemberOf -UserId $user.Id -All
    foreach ($m in $memberships) {
        # Directory roles and administrative units come back here too; only touch groups.
        if ($m.AdditionalProperties['@odata.type'] -ne '#microsoft.graph.group') { continue }

        $name = $m.AdditionalProperties['displayName']
        if ($KeepGroups -contains $name) {
            Write-Step "Keeping membership in '$name'"
            $kept++
            continue
        }

        try {
            Remove-MgGroupMemberByRef -GroupId $m.Id -DirectoryObjectId $user.Id -ErrorAction Stop
            $removed++
        }
        catch {
            # Dynamic groups and mail-enabled security groups cannot be edited this way.
            Write-Warn "Could not remove from '$name' (likely dynamic or mail-enabled): $($_.Exception.Message)"
        }
    }
    Write-Ok "Removed from $removed group(s), kept $kept"
}
catch { Write-Warn "Could not enumerate group memberships: $($_.Exception.Message)" }

# --- Summary -----------------------------------------------------------------

Write-Host ""
Write-Host "Offboarding complete for $UserPrincipalName" -ForegroundColor Green
Write-Host "  The account is blocked but NOT deleted. Data remains recoverable." -ForegroundColor DarkGray
Write-Host "  Remaining manual steps to confirm:" -ForegroundColor DarkGray
Write-Host "    - transfer OneDrive ownership" -ForegroundColor DarkGray
Write-Host "    - reassign ownership of any Teams, SharePoint sites or shared resources" -ForegroundColor DarkGray
Write-Host "    - collect hardware and revoke building access" -ForegroundColor DarkGray
