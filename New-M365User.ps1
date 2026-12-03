#Requires -Version 7.0
#Requires -Modules Microsoft.Graph.Users, Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement

<#
.SYNOPSIS
    Creates a Microsoft 365 user and completes the full onboarding sequence in one call.

.DESCRIPTION
    Creates the account in Entra ID, sets the usage location (required before any license can be
    assigned), assigns a license by SKU part number, adds the user to the requested groups and sets
    the manager. Prints a summary suitable for pasting into a service desk ticket.

    Steps after account creation are non-fatal: if a group is missing or a license has no seats left,
    the script reports it and continues, so a single bad parameter does not leave a half-created user.

.PARAMETER DisplayName
    Full display name, e.g. "Jane Doe".

.PARAMETER UserPrincipalName
    The UPN / sign-in address, e.g. "jane.doe@contoso.com".

.PARAMETER UsageLocation
    Two-letter ISO country code. Required by Microsoft before a license can be assigned.

.PARAMETER LicenseSku
    SKU part number to assign, e.g. "SPE_E3". Run Get-LicenseReport.ps1 to list what the tenant has.

.PARAMETER Groups
    Display names of groups to add the user to.

.PARAMETER ManagerUpn
    UPN of the user's manager.

.EXAMPLE
    ./New-M365User.ps1 -DisplayName "Jane Doe" -UserPrincipalName "jane.doe@contoso.com" `
        -JobTitle "Accountant" -Department "Finance" -UsageLocation "US" -LicenseSku "SPE_E3"
#>

[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)][string]   $DisplayName,
    [Parameter(Mandatory)][string]   $UserPrincipalName,
    [string]                         $GivenName,
    [string]                         $Surname,
    [string]                         $JobTitle,
    [string]                         $Department,
    [Parameter(Mandatory)]
    [ValidatePattern('^[A-Z]{2}$')]
    [string]                         $UsageLocation,
    [string]                         $LicenseSku,
    [string[]]                       $Groups = @(),
    [string]                         $ManagerUpn
)

$ErrorActionPreference = 'Stop'

function Write-Step { param($Message) Write-Host "  -> $Message" -ForegroundColor Cyan }
function Write-Ok   { param($Message) Write-Host "  OK $Message" -ForegroundColor Green }
function Write-Warn { param($Message) Write-Host "  !! $Message" -ForegroundColor Yellow }

# --- Connect -----------------------------------------------------------------

$requiredScopes = @(
    'User.ReadWrite.All'
    'Group.ReadWrite.All'
    'Organization.Read.All'
    'Directory.ReadWrite.All'
)

if (-not (Get-MgContext)) {
    Write-Step "Connecting to Microsoft Graph"
    Connect-MgGraph -Scopes $requiredScopes -NoWelcome
}

# --- Guard: does the user already exist? -------------------------------------

$existing = Get-MgUser -Filter "userPrincipalName eq '$UserPrincipalName'" -ErrorAction SilentlyContinue
if ($existing) {
    throw "A user with UPN '$UserPrincipalName' already exists (id $($existing.Id)). Aborting."
}

# --- Create the account ------------------------------------------------------

# Generated rather than passed as a parameter so the password never ends up in shell history
# or in a script file. It must be changed at first sign-in.
$initialPassword = -join (
    (65..90)  + (97..122) + (48..57) + (33,35,36,37,38,42) |
    Get-Random -Count 16 |
    ForEach-Object { [char]$_ }
)

$mailNickname = ($UserPrincipalName -split '@')[0]

$userParams = @{
    DisplayName       = $DisplayName
    UserPrincipalName = $UserPrincipalName
    MailNickname      = $mailNickname
    AccountEnabled    = $true
    UsageLocation     = $UsageLocation
    PasswordProfile   = @{
        Password                             = $initialPassword
        ForceChangePasswordNextSignIn        = $true
        ForceChangePasswordNextSignInWithMfa = $false
    }
}

foreach ($optional in 'GivenName','Surname','JobTitle','Department') {
    $value = Get-Variable -Name $optional -ValueOnly
    if ($value) { $userParams[$optional] = $value }
}

if (-not $PSCmdlet.ShouldProcess($UserPrincipalName, "Create Microsoft 365 user")) { return }

Write-Step "Creating account $UserPrincipalName"
$user = New-MgUser @userParams
Write-Ok "Created (id $($user.Id))"

# --- Assign license ----------------------------------------------------------

if ($LicenseSku) {
    try {
        $sku = Get-MgSubscribedSku -All | Where-Object SkuPartNumber -eq $LicenseSku
        if (-not $sku) {
            Write-Warn "License SKU '$LicenseSku' not found in this tenant - skipped"
        }
        else {
            $available = $sku.PrepaidUnits.Enabled - $sku.ConsumedUnits
            if ($available -le 0) {
                Write-Warn "No seats available for '$LicenseSku' ($($sku.ConsumedUnits)/$($sku.PrepaidUnits.Enabled) used) - skipped"
            }
            else {
                Set-MgUserLicense -UserId $user.Id -AddLicenses @(@{ SkuId = $sku.SkuId }) -RemoveLicenses @() | Out-Null
                Write-Ok "Assigned $LicenseSku ($($available - 1) seats left)"
            }
        }
    }
    catch { Write-Warn "License assignment failed: $($_.Exception.Message)" }
}

# --- Group membership --------------------------------------------------------

foreach ($groupName in $Groups) {
    try {
        $escaped = $groupName.Replace("'", "''")
        $group = Get-MgGroup -Filter "displayName eq '$escaped'" -ErrorAction Stop | Select-Object -First 1
        if (-not $group) { Write-Warn "Group '$groupName' not found - skipped"; continue }

        New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $user.Id -ErrorAction Stop
        Write-Ok "Added to group '$groupName'"
    }
    catch { Write-Warn "Could not add to '$groupName': $($_.Exception.Message)" }
}

# --- Manager -----------------------------------------------------------------

if ($ManagerUpn) {
    try {
        $manager = Get-MgUser -Filter "userPrincipalName eq '$ManagerUpn'" -ErrorAction Stop
        if (-not $manager) { Write-Warn "Manager '$ManagerUpn' not found - skipped" }
        else {
            Set-MgUserManagerByRef -UserId $user.Id -BodyParameter @{
                '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($manager.Id)"
            }
            Write-Ok "Manager set to $ManagerUpn"
        }
    }
    catch { Write-Warn "Could not set manager: $($_.Exception.Message)" }
}

# --- Summary -----------------------------------------------------------------

Write-Host ""
Write-Host "User created" -ForegroundColor Green
Write-Host "  Display name : $DisplayName"
Write-Host "  Sign-in      : $UserPrincipalName"
Write-Host "  Object id    : $($user.Id)"
Write-Host "  License      : $(if ($LicenseSku) { $LicenseSku } else { 'none' })"
Write-Host "  Groups       : $(if ($Groups) { $Groups -join ', ' } else { 'none' })"
Write-Host ""
Write-Host "  Temporary password (must be changed at first sign-in):" -ForegroundColor Yellow
Write-Host "  $initialPassword" -ForegroundColor Yellow
Write-Host ""
Write-Host "  Deliver this password over a separate channel from the username, and do not store it." -ForegroundColor DarkGray
