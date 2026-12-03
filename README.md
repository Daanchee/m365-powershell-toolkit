# M365 PowerShell Toolkit

A small set of PowerShell scripts for day-to-day Microsoft 365 administration: user provisioning,
offboarding, license reporting and mailbox reporting. Built with the Microsoft Graph PowerShell SDK.

I wrote these because the same three or four tasks came up every week in corporate IT support, each of
them a multi-step manual checklist that was easy to get wrong under pressure. Turning them into scripts
made them repeatable, auditable and fast.

## Why this exists

A typical onboarding by hand looks like this: create the user in Entra ID, set usage location, assign a
license, wait for the mailbox to provision, add the user to the right groups, set the manager, then write
the credentials down somewhere. That is seven places to make a mistake, and nobody remembers which step
they were on when the phone rings.

`New-M365User.ps1` does the whole thing from one command and prints a summary you can paste into a ticket.

## Requirements

- PowerShell 7+
- Microsoft Graph PowerShell SDK: `Install-Module Microsoft.Graph -Scope CurrentUser`
- An account with the appropriate Entra ID role (User Administrator or higher for the write scripts)

## Scripts

| Script | What it does |
|---|---|
| `New-M365User.ps1` | Creates a user, sets usage location, assigns a license, adds group memberships and sets the manager — in one call. |
| `Disable-M365User.ps1` | Offboarding: blocks sign-in, revokes active sessions, converts the mailbox to shared, removes licenses and strips group memberships. |
| `Get-LicenseReport.ps1` | Reports license SKUs with consumed vs. available units, and flags SKUs about to run out. |
| `Get-MailboxReport.ps1` | Reports mailbox sizes and quota usage, flagging mailboxes close to their limit. |

## Usage

```powershell
# Onboarding
./New-M365User.ps1 -DisplayName "Jane Doe" -UserPrincipalName "jane.doe@contoso.com" `
    -JobTitle "Accountant" -Department "Finance" -UsageLocation "US" `
    -LicenseSku "SPE_E3" -Groups "All Staff","Finance" -ManagerUpn "controller@contoso.com"

# Offboarding
./Disable-M365User.ps1 -UserPrincipalName "jane.doe@contoso.com" -ConvertToShared

# Reporting
./Get-LicenseReport.ps1 -WarnBelow 5
./Get-MailboxReport.ps1 -WarnAbovePercent 85 -ExportCsv ./mailbox-report.csv
```

Every script that writes supports `-WhatIf`, so you can see what would happen before it happens.

## Notes

- These are written against a generic tenant. Group names, SKUs and usage locations are parameters, not
  hardcoded values.
- `Disable-M365User.ps1` is deliberately conservative: it blocks and revokes rather than deleting, so the
  account and its data are recoverable while the offboarding is reviewed.
- Mailbox conversion to shared requires the Exchange Online module and is skipped with a warning if it is
  not available.

## License

MIT
