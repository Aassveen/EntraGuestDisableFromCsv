# Entra Guest Disable From CSV

This repository contains a production-ready PowerShell script that uses the Microsoft Graph PowerShell SDK to disable guest users from a CSV file and add them to a date-stamped security group in Microsoft Entra ID.

## Contents

- Disable-EntraGuestUsersFromCsv.ps1
- examples/sample-input-andeby.csv
- examples/sample-report-andeby.csv

## What The Script Does

- Reads users from the CSV column UserPrincipalName
- Creates or reuses the group Auto-Gjest-Disabled-DDMMYYYY
- Verifies that each user is a Guest
- Disables the account when AccountEnabled is True
- Adds the user to the group (also when already disabled)
- Continues processing even if one user fails
- Exports a detailed result report per user

## Requirements

- PowerShell 7+
- Microsoft Graph PowerShell SDK
- Sufficient Microsoft Graph permissions

Install the module if needed:

```powershell
Install-Module Microsoft.Graph -Scope CurrentUser
```

## Required Graph Scopes

- User.ReadWrite.All
- Group.ReadWrite.All
- GroupMember.ReadWrite.All

## CSV Format

The CSV file must include this column:

UserPrincipalName

See sample file:

- examples/sample-input-andeby.csv

## Recommended Operational Routine

1. Run with WhatIf first.
2. Verify expected actions in console output.
3. Run without WhatIf to apply changes.
4. Review and archive the report for audit purposes.

## Examples

WhatIf dry run:

```powershell
.\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\examples\sample-input-andeby.csv" -ReportPath ".\reports\DisableGuestReport.csv" -WhatIf
```

Production run:

```powershell
.\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\examples\sample-input-andeby.csv" -ReportPath ".\reports\DisableGuestReport.csv"
```

## Report Fields

- UserPrincipalName
- DisplayName
- ObjectId
- GuestStatus
- AccountEnabledBefore
- AccountEnabledAfter
- AddedToGroup
- Result
- ErrorMessage

## Security

- The script uses modern Graph cmdlets (no AzureAD/MSOnline modules)
- WhatIf is supported for safe validation before execution
- Error handling is implemented with try/catch so one failure does not stop the full run

## Disclaimer

The sample data in examples is fictional Andeby data for testing and documentation.
