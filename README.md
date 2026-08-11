# Entra Guest Disable From CSV

Dette repoet inneholder et produksjonsrettet PowerShell-script som bruker Microsoft Graph PowerShell SDK til å deaktivere gjestebrukere basert på CSV, og legge dem i en datostemplet sikkerhetsgruppe i Entra ID.

## Innhold

- Disable-EntraGuestUsersFromCsv.ps1
- examples/sample-input-andeby.csv
- examples/sample-report-andeby.csv

## Hva scriptet gjør

- Leser brukere fra CSV-kolonnen UserPrincipalName
- Oppretter eller gjenbruker gruppen Auto-Gjest-Disabled-DDMMYYYY
- Verifiserer at brukeren er Guest
- Deaktiverer konto når AccountEnabled er True
- Legger bruker i gruppen (også når bruker allerede er deaktivert)
- Fortsetter videre ved feil per bruker
- Eksporterer rapport med full status per bruker

## Krav

- PowerShell 7+
- Microsoft Graph PowerShell SDK
- Tilstrekkelige Graph-rettigheter

Installer modul ved behov:

Install-Module Microsoft.Graph -Scope CurrentUser

## Nødvendige Graph scopes

- User.ReadWrite.All
- Group.ReadWrite.All
- GroupMember.ReadWrite.All

## CSV-format

CSV må inneholde kolonnen:

UserPrincipalName

Se eksempel:

- examples/sample-input-andeby.csv

## Anbefalt driftsrutine

1. Kjør først med WhatIf
2. Verifiser resultat i konsoll
3. Kjør uten WhatIf for faktisk endring
4. Kontroller rapportfil og arkiver for revisjon

## Eksempler

WhatIf-test:

.\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\examples\sample-input-andeby.csv" -ReportPath ".\reports\DisableGuestReport.csv" -WhatIf

Produksjonskjøring:

.\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\examples\sample-input-andeby.csv" -ReportPath ".\reports\DisableGuestReport.csv"

## Rapportfelter

- UserPrincipalName
- DisplayName
- ObjectId
- GuestStatus
- AccountEnabledBefore
- AccountEnabledAfter
- AddedToGroup
- Result
- ErrorMessage

## Sikkerhet

- Scriptet bruker moderne Graph-cmdlets (ingen AzureAD/MSOnline)
- WhatIf er støttet for trygg validering
- Feilhåndtering er implementert med try/catch slik at én feil ikke stopper hele kjøringen

## Ansvarsfraskrivelse

Eksempeldata i examples er fiktive Andeby-data for test/dokumentasjon.
