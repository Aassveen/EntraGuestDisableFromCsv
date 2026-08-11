<#
.SYNOPSIS
    Disables guest users in Microsoft Entra ID based on a CSV input file.

.DESCRIPTION
    Reads UserPrincipalName values from a CSV file, creates or reuses a dated
    security group, disables guest accounts, adds them to that group, and exports
    a processing report to CSV.

.NOTES
    Required Microsoft Graph scopes:
    - User.ReadWrite.All
    - Group.ReadWrite.All
    - GroupMember.ReadWrite.All

.EXAMPLE
    .\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\input.csv" -ReportPath ".\reports\DisableGuestReport.csv"

.EXAMPLE
    .\Disable-EntraGuestUsersFromCsv.ps1 -CsvPath ".\input.csv" -ReportPath ".\reports\DisableGuestReport.csv" -WhatIf
#>

[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$CsvPath,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$ReportPath
)

#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$script:RequiredScopes = @(
    'User.ReadWrite.All',
    'Group.ReadWrite.All',
    'GroupMember.ReadWrite.All'
)

function Write-Log {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$Message,

        [Parameter(Mandatory = $false)]
        [ValidateSet('INFO', 'SUCCESS', 'WARNING', 'ERROR')]
        [string]$Level = 'INFO'
    )

    $prefix = "[$Level]"
    switch ($Level) {
        'SUCCESS' { Write-Host "$prefix $Message" -ForegroundColor Green }
        'WARNING' { Write-Host "$prefix $Message" -ForegroundColor Yellow }
        'ERROR' { Write-Host "$prefix $Message" -ForegroundColor Red }
        default { Write-Host "$prefix $Message" -ForegroundColor White }
    }
}

function Connect-Graph {
    [CmdletBinding()]
    param()

    if (-not (Get-Module -ListAvailable -Name Microsoft.Graph)) {
        throw 'Microsoft.Graph module not found. Install with: Install-Module Microsoft.Graph -Scope CurrentUser'
    }

    Write-Log -Message 'Connecting to Microsoft Graph...' -Level INFO
    Connect-MgGraph -Scopes $script:RequiredScopes -NoWelcome | Out-Null

    $context = Get-MgContext
    if ($null -eq $context) {
        throw 'Graph context is null after authentication.'
    }

    $missingScopes = @($script:RequiredScopes | Where-Object { $context.Scopes -notcontains $_ })
    if ($missingScopes.Count -gt 0) {
        throw "Missing required scopes: $($missingScopes -join ', ')"
    }

    Write-Log -Message "Connected to tenant $($context.TenantId)" -Level SUCCESS
}

function Get-OrCreateDisableGroup {
    [CmdletBinding()]
    param()

    $groupName = 'Auto-Gjest-Disabled-{0}' -f (Get-Date -Format 'ddMMyyyy')
    $safeGroupName = $groupName.Replace("'", "''")

    Write-Log -Message "Looking up group '$groupName'..." -Level INFO

    $existing = Get-MgGroup -Filter "displayName eq '$safeGroupName' and securityEnabled eq true and mailEnabled eq false" -Property Id,DisplayName,SecurityEnabled,MailEnabled,GroupTypes -All
    $group = $existing | Select-Object -First 1

    if ($null -ne $group) {
        Write-Log -Message "Reusing existing group: $($group.DisplayName) ($($group.Id))" -Level SUCCESS
        return $group
    }

    if ($PSCmdlet.ShouldProcess($groupName, 'Create Entra security group')) {
        $mailNicknameBase = ($groupName -replace '[^a-zA-Z0-9]', '').ToLowerInvariant()
        if ([string]::IsNullOrWhiteSpace($mailNicknameBase)) {
            $mailNicknameBase = 'autogjestdisabled'
        }

        # Ensure a unique and valid mailNickname even though this is not an M365 group.
        $mailNickname = "{0}{1}" -f $mailNicknameBase.Substring(0, [Math]::Min($mailNicknameBase.Length, 40)), (Get-Random -Minimum 1000 -Maximum 9999)

        $group = New-MgGroup -DisplayName $groupName -Description 'Auto-created group containing guest users disabled by automation' -MailEnabled:$false -MailNickname $mailNickname -SecurityEnabled:$true
        Write-Log -Message "Created group: $($group.DisplayName) ($($group.Id))" -Level SUCCESS
        return $group
    }

    Write-Log -Message "WhatIf: would create group '$groupName'." -Level INFO
    return [pscustomobject]@{
        Id = 'WHATIF-GROUP-ID'
        DisplayName = $groupName
        SecurityEnabled = $true
        MailEnabled = $false
        GroupTypes = @()
    }
}

function Disable-GuestUser {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [object]$User
    )

    $before = [bool]$User.AccountEnabled
    $after = $before

    if ($before) {
        if ($PSCmdlet.ShouldProcess($User.UserPrincipalName, 'Disable guest account')) {
            Update-MgUser -UserId $User.Id -BodyParameter @{ accountEnabled = $false }
            $after = $false
            Write-Log -Message "Disabled guest user: $($User.UserPrincipalName)" -Level SUCCESS
        }
        else {
            $after = $before
            Write-Log -Message "WhatIf: would disable guest user: $($User.UserPrincipalName)" -Level INFO
        }
    }
    else {
        Write-Log -Message "User already disabled: $($User.UserPrincipalName)" -Level INFO
    }

    return [pscustomobject]@{
        AccountEnabledBefore = $before
        AccountEnabledAfter = $after
    }
}

function Add-GuestToGroup {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$GroupId,

        [Parameter(Mandatory = $true)]
        [object]$User
    )

    if ($GroupId -eq 'WHATIF-GROUP-ID') {
        Write-Log -Message "WhatIf: would add $($User.UserPrincipalName) to target group." -Level INFO
        return $true
    }

    $membershipUri = "https://graph.microsoft.com/v1.0/groups/$GroupId/members/$($User.Id)"

    try {
        Invoke-MgGraphRequest -Method GET -Uri $membershipUri | Out-Null
        Write-Log -Message "User already member of group: $($User.UserPrincipalName)" -Level INFO
        return $false
    }
    catch {
        $message = $_.Exception.Message
        $statusCode = $null
        if ($_.Exception.PSObject.Properties.Name -contains 'ResponseStatusCode') {
            $statusCode = [int]$_.Exception.ResponseStatusCode
        }

        $isNotFound = $false
        if ($statusCode -eq 404) {
            $isNotFound = $true
        }
        elseif ($message -match '404|NotFound|Request_ResourceNotFound|does not exist') {
            $isNotFound = $true
        }

        if (-not $isNotFound) {
            throw
        }
    }

    if ($PSCmdlet.ShouldProcess($User.UserPrincipalName, 'Add guest user to disable group')) {
        $body = @{
            '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$($User.Id)"
        }
        New-MgGroupMemberByRef -GroupId $GroupId -BodyParameter $body | Out-Null
        Write-Log -Message "Added user to group: $($User.UserPrincipalName)" -Level SUCCESS
        return $true
    }

    Write-Log -Message "WhatIf: would add user to group: $($User.UserPrincipalName)" -Level INFO
    return $true
}

function Export-Report {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [System.Collections.Generic.List[object]]$Rows,

        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $directory = Split-Path -Path $Path -Parent
    if (-not [string]::IsNullOrWhiteSpace($directory) -and -not (Test-Path -Path $directory)) {
        New-Item -Path $directory -ItemType Directory -Force | Out-Null
    }

    $Rows |
        Select-Object UserPrincipalName, DisplayName, ObjectId, GuestStatus, AccountEnabledBefore, AccountEnabledAfter, AddedToGroup, Result, ErrorMessage |
        Export-Csv -Path $Path -NoTypeInformation -Encoding UTF8

    Write-Log -Message "Report exported to: $Path" -Level SUCCESS
}

function Get-UserByUpn {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory = $true)]
        [string]$UserPrincipalName
    )

    try {
        return Get-MgUser -UserId $UserPrincipalName -Property Id,DisplayName,UserPrincipalName,UserType,AccountEnabled -ErrorAction Stop
    }
    catch {
        $msg = $_.Exception.Message
        if ($msg -match 'Request_ResourceNotFound|does not exist|NotFound') {
            return $null
        }
        throw
    }
}

try {
    if (-not (Test-Path -Path $CsvPath)) {
        throw "CSV file not found: $CsvPath"
    }

    $csvRows = Import-Csv -Path $CsvPath
    if ($csvRows.Count -eq 0) {
        throw 'CSV file is empty.'
    }

    if (-not ($csvRows[0].PSObject.Properties.Name -contains 'UserPrincipalName')) {
        throw "CSV is missing required column: UserPrincipalName"
    }

    Connect-Graph
    $group = Get-OrCreateDisableGroup

    $reportRows = New-Object System.Collections.Generic.List[object]
    $total = @($csvRows).Count
    $index = 0

    foreach ($entry in $csvRows) {
        $index++
        $upn = [string]$entry.UserPrincipalName

        $resultRow = [ordered]@{
            UserPrincipalName = $upn
            DisplayName = ''
            ObjectId = ''
            GuestStatus = ''
            AccountEnabledBefore = ''
            AccountEnabledAfter = ''
            AddedToGroup = ''
            Result = ''
            ErrorMessage = ''
        }

        Write-Progress -Activity 'Processing guest users' -Status "$index of $total" -PercentComplete (($index / [Math]::Max($total, 1)) * 100)

        try {
            if ([string]::IsNullOrWhiteSpace($upn)) {
                throw 'UserPrincipalName is empty.'
            }

            $user = Get-UserByUpn -UserPrincipalName $upn
            if ($null -eq $user) {
                throw "User not found in Entra ID: $upn"
            }

            $resultRow.DisplayName = [string]$user.DisplayName
            $resultRow.ObjectId = [string]$user.Id
            $resultRow.GuestStatus = [string]$user.UserType

            if ($user.UserType -ne 'Guest') {
                $resultRow.AccountEnabledBefore = [bool]$user.AccountEnabled
                $resultRow.AccountEnabledAfter = [bool]$user.AccountEnabled
                $resultRow.AddedToGroup = $false
                $resultRow.Result = 'Skipped-NotGuest'

                Write-Log -Message "Skipped non-guest user: $upn (UserType=$($user.UserType))" -Level WARNING
                [void]$reportRows.Add([pscustomobject]$resultRow)
                continue
            }

            $disableResult = Disable-GuestUser -User $user
            $added = Add-GuestToGroup -GroupId $group.Id -User $user

            $resultRow.AccountEnabledBefore = $disableResult.AccountEnabledBefore
            $resultRow.AccountEnabledAfter = $disableResult.AccountEnabledAfter
            $resultRow.AddedToGroup = $added
            $resultRow.Result = 'Success'

            [void]$reportRows.Add([pscustomobject]$resultRow)
            Write-Log -Message "Processed guest user: $upn" -Level SUCCESS
        }
        catch {
            $resultRow.Result = 'Failed'
            $resultRow.ErrorMessage = $_.Exception.Message
            if ([string]::IsNullOrWhiteSpace($resultRow.GuestStatus)) {
                $resultRow.GuestStatus = 'Unknown'
            }

            [void]$reportRows.Add([pscustomobject]$resultRow)
            Write-Log -Message "Failed to process $upn. $($_.Exception.Message)" -Level ERROR
            continue
        }
    }

    Write-Progress -Activity 'Processing guest users' -Completed
    Export-Report -Rows $reportRows -Path $ReportPath

    Write-Host ''
    Write-Host 'Processing summary:' -ForegroundColor Cyan
    Write-Host "Total rows: $($reportRows.Count)" -ForegroundColor Cyan
    Write-Host "Success: $(@($reportRows | Where-Object { $_.Result -eq 'Success' }).Count)" -ForegroundColor Cyan
    Write-Host "Failed: $(@($reportRows | Where-Object { $_.Result -eq 'Failed' }).Count)" -ForegroundColor Cyan
    Write-Host "Skipped (not guest): $(@($reportRows | Where-Object { $_.Result -eq 'Skipped-NotGuest' }).Count)" -ForegroundColor Cyan
}
catch {
    Write-Log -Message "Script failed: $($_.Exception.Message)" -Level ERROR
    throw
}
finally {
    try {
        Disconnect-MgGraph | Out-Null
    }
    catch {
        # Ignore disconnect errors.
    }
}
