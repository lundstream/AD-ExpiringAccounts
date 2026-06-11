<#
.SYNOPSIS
    Sends individual email notifications for Active Directory accounts approaching expiration.

.DESCRIPTION
    Queries Active Directory for enabled user accounts with an AccountExpirationDate
    occurring between today and today + DaysUntilExpiration. For each account not
    already notified, sends a single email with account details in the body and
    attaches CSV and XML exports of that account's data.

.PARAMETER DaysUntilExpiration
    The number of days from today to use as the upper boundary for account expiration.
    Default: 30

.PARAMETER SmtpServer
    SMTP server hostname or IP address.

.PARAMETER SmtpPort
    SMTP server port. Default: 25

.PARAMETER Sender
    The FROM email address. If omitted but credentials are loaded, the credential username is used as fallback.

.PARAMETER Recipient
    The TO email address (ticketing system).

.PARAMETER UseSsl
    Switch to enable SSL for SMTP connection.

.PARAMETER CredentialFilePath
    Full path to the DPAPI-encrypted credential file.
    Default: .\smtp-credential.xml in the script's directory.

.PARAMETER StateFilePath
    Full path to the JSON state file that tracks sent notifications.
    Default: .\SentNotifications.json in the script's directory.

.EXAMPLE
    .\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com"

.NOTES
    Requires the ActiveDirectory PowerShell module.
    Run with an account that has read access to Active Directory.
    First run Save-SmtpCredential.ps1 as the same account that will execute this script.
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $false, HelpMessage = "Number of days until expiration to include.")]
    [ValidateRange(1, 3650)]
    [int]$DaysUntilExpiration = 30,

    [Parameter(Mandatory = $true, HelpMessage = "SMTP server hostname or IP.")]
    [string]$SmtpServer,

    [Parameter(Mandatory = $false, HelpMessage = "SMTP server port.")]
    [ValidateRange(1, 65535)]
    [int]$SmtpPort = 25,

    [Parameter(Mandatory = $false, HelpMessage = "Sender email address (fallback to credential username if omitted).")]
    [string]$Sender,

    [Parameter(Mandatory = $true, HelpMessage = "Recipient email address (ticketing system).")]
    [string]$Recipient,

    [Parameter(Mandatory = $false, HelpMessage = "Enable SSL for SMTP.")]
    [switch]$UseSsl,

    [Parameter(Mandatory = $false, HelpMessage = "Path to the DPAPI-encrypted credential file.")]
    [string]$CredentialFilePath,

    [Parameter(Mandatory = $false, HelpMessage = "Path to the JSON state file.")]
    [string]$StateFilePath
)

#region Functions

function Test-ADModuleAvailable {
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        throw "The ActiveDirectory PowerShell module is not installed. Install RSAT or run on a domain controller."
    }
    if (-not (Get-Module -Name ActiveDirectory)) {
        Import-Module ActiveDirectory -ErrorAction Stop
        Write-Verbose "ActiveDirectory module imported."
    }
}

function Get-ManagerInfo {
    param ([string]$ManagerDN)

    $empty = [PSCustomObject]@{
        ManagerSamAccountName = ""
        ManagerGivenName      = ""
        ManagerSurname        = ""
        ManagerMail           = ""
    }

    if ([string]::IsNullOrWhiteSpace($ManagerDN)) {
        return $empty
    }

    try {
        $manager = Get-ADUser -Identity $ManagerDN `
            -Properties SamAccountName, GivenName, Surname, Mail `
            -ErrorAction Stop

        return [PSCustomObject]@{
            ManagerSamAccountName = $manager.SamAccountName
            ManagerGivenName      = $manager.GivenName
            ManagerSurname        = $manager.Surname
            ManagerMail           = if ($manager.Mail) { $manager.Mail } else { "" }
        }
    }
    catch {
        Write-Verbose "Could not resolve manager '$ManagerDN': $_"
        return $empty
    }
}

function Get-ExpiringUsers {
    param (
        [datetime]$DateFrom,
        [datetime]$DateTo
    )

    Write-Verbose "Querying AD for accounts expiring between $($DateFrom.ToShortDateString()) and $($DateTo.ToShortDateString())."

    $dateFromFT = $DateFrom.ToFileTime()
    $dateToFT   = $DateTo.ToFileTime()

    $ldapFilter = "(&(objectCategory=person)(objectClass=user)(!(userAccountControl:1.2.840.113556.1.4.803:=2))(accountExpires>=$dateFromFT)(accountExpires<=$dateToFT))"

    $properties = @(
        "SamAccountName"
        "UserPrincipalName"
        "GivenName"
        "Surname"
        "Mail"
        "Company"
        "AccountExpirationDate"
        "Manager"
    )

    try {
        $users = @(Get-ADUser -LDAPFilter $ldapFilter -Properties $properties -ErrorAction Stop)
        Write-Verbose "Found $($users.Count) user(s) matching the criteria."
        return $users
    }
    catch {
        throw "Failed to query Active Directory: $_"
    }
}

function Build-ExportRecord {
    param (
        [object]$User,
        [PSCustomObject]$ManagerInfo,
        [datetime]$Today
    )

    $daysRemaining = [math]::Ceiling(($User.AccountExpirationDate - $Today).TotalDays)

    return [PSCustomObject]@{
        SamAccountName        = $User.SamAccountName
        UserPrincipalName     = if ($User.UserPrincipalName) { $User.UserPrincipalName } else { "" }
        GivenName             = $User.GivenName
        Surname               = $User.Surname
        Mail                  = if ($User.Mail) { $User.Mail } else { "" }
        Company               = if ($User.Company) { $User.Company } else { "" }
        AccountExpirationDate = $User.AccountExpirationDate.ToString("yyyy-MM-dd")
        DaysRemaining         = $daysRemaining
        ManagerSamAccountName = $ManagerInfo.ManagerSamAccountName
        ManagerGivenName      = $ManagerInfo.ManagerGivenName
        ManagerSurname        = $ManagerInfo.ManagerSurname
        ManagerMail           = $ManagerInfo.ManagerMail
    }
}

function Get-StateFile {
    param ([string]$Path)

    if (Test-Path -Path $Path) {
        try {
            return Get-Content -Path $Path -Raw | ConvertFrom-Json -ErrorAction Stop
        }
        catch {
            Write-Warning "State file is corrupted: $_. Re-initializing."
            return @()
        }
    }
    return @()
}

function Save-StateFile {
    param (
        [array]$State,
        [string]$Path
    )

    $state | ConvertTo-Json -Compress | Out-File -FilePath $Path -Encoding UTF8 -Force
}

function Test-AlreadyNotified {
    param (
        [array]$State,
        [string]$SamAccountName,
        [string]$ExpirationDate
    )

    $key = "$SamAccountName|$ExpirationDate"
    return $State | Where-Object { $_.Key -eq $key }
}

function Build-MailBody {
    param ([PSCustomObject]$Record)

    $lines = @(
        "Expiring Account Info",
        "-------------------------------",
        "Login Name  : $($Record.SamAccountName)",
        "First Name  : $($Record.GivenName)",
        "Last Name   : $($Record.Surname)",
        "Email       : $($Record.Mail)",
        "Company     : $($Record.Company)",
        "Expires     : $($Record.AccountExpirationDate)",
        "Days Left   : $($Record.DaysRemaining)",
        "",
        "Manager Info",
        "-------------------------------",
        "Login Name : $($Record.ManagerSamAccountName)",
        "First Name : $($Record.ManagerGivenName)",
        "Last Name  : $($Record.ManagerSurname)",
        "Email      : $($Record.ManagerMail)"
    )

    return $lines -join "`r`n"
}

function Send-Notification {
    param (
        [PSCustomObject]$Record,
        [string]$CsvPath,
        [string]$XmlPath,
        [string]$SmtpServer,
        [int]$SmtpPort,
        [string]$Sender,
        [string]$Recipient,
        [bool]$UseSsl,
        [System.Management.Automation.PSCredential]$Credential
    )

    $subject = "AD Account Expiring: $($Record.UserPrincipalName) ($($Record.AccountExpirationDate))"

    $body = Build-MailBody -Record $Record

    $mailParams = @{
        SmtpServer  = $SmtpServer
        Port        = $SmtpPort
        From        = $Sender
        To          = $Recipient
        Subject     = $subject
        Body        = $body
        Attachments = @($CsvPath, $XmlPath)
    }

    if ($UseSsl) {
        $mailParams["UseSsl"] = $true
    }

    if ($Credential) {
        $mailParams["Credential"] = $Credential
    }

    Send-MailMessage @mailParams
}

#endregion Functions

#region Main

try {
    Test-ADModuleAvailable

    if ([string]::IsNullOrWhiteSpace($CredentialFilePath)) {
        $CredentialFilePath = Join-Path -Path $PSScriptRoot -ChildPath "smtp-credential.xml"
        Write-Verbose "Using default credential file path: $CredentialFilePath"
    }

    if (Test-Path -Path $CredentialFilePath) {
        $smtpCredential = Import-Clixml -Path $CredentialFilePath
        Write-Verbose "SMTP credentials loaded from $CredentialFilePath"
    }
    else {
        $smtpCredential = $null
        Write-Warning "Credential file not found: $CredentialFilePath. Emails will be sent without authentication."
    }

    if ([string]::IsNullOrWhiteSpace($Sender) -and $smtpCredential) {
        $Sender = $smtpCredential.UserName
        Write-Verbose "Using credential user as sender: $Sender"
    }

    if ([string]::IsNullOrWhiteSpace($StateFilePath)) {
        $StateFilePath = Join-Path -Path $PSScriptRoot -ChildPath "SentNotifications.json"
        Write-Verbose "Using default state file path: $StateFilePath"
    }

    $state = Get-StateFile -Path $StateFilePath

    $today  = (Get-Date).Date
    $dateTo = $today.AddDays($DaysUntilExpiration)

    Write-Verbose "Expiration window: $($today.ToShortDateString()) to $($dateTo.ToShortDateString()) ($DaysUntilExpiration days)"

    $users = @(Get-ExpiringUsers -DateFrom $today -DateTo $dateTo)

    if ($users.Count -eq 0) {
        Write-Host "No expiring accounts found within the next $DaysUntilExpiration day(s)." -ForegroundColor Yellow
        exit 0
    }

    $total     = $users.Count
    $processed = 0
    $notified  = 0
    $skipped   = 0

    foreach ($user in $users) {
        $processed++
        $percentComplete = [math]::Round(($processed / $total) * 100)
        Write-Progress -Activity "Processing expiring accounts" `
            -Status "[$processed/$total] $($user.SamAccountName)" `
            -PercentComplete $percentComplete

        $expDate = $user.AccountExpirationDate.ToString("yyyy-MM-dd")
        Write-Verbose "Processing: $($user.SamAccountName) - expires $expDate"

        if (Test-AlreadyNotified -State $state -SamAccountName $user.SamAccountName -ExpirationDate $expDate) {
            Write-Verbose "Skipping $($user.SamAccountName) - already notified for expiration on $expDate"
            $skipped++
            continue
        }

        $managerInfo = Get-ManagerInfo -ManagerDN $user.Manager
        $record      = Build-ExportRecord -User $user -ManagerInfo $managerInfo -Today $today

        $tempDir = [System.IO.Path]::GetTempPath()
        $csvPath = Join-Path -Path $tempDir -ChildPath "${user.SamAccountName}_expiring.csv"
        $xmlPath = Join-Path -Path $tempDir -ChildPath "${user.SamAccountName}_expiring.xml"

        try {
            $record | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Force
            $record | Export-Clixml -Path $xmlPath -Encoding UTF8 -Force

            Send-Notification `
                -Record       $record `
                -CsvPath      $csvPath `
                -XmlPath      $xmlPath `
                -SmtpServer   $SmtpServer `
                -SmtpPort     $SmtpPort `
                -Sender       $Sender `
                -Recipient    $Recipient `
                -UseSsl       $UseSsl.IsPresent `
                -Credential   $smtpCredential

            $state += [PSCustomObject]@{
                Key       = "$($user.SamAccountName)|$expDate"
                NotifiedAt = (Get-Date -Format "yyyy-MM-ddTHH:mm:ssZ")
            }
            Save-StateFile -State $state -Path $StateFilePath

            $notified++
            Write-Verbose "Notified for $($user.SamAccountName)"
        }
        catch {
            Write-Warning "Failed to send notification for $($user.SamAccountName): $_"
        }
        finally {
            if (Test-Path $csvPath) { Remove-Item -Path $csvPath -Force }
            if (Test-Path $xmlPath) { Remove-Item -Path $xmlPath -Force }
        }
    }

    Write-Progress -Activity "Processing expiring accounts" -Completed

    Write-Host ""
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host " Notification Summary" -ForegroundColor Cyan
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host " Window          : Today to +$DaysUntilExpiration days"
    Write-Host " Total found     : $total"
    Write-Host " Notified        : $notified" -ForegroundColor Green
    Write-Host " Already sent    : $skipped" -ForegroundColor DarkGray
    Write-Host " State file      : $StateFilePath"
    Write-Host "========================================" -ForegroundColor Cyan
    Write-Host ""
}
catch {
    Write-Error "Script failed: $_"
    exit 1
}

#endregion Main

<#
.EXAMPLE USAGE

# Send with defaults (30 days, port 25, no SSL)
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com"

# 60-day window with SSL on port 587
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -SmtpPort 587 -Sender "ad-alerts@example.com" -Recipient "tickets@example.com" -UseSsl -DaysUntilExpiration 60

# Custom state file location
.\Get-ExpiringADAccounts.ps1 -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com" -StateFilePath "C:\State\SentNotifications.json"
#>
