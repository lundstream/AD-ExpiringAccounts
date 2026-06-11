<#
.SYNOPSIS
    Installs or uninstalls a scheduled task that runs Get-ExpiringADAccounts.ps1.

.DESCRIPTION
    Registers a Windows Scheduled Task that periodically executes the
    Get-ExpiringADAccounts.ps1 script. Supports installation and uninstallation.
    Must be run with administrator privileges.

.PARAMETER Action
    Action to perform: Install or Uninstall. Default: Install.

.PARAMETER ScriptPath
    Full path to Get-ExpiringADAccounts.ps1.
    Default: same directory as this installer script.

.PARAMETER DaysUntilExpiration
    Days until expiration window passed to the main script. Default: 30.

.PARAMETER SmtpServer
    SMTP server hostname or IP address.

.PARAMETER SmtpPort
    SMTP server port. Default: 25.

.PARAMETER Sender
    Sender email address (fallback to credential username if omitted).

.PARAMETER Recipient
    Recipient email address (ticketing system).

.PARAMETER CredentialFilePath
    Path to the DPAPI-encrypted credential file.

.PARAMETER UseSsl
    Switch to enable SSL for SMTP connection.

.PARAMETER TaskName
    Name of the scheduled task. Default: AD-ExpiringAccounts.

.PARAMETER TaskDescription
    Description shown in Task Scheduler. Default: Sends email notifications for AD accounts expiring soon.

.PARAMETER RunAsUser
    The account under which the task runs.
    Default: SYSTEM

.PARAMETER RunAsPassword
    Password for RunAsUser if not using SYSTEM.

.PARAMETER TriggerTime
    Daily trigger time in HH:mm format. Default: 07:00.

.PARAMETER TriggerDaysInterval
    How many days between runs. Default: 1.

.EXAMPLE
    .\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com"

.EXAMPLE
    .\Install-ScheduledTask.ps1 -Action Uninstall

.NOTES
    Requires administrator privileges and the ScheduledTasks module (built-in on Windows Server 2012+/Windows 8+).
#>

[CmdletBinding(SupportsShouldProcess)]
param (
    [Parameter(Mandatory = $false)]
    [ValidateSet("Install", "Uninstall")]
    [string]$Action = "Install",

    [Parameter(Mandatory = $false)]
    [string]$ScriptPath,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 3650)]
    [int]$DaysUntilExpiration = 30,

    [Parameter(Mandatory = $true)]
    [string]$SmtpServer,

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 65535)]
    [int]$SmtpPort = 25,

    [Parameter(Mandatory = $false)]
    [string]$Sender = "",

    [Parameter(Mandatory = $true)]
    [string]$Recipient,

    [Parameter(Mandatory = $false)]
    [switch]$UseSsl,

    [Parameter(Mandatory = $false)]
    [string]$TaskName = "AD-ExpiringAccounts",

    [Parameter(Mandatory = $false)]
    [string]$TaskDescription = "Sends email notifications for AD accounts expiring within $DaysUntilExpiration days.",

    [Parameter(Mandatory = $false)]
    [string]$RunAsUser = "SYSTEM",

    [Parameter(Mandatory = $false)]
    [string]$RunAsPassword = "",

    [Parameter(Mandatory = $false)]
    [ValidatePattern("^\d{2}:\d{2}$")]
    [string]$TriggerTime = "07:00",

    [Parameter(Mandatory = $false)]
    [ValidateRange(1, 365)]
    [int]$TriggerDaysInterval = 1
)

#region Functions

function Assert-Administrator {
    $currentPrincipal = [Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()
    if (-not $currentPrincipal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        throw "This script must be run as Administrator."
    }
}

function Resolve-MainScriptPath {
    param ([string]$ProvidedPath)

    if (-not [string]::IsNullOrWhiteSpace($ProvidedPath)) {
        if (-not (Test-Path -Path $ProvidedPath -PathType Leaf)) {
            throw "ScriptPath not found: $ProvidedPath"
        }
        return $ProvidedPath
    }

    $defaultPath = Join-Path -Path $PSScriptRoot -ChildPath "Get-ExpiringADAccounts.ps1"
    if (-not (Test-Path -Path $defaultPath -PathType Leaf)) {
        throw "Get-ExpiringADAccounts.ps1 not found at '$defaultPath'. Use -ScriptPath to specify the location."
    }
    return $defaultPath
}

function Install-ExpiringAccountsTask {
    param (
        [string]$ResolvedScriptPath,
        [string]$Name,
        [string]$Description,
        [string]$RunUser,
        [string]$RunPassword,
        [string]$TrigTime,
        [int]$DaysInterval,
        [int]$Days,
        [string]$SmtpServer,
        [int]$SmtpPort,
        [string]$Sender,
        [string]$Recipient,
        [bool]$UseSsl
    )

    Write-Verbose "Building scheduled task components for '$Name'."

    $psArgs = "-NonInteractive -NoProfile -ExecutionPolicy Bypass -File `"$ResolvedScriptPath`" " +
              "-DaysUntilExpiration $Days " +
              "-SmtpServer `"$SmtpServer`" " +
              "-SmtpPort $SmtpPort " +
              "-Recipient `"$Recipient`""

    if (-not [string]::IsNullOrWhiteSpace($Sender)) {
        $psArgs += " -Sender `"$Sender`""
    }

    if ($UseSsl) {
        $psArgs += " -UseSsl"
    }

    $action = New-ScheduledTaskAction `
        -Execute "powershell.exe" `
        -Argument $psArgs

    $triggerAt = [datetime]::ParseExact($TrigTime, "HH:mm", $null)
    $trigger   = New-ScheduledTaskTrigger -Daily -At $triggerAt -DaysInterval $DaysInterval

    if ($RunUser -eq "SYSTEM") {
        $principal = New-ScheduledTaskPrincipal `
            -UserId "NT AUTHORITY\SYSTEM" `
            -LogonType ServiceAccount `
            -RunLevel Highest
    }
    else {
        $principal = New-ScheduledTaskPrincipal `
            -UserId $RunUser `
            -LogonType Password `
            -RunLevel Highest
    }

    $settings = New-ScheduledTaskSettingsSet `
        -ExecutionTimeLimit (New-TimeSpan -Hours 1) `
        -MultipleInstances IgnoreNew `
        -StartWhenAvailable `
        -RunOnlyIfNetworkAvailable

    if (Get-ScheduledTask -TaskName $Name -ErrorAction SilentlyContinue) {
        Write-Verbose "Removing existing task '$Name'."
        Unregister-ScheduledTask -TaskName $Name -Confirm:$false
    }

    $registerParams = @{
        TaskName    = $Name
        Description = $Description
        Action      = $action
        Trigger     = $trigger
        Principal   = $principal
        Settings    = $settings
        Force       = $true
    }

    if ($RunUser -ne "SYSTEM" -and -not [string]::IsNullOrWhiteSpace($RunPassword)) {
        $registerParams["Password"] = $RunPassword
    }

    Register-ScheduledTask @registerParams | Out-Null

    Write-Host ""
    Write-Host "========================================" -ForegroundColor Green
    Write-Host " Scheduled Task Installed Successfully" -ForegroundColor Green
    Write-Host "========================================" -ForegroundColor Green
    Write-Host " Task name   : $Name"
    Write-Host " Script      : $ResolvedScriptPath"
    Write-Host " Runs as     : $RunUser"
    Write-Host " Trigger     : Daily at $TrigTime (every $DaysInterval day(s))"
    Write-Host " Days window : $Days"
    Write-Host " SMTP server : $SmtpServer ($SmtpPort)"
    Write-Host " Sender      : $Sender"
    Write-Host " Recipient   : $Recipient"
    Write-Host " SSL         : $UseSsl"
    Write-Host "========================================" -ForegroundColor Green
    Write-Host ""
    Write-Host "To run the task immediately:" -ForegroundColor Cyan
    Write-Host "  Start-ScheduledTask -TaskName '$Name'" -ForegroundColor Cyan
    Write-Host ""
}

function Uninstall-ExpiringAccountsTask {
    param ([string]$Name)

    $task = Get-ScheduledTask -TaskName $Name -ErrorAction SilentlyContinue
    if (-not $task) {
        Write-Warning "Scheduled task '$Name' was not found. Nothing to remove."
        return
    }

    Unregister-ScheduledTask -TaskName $Name -Confirm:$false
    Write-Host "Scheduled task '$Name' has been removed." -ForegroundColor Yellow
}

#endregion Functions

#region Main

try {
    Assert-Administrator

    switch ($Action) {
        "Install" {
            $resolvedScript = Resolve-MainScriptPath -ProvidedPath $ScriptPath

            if ($PSCmdlet.ShouldProcess($TaskName, "Register scheduled task")) {
                Install-ExpiringAccountsTask `
                    -ResolvedScriptPath $resolvedScript `
                    -Name               $TaskName `
                    -Description        $TaskDescription `
                    -RunUser            $RunAsUser `
                    -RunPassword        $RunAsPassword `
                    -TrigTime           $TriggerTime `
                    -DaysInterval       $TriggerDaysInterval `
                    -Days               $DaysUntilExpiration `
                    -SmtpServer         $SmtpServer `
                    -SmtpPort           $SmtpPort `
                    -Sender             $Sender `
                    -Recipient          $Recipient `
                    -UseSsl             $UseSsl.IsPresent
            }
        }

        "Uninstall" {
            if ($PSCmdlet.ShouldProcess($TaskName, "Unregister scheduled task")) {
                Uninstall-ExpiringAccountsTask -Name $TaskName
            }
        }
    }
}
catch {
    Write-Error "Installer failed: $_"
    exit 1
}

#endregion Main

<#
.EXAMPLE USAGE

# Install with required SMTP params
.\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com"

# Install with SSL, custom schedule, and service account
.\Install-ScheduledTask.ps1 -Action Install `
    -SmtpServer "smtp.example.com" `
    -SmtpPort 587 `
    -Sender "ad-alerts@example.com" `
    -Recipient "tickets@example.com" `
    -UseSsl `
    -RunAsUser "DOMAIN\svc_reports" `
    -RunAsPassword "P@ssw0rd!" `
    -TriggerTime "06:30" `
    -DaysUntilExpiration 60

# Preview what would be registered
.\Install-ScheduledTask.ps1 -Action Install -SmtpServer "smtp.example.com" -Sender "ad-alerts@example.com" -Recipient "tickets@example.com" -WhatIf

# Uninstall
.\Install-ScheduledTask.ps1 -Action Uninstall
#>
