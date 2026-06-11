<#
.SYNOPSIS
    Saves SMTP credentials to an encrypted file for use by Get-ExpiringADAccounts.ps1

.DESCRIPTION
    Prompts for username/password and stores them as a DPAPI-encrypted credential file
    (smtp-credential.xml). DPAPI ties the encryption to the current user AND machine,
    so this must be run as the same account the scheduled task runs as.

    For SYSTEM: psexec -s -i powershell -File "C:\Scripts\Save-SmtpCredential.ps1"

.NOTES
    The credential file can only be decrypted by the same user on the same machine.
#>

$ScriptDir = if ($PSScriptRoot) { $PSScriptRoot } else { $PWD.Path }
$credFile  = Join-Path $ScriptDir "smtp-credential.xml"

Write-Host "Save SMTP Credential" -ForegroundColor Cyan
Write-Host "Running as: $([System.Security.Principal.WindowsIdentity]::GetCurrent().Name)" -ForegroundColor Yellow
Write-Host "Credential file: $credFile" -ForegroundColor Yellow
Write-Host ""

$cred = Get-Credential -Message "Enter SMTP credentials (username + password)"

if ($cred) {
    $cred | Export-Clixml -Path $credFile
    Write-Host "Credential saved to $credFile" -ForegroundColor Green
}
else {
    Write-Host "No credential provided -- file not created." -ForegroundColor Red
}
