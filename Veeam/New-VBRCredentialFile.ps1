<#
.SYNOPSIS
    Creates an encrypted credential XML file for use with Export-VBRUserRoleReport.ps1.

.DESCRIPTION
    Prompts for a username and password, then exports the credential to an XML file
    using Export-Clixml. The password is encrypted with the Windows Data Protection
    API (DPAPI), which means the file can only be decrypted by:
      - The SAME user account that created it
      - On the SAME computer where it was created

    Run this script on the machine that will execute the report script, logged on
    as the account that will run it (e.g. the scheduled task service account).

.PARAMETER Path
    Destination path of the credential XML file.
    Default: .\VBRCredential.xml

.EXAMPLE
    .\New-VBRCredentialFile.ps1 -Path 'C:\Scripts\Veeam\VBRCredential.xml'
#>

[CmdletBinding()]
param (
    [Parameter()]
    [string]$Path = '.\VBRCredential.xml'
)

$credential = Get-Credential -Message 'Enter the account used to log in to the Veeam Backup & Replication server (e.g. DOMAIN\svc_veeam)'

if (-not $credential) {
    Write-Warning 'No credential entered. Nothing was saved.'
    return
}

try {
    $credential | Export-Clixml -Path $Path -ErrorAction Stop
    Write-Host "Credential file saved to: $((Resolve-Path $Path).Path)" -ForegroundColor Green
    Write-Host 'NOTE: This file can only be decrypted by this user account on this computer.' -ForegroundColor Yellow
}
catch {
    Write-Error "Failed to save credential file: $($_.Exception.Message)"
}
