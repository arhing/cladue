<#
.SYNOPSIS
    Extracts user and role assignments from a Veeam Backup & Replication server
    and sends the result as an HTML email report.

.DESCRIPTION
    The script:
      1. Imports the VBR login credential from an external XML file
         (created beforehand with New-VBRCredentialFile.ps1 / Export-Clixml).
      2. Connects to the VBR server.
      3. Collects all user/group role assignments (Get-VBRUserRoleAssignment).
      4. Builds a styled HTML report.
      5. Sends the report by email (inline HTML body, optional file attachment).

    Requirements:
      - Veeam Backup & Replication Console installed on the machine running the
        script (provides the Veeam.Backup.PowerShell module) - VBR v11 or later.
      - The credential XML file must be created by the SAME user on the SAME
        machine that runs this script (DPAPI encryption).

.PARAMETER VBRServer
    Hostname or IP address of the Veeam Backup & Replication server.

.PARAMETER CredentialFile
    Path to the XML credential file created with Export-Clixml.

.PARAMETER SmtpServer
    SMTP server used to send the report.

.PARAMETER SmtpPort
    SMTP port. Default: 25.

.PARAMETER UseSsl
    Use SSL/TLS for the SMTP connection.

.PARAMETER SmtpCredentialFile
    Optional path to a second XML credential file for SMTP authentication.
    If omitted, the mail is sent without authentication (anonymous relay).

.PARAMETER From
    Sender email address.

.PARAMETER To
    One or more recipient email addresses.

.PARAMETER AttachHtml
    Also attach the report as an .html file in addition to the inline body.

.PARAMETER ReportPath
    Folder where the HTML file is saved when -AttachHtml is used.
    Default: the system temp folder.

.EXAMPLE
    .\Export-VBRUserRoleReport.ps1 -VBRServer 'vbr01.corp.local' `
        -CredentialFile 'C:\Scripts\Veeam\VBRCredential.xml' `
        -SmtpServer 'smtp.corp.local' `
        -From 'veeam-reports@corp.local' `
        -To 'backup-admins@corp.local'

.EXAMPLE
    .\Export-VBRUserRoleReport.ps1 -VBRServer 'vbr01' `
        -CredentialFile '.\VBRCredential.xml' `
        -SmtpServer 'smtp.office365.com' -SmtpPort 587 -UseSsl `
        -SmtpCredentialFile '.\SmtpCredential.xml' `
        -From 'reports@corp.com' -To 'admin1@corp.com','admin2@corp.com' -AttachHtml
#>

[CmdletBinding()]
param (
    [Parameter(Mandatory = $true)]
    [string]$VBRServer,

    [Parameter(Mandatory = $true)]
    [string]$CredentialFile,

    [Parameter(Mandatory = $true)]
    [string]$SmtpServer,

    [Parameter()]
    [int]$SmtpPort = 25,

    [Parameter()]
    [switch]$UseSsl,

    [Parameter()]
    [string]$SmtpCredentialFile,

    [Parameter(Mandatory = $true)]
    [string]$From,

    [Parameter(Mandatory = $true)]
    [string[]]$To,

    [Parameter()]
    [switch]$AttachHtml,

    [Parameter()]
    [string]$ReportPath = $env:TEMP
)

$ErrorActionPreference = 'Stop'

#region --- Helper: HTML encoding ---------------------------------------------
function ConvertTo-HtmlEncoded {
    param ([string]$Text)
    if ([string]::IsNullOrEmpty($Text)) { return '' }
    return [System.Net.WebUtility]::HtmlEncode($Text)
}
#endregion

#region --- 1. Import VBR credential from XML ---------------------------------
Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Importing VBR credential from '$CredentialFile'..."

if (-not (Test-Path -Path $CredentialFile)) {
    throw "Credential file not found: $CredentialFile. Create it first with New-VBRCredentialFile.ps1."
}

try {
    $vbrCredential = Import-Clixml -Path $CredentialFile
    if ($vbrCredential -isnot [System.Management.Automation.PSCredential]) {
        throw 'The XML file does not contain a PSCredential object.'
    }
}
catch {
    throw "Failed to import credential from '$CredentialFile': $($_.Exception.Message) (Remember: the file must be created by the same user on the same machine.)"
}
#endregion

#region --- 2. Connect to VBR server ------------------------------------------
Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Loading Veeam PowerShell module..."

if (-not (Get-Module -Name Veeam.Backup.PowerShell -ListAvailable)) {
    throw 'Veeam.Backup.PowerShell module not found. Install the Veeam Backup & Replication Console on this machine.'
}
Import-Module Veeam.Backup.PowerShell -WarningAction SilentlyContinue

Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Connecting to VBR server '$VBRServer' as '$($vbrCredential.UserName)'..."

# Drop any leftover session from a previous run before opening a new one
Disconnect-VBRServer -ErrorAction SilentlyContinue

$connected = $false
try {
    Connect-VBRServer -Server $VBRServer -Credential $vbrCredential
    $connected = $true

    #region --- 3. Collect user and role assignments --------------------------
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Collecting user and role assignments..."

    $roleAssignments = Get-VBRUserRoleAssignment

    $reportData = foreach ($assignment in $roleAssignments) {
        [PSCustomObject]@{
            AccountName = $assignment.AccountName
            AccountType = if ($assignment.PSObject.Properties['AccountType']) { [string]$assignment.AccountType } else { 'N/A' }
            Roles       = ($assignment.Roles -join ', ')
        }
    }

    $reportData = @($reportData | Sort-Object -Property AccountName)
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Found $($reportData.Count) role assignment(s)."
    #endregion
}
finally {
    if ($connected) {
        Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Disconnecting from VBR server..."
        Disconnect-VBRServer -ErrorAction SilentlyContinue
    }
}
#endregion

#region --- 4. Build HTML report ----------------------------------------------
Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Building HTML report..."

$generatedAt = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'

$tableRows = if ($reportData.Count -gt 0) {
    ($reportData | ForEach-Object {
        @"
        <tr>
            <td>$(ConvertTo-HtmlEncoded $_.AccountName)</td>
            <td>$(ConvertTo-HtmlEncoded $_.AccountType)</td>
            <td>$(ConvertTo-HtmlEncoded $_.Roles)</td>
        </tr>
"@
    }) -join "`n"
}
else {
    '        <tr><td colspan="3" style="text-align:center;">No role assignments found.</td></tr>'
}

$htmlBody = @"
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
    body { font-family: Segoe UI, Arial, sans-serif; font-size: 13px; color: #333; margin: 20px; }
    h1   { font-size: 20px; color: #00543D; border-bottom: 3px solid #00B336; padding-bottom: 8px; }
    .meta { color: #666; margin-bottom: 16px; }
    .meta span { display: inline-block; margin-right: 24px; }
    table { border-collapse: collapse; width: 100%; max-width: 900px; }
    th   { background-color: #00543D; color: #fff; text-align: left; padding: 8px 12px; }
    td   { border-bottom: 1px solid #ddd; padding: 8px 12px; vertical-align: top; }
    tr:nth-child(even) td { background-color: #f4f8f6; }
    .footer { margin-top: 20px; font-size: 11px; color: #999; }
</style>
</head>
<body>
    <h1>Veeam Backup &amp; Replication &ndash; User and Role Assignment Report</h1>
    <div class="meta">
        <span><b>VBR Server:</b> $(ConvertTo-HtmlEncoded $VBRServer)</span>
        <span><b>Generated:</b> $generatedAt</span>
        <span><b>Total assignments:</b> $($reportData.Count)</span>
    </div>
    <table>
        <tr>
            <th>Account Name</th>
            <th>Account Type</th>
            <th>Assigned Role(s)</th>
        </tr>
$tableRows
    </table>
    <div class="footer">Automatically generated by Export-VBRUserRoleReport.ps1</div>
</body>
</html>
"@
#endregion

#region --- 5. Send email -----------------------------------------------------
Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Sending email report via '$SmtpServer:$SmtpPort'..."

$mailParams = @{
    SmtpServer = $SmtpServer
    Port       = $SmtpPort
    From       = $From
    To         = $To
    Subject    = "Veeam VBR User & Role Report - $VBRServer - $(Get-Date -Format 'yyyy-MM-dd')"
    Body       = $htmlBody
    BodyAsHtml = $true
    Encoding   = [System.Text.Encoding]::UTF8
}

if ($UseSsl) {
    $mailParams['UseSsl'] = $true
}

if ($SmtpCredentialFile) {
    if (-not (Test-Path -Path $SmtpCredentialFile)) {
        throw "SMTP credential file not found: $SmtpCredentialFile"
    }
    $mailParams['Credential'] = Import-Clixml -Path $SmtpCredentialFile
}

if ($AttachHtml) {
    $fileName = "VBR-UserRoleReport_$($VBRServer)_$(Get-Date -Format 'yyyyMMdd-HHmmss').html"
    $filePath = Join-Path -Path $ReportPath -ChildPath $fileName
    $htmlBody | Out-File -FilePath $filePath -Encoding utf8
    $mailParams['Attachments'] = $filePath
    Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Report file saved: $filePath"
}

Send-MailMessage @mailParams

Write-Host "[$(Get-Date -Format 'HH:mm:ss')] Report sent successfully to: $($To -join ', ')" -ForegroundColor Green
#endregion
