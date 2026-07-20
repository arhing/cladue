# Veeam VBR User & Role Assignment Email Report

PowerShell scripts to extract user and role assignments from a Veeam Backup &
Replication (VBR) server and send them as a styled HTML email report. The VBR
login credential is imported from an external, encrypted XML file.

## Files

| File | Purpose |
|------|---------|
| `New-VBRCredentialFile.ps1` | One-time helper that prompts for a credential and saves it to an encrypted XML file (`Export-Clixml` / DPAPI). |
| `Export-VBRUserRoleReport.ps1` | Main script: connects to VBR, collects role assignments via `Get-VBRUserRoleAssignment`, builds an HTML report, and emails it. |

## Requirements

- Windows machine with the **Veeam Backup & Replication Console** installed
  (provides the `Veeam.Backup.PowerShell` module) — VBR **v11 or later**.
- Network access to the VBR server (port 9392) and the SMTP server.
- An account with sufficient VBR permissions (e.g. Veeam Backup Administrator
  or Security Administrator) to read role assignments.

## Setup

### 1. Create the credential file

Run **as the same user account, on the same machine** that will run the report
(important: DPAPI encryption ties the file to that user + machine):

```powershell
.\New-VBRCredentialFile.ps1 -Path 'C:\Scripts\Veeam\VBRCredential.xml'
```

If your SMTP server requires authentication, create a second file the same way:

```powershell
.\New-VBRCredentialFile.ps1 -Path 'C:\Scripts\Veeam\SmtpCredential.xml'
```

### 2. Run the report

Anonymous SMTP relay (port 25):

```powershell
.\Export-VBRUserRoleReport.ps1 -VBRServer 'vbr01.corp.local' `
    -CredentialFile 'C:\Scripts\Veeam\VBRCredential.xml' `
    -SmtpServer 'smtp.corp.local' `
    -From 'veeam-reports@corp.local' `
    -To 'backup-admins@corp.local'
```

Authenticated SMTP over TLS (e.g. Office 365), with the report also attached
as an .html file:

```powershell
.\Export-VBRUserRoleReport.ps1 -VBRServer 'vbr01' `
    -CredentialFile 'C:\Scripts\Veeam\VBRCredential.xml' `
    -SmtpServer 'smtp.office365.com' -SmtpPort 587 -UseSsl `
    -SmtpCredentialFile 'C:\Scripts\Veeam\SmtpCredential.xml' `
    -From 'reports@corp.com' -To 'admin1@corp.com','admin2@corp.com' -AttachHtml
```

### 3. (Optional) Schedule it

Create a Windows Scheduled Task running as the account that created the
credential file:

```powershell
$action = New-ScheduledTaskAction -Execute 'powershell.exe' -Argument (
    '-NoProfile -ExecutionPolicy Bypass -File "C:\Scripts\Veeam\Export-VBRUserRoleReport.ps1" ' +
    '-VBRServer vbr01.corp.local -CredentialFile C:\Scripts\Veeam\VBRCredential.xml ' +
    '-SmtpServer smtp.corp.local -From veeam-reports@corp.local -To backup-admins@corp.local'
)
$trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday -At 07:00
Register-ScheduledTask -TaskName 'Veeam VBR User Role Report' -Action $action -Trigger $trigger -User 'CORP\svc_veeamreport' -Password (Read-Host 'Task password')
```

## Report contents

The HTML email contains one row per assignment:

| Account Name | Account Type | Assigned Role(s) |
|--------------|--------------|------------------|
| CORP\Backup Admins | Group | Veeam Backup Administrator |
| CORP\jsmith | User | Veeam Restore Operator, Veeam Backup Viewer |

## Security notes

- The password inside the XML file is encrypted with Windows DPAPI; it is
  **not** portable — copying the file to another machine or user makes it
  unreadable. This is a feature, not a bug.
- Never commit real credential XML files to source control.
- `Send-MailMessage` is used for maximum compatibility; if your organization
  has deprecated unauthenticated SMTP, use the `-UseSsl` and
  `-SmtpCredentialFile` options.
