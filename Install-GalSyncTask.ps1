#Requires -Version 7.4

<#
.SYNOPSIS
    Creates or removes the scheduled task that runs Sync-GalContacts.ps1 once a day.
.DESCRIPTION
    The task runs as SYSTEM or as a gMSA, without a stored password. The certificate must be in the computer store,
    and for a gMSA the account needs read access to its private key.
    Because the task runs with high rights, the script refuses a folder in which ordinary users can change files.
    That applies to its own folder and to the one PowerShell 7 is started from.
    Run it as administrator.
.PARAMETER Time
    Daily start, default 02:00.
.PARAMETER Account
    SYSTEM (default) or a gMSA such as CONTOSO\galsync$.
.PARAMETER ConfigPath
    Configuration file, default GalContactSync.config.psd1 next to the script.
.PARAMETER Remove
    Removes the task.
.EXAMPLE
    .\Install-GalSyncTask.ps1 -Time 03:30
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [ValidatePattern('^([01]?\d|2[0-3]):[0-5]\d$')][string]$Time = '02:00',
    [string]$Account = 'SYSTEM',
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'GalContactSync.config.psd1'),
    [switch]$Remove
)
$ErrorActionPreference = 'Stop'
$name = 'GalContactSync'
# One line says why nothing was set up.
trap { [Console]::Error.WriteLine("Not set up. $($_.Exception.Message)"); exit 1 }
. (Join-Path $PSScriptRoot 'GalSync-Functions.ps1')

if ($Remove) {
    if ($PSCmdlet.ShouldProcess($name, 'Remove scheduled task')) { Unregister-ScheduledTask -TaskName $name -Confirm:$false; "Task '$name' removed." }
    return
}

$ConfigPath = (Resolve-Path -LiteralPath $ConfigPath).ProviderPath
$config = Read-GalConfig $ConfigPath
if (-not (Test-Path "Cert:\LocalMachine\My\$($config.CertificateThumbprint)")) { throw "Certificate $($config.CertificateThumbprint) is not in the computer store (LocalMachine\My). The task cannot use a certificate from your user store." }
$pwsh = (Get-Process -Id $PID).Path
Assert-GalTaskFiles -Root $PSScriptRoot -ConfigPath $ConfigPath -Pwsh $pwsh

$action = New-ScheduledTaskAction -Execute $pwsh -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$(Join-Path $PSScriptRoot 'Sync-GalContacts.ps1')`" -ConfigPath `"$ConfigPath`" -Scheduled" -WorkingDirectory $PSScriptRoot
$trigger = New-ScheduledTaskTrigger -Daily -At $Time
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 20)
$principal = if ($Account -eq 'SYSTEM') { New-ScheduledTaskPrincipal -UserId SYSTEM -LogonType ServiceAccount -RunLevel Highest } else { New-ScheduledTaskPrincipal -UserId $Account -LogonType Password }
if ($PSCmdlet.ShouldProcess($name, "Create scheduled task, daily at $Time as $Account")) {
    $null = Register-ScheduledTask -TaskName $name -Action $action -Trigger $trigger -Settings $settings -Principal $principal -Description 'Keeps GAL entries as contacts in Exchange Online mailboxes up to date' -Force
    "Task '$name' created: daily at $Time as $Account. Result code 0 = OK, 1 = errors, 2 = safety brake."
}
