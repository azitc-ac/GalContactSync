#Requires -Version 7.4

<#
.SYNOPSIS
    Writes entries of the global address list as contacts into Exchange Online mailboxes and keeps them up to date.

.DESCRIPTION
    Groups collect people: fixed addresses, rules such as Company = Contoso, mail groups, address lists or everybody.
    A profile assigns contact groups to recipient groups and names the target folder. Exchange decides who belongs to a
    group, Microsoft Graph delivers the fields and writes the contacts. Hidden recipients never become contacts.
    The script only touches contacts it created itself; it recognises them by hidden markers.

    Exit code: 0 = all mailboxes OK, 1 = errors, 2 = no errors, but the safety brake prevented deletions.

.PARAMETER ConfigPath
    Configuration file, default GalContactSync.config.psd1 next to the script.
.PARAMETER ProfileName
    Only these profiles.
.PARAMETER Mailbox
    Only these target mailboxes. They must belong to the recipients of the profile.
.PARAMETER RemoveProfile
    Deletes the contacts of this profile from all mailboxes that received it, and the folder if the script created it and it is empty.
.PARAMETER AllowMassDelete
    Overrides the safety brake for this run.
.PARAMETER WhatIf
    Shows per mailbox what would be created, changed and deleted. Writes nothing.
.PARAMETER Scheduled
    Set by the scheduled task, so that the list of runs shows where a run came from.

.EXAMPLE
    .\Sync-GalContacts.ps1 -WhatIf
.EXAMPLE
    .\Sync-GalContacts.ps1 -ProfileName Firma -Mailbox anna@contoso.com
#>
[CmdletBinding(DefaultParameterSetName = 'Sync')]
param(
    [string]$ConfigPath = (Join-Path $PSScriptRoot 'GalContactSync.config.psd1'),
    [Parameter(ParameterSetName = 'Sync')][string[]]$ProfileName,
    [string[]]$Mailbox,
    [Parameter(ParameterSetName = 'Remove', Mandatory)][string]$RemoveProfile,
    [Parameter(ParameterSetName = 'Sync')][switch]$AllowMassDelete,
    [switch]$WhatIf,
    [switch]$Scheduled
)
$ErrorActionPreference = 'Stop'
$functions = Join-Path $PSScriptRoot 'GalSync-Functions.ps1'
. $functions

# A problem in the configuration is reported in one line; no run is recorded, because the log folder is not known yet.
function Stop-GalStart([string]$Message) { [Console]::Error.WriteLine($(if ($Message -like 'Configuration*') { $Message } else { "Configuration: $Message" })); exit 1 }
try { $config = Read-GalConfig $ConfigPath } catch { Stop-GalStart $_.Exception.Message }
$wanted = if ($RemoveProfile) { @($RemoveProfile) } else { @($ProfileName | Where-Object { $_ }) }
foreach ($n in $wanted) { if ($n -notin $config.Profiles.Name) { Stop-GalStart "Profile '$n' is not in $ConfigPath. Profiles there: $($config.Profiles.Name -join ', ')" } }
$profiles = @($config.Profiles | Where-Object { -not $wanted.Count -or $_.Name -in $wanted })

try { $null = New-Item -ItemType Directory -Path $config.LogPath -Force } catch { Stop-GalStart "The log folder '$($config.LogPath)' (LogPath) cannot be created. $($_.Exception.Message)" }
if (-not (Test-Path -LiteralPath $config.LogPath -PathType Container)) { Stop-GalStart "The log folder '$($config.LogPath)' (LogPath) cannot be created." }
$log = Join-Path $config.LogPath ("GalContactSync_{0:yyyyMMdd_HHmmss}.csv" -f (Get-Date))
$changesLog = $log -replace '\.csv$', '_changes.csv'
# Start and result of the run for the list in the window. Written at the start, so an interrupted run is visible too.
$run = [ordered]@{
    Kind = $(if ($WhatIf) { 'Preview' } elseif ($RemoveProfile) { 'Removal' } elseif ($Scheduled) { 'Scheduled' } else { 'Manual' })
    Started = (Get-Date).ToString('o'); Finished = $null; ExitCode = $null; Error = ''; ProcessId = $PID
}
function Save-GalRun { [IO.File]::WriteAllText([IO.Path]::ChangeExtension($log, '.json'), ($run | ConvertTo-Json)) }
function Complete-GalRun([int]$Code, [string]$Message) { $run.Finished = (Get-Date).ToString('o'); $run.ExitCode = $Code; $run.Error = $Message; Save-GalRun }
Save-GalRun
# What the script itself reports ends in one line; anything unexpected keeps its position in the script.
trap { Complete-GalRun 1 $_.Exception.Message; if ($_.Exception.WasThrownFromThrowStatement) { [Console]::Error.WriteLine($_.Exception.Message); exit 1 }; break }

$context = @{ TenantId = $config.TenantId; ClientId = $config.ClientId; Thumbprint = $config.CertificateThumbprint }
$script:GalContext = @{ TenantId = $config.TenantId; ClientId = $config.ClientId; Thumbprint = $config.CertificateThumbprint; Token = $null; Throttled = 0 }

# Two runs at the same time would create every new contact twice.
$key = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Resolve-Path -LiteralPath $ConfigPath).ProviderPath.ToLowerInvariant()))).Substring(0, 16)
$lock = [Threading.Mutex]::new($false, "Global\GalContactSync-$key")
$free = try { $lock.WaitOne(0) } catch [Threading.AbandonedMutexException] { $true }
if (-not $free) { throw 'Another run with this configuration is still active.' }

# Which mailboxes received which profile. Needed to clean up when somebody is no longer a recipient.
$statePath = Join-Path $config.LogPath 'served-mailboxes.json'
$state = Read-GalState $statePath

$results = [Collections.Generic.List[object]]::new()
$connected = $false
try {
    if (-not (Get-GalCertificate $config.CertificateThumbprint)) { throw "Certificate $($config.CertificateThumbprint) not found in the computer or user store." }
    Import-Module ExchangeOnlineManagement -MinimumVersion 3.6.0
    Connect-GalExchange $config
    $connected = $true
    Write-Host 'Reading recipients from Exchange Online ...'
    $directory = @(Get-Recipient -ResultSize Unlimited -ErrorAction Stop -WarningAction SilentlyContinue)
    $used = @($profiles | ForEach-Object { $_.Recipients; $_.Contacts } | Sort-Object -Unique)
    $members = @{}
    foreach ($g in $config.Groups | Where-Object Name -In $used) {
        foreach ($m in $g.MembersOf) { if (-not $members.ContainsKey($m)) { $members[$m] = Get-GalGroupMembers $m } }
        foreach ($m in $g.Members) { if (-not @($directory | Where-Object { Test-GalMember $_ $m }).Count) { Write-Warning "Group '$($g.Name)': $m does not exist in Exchange Online." } }
    }
    if (-not $RemoveProfile) {
        Write-Host 'Reading users and contacts from Microsoft Graph ...'
        $users = @{}; $orgContacts = @{}
        $select = 'id,givenName,surname,displayName,mail,companyName,department,jobTitle,officeLocation,businessPhones,mobilePhone,streetAddress,postalCode,city,state,country'
        foreach ($u in Get-GalPages "/users?`$top=999&`$select=$select") { $users[$u.id] = $u }
        foreach ($c in Get-GalPages '/contacts?$top=999&$select=id,givenName,surname,displayName,mail,companyName,department,jobTitle,phones,addresses') { $orgContacts[$c.id] = $c }
    }

    foreach ($p in $profiles) {
        $known = if ($state[$p.Name]) { $state[$p.Name] } else { @{} }
        $address = @{}; foreach ($k in $known.Keys) { $address[$k] = $known[$k].Address }
        $targets = @(Select-GalMailboxes (Get-GalProfileRecipients $p.Recipients $config.Groups $directory $members) | ForEach-Object { $address["$($_.ExternalDirectoryObjectId)"] = "$($_.PrimarySmtpAddress)"; "$($_.ExternalDirectoryObjectId)" })
        $former = @()
        if ($RemoveProfile) { $targets = @($targets + @($known.Keys) | Sort-Object -Unique) }
        elseif (-not $Mailbox -and $p.DeleteMissing) {
            $f = Get-GalFormerTargets $known $targets $config.SafetyMinRatio $config.SafetyFreeDeletes -AllowMassDelete:$AllowMassDelete
            if ($f.Blocked) {
                Write-Host "  BLOCKED  former recipients keep their contacts: $($f.Reason). Use -AllowMassDelete if this is correct." -ForegroundColor Yellow
                $results.Add([pscustomobject]@{ Status = 'BLOCKED' })
            } else { $former = $f.Ids }
        }
        if ($Mailbox) {
            $Mailbox = @($Mailbox | ForEach-Object { Resolve-GalAddress $directory $_ })
            $unknown = @($Mailbox | Where-Object { $m = $_; -not @($targets | Where-Object { $address[$_] -eq $m }).Count })
            if ($unknown.Count) { throw "Not a recipient of profile '$($p.Name)': $($unknown -join ', ')" }
            $targets = @($targets | Where-Object { $address[$_] -in $Mailbox })
        }
        if (-not $WhatIf -and -not $RemoveProfile) {
            # Before writing: after an abort every mailbox that may already have contacts must be known.
            foreach ($t in $targets) {
                if ($known[$t]) { $known[$t].Address = $address[$t] } else { $known[$t] = @{ Address = $address[$t]; Folder = ConvertTo-GalFolderKey $p.TargetFolder } }
            }
            $state[$p.Name] = $known; Save-GalState $statePath $state
        }

        $source = if ($RemoveProfile) { [pscustomobject]@{ Records = @{}; KeepIds = @(); Hidden = 0 } } else { Get-GalSource $p @(Get-GalProfileRecipients $p.Contacts $config.Groups $directory $members) $users $orgContacts }
        Write-Host "Profile '$($p.Name)': $($source.Records.Count) entries, $($targets.Count) mailboxes$(if ($former.Count) { ", $($former.Count) former" }), folder $(Format-GalFolder $p.TargetFolder)$(if ($WhatIf) { ', preview' })"
        if ($source.Hidden) { Write-Host "  $($source.Hidden) hidden from the address lists, not used as contacts." }
        if (-not $targets.Count) { Write-Warning "Profile '$($p.Name)' has no recipients." }
        if ($source.KeepIds.Count) { Write-Warning "$($source.KeepIds.Count) recipients are not readable in Graph; their contacts stay unchanged." }

        $photos = $null
        if ($p.Photos -and -not $RemoveProfile) {
            Write-Host '  Reading photos ...'
            $photos = @{}
            $ids = @($source.Records.Keys | Where-Object { $users.ContainsKey($_) })
            $size = [Math]::Max(1, [Math]::Ceiling($ids.Count / 8))
            $blocks = for ($i = 0; $i -lt $ids.Count; $i += $size) { , @($ids[$i..([Math]::Min($i + $size, $ids.Count) - 1)]) }
            $parts = $blocks | ForEach-Object -ThrottleLimit 8 -Parallel {
                . $using:functions
                $c = $using:context
                $script:GalContext = @{ TenantId = $c.TenantId; ClientId = $c.ClientId; Thumbprint = $c.Thumbprint; Token = $null; Throttled = 0 }
                Get-GalPhotos $_
            }
            foreach ($h in $parts) { foreach ($k in $h.Keys) { $photos[$k] = $h[$k] } }
            if ($photos.Count -lt $ids.Count) { Write-Warning "$($ids.Count - $photos.Count) photos could not be read; existing ones stay." }
        }

        $options = @{
            ProfileConfig = $p; Source = $source.Records; KeepIds = $source.KeepIds; MinRatio = $config.SafetyMinRatio; FreeDeletes = $config.SafetyFreeDeletes
            AllowMassDelete = [bool]$AllowMassDelete; Preview = [bool]$WhatIf; Remove = [bool]$RemoveProfile; Photos = $photos
        }
        @($targets | ForEach-Object { @{ Id = $_; Former = $false; Folder = "$($known[$_].Folder)" } }) + @($former | ForEach-Object { @{ Id = $_; Former = $true; Folder = "$($known[$_].Folder)" } }) | ForEach-Object -ThrottleLimit $config.MaxParallelMailboxes -Parallel {
            . $using:functions
            $c = $using:context
            $script:GalContext = @{ TenantId = $c.TenantId; ClientId = $c.ClientId; Thumbprint = $c.Thumbprint; Token = $null; Throttled = 0 }
            $o = $using:options
            if ($_.Former) { $o = $o.Clone(); $o['Remove'] = $true; $o.Source = @{}; $o.KeepIds = @(); $o.Photos = $null }
            $r = Sync-GalTarget -Mailbox $_.Id -OldFolder $_.Folder -Options $o
            $r | Add-Member -NotePropertyName Former -NotePropertyValue ([bool]$_.Former)
            $r | Add-Member -NotePropertyName Throttled -NotePropertyValue $script:GalContext.Throttled -PassThru
        } | ForEach-Object {
            $id = $_.Mailbox; $_.Mailbox = $address[$id]
            # A deleted mailbox needs no cleaning any more.
            if (-not $WhatIf -and ($_.Former -or $RemoveProfile) -and ($_.Status -eq 'OK' -or $id -notin $directory.ExternalDirectoryObjectId)) {
                $known.Remove($id); $_.Status = 'OK'
            } elseif (-not $WhatIf -and $_.Status -eq 'OK' -and $known[$id]) { $known[$id].Folder = ConvertTo-GalFolderKey $p.TargetFolder }
            $results.Add($_)
            $_ | Select-Object -ExcludeProperty Changes | Export-Csv -LiteralPath $log -Append -Encoding utf8BOM
            Write-Host ("  {0,-8} {1}$(if ($_.Former) { ' (no longer a recipient)' }): +{2} ~{3} -{4} ={5} obsolete {6} photos {7} {8}" -f $_.Status, $_.Mailbox, $_.Created, $_.Updated, $_.Deleted, $_.Unchanged, $_.Obsolete, $_.Photos, $_.Message)
            # Who is affected: every name in the file next to the log, the first ones on the screen in a preview.
            $changes = @($_.Changes)
            if ($changes.Count) {
                $box = $_.Mailbox; $prof = $_.Profile
                $changes | ForEach-Object { [pscustomobject]@{ Mailbox = $box; Profile = $prof; Action = $_.Action; Name = $_.Name; Detail = "$($_.Detail)" } } | Export-Csv -LiteralPath $changesLog -Append -Encoding utf8BOM
                if ($WhatIf) {
                    $signs = @{ Create = '+'; Update = '~'; Delete = '-'; Blocked = '!' }
                    $changes | Select-Object -First 20 | ForEach-Object { Write-Host "             $($signs[$_.Action]) $($_.Name)$(if ($_.Detail) { "  ($($_.Detail))" })" }
                    if ($changes.Count -gt 20) { Write-Host "             ... and $($changes.Count - 20) more, see $changesLog" }
                }
            }
        }
        if (-not $WhatIf) { if ($known.Count) { $state[$p.Name] = $known } else { $state.Remove($p.Name) }; Save-GalState $statePath $state }
    }
} finally {
    if ($connected) { Disconnect-ExchangeOnline -Confirm:$false }
    $lock.ReleaseMutex(); $lock.Dispose()
}
if ($WhatIf) { Write-Host 'Preview, nothing was written.  + new   ~ changed   - removed   ! held back by the safety brake   = unchanged' }
Write-Host "Log: $log"
$code = if (@($results | Where-Object Status -EQ 'ERROR').Count) { 1 } elseif (@($results | Where-Object Status -EQ 'BLOCKED').Count) { 2 } else { 0 }
Complete-GalRun $code ''
exit $code
