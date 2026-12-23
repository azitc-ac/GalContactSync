#Requires -Version 7.4
<#
.SYNOPSIS
    Writes entries of the global address list as contacts into Exchange Online mailboxes and keeps them up to date.

.DESCRIPTION
    Exchange decides who is synchronised (GAL, address list or filter, without hidden recipients), Microsoft Graph
    delivers the fields and writes the contacts. Each profile in the configuration is one source with one target folder.
    The script only touches contacts it created itself; it recognises them by hidden markers.

    Exit code: 0 = all mailboxes OK, 1 = errors, 2 = no errors, but the safety brake prevented deletions.

.PARAMETER ConfigPath
    Configuration file, default GalContactSync.config.psd1 next to the script.
.PARAMETER ProfileName
    Only these profiles.
.PARAMETER Mailbox
    Only these target mailboxes. They must belong to the targets of the profile.
.PARAMETER RemoveProfile
    Deletes the contacts of this profile from its target mailboxes, and the folder if the script created it and it is empty.
.PARAMETER AllowMassDelete
    Overrides the safety brake for this run.
.PARAMETER WhatIf
    Shows per mailbox what would be created, changed and deleted. Writes nothing.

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
    [switch]$WhatIf
)
$ErrorActionPreference = 'Stop'
$functions = Join-Path $PSScriptRoot 'GalSync-Functions.ps1'
. $functions

$config = Read-GalConfig $ConfigPath
$wanted = if ($RemoveProfile) { @($RemoveProfile) } else { @($ProfileName | Where-Object { $_ }) }
foreach ($n in $wanted) { if ($n -notin $config.Profiles.Name) { throw "Profile '$n' is not in the configuration." } }
$profiles = @($config.Profiles | Where-Object { -not $wanted.Count -or $_.Name -in $wanted })

$null = New-Item -ItemType Directory -Path $config.LogPath -Force
$log = Join-Path $config.LogPath ("GalContactSync_{0:yyyyMMdd_HHmmss}.csv" -f (Get-Date))
$context = @{ TenantId = $config.TenantId; ClientId = $config.ClientId; Thumbprint = $config.CertificateThumbprint }
$script:GalContext = @{ TenantId = $config.TenantId; ClientId = $config.ClientId; Thumbprint = $config.CertificateThumbprint; Token = $null; Throttled = 0 }

# Two runs at the same time would create every new contact twice.
$key = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes((Resolve-Path -LiteralPath $ConfigPath).ProviderPath.ToLowerInvariant()))).Substring(0, 16)
$lock = [Threading.Mutex]::new($false, "Global\GalContactSync-$key")
$free = try { $lock.WaitOne(0) } catch [Threading.AbandonedMutexException] { $true }
if (-not $free) { throw 'Another run with this configuration is still active.' }

$script:GalContext.Token = Get-GalToken $config.TenantId $config.ClientId $config.CertificateThumbprint
Assert-GalPermission $script:GalContext.Token.Value

$results = [Collections.Generic.List[object]]::new()
$connected = $false
try {
    if (-not $RemoveProfile) {
        Import-Module ExchangeOnlineManagement -MinimumVersion 3.6.0
        Connect-ExchangeOnline -AppId $config.ClientId -CertificateThumbprint $config.CertificateThumbprint -Organization $config.Organization -ShowBanner:$false
        $connected = $true
        Write-Host 'Reading users and contacts from Microsoft Graph ...'
        $users = @{}; $orgContacts = @{}
        $select = 'id,givenName,surname,displayName,mail,companyName,department,jobTitle,officeLocation,businessPhones,mobilePhone,streetAddress,postalCode,city,state,country'
        foreach ($u in Get-GalPages "/users?`$top=999&`$select=$select") { $users[$u.id] = $u }
        foreach ($c in Get-GalPages '/contacts?$top=999&$select=id,givenName,surname,displayName,mail,companyName,department,jobTitle,phones,addresses') { $orgContacts[$c.id] = $c }
    }

    foreach ($p in $profiles) {
        $targets = [Collections.Generic.List[string]]::new()
        if ($p.TargetGroup) {
            $filter = [Uri]::EscapeDataString("mail eq '$($p.TargetGroup.Replace("'", "''"))'")
            $group = @(Get-GalPages "/groups?`$filter=$filter&`$select=id")
            if ($group.Count -ne 1) { throw "Profile '$($p.Name)': group $($p.TargetGroup) not found." }
            foreach ($m in Get-GalPages "/groups/$($group[0].id)/members/microsoft.graph.user?`$top=999&`$select=id,mail,userPrincipalName") { $targets.Add($m.userPrincipalName) }
        }
        foreach ($m in @($p.TargetMailboxes | Where-Object { $_ })) { $targets.Add($m) }
        $targets = @($targets | Sort-Object -Unique)
        if ($Mailbox) {
            $unknown = @($Mailbox | Where-Object { $_ -notin $targets })
            if ($unknown.Count) { throw "Not a target of profile '$($p.Name)': $($unknown -join ', ')" }
            $targets = @($targets | Where-Object { $_ -in $Mailbox })
        }

        $source = if ($RemoveProfile) { [pscustomobject]@{ Records = @{}; KeepIds = @() } } else { Get-GalSource $p $users $orgContacts }
        Write-Host "Profile '$($p.Name)': $($source.Records.Count) entries, $($targets.Count) mailboxes$(if ($WhatIf) { ', preview' })"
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
        $targets | ForEach-Object -ThrottleLimit $config.MaxParallelMailboxes -Parallel {
            . $using:functions
            $c = $using:context
            $script:GalContext = @{ TenantId = $c.TenantId; ClientId = $c.ClientId; Thumbprint = $c.Thumbprint; Token = $null; Throttled = 0 }
            $o = $using:options
            $r = Sync-GalMailbox -Mailbox $_ @o
            $r | Add-Member -NotePropertyName Throttled -NotePropertyValue $script:GalContext.Throttled -PassThru
        } | ForEach-Object {
            $results.Add($_)
            $_ | Export-Csv -LiteralPath $log -Append -Encoding utf8BOM
            Write-Host ("  {0,-8} {1}: +{2} ~{3} -{4} ={5} obsolete {6} photos {7} {8}" -f $_.Status, $_.Mailbox, $_.Created, $_.Updated, $_.Deleted, $_.Unchanged, $_.Obsolete, $_.Photos, $_.Message)
        }
    }
} finally {
    if ($connected) { Disconnect-ExchangeOnline -Confirm:$false }
    $lock.ReleaseMutex(); $lock.Dispose()
}
Write-Host "Log: $log"
if (@($results | Where-Object Status -EQ 'ERROR').Count) { exit 1 }
if (@($results | Where-Object Status -EQ 'BLOCKED').Count) { exit 2 }
exit 0
