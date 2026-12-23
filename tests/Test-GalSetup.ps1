#Requires -Version 7.4
<#
.SYNOPSIS
    Tests app registration, schedule and list of runs without a tenant: an in-memory Entra answers like Microsoft Graph.
.PARAMETER Setup
    Other setup file, for the rollback tests.
.PARAMETER Mutate
    Removes each guard from a copy; the tests must then fail at the named place.
#>
param([string]$Setup = (Join-Path (Split-Path $PSScriptRoot) 'GalSync-Setup.ps1'), [switch]$Mutate)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot

if ($Mutate) {
    $cases = @(
        , @('certificates of other computers stay', '@($keep) + $key', '@($key)')
        , @('unreadable certificates stop the change', 'if (@($keep | Where-Object { -not $_.key }).Count)', 'if ($false)')
        , @('second registration changes nothing', 'if ($key.key -notin $raw)', 'if ($true)')
        , @('all mailboxes only if wanted', 'if ($AllMailboxes) { $wanted', 'if ($true) { $wanted')
        , @('earlier right for all mailboxes is mentioned', 'if (@($granted | Where-Object { $write -and', 'if (@($granted | Where-Object { $false -and')
        , @('other permissions of the app stay', '@($Old | Where-Object { $_ -and $_.resourceAppId -notin $api.Keys })', '@()')
        , @('new app is not known everywhere at once', '$_.Exception.Data[''Status''] -notin 400, 403, 404', '$true')
        , @('two apps with the same name are refused', 'if ($apps.Count -gt 1)', 'if ($false)')
        , @('certificate that expires soon is replaced', 'AddDays(30)', 'AddDays(-900)')
        , @('interrupted run is noticed', 'if ($j -and -not $j.Finished)', 'if ($false)')
        , @('a task that never ran has no last run', 'if ($code -ne 267011)', 'if ($true)')
    )
    $text = [IO.File]::ReadAllText($Setup)
    $dir = New-Item -ItemType Directory (Join-Path ([IO.Path]::GetTempPath()) "galsetup-$([guid]::NewGuid())")
    try {
        $out = $cases | ForEach-Object -ThrottleLimit 6 -Parallel {
            $n = [regex]::Matches($using:text, [regex]::Escape($_[1])).Count
            if ($n -ne 1) { return "FAIL  $($_[0]): guard found $n times" }
            $f = Join-Path $using:dir "$([guid]::NewGuid()).ps1"; [IO.File]::WriteAllText($f, ($using:text).Replace($_[1], $_[2]), [Text.UTF8Encoding]::new($true))
            $o = & (Get-Process -Id $PID).Path -NoProfile -File $using:PSCommandPath -Setup $f 2>&1
            if ($LASTEXITCODE -and ($o -match ('^\s*FAIL\s+' + [regex]::Escape($_[0])))) { "OK    $($_[0])" } else { "FAIL  $($_[0]): test did not notice $(($o | Select-Object -Last 2) -join ' ')" }
        }
    } finally { Remove-Item $dir -Recurse -Force }
    $out; $bad = @($out -match '^FAIL').Count; "Rollback tests: $($cases.Count - $bad) of $($cases.Count) noticed"; exit [int][bool]$bad
}

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) { if ($Ok) { $script:pass++; "  OK    $Name" } else { $script:fail++; "  FAIL  $Name" } }
. (Join-Path $root 'GalSync-Functions.ps1'); . $Setup

# ---------------------------------------------------------------- registration
$graph = '00000003-0000-0000-c000-000000000000'; $exo = '00000002-0000-0ff1-ce00-000000000000'
function Reset { $script:app = $null; $script:sp = $null; $script:grants = @(); $script:roles = @(); $script:writes = @(); $script:slow = 0; $script:hideKeys = $false; $script:twins = 1 }
function Start-Sleep { }
function Get-GalPages([string]$Path) { (Invoke-GalGraph GET $Path).value }
function Invoke-GalGraph([string]$Method, [string]$Path, $Body) {
    if ($Method -ne 'GET') { $script:writes += "$Method $Path" }
    $p = [Uri]::UnescapeDataString($Path); $list = { param($x) [pscustomobject]@{ value = @($x | Where-Object { $_ }) } }
    if ($Method -ne 'GET') { $Body = $Body | ConvertTo-Json -Depth 8 | ConvertFrom-Json }
    if ($p -like '/organization*') { return & $list ([pscustomobject]@{ id = 't1'; displayName = 'Contoso'; verifiedDomains = @([pscustomobject]@{ name = 'contoso.com'; isInitial = $false }, [pscustomobject]@{ name = 'contoso.onmicrosoft.com'; isInitial = $true }) }) }
    if ($p -match "^/servicePrincipals\?.*appId eq '([^']+)'") {
        if ($Matches[1] -eq $graph) { return & $list ([pscustomobject]@{ id = 'sp-graph'; appRoles = @('User.Read.All', 'OrgContact.Read.All', 'GroupMember.Read.All', 'Contacts.ReadWrite', 'Mail.Read' | ForEach-Object { [pscustomobject]@{ id = "r-$_"; value = $_ } }) }) }
        if ($Matches[1] -eq $exo) { return & $list ([pscustomobject]@{ id = 'sp-exo'; appRoles = @([pscustomobject]@{ id = 'r-manage'; value = 'Exchange.ManageAsApp' }) }) }
        return & $list $script:sp
    }
    if ($Method -eq 'GET' -and $p -like '/applications`?*') { return & $list @(if ($script:app) { 1..$script:twins | ForEach-Object { $script:app } }) }
    if ($Method -eq 'GET' -and $p -like '/applications/*') { $a = $script:app | ConvertTo-Json -Depth 8 | ConvertFrom-Json; if ($script:hideKeys) { foreach ($k in $a.keyCredentials) { $k.key = $null } }; return $a }
    if ($p -eq '/applications') { $script:app = [pscustomobject]@{ id = 'o1'; appId = 'c1'; displayName = $Body.displayName; keyCredentials = @($Body.keyCredentials | Select-Object *, @{ n = 'endDateTime'; e = { (Get-Date).AddYears(1).ToString('o') } }); requiredResourceAccess = $Body.requiredResourceAccess }; return $script:app }
    if ($Method -eq 'PATCH') { foreach ($x in $Body.PSObject.Properties) { $script:app.($x.Name) = $x.Value }; foreach ($k in $script:app.keyCredentials) { if (-not $k.endDateTime) { $k | Add-Member endDateTime (Get-Date).AddYears(1).ToString('o') -Force } }; return }
    if ($Method -eq 'POST' -and $script:slow -gt 0) { $script:slow--; $e = [InvalidOperationException]::new('Graph 400: not found yet'); $e.Data['Status'] = 400; throw $e }
    if ($p -eq '/servicePrincipals') { $script:sp = [pscustomobject]@{ id = 'sp1' }; return $script:sp }
    if ($p -like '*/appRoleAssignments') { if ($Method -eq 'GET') { return & $list $script:grants }; $script:grants += $Body; return $Body }
    if ($p -like '/roleManagement/*') { if ($Method -eq 'GET') { return & $list $script:roles }; $script:roles += $Body; return $Body }
    throw "unexpected request $Method $p"
}
$cert = [pscustomobject]@{ RawData = [byte[]](1, 2, 3); Thumbprint = 'AA' }; $cert2 = [pscustomobject]@{ RawData = [byte[]](4, 5, 6); Thumbprint = 'BB' }
$do = { param($Certificate, $All = $true) Register-GalApp 'token' (Get-GalSetupPlan 'token') $Certificate -AllMailboxes $All }

Reset; $plan = Get-GalSetupPlan 'token'
Check 'reading the tenant changes nothing' ($plan.TenantId -eq 't1' -and $plan.Organization -eq 'contoso.onmicrosoft.com' -and -not $plan.App -and -not $writes.Count)
$r = & $do $cert
Check 'new app gets certificate, permissions and role' ($r.ClientId -eq 'c1' -and $app.keyCredentials.Count -eq 1 -and $grants.Count -eq 5 -and $roles[0].roleDefinitionId -eq 'f2ef992c-3afb-46b9-b7cf-a126ee74c451' -and 'r-Contacts.ReadWrite' -in $grants.appRoleId)
Check 'app asks for the same permissions it gets' (@($app.requiredResourceAccess.resourceAccess).Count -eq 5)
$script:writes = @(); $r = & $do $cert
Check 'second registration changes nothing' (-not $r.Done.Count -and $app.keyCredentials.Count -eq 1 -and -not @($writes -like 'POST*').Count)
$r = & $do $cert2
Check 'certificates of other computers stay' (@($app.keyCredentials.key) -join ',' -eq 'AQID,BAUG' -and $r.Thumbprint -eq 'BB')
$app.keyCredentials[0].endDateTime = (Get-Date).AddDays(-1).ToString('o'); $null = & $do ([pscustomobject]@{ RawData = [byte[]](7, 8, 9); Thumbprint = 'CC' })
Check 'expired certificates are cleaned up' (@($app.keyCredentials.key) -join ',' -eq 'BAUG,BwgJ')
$script:hideKeys = $true; $script:writes = @(); $stop = $false; try { $null = & $do $cert } catch { $stop = "$_" -match 'Nothing was changed' }
Check 'unreadable certificates stop the change' ($stop -and -not $writes.Count)
Reset; $r = & $do $cert $false
Check 'all mailboxes only if wanted' ('r-Contacts.ReadWrite' -notin $grants.appRoleId -and $grants.Count -eq 4 -and $r.Note -match 'cannot write')
$null = & $do $cert $true; $r = & $do $cert $false
Check 'earlier right for all mailboxes is mentioned' ($r.Note -match 'still has')
Reset; $null = & $do $cert; $app.requiredResourceAccess = @($app.requiredResourceAccess) + [pscustomobject]@{ resourceAppId = 'other'; resourceAccess = @([pscustomobject]@{ id = 'x'; type = 'Role' }) }; $null = & $do $cert
Check 'other permissions of the app stay' ('other' -in $app.requiredResourceAccess.resourceAppId -and @($app.requiredResourceAccess.resourceAccess).Count -eq 6)
Reset; $script:slow = 2; $r = $null; try { $r = & $do $cert } catch { }
Check 'new app is not known everywhere at once' ($r.ClientId -eq 'c1' -and $grants.Count -eq 5)
$script:twins = 2; $stop = $false; try { $null = Get-GalSetupPlan 'token' } catch { $stop = $true }
Check 'two apps with the same name are refused' $stop

# ---------------------------------------------------------------- certificate. In memory only, nothing goes into a store.
$made = { param($Days) $rsa = [Security.Cryptography.RSA]::Create(2048); [Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=GalContactSync', $rsa, 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pkcs1).CreateSelfSigned([DateTimeOffset]::Now.AddDays(-400), [DateTimeOffset]::Now.AddDays($Days)) }
$script:inStore = @(); $script:place = ''
function New-GalSetupCertificate([string]$Place) { $script:place = $Place; 'NEW' }
# The store is read by .NET, so the test replaces only that line.
$body = (Get-Command Get-GalSetupCertificate).Definition; $cut = '$store.Open(''ReadOnly''); $all = @($store.Certificates'
if (-not $body.Contains($cut)) { throw 'store access not found' }
Set-Item Function:\Get-GalSetupCertificate ([scriptblock]::Create($body.Replace($cut, '$all = @($script:inStore')))
$old = & $made 10; $good = & $made 300
$script:inStore = @($old, $good); Check 'valid certificate is used again' ((Get-GalSetupCertificate '' $false).Thumbprint -eq $good.Thumbprint)
$script:inStore = @(, $old); Check 'certificate that expires soon is replaced' ((Get-GalSetupCertificate $old.Thumbprint $true) -eq 'NEW' -and $script:place -eq 'LocalMachine')
$null = Get-GalSetupCertificate '' $false; Check 'without administrator rights it lies in the user store' ($script:place -eq 'CurrentUser')

# ---------------------------------------------------------------- scheduled task
$task = [pscustomobject]@{ State = 'Ready'; Principal = [pscustomobject]@{ UserId = 'SYSTEM' }; Triggers = @([pscustomobject]@{ StartBoundary = '2026-05-01T03:30:00' }); Actions = @([pscustomobject]@{ Arguments = '-NoProfile -File "C:\G\Sync-GalContacts.ps1" -ConfigPath "C:\G H\a.psd1" -Scheduled' }) }
$s = ConvertTo-GalSchedule $task ([pscustomobject]@{ LastTaskResult = 2; LastRunTime = [datetime]'2026-05-04'; NextRunTime = [datetime]'2026-05-05' })
Check 'schedule is read from the task' ($s.Time -eq '03:30' -and $s.Account -eq 'SYSTEM' -and $s.ConfigPath -eq 'C:\G H\a.psd1' -and $s.LastResult -match 'safety brake')
$s = ConvertTo-GalSchedule $task ([pscustomobject]@{ LastTaskResult = 267011; LastRunTime = [datetime]'1999-11-30'; NextRunTime = $null })
Check 'a task that never ran has no last run' ($null -eq $s.LastRun)
$s = ConvertTo-GalSchedule $task ([pscustomobject]@{ LastTaskResult = 2147942402; LastRunTime = [datetime]'2026-05-04'; NextRunTime = $null })
Check 'failed start shows the code' ($s.LastResult -match '0x80070002')
Check 'the task marks its runs' ((Get-Content (Join-Path $root 'Install-GalSyncTask.ps1') -Raw).Contains('-Scheduled"'))

# ---------------------------------------------------------------- runs, written by the real script. The certificate does not exist, so it stops before any request.
$dir = New-Item -ItemType Directory (Join-Path ([IO.Path]::GetTempPath()) "galsetup-$([guid]::NewGuid())")
try {
    $cfg = Join-Path $dir 'c.psd1'; $logs = Join-Path $dir 'logs'
    Save-GalConfig $cfg ([ordered]@{ TenantId = 't'; ClientId = 'c'; CertificateThumbprint = '00'; Organization = 'contoso.onmicrosoft.com'; LogPath = $logs; Groups = @([ordered]@{ Name = 'g'; All = $true }); Profiles = @([ordered]@{ Name = 'p'; Recipients = @('g'); Contacts = @('g'); TargetFolder = [ordered]@{ Below = 'Contacts'; Path = 'x' } }) })
    $null = & (Get-Process -Id $PID).Path -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $cfg -Scheduled 2>&1; $code = $LASTEXITCODE
    $r = @(Get-GalRuns $logs)
    Check 'stopped run is recorded with its reason' ($code -eq 1 -and $r.Count -eq 1 -and $r[0].State -eq 'Aborted' -and $r[0].Kind -eq 'Scheduled' -and $r[0].Text -match 'Stopped: \S')
    @{ Kind = 'Scheduled'; Finished = $null; ProcessId = 0 } | ConvertTo-Json | Set-Content (Join-Path $logs 'GalContactSync_20200101_020000.json')
    [pscustomobject]@{ Mailbox = 'a@x'; Created = 3; Updated = 0; Deleted = 1; Status = 'BLOCKED' } | Export-Csv (Join-Path $logs 'GalContactSync_20190101_020000.csv')
    'x' | Set-Content (Join-Path $logs 'served-mailboxes.json')
    $r = @(Get-GalRuns $logs)
    Check 'interrupted run is noticed' ($r[1].State -eq 'Interrupted')
    Check 'run of an older version is listed' ($r.Count -eq 3 -and $r[2].State -eq 'Blocked' -and $r[2].Kind -eq 'Unknown' -and $r[2].Text -match '1 mailbox: 3 new, 0 changed, 1 deleted')
    Check 'no log folder yet' (@(Get-GalRuns (Join-Path $dir 'none')).Count -eq 0)
} finally { Remove-Item $dir -Recurse -Force }

"  $pass passed, $fail failed"
exit [int][bool]$fail
