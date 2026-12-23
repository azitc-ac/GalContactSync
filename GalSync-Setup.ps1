# Setup functions of the window: app registration, scheduled task, list of runs.
# Needs GalSync-Functions.ps1. The sync itself does not use this file.

$script:GalAppName = 'GalContactSync'
$script:GalTaskName = 'GalContactSync'
# Public client of Microsoft ("Microsoft Graph Command Line Tools"). It signs in the administrator before the own app exists.
$script:GalSignInClient = '14d82eec-204b-4c2f-b7e8-296a70dab67e'
$script:GalSignInScope = 'https://graph.microsoft.com/Application.ReadWrite.All https://graph.microsoft.com/AppRoleAssignment.ReadWrite.All https://graph.microsoft.com/RoleManagement.ReadWrite.Directory https://graph.microsoft.com/User.Read'
$script:GalApis = [ordered]@{
    '00000003-0000-0000-c000-000000000000' = @('User.Read.All', 'OrgContact.Read.All', 'GroupMember.Read.All')   # Microsoft Graph
    '00000002-0000-0ff1-ce00-000000000000' = @('Exchange.ManageAsApp')                                         # Office 365 Exchange Online
}
$script:GalGraphApi = '00000003-0000-0000-c000-000000000000'
$script:GalWriteRole = 'Contacts.ReadWrite'
# Directory roles that may read recipients. The first one is assigned if the app has none of them.
$script:GalReaderRoles = 'f2ef992c-3afb-46b9-b7cf-a126ee74c451', '29232cdf-9323-42fd-ade2-1d097af3e4de', '62e90394-69f5-4237-9190-012177145e10'

function Test-GalAdministrator { [Security.Principal.WindowsPrincipal]::new([Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) }

# ---------------------------------------------------------------- sign-in of the administrator
function Start-GalSignIn {
    Invoke-RestMethod -Method Post -Uri 'https://login.microsoftonline.com/organizations/oauth2/v2.0/devicecode' -Body @{ client_id = $script:GalSignInClient; scope = $script:GalSignInScope }
}

function Wait-GalSignIn {
    # Waits until the administrator has entered the code, returns the token
    param([Parameter(Mandatory)]$Code)
    $end = (Get-Date).AddSeconds([int]$Code.expires_in); $pause = [Math]::Max(1, [int]$Code.interval)
    while ((Get-Date) -lt $end) {
        Start-Sleep -Seconds $pause
        $r = Invoke-RestMethod -Method Post -Uri 'https://login.microsoftonline.com/organizations/oauth2/v2.0/token' -SkipHttpErrorCheck -Body @{ client_id = $script:GalSignInClient; grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; device_code = $Code.device_code }
        if ($r.access_token) { return [pscustomobject]@{ Value = $r.access_token; Expires = (Get-Date).AddSeconds($r.expires_in) } }
        if ($r.error -eq 'slow_down') { $pause += 5 } elseif ($r.error -ne 'authorization_pending') { throw "Sign-in failed: $("$($r.error_description)".Split("`n")[0].Trim())" }
    }
    throw 'The code has expired. Please start again.'
}

# ---------------------------------------------------------------- app registration
function Get-GalSetupPlan {
    # Reads tenant and existing app. Changes nothing, so the administrator can still say no.
    param([Parameter(Mandatory)]$Token, [string]$ClientId)
    $script:GalContext = @{ Token = $Token; Throttled = 0 }
    $org = @((Invoke-GalGraph GET '/organization?$select=id,displayName,verifiedDomains').value)[0]
    $select = '$select=id,appId,displayName'
    $apps = @(if ($ClientId) { (Invoke-GalGraph GET "/applications?`$filter=$([Uri]::EscapeDataString("appId eq '$ClientId'"))&$select").value })
    if (-not $apps.Count) { $apps = @((Invoke-GalGraph GET "/applications?`$filter=$([Uri]::EscapeDataString("displayName eq '$($script:GalAppName)'"))&$select").value) }
    if ($apps.Count -gt 1) { throw "There are $($apps.Count) apps named '$($script:GalAppName)' in this tenant. Enter the application ID of the right one and start again." }
    [pscustomobject]@{ TenantId = "$($org.id)"; TenantName = "$($org.displayName)"; Organization = "$(@($org.verifiedDomains | Where-Object isInitial)[0].name)"; App = $(if ($apps.Count) { $apps[0] }) }
}

function Get-GalSetupCertificate {
    <#
      Certificate for the app: the configured one or an earlier one of this program, if it is still valid for 30 days.
      Otherwise a new one. As administrator it lies in the computer store, where the scheduled task finds it.
    #>
    param([string]$Thumbprint, [bool]$Computer = (Test-GalAdministrator))
    $place = if ($Computer) { 'LocalMachine' } else { 'CurrentUser' }
    $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', $place)
    try { $store.Open('ReadOnly'); $all = @($store.Certificates | Where-Object { $_.HasPrivateKey -and $_.NotAfter -gt (Get-Date).AddDays(30) }) } finally { $store.Dispose() }
    $c = @($all | Where-Object Thumbprint -EQ $Thumbprint) + @($all | Where-Object Subject -EQ "CN=$($script:GalAppName)" | Sort-Object NotAfter -Descending) | Select-Object -First 1
    if ($c) { $c } else { New-GalSetupCertificate $place }
}
function New-GalSetupCertificate([string]$Place) {
    New-SelfSignedCertificate -Subject "CN=$($script:GalAppName)" -CertStoreLocation "Cert:\$Place\My" -KeySpec KeyExchange -KeyExportPolicy NonExportable -NotAfter (Get-Date).AddYears(1)
}

function Invoke-GalRetry([scriptblock]$Action, [int]$Tries = 12, [int]$Pause = 5) {
    # A new app is not known everywhere at once: Entra answers 400, 403 or 404 for some seconds.
    for ($i = 1; ; $i++) { try { return & $Action } catch { if ($i -ge $Tries -or $_.Exception.Data['Status'] -notin 400, 403, 404) { throw }; Start-Sleep -Seconds $Pause } }
}

function Register-GalApp {
    <#
      Creates the app or completes an existing one: certificate, permissions with consent, role. Can be repeated.
      Certificates of other computers stay. AllMailboxes also grants writing contacts in all mailboxes.
    #>
    param([Parameter(Mandatory)]$Token, [Parameter(Mandatory)]$Plan, [Parameter(Mandatory)]$Certificate, [bool]$AllMailboxes)
    $script:GalContext = @{ Token = $Token; Throttled = 0 }
    $wanted = [ordered]@{}; foreach ($k in $script:GalApis.Keys) { $wanted[$k] = @($script:GalApis[$k]) }
    if ($AllMailboxes) { $wanted[$script:GalGraphApi] += $script:GalWriteRole }
    $api = @{}
    foreach ($id in $wanted.Keys) {
        $sp = @((Invoke-GalGraph GET "/servicePrincipals?`$filter=$([Uri]::EscapeDataString("appId eq '$id'"))&`$select=id,appId,appRoles").value)[0]
        if (-not $sp) { throw "The tenant does not know the API $id." }
        $roles = @(foreach ($n in $wanted[$id]) { $r = @($sp.appRoles | Where-Object value -CEQ $n)[0]; if (-not $r) { throw "The tenant does not offer the permission $n." }; $r })
        $api[$id] = @{ Id = $sp.id; Roles = $roles; All = @($sp.appRoles) }
    }

    $key = @{ type = 'AsymmetricX509Cert'; usage = 'Verify'; key = [Convert]::ToBase64String($Certificate.RawData); displayName = "$($script:GalAppName) $env:COMPUTERNAME" }
    $access = { param($Old) @(foreach ($id in $api.Keys) {
                $have = @($Old | Where-Object resourceAppId -EQ $id | ForEach-Object { $_.resourceAccess })
                $new = @($api[$id].Roles | Where-Object { $_.id -notin $have.id } | ForEach-Object { @{ id = $_.id; type = 'Role' } })
                @{ resourceAppId = $id; resourceAccess = @($have + $new | Where-Object { $_ }) } }) + @($Old | Where-Object { $_ -and $_.resourceAppId -notin $api.Keys }) }
    $done = [Collections.Generic.List[string]]::new()
    if ($Plan.App) {
        # Only the request for a single app returns the keys, and only with them the other certificates survive the change.
        $app = Invoke-GalGraph GET "/applications/$($Plan.App.id)?`$select=id,appId,keyCredentials,requiredResourceAccess"
        $body = @{ requiredResourceAccess = @(& $access $app.requiredResourceAccess) }
        $raw = @($app.keyCredentials | ForEach-Object { "$($_.key)" })
        if ($key.key -notin $raw) {
            $keep = @($app.keyCredentials | Where-Object { $_ -and ([datetime]$_.endDateTime).ToUniversalTime() -gt [datetime]::UtcNow })
            if (@($keep | Where-Object { -not $_.key }).Count) { throw 'The existing certificates of the app cannot be read. Nothing was changed. Please upload the new certificate in Entra.' }
            $body.keyCredentials = @($keep) + $key; $done.Add('certificate added')
        }
        $null = Invoke-GalGraph PATCH "/applications/$($app.id)" $body
    } else {
        $app = Invoke-GalGraph POST '/applications' @{ displayName = $script:GalAppName; signInAudience = 'AzureADMyOrg'; keyCredentials = @($key); requiredResourceAccess = @(& $access @()) }
        $done.Add('app created')
    }

    $sp = @((Invoke-GalGraph GET "/servicePrincipals?`$filter=$([Uri]::EscapeDataString("appId eq '$($app.appId)'"))&`$select=id").value)[0]
    if (-not $sp) { $sp = Invoke-GalRetry { Invoke-GalGraph POST '/servicePrincipals' @{ appId = $app.appId } } }
    $granted = @(Invoke-GalRetry { Get-GalPages "/servicePrincipals/$($sp.id)/appRoleAssignments" })
    foreach ($id in $api.Keys) {
        foreach ($r in $api[$id].Roles) {
            if (@($granted | Where-Object { $_.resourceId -eq $api[$id].Id -and $_.appRoleId -eq $r.id }).Count) { continue }
            $null = Invoke-GalRetry { Invoke-GalGraph POST "/servicePrincipals/$($sp.id)/appRoleAssignments" @{ principalId = $sp.id; resourceId = $api[$id].Id; appRoleId = $r.id } }
            $done.Add($r.value)
        }
    }
    $has = @((Invoke-GalGraph GET "/roleManagement/directory/roleAssignments?`$filter=$([Uri]::EscapeDataString("principalId eq '$($sp.id)'"))").value)
    if (-not @($has | Where-Object { $_.roleDefinitionId -in $script:GalReaderRoles }).Count) {
        $null = Invoke-GalRetry { Invoke-GalGraph POST '/roleManagement/directory/roleAssignments' @{ principalId = $sp.id; roleDefinitionId = $script:GalReaderRoles[0]; directoryScopeId = '/' } }
        $done.Add('role Global Reader')
    }
    $write = @($api[$script:GalGraphApi].All | Where-Object value -CEQ $script:GalWriteRole)[0]
    $note = if (-not $AllMailboxes) {
        if (@($granted | Where-Object { $write -and $_.appRoleId -eq $write.id }).Count) { "The app still has $($script:GalWriteRole) for all mailboxes from earlier. Remove it in Entra if you want to limit it." }
        else { 'The app cannot write contacts yet. Grant that for a group of mailboxes in Exchange Online, see the README.' }
    }
    [pscustomobject]@{ TenantId = $Plan.TenantId; Organization = $Plan.Organization; ClientId = $app.appId; ObjectId = $sp.id; Thumbprint = $Certificate.Thumbprint; Done = @($done); Note = "$note" }
}

# ---------------------------------------------------------------- scheduled task
function Get-GalSchedule {
    # $null if there is no task or it is not visible: only administrators see tasks of SYSTEM.
    $t = Get-ScheduledTask -TaskName $script:GalTaskName -TaskPath '\' -ErrorAction SilentlyContinue
    if ($t) { $i = $t | Get-ScheduledTaskInfo; ConvertTo-GalSchedule $t $i }
}
function ConvertTo-GalSchedule($Task, $Info) {
    $path = if ("$(@($Task.Actions)[0].Arguments)" -match '-ConfigPath "([^"]+)"') { $Matches[1] }
    $code = [long]$Info.LastTaskResult
    [pscustomobject]@{
        Time = ([datetime]@($Task.Triggers)[0].StartBoundary).ToString('HH:mm'); Account = "$($Task.Principal.UserId)"; ConfigPath = "$path"; Enabled = "$($Task.State)" -ne 'Disabled'; Running = "$($Task.State)" -eq 'Running'
        NextRun = $Info.NextRunTime; LastRun = $(if ($code -ne 267011) { $Info.LastRunTime })
        LastResult = $(switch ($code) { 0 { 'without errors' } 1 { 'with errors' } 2 { 'safety brake prevented deletions' } 267009 { 'still running' } 267011 { '' } 267014 { 'stopped' } default { 'did not start properly, code 0x{0:X}' -f $code } })
    }
}

# ---------------------------------------------------------------- runs
function Get-GalRuns {
    <#
      The latest runs, newest first. Each run writes a .json with start, end and result, and a .csv with one line per mailbox.
      A .csv without .json comes from an older version and is listed too.
    #>
    param([Parameter(Mandatory)][string]$LogPath, [int]$First = 60)
    if (-not (Test-Path -LiteralPath $LogPath)) { return }
    $names = @(Get-ChildItem -LiteralPath $LogPath -File | Where-Object Name -Match '^GalContactSync_\d{8}_\d{6}\.(csv|json)$' | ForEach-Object BaseName | Sort-Object -Unique -Descending | Select-Object -First $First)
    foreach ($n in $names) {
        $csv = Join-Path $LogPath "$n.csv"; $json = Join-Path $LogPath "$n.json"; $j = $null
        if (Test-Path -LiteralPath $json) { try { $j = Get-Content -LiteralPath $json -Raw | ConvertFrom-Json } catch { } }
        $rows = @(if (Test-Path -LiteralPath $csv) { try { Import-Csv -LiteralPath $csv } catch { } })
        $sum = { param($Column) [int]($rows | Measure-Object $Column -Sum).Sum }
        $bad = @($rows | Where-Object Status -EQ 'ERROR').Count; $blocked = @($rows | Where-Object Status -EQ 'BLOCKED').Count
        $boxes = @($rows.Mailbox | Where-Object { $_ } | Sort-Object -Unique).Count
        $state = if ($j -and -not $j.Finished) { if (Get-Process -Id $j.ProcessId -ErrorAction SilentlyContinue | Where-Object ProcessName -EQ 'pwsh') { 'Running' } else { 'Interrupted' } }
        elseif ($j.Error) { 'Aborted' } elseif ($bad -or $j.ExitCode -eq 1) { 'Errors' } elseif ($blocked -or $j.ExitCode -eq 2) { 'Blocked' } else { 'OK' }
        $text = "$boxes $(if ($boxes -eq 1) { 'mailbox' } else { 'mailboxes' }): $(& $sum Created) new, $(& $sum Updated) changed, $(& $sum Deleted) deleted"
        [pscustomobject]@{
            Name = $n; Started = [datetime]::ParseExact($n.Substring(15), 'yyyyMMdd_HHmmss', [cultureinfo]::InvariantCulture); Finished = $j.Finished
            Kind = $(if ($j) { "$($j.Kind)" } else { 'Unknown' }); State = $state; Rows = $rows
            Text = $(switch ($state) {
                    'Aborted' { "Stopped: $($j.Error)" } 'Running' { 'Is running' } 'Interrupted' { "Ended unexpectedly. $text" }
                    'Errors' { "$bad with errors. $text" } 'Blocked' { "Safety brake. $text" } default { $text }
                })
        }
    }
}
