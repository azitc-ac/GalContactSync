# Functions of GalContactSync. Dot-sourced by Sync-GalContacts.ps1 and by the tests.
# Decisions (what to create, change, delete) are separate from Graph, so they can be tested without a tenant.

# Own namespace for the markers. Never change it: contacts written earlier would no longer be recognised.
$script:GalNs = '{7c1d2f64-3c0e-4b0b-9a57-6d0f5f6b8e21}'
$script:GalProp = [ordered]@{
    SourceId = "String $GalNs Name GalSyncSourceId"
    Hash     = "String $GalNs Name GalSyncHash"
    Profile  = "String $GalNs Name GalSyncProfile"
    Photo    = "String $GalNs Name GalSyncPhoto"
}

# Config field -> where it comes from and which contact property it fills.
# U = Graph user, C = Graph orgContact
$script:GalFields = [ordered]@{
    givenName      = @{ U = { $_.givenName };      C = { $_.givenName } }
    surname        = @{ U = { $_.surname };        C = { $_.surname } }
    displayName    = @{ U = { $_.displayName };    C = { $_.displayName } }
    mail           = @{ U = { $_.mail };           C = { $_.mail } }
    companyName    = @{ U = { $_.companyName };    C = { $_.companyName } }
    department     = @{ U = { $_.department };     C = { $_.department } }
    jobTitle       = @{ U = { $_.jobTitle };       C = { $_.jobTitle } }
    officeLocation = @{ U = { $_.officeLocation }; C = { @($_.addresses)[0].officeLocation } }
    businessPhone  = @{ U = { @($_.businessPhones)[0] }; C = { (@($_.phones) | Where-Object type -EQ 'business' | Select-Object -First 1).number } }
    mobilePhone    = @{ U = { $_.mobilePhone };    C = { (@($_.phones) | Where-Object type -EQ 'mobile' | Select-Object -First 1).number } }
    street         = @{ U = { $_.streetAddress };  C = { @($_.addresses)[0].street } }
    postalCode     = @{ U = { $_.postalCode };     C = { @($_.addresses)[0].postalCode } }
    city           = @{ U = { $_.city };           C = { @($_.addresses)[0].city } }
    state          = @{ U = { $_.state };          C = { @($_.addresses)[0].state } }
    country        = @{ U = { $_.country };        C = { @($_.addresses)[0].countryOrRegion } }
}
$script:GalAddressFields = 'street', 'postalCode', 'city', 'state', 'country'

# Rule field -> property of the Exchange recipient
$script:GalRuleFields = [ordered]@{
    Company = 'Company'; Department = 'Department'; Title = 'Title'; Office = 'Office'; City = 'City'; State = 'StateOrProvince'; Country = 'CountryOrRegion'
}
foreach ($i in 1..15) { $script:GalRuleFields["CustomAttribute$i"] = "CustomAttribute$i" }

# ---------------------------------------------------------------- configuration
function Assert-GalKeys([hashtable]$Table, [string[]]$Allowed, [string[]]$Required, [string]$Where) {
    foreach ($k in $Table.Keys) { if ($k -notin $Allowed) { throw "${Where}: unknown setting '$k'. Allowed: $($Allowed -join ', ')" } }
    foreach ($k in $Required) { if (-not $Table[$k]) { throw "${Where}: setting '$k' is missing." } }
}

function Read-GalConfig {
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { throw "Configuration not found: $Path" }
    try { $c = Import-PowerShellDataFile -LiteralPath $Path } catch {
        $broken = $null; $null = [Management.Automation.Language.Parser]::ParseFile((Resolve-Path -LiteralPath $Path).ProviderPath, [ref]$null, [ref]$broken)
        if ($broken) { throw "$Path cannot be read, line $($broken[0].Extent.StartLineNumber): $($broken[0].Message)" }
        throw
    }
    Assert-GalKeys $c @('TenantId', 'ClientId', 'CertificateThumbprint', 'Organization', 'Groups', 'Profiles', 'SafetyMinRatio', 'SafetyFreeDeletes', 'MaxParallelMailboxes', 'LogPath') `
        @('TenantId', 'ClientId', 'CertificateThumbprint', 'Organization', 'Groups') 'Configuration'
    # A file without any assignment is valid: it is what remains when the last one is deleted.
    if (-not $c.ContainsKey('Profiles')) { throw "Configuration: setting 'Profiles' is missing." }
    if (-not $c.ContainsKey('SafetyMinRatio')) { $c.SafetyMinRatio = 0.9 }
    if (-not $c.ContainsKey('SafetyFreeDeletes')) { $c.SafetyFreeDeletes = 5 }
    if (-not $c.ContainsKey('MaxParallelMailboxes')) { $c.MaxParallelMailboxes = 8 }
    if (-not $c.LogPath) { $c.LogPath = Join-Path $env:ProgramData 'GalContactSync\Logs' }
    # A relative folder would depend on where the run is started; the scheduled task starts somewhere else than the window.
    if (-not [IO.Path]::IsPathFullyQualified("$($c.LogPath)")) { throw "LogPath '$($c.LogPath)' must be a full path such as D:\Logs\GalContactSync." }
    if ($c.SafetyMinRatio -le 0 -or $c.SafetyMinRatio -gt 1) { throw 'SafetyMinRatio must be greater than 0 and at most 1.' }
    if ($c.SafetyFreeDeletes -lt 0) { throw 'SafetyFreeDeletes must not be negative.' }
    if ($c.MaxParallelMailboxes -lt 1 -or $c.MaxParallelMailboxes -gt 32) { throw 'MaxParallelMailboxes must be between 1 and 32.' }

    $c.Groups = @($c.Groups); $groups = @{}
    foreach ($g in $c.Groups) {
        $where = "Group '$($g.Name)'"
        Assert-GalKeys $g @('Name', 'All', 'Members', 'MembersOf', 'AddressLists', 'Rules', 'Exclude') @('Name') $where
        if ($groups[$g.Name]) { throw "$where exists twice." }
        $groups[$g.Name] = $true
        if (-not $g.ContainsKey('All')) { $g.All = $false }
        if ($g.All -isnot [bool]) { throw "${where}: All must be `$true or `$false." }
        foreach ($k in 'Members', 'MembersOf', 'AddressLists', 'Rules', 'Exclude') { $g[$k] = @($g[$k] | Where-Object { $_ }) }
        # A mail group is looked up by its address; a name or two addresses in one entry would only fail in the run.
        foreach ($m in $g.MembersOf) { if ("$m" -notmatch '^[^@\s,;]+@[^@\s,;]+$') { throw "${where}, MembersOf: '$m' is not the address of a mail group, like sales@contoso.com. One address per entry." } }
        foreach ($r in $g.Rules) {
            if ($r -isnot [hashtable] -or -not $r.Count) { throw "${where}: a rule must look like @{ Company = 'Contoso' }." }
            # An empty value would match everybody whose field is not maintained.
            Assert-GalKeys $r @($script:GalRuleFields.Keys) @($r.Keys) "$where, Rules"
        }
        if (-not $g.All -and -not ($g.Members.Count + $g.MembersOf.Count + $g.AddressLists.Count + $g.Rules.Count)) { throw "${where}: set All, Members, MembersOf, AddressLists or Rules." }
    }

    $c.Profiles = @($c.Profiles)
    $names = @{}
    foreach ($p in $c.Profiles) {
        $where = "Profile '$($p.Name)'"
        Assert-GalKeys $p @('Name', 'Recipients', 'Contacts', 'Types', 'TargetFolder', 'Fields', 'Category', 'DeleteMissing', 'Photos') @('Name', 'Recipients', 'Contacts', 'TargetFolder') $where
        if ($names[$p.Name]) { throw "$where exists twice." }
        $names[$p.Name] = $true

        foreach ($k in 'Recipients', 'Contacts') {
            $p[$k] = @($p[$k])
            foreach ($n in $p[$k]) { if (-not $groups[$n]) { throw "$where, ${k}: group '$n' does not exist." } }
        }

        Assert-GalKeys $p.TargetFolder @('Below', 'Path') @('Below') "$where, TargetFolder"
        if ($p.TargetFolder.Below -notin 'Contacts', 'Mailbox') { throw "$where, TargetFolder: Below must be 'Contacts' or 'Mailbox'." }
        $p.TargetFolder.Path = @("$($p.TargetFolder.Path)".Split('\') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($p.TargetFolder.Below -eq 'Mailbox' -and -not $p.TargetFolder.Path.Count) { throw "$where, TargetFolder: Path is required when Below is 'Mailbox'." }

        if (-not $p.ContainsKey('DeleteMissing')) { $p.DeleteMissing = $true }
        if ($p.DeleteMissing -isnot [bool]) { throw "${where}: DeleteMissing must be `$true or `$false." }
        if (-not $p.ContainsKey('Photos')) { $p.Photos = $false }
        if ($p.Photos -isnot [bool]) { throw "${where}: Photos must be `$true or `$false." }

        if (-not $p.Types) { $p.Types = @('UserMailbox', 'MailUser', 'MailContact') }
        $p.Types = @($p.Types)
        if (-not $p.Fields -or "$($p.Fields)" -eq 'Standard') { $p.Fields = @($script:GalFields.Keys) }
        $p.Fields = @($p.Fields)
        foreach ($f in $p.Fields) { if (-not $script:GalFields.Contains($f)) { throw "${where}: unknown field '$f'. Allowed: $($script:GalFields.Keys -join ', ')" } }
        if ('displayName' -notin $p.Fields) { throw "${where}: the field displayName is required." }
    }
    return $c
}

# ---------------------------------------------------------------- records
function ConvertTo-GalRecord {
    # Source object -> flat record with the configured fields only; empty values become ''.
    param([Parameter(Mandatory)]$Object, [ValidateSet('U', 'C')][string]$Kind, [Parameter(Mandatory)][string[]]$Fields)
    $r = [ordered]@{}
    foreach ($f in $script:GalFields.Keys) {
        if ($f -notin $Fields) { continue }
        $v = "$($Object | ForEach-Object $script:GalFields[$f][$Kind])".Trim()
        $r[$f] = if ($f -eq 'mail') { $v.ToLowerInvariant() } else { $v }
    }
    return $r
}

function ConvertFrom-GalContact {
    # Contact as Graph returns it -> the same flat record, to notice changes made by the user.
    param([Parameter(Mandatory)]$Contact, [Parameter(Mandatory)][string[]]$Fields)
    $a = $Contact.businessAddress
    $all = @{
        givenName = $Contact.givenName; surname = $Contact.surname; displayName = $Contact.displayName
        mail = "$(@($Contact.emailAddresses)[0].address)".ToLowerInvariant()
        companyName = $Contact.companyName; department = $Contact.department; jobTitle = $Contact.jobTitle; officeLocation = $Contact.officeLocation
        businessPhone = @($Contact.businessPhones)[0]; mobilePhone = $Contact.mobilePhone
        street = $a.street; postalCode = $a.postalCode; city = $a.city; state = $a.state; country = $a.countryOrRegion
    }
    $r = [ordered]@{}
    foreach ($f in $script:GalFields.Keys) { if ($f -in $Fields) { $r[$f] = "$($all[$f])".Trim() } }
    return $r
}

function Get-GalHash {
    param([Parameter(Mandatory)][System.Collections.IDictionary]$Record)
    $text = ($Record.Keys | ForEach-Object { "$_=$($Record[$_])" }) -join "`u{1F}"
    [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([Text.Encoding]::UTF8.GetBytes($text)))
}

function ConvertTo-GalBody {
    # Record -> body for POST/PATCH, including the three markers. Empty fields are sent as null so a value removed in the GAL disappears.
    param([Parameter(Mandatory)][System.Collections.IDictionary]$Record, [Parameter(Mandatory)][string]$SourceId,
          [Parameter(Mandatory)][string]$ProfileName, [string]$Category)
    $b = [ordered]@{}
    foreach ($f in $Record.Keys) {
        $v = if ($Record[$f]) { $Record[$f] } else { $null }
        switch ($f) {
            'mail'          { $b.emailAddresses = @(if ($v) { @{ address = $v; name = $Record['displayName'] } }) }
            'businessPhone' { $b.businessPhones = @(if ($v) { $v }) }
            { $_ -in $script:GalAddressFields } { }
            default         { $b[$f] = $v }
        }
    }
    if (@($Record.Keys | Where-Object { $_ -in $script:GalAddressFields }).Count) {
        $b.businessAddress = @{ street = $Record['street']; postalCode = $Record['postalCode']; city = $Record['city']; state = $Record['state']; countryOrRegion = $Record['country'] }
    }
    if ($Category) { $b.categories = @($Category) }
    $b.singleValueExtendedProperties = @(
        @{ id = $script:GalProp.SourceId; value = $SourceId }
        @{ id = $script:GalProp.Hash; value = (Get-GalHash $Record) }
        @{ id = $script:GalProp.Profile; value = $ProfileName }
    )
    return $b
}

function Get-GalMarker {
    # Exchange may return the GUID and the name in different case, so ids are compared without case.
    param($Item, [Parameter(Mandatory)][string]$Name)
    foreach ($p in @($Item.singleValueExtendedProperties)) { if ($p -and $p.id -eq $script:GalProp[$Name]) { return [string]$p.value } }
}

# ---------------------------------------------------------------- comparison
function Compare-GalContacts {
    <#
      Decides what has to happen in one folder. Changes nothing.
      Source:   hashtable source id -> record
      Existing: contacts of the target folder with their markers
      KeepIds:  source ids that exist but could not be read completely; their contacts stay as they are
      KeepMissing: contacts that are no longer in the source are only counted (Obsolete), not deleted
      Photos: source id -> photo (Hash, Bytes); Hash is '' if the person has none. An id that is missing could not be read and
              keeps its photo. $null = photos are switched off.
      A contact without the marker of THIS profile is never touched.
    #>
    param([Parameter(Mandatory)][hashtable]$Source, [object[]]$Existing = @(), [string[]]$KeepIds = @(),
          [Parameter(Mandatory)][string]$ProfileName, [Parameter(Mandatory)][string[]]$Fields,
          [double]$MinRatio = 0.9, [int]$FreeDeletes = 5, [switch]$AllowMassDelete, [switch]$KeepMissing, [hashtable]$Photos)
    $plan = [pscustomobject]@{
        Create = [Collections.Generic.List[object]]::new(); Update = [Collections.Generic.List[object]]::new()
        Delete = [Collections.Generic.List[object]]::new(); Duplicate = [Collections.Generic.List[object]]::new()
        Photo = [Collections.Generic.List[object]]::new()
        Unchanged = 0; Obsolete = 0; Foreign = 0; Blocked = $false; BlockReason = ''
        # One entry per contact that changes: Action (Create, Update, Delete, Blocked), Name and for Update the Detail
        # (fields with old and new value). Blocked = held back by the safety brake.
        Changes = [Collections.Generic.List[object]]::new()
    }
    $seen = @{}
    foreach ($c in @($Existing | Where-Object { $_ })) {
        $id = Get-GalMarker $c 'SourceId'
        if (-not $id -or (Get-GalMarker $c 'Profile') -cne $ProfileName) { $plan.Foreign++; continue }
        if ($seen[$id]) { $plan.Duplicate.Add($c); continue }
        $seen[$id] = $true
        if ($Source.ContainsKey($id)) {
            if ($Photos -and $Photos.ContainsKey($id)) {
                $has = "$(Get-GalMarker $c 'Photo')"; $new = $Photos[$id].Hash
                if ($has -and -not $new) {
                    # Graph cannot delete the photo of a contact, so the contact is created again without it.
                    $plan.Duplicate.Add($c); $plan.Create.Add([pscustomobject]@{ SourceId = $id; Record = $Source[$id] }); continue
                }
                if ($new -and $has -ne $new) { $plan.Photo.Add([pscustomobject]@{ Id = $c.id; SourceId = $id }) }
            }
            $want = Get-GalHash $Source[$id]
            # Second comparison: the user may have edited the contact while the stored hash stayed the same.
            if ((Get-GalMarker $c 'Hash') -ne $want -or (Get-GalHash (ConvertFrom-GalContact $c $Fields)) -ne $want) {
                # What changes, for the preview: field with old and new value.
                $old = ConvertFrom-GalContact $c $Fields; $new = $Source[$id]
                $detail = @(foreach ($f in $new.Keys) { if ("$($new[$f])".Trim() -ne "$($old[$f])") { "${f}: '$($old[$f])' -> '$("$($new[$f])".Trim())'" } }) -join ', '
                $plan.Update.Add([pscustomobject]@{ Id = $c.id; SourceId = $id; Record = $Source[$id]; Detail = $detail })
            } else { $plan.Unchanged++ }
        }
        elseif ($id -in $KeepIds) { $plan.Unchanged++ }
        elseif ($KeepMissing) { $plan.Obsolete++ }
        else { $plan.Delete.Add($c) }
    }
    foreach ($id in $Source.Keys) { if (-not $seen[$id]) { $plan.Create.Add([pscustomobject]@{ SourceId = $id; Record = $Source[$id] }) } }

    # Safety brake: a source that suddenly shrinks is more likely an error than a wave of departures.
    if ($plan.Delete.Count -and -not $AllowMassDelete) {
        $limit = [Math]::Max($FreeDeletes, [Math]::Floor($seen.Count * (1 - $MinRatio) + 1e-9))
        if (-not $Source.Count) { $plan.BlockReason = 'the source is empty' }
        elseif ($plan.Delete.Count -gt $limit) { $plan.BlockReason = "$($plan.Delete.Count) of $($seen.Count) contacts would be deleted, limit is $limit" }
        if ($plan.BlockReason) {
            foreach ($c in $plan.Delete) { $plan.Changes.Add([pscustomobject]@{ Action = 'Blocked'; Name = "$($c.displayName)" }) }
            $plan.Blocked = $true; $plan.Obsolete = $plan.Delete.Count; $plan.Delete.Clear()
        }
    }
    foreach ($c in $plan.Create) { $plan.Changes.Add([pscustomobject]@{ Action = 'Create'; Name = "$($c.Record.displayName)" }) }
    foreach ($c in $plan.Update) { $plan.Changes.Add([pscustomobject]@{ Action = 'Update'; Name = "$($c.Record.displayName)"; Detail = $c.Detail }) }
    foreach ($c in @($plan.Delete) + @($plan.Duplicate)) { $plan.Changes.Add([pscustomobject]@{ Action = 'Delete'; Name = "$($c.displayName)" }) }
    return $plan
}

# ---------------------------------------------------------------- Exchange Online
function Connect-GalExchange([Collections.IDictionary]$Config) {
    # The module prints its own long trace for a failed sign-in straight to the console; only the short reason is shown.
    $out = [Console]::Out; $err = [Console]::Error
    try {
        [Console]::SetOut([IO.TextWriter]::Null); [Console]::SetError([IO.TextWriter]::Null)
        Connect-ExchangeOnline -AppId $Config.ClientId -CertificateThumbprint $Config.CertificateThumbprint -Organization $Config.Organization -ShowBanner:$false *>$null
    } catch { throw "Sign-in to Exchange Online failed. $(Format-GalError $_.Exception.Message)" }
    finally { [Console]::SetOut($out); [Console]::SetError($err) }
}

# ---------------------------------------------------------------- Graph
function Format-GalError([string]$Message) {
    <#
      Puts the cause of a refused sign-in in front of the raw text of Entra. Other messages stay as they are.
    #>
    $hints = [ordered]@{
        AADSTS700016 = 'The application (client) ID is not known in this tenant. Check the ID and the tenant.'
        AADSTS90002  = 'The tenant was not found. Check the tenant name and the tenant ID.'
        AADSTS900023 = 'The tenant ID is not valid. It is a GUID such as 00000000-0000-0000-0000-000000000000.'
        AADSTS700027 = 'The certificate is not registered at the app. Upload it in Entra or use "Register app".'
        AADSTS7000222 = 'The certificate registered at the app has expired. See "Zertifikat erneuern" in docs/betrieb.md.'
        AADSTS7000112 = 'The app is disabled in this tenant.'
        AADSTS65001 = 'The administrator consent for the app is missing.'
    }
    foreach ($code in $hints.Keys) { if ($Message -match "$code(?!\d)") { return "$($hints[$code]) ($code)" } }
    return $Message
}

function Test-GalConnectionFormat([hashtable]$Connection) {
    <#
      What does not look right in the connection data, as sentences; empty if nothing is noticed. Empty values are not judged.
    #>
    $guid = '^[0-9a-fA-F]{8}(-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}$'
    if ("$($Connection.TenantId)" -and "$($Connection.TenantId)" -notmatch $guid) { 'Tenant ID does not look like a GUID (00000000-0000-0000-0000-000000000000).' }
    if ("$($Connection.ClientId)" -and "$($Connection.ClientId)" -notmatch $guid) { 'Application (client) ID does not look like a GUID.' }
    $t = "$($Connection.CertificateThumbprint)"
    if ($t -and $t -notmatch '^[0-9a-fA-F]{40}$') { "Certificate thumbprint has $($t.Length) characters; expected are 40 (0-9, A-F)." }
    if ("$($Connection.Organization)" -and "$($Connection.Organization)" -notmatch '^[^\s@]+\.[^\s@]+$') { 'Tenant should be a domain such as contoso.onmicrosoft.com.' }
}

function Get-GalCertificate([string]$Thumbprint) {
    # Not through the Cert: drive: with several mailboxes in parallel it is sometimes not there yet.
    foreach ($place in 'LocalMachine', 'CurrentUser') {
        $store = [Security.Cryptography.X509Certificates.X509Store]::new('My', $place)
        try { $store.Open('ReadOnly'); $c = $store.Certificates.Find('FindByThumbprint', $Thumbprint, $false); if ($c.Count) { return $c[0] } } finally { $store.Dispose() }
    }
}

function Get-GalToken {
    # App-only token with a certificate from the computer or user store. No secret.
    param([Parameter(Mandatory)][string]$TenantId, [Parameter(Mandatory)][string]$ClientId, [Parameter(Mandatory)][string]$Thumbprint)
    $cert = Get-GalCertificate $Thumbprint
    if (-not $cert) { throw "Certificate $Thumbprint not found in the computer or user store." }
    $b64 = { param([byte[]]$x) [Convert]::ToBase64String($x).TrimEnd('=').Replace('+', '-').Replace('/', '_') }
    $uri = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token"
    $now = [DateTimeOffset]::UtcNow
    $head = @{ alg = 'PS256'; typ = 'JWT'; 'x5t#S256' = (& $b64 $cert.GetCertHash('SHA256')) } | ConvertTo-Json -Compress
    $claims = @{ aud = $uri; iss = $ClientId; sub = $ClientId; jti = [guid]::NewGuid().ToString(); nbf = $now.AddMinutes(-2).ToUnixTimeSeconds(); exp = $now.AddMinutes(10).ToUnixTimeSeconds() } | ConvertTo-Json -Compress
    $sign = (& $b64 ([Text.Encoding]::UTF8.GetBytes($head))) + '.' + (& $b64 ([Text.Encoding]::UTF8.GetBytes($claims)))
    $rsa = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
    if (-not $rsa) { throw "No access to the private key of certificate $Thumbprint." }
    $sig = $rsa.SignData([Text.Encoding]::UTF8.GetBytes($sign), 'SHA256', [Security.Cryptography.RSASignaturePadding]::Pss)
    try {
        $r = Invoke-RestMethod -Method Post -Uri $uri -Body @{
            client_id = $ClientId; scope = 'https://graph.microsoft.com/.default'; grant_type = 'client_credentials'
            client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'; client_assertion = "$sign.$(& $b64 $sig)"
        }
    } catch {
        # The answer of Entra names the cause; the bare exception only says 400.
        $text = try { "$(($_.ErrorDetails.Message | ConvertFrom-Json).error_description)" } catch { '' }
        if (-not $text) { $text = $_.Exception.Message }
        throw "Sign-in to Microsoft Graph failed. $(Format-GalError (($text -split "`r?`n")[0]))"
    }
    [pscustomobject]@{ Value = $r.access_token; Expires = (Get-Date).AddSeconds($r.expires_in) }
}

function Invoke-GalGraph {
    <#
      One Graph request. Repeats 429, 5xx and network errors, honouring Retry-After. $script:GalContext holds the
      connection data and the counter of throttled requests.
      Binary returns the raw bytes (photos). A byte array as body is sent as JPEG.
      POST is not repeated after a 5xx or a network error: the contact may have been created although the answer was lost.
      The next run finds it by its marker.
    #>
    param([Parameter(Mandatory)][string]$Method, [Parameter(Mandatory)][string]$Path, $Body, [int]$MaxTries = 6, [switch]$Binary)
    $ctx = $script:GalContext
    $uri = if ($Path -like 'https://*') { $Path } else { "https://graph.microsoft.com/v1.0$Path" }
    for ($try = 1; ; $try++) {
        if (-not $ctx.Token -or $ctx.Token.Expires -lt (Get-Date).AddMinutes(5)) { $ctx.Token = Get-GalToken $ctx.TenantId $ctx.ClientId $ctx.Thumbprint }
        $p = @{ Method = $Method; Uri = $uri; Headers = @{ Authorization = "Bearer $($ctx.Token.Value)" }; SkipHttpErrorCheck = $true; StatusCodeVariable = 'status'; ResponseHeadersVariable = 'headers' }
        if ($Body -is [byte[]]) { $p.Body = $Body; $p.ContentType = 'image/jpeg' }
        elseif ($null -ne $Body) { $p.Body = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 8 -Compress)); $p.ContentType = 'application/json; charset=utf-8' }
        try {
        if ($Binary) {
            $p.Remove('StatusCodeVariable'); $p.Remove('ResponseHeadersVariable')
            $w = Invoke-WebRequest @p; $status = [int]$w.StatusCode; $headers = $w.Headers
            if ($status -lt 400) { return , [byte[]]$w.Content }
            $r = $null
        } else { $r = Invoke-RestMethod @p }
        } catch [Net.Http.HttpRequestException] {
            if ($Method -eq 'POST' -or $try -ge $MaxTries) { throw }
            Start-Sleep -Seconds ([Math]::Min(60, [Math]::Pow(2, $try))); continue
        }
        if ($status -lt 400) { return $r }
        $again = $status -eq 429 -or ($status -ge 500 -and $Method -ne 'POST')
        if (-not $again -or $try -ge $MaxTries) {
            $e = [InvalidOperationException]::new("Graph $status $($r.error.code): $($r.error.message)")
            $e.Data['Status'] = [int]$status
            throw $e
        }
        if ($status -eq 429) { $ctx.Throttled++ }
        $wait = [Math]::Min(60, [Math]::Pow(2, $try))
        if ($headers['Retry-After']) { $wait = [int]"$($headers['Retry-After'])" }
        Start-Sleep -Seconds $wait
    }
}

function Get-GalPhotos {
    # Source ids -> photo. 404 = no photo. Any other error: the id stays out, so the existing photo is kept.
    param([string[]]$Ids)
    $h = @{}
    foreach ($id in $Ids) {
        try {
            $b = Invoke-GalGraph GET "/users/$id/photos/240x240/`$value" -Binary
            $h[$id] = [pscustomobject]@{ Hash = [Convert]::ToHexString([Security.Cryptography.SHA256]::HashData([byte[]]$b)); Bytes = [byte[]]$b }
        } catch { if ($_.Exception.Data['Status'] -eq 404) { $h[$id] = [pscustomobject]@{ Hash = ''; Bytes = $null } } }
    }
    return $h
}

function Get-GalWeakWriters([string]$Path) {
    # Well-known groups of ordinary users that may change a file or folder
    $weak = 'S-1-1-0', 'S-1-5-11', 'S-1-5-32-545', 'S-1-5-4'
    $write = [Security.AccessControl.FileSystemRights]'WriteData, AppendData, Delete, DeleteSubdirectoriesAndFiles, ChangePermissions, TakeOwnership'
    foreach ($r in (Get-Acl -LiteralPath $Path).GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])) {
        if ($r.AccessControlType -eq 'Allow' -and $r.IdentityReference.Value -in $weak -and ($r.FileSystemRights -band $write)) {
            try { $r.IdentityReference.Translate([Security.Principal.NTAccount]).Value } catch { $r.IdentityReference.Value }
        }
    }
}

function Assert-GalTaskFiles([string]$Root, [string]$ConfigPath, [string]$Pwsh) {
    # The task runs with high rights, so ordinary users must not be able to change anything it starts
    foreach ($p in $Pwsh, (Split-Path $Pwsh)) {
        $open = @(Get-GalWeakWriters $p)
        if ($open.Count) { throw "Ordinary users can change PowerShell itself in '$p' ($($open -join ', ')). The task would run their changes with high rights. Install PowerShell 7 under C:\Program Files and start this script with it." }
    }
    foreach ($p in $Root, $ConfigPath, (Join-Path $Root 'Sync-GalContacts.ps1'), (Join-Path $Root 'GalSync-Functions.ps1')) {
        $open = @(Get-GalWeakWriters $p)
        if ($open.Count) { throw "Ordinary users can change '$p' ($($open -join ', ')). The task would run their changes with high rights. Move the folder, for example to C:\Program Files\GalContactSync." }
    }
}

function Get-GalPages {
    param([Parameter(Mandatory)][string]$Path)
    while ($Path) {
        $r = Invoke-GalGraph GET $Path
        $r.value
        $Path = $r.'@odata.nextLink'
    }
}

function Get-GalExpand([string[]]$Names) {
    $f = ($Names | ForEach-Object { "id eq '$($script:GalProp[$_])'" }) -join ' or '
    'singleValueExtendedProperties($filter=' + [Uri]::EscapeDataString($f) + ')'
}

# ---------------------------------------------------------------- target folder and mailbox
function Resolve-GalFolder {
    <#
      Finds the target folder of a profile, creates it if needed. The last folder of the path is recognised by its
      marker, so it may be renamed by the user. A folder the user already had is used, but not marked as ours.
      Returns Id ($null in a preview if it does not exist yet), Owned and BasePath.
    #>
    param([Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)]$TargetFolder, [Parameter(Mandatory)][string]$ProfileName, [switch]$Preview)
    $base = "/users/$([Uri]::EscapeDataString($Mailbox))/contactFolders"
    $id = if ($TargetFolder.Below -eq 'Contacts') { 'contacts' } else { 'msgfolderroot' }
    $owned = $false
    $path = @($TargetFolder.Path)
    for ($i = 0; $i -lt $path.Count; $i++) {
        $last = $i -eq $path.Count - 1
        $children = @(Get-GalPages "$base/$id/childFolders?`$top=100&`$select=id,displayName&`$expand=$(Get-GalExpand 'Profile')")
        $hit = $null
        if ($last) { $hit = $children | Where-Object { (Get-GalMarker $_ 'Profile') -ceq $ProfileName } | Select-Object -First 1; $owned = [bool]$hit }
        if (-not $hit) { $hit = $children | Where-Object { $_.displayName -eq $path[$i] } | Select-Object -First 1 }
        if (-not $hit) {
            if ($Preview) { return [pscustomobject]@{ Id = $null; Owned = $false; Base = $base } }
            $body = @{ displayName = $path[$i] }
            if ($last) { $body.singleValueExtendedProperties = @(@{ id = $script:GalProp.Profile; value = $ProfileName }); $owned = $true }
            $hit = Invoke-GalGraph POST "$base/$id/childFolders" $body
        }
        $id = $hit.id
    }
    [pscustomobject]@{ Id = $id; Owned = $owned; Base = $base }
}

function Get-GalFolderContacts {
    param([Parameter(Mandatory)]$Folder)
    $select = 'id,givenName,surname,displayName,emailAddresses,companyName,department,jobTitle,officeLocation,businessPhones,mobilePhone,businessAddress'
    @(Get-GalPages "$($Folder.Base)/$($Folder.Id)/contacts?`$top=500&`$select=$select&`$expand=$(Get-GalExpand 'SourceId', 'Hash', 'Profile', 'Photo')")
}

function Sync-GalMailbox {
    <#
      Brings one mailbox in line with the source. An error with one contact does not stop the others; it is counted.
      -Remove empties the profile: same path with an empty source, then the folder goes if it is ours and empty.
    #>
    param([Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][hashtable]$ProfileConfig, [Parameter(Mandatory)][hashtable]$Source,
          [string[]]$KeepIds = @(), [double]$MinRatio = 0.9, [int]$FreeDeletes = 5, [switch]$AllowMassDelete, [switch]$Preview, [switch]$Remove, [hashtable]$Photos)
    $res = [pscustomobject]@{ Mailbox = $Mailbox; Profile = $ProfileConfig.Name; Created = 0; Updated = 0; Deleted = 0; Photos = 0; Unchanged = 0; Obsolete = 0; Foreign = 0; Failed = 0; Status = 'OK'; Message = ''; Changes = @() }
    $errors = [Collections.Generic.List[string]]::new()
    try {
        if ($Remove) { $Source = @{}; $KeepIds = @(); $AllowMassDelete = $true }
        # With -Remove the folder is only looked up, never created.
        $folder = Resolve-GalFolder $Mailbox $ProfileConfig.TargetFolder $ProfileConfig.Name -Preview:($Preview -or $Remove)
        $existing = if ($folder.Id) { Get-GalFolderContacts $folder } else { @() }
        $plan = Compare-GalContacts -Source $Source -Existing $existing -KeepIds $KeepIds -ProfileName $ProfileConfig.Name -Fields $ProfileConfig.Fields `
            -MinRatio $MinRatio -FreeDeletes $FreeDeletes -AllowMassDelete:$AllowMassDelete -KeepMissing:($ProfileConfig.DeleteMissing -eq $false -and -not $Remove) -Photos $Photos
        $res.Unchanged = $plan.Unchanged; $res.Obsolete = $plan.Obsolete; $res.Foreign = $plan.Foreign; $res.Changes = @($plan.Changes)
        if ($Preview) {
            $res.Created = $plan.Create.Count; $res.Updated = $plan.Update.Count; $res.Deleted = $plan.Delete.Count + $plan.Duplicate.Count
            $res.Photos = $plan.Photo.Count + @($plan.Create | Where-Object { $Photos -and $Photos[$_.SourceId].Hash }).Count
        } else {
            $url = "$($folder.Base)/$($folder.Id)/contacts"
            foreach ($c in $plan.Create) {
                try {
                    $new = Invoke-GalGraph POST $url (ConvertTo-GalBody $c.Record $c.SourceId $ProfileConfig.Name $ProfileConfig.Category); $res.Created++
                    if ($Photos -and $Photos[$c.SourceId].Hash) { $plan.Photo.Add([pscustomobject]@{ Id = $new.id; SourceId = $c.SourceId }) }
                }
                catch { $res.Failed++; $errors.Add($_.Exception.Message) }
            }
            foreach ($c in $plan.Update) {
                try { $null = Invoke-GalGraph PATCH "$url/$($c.Id)" (ConvertTo-GalBody $c.Record $c.SourceId $ProfileConfig.Name $ProfileConfig.Category); $res.Updated++ }
                catch { $res.Failed++; $errors.Add($_.Exception.Message) }
            }
            foreach ($c in $plan.Photo) {
                # The marker follows the photo: after an abort in between the next run simply uploads it again.
                try {
                    $null = Invoke-GalGraph PUT "$url/$($c.Id)/photo/`$value" ([byte[]]$Photos[$c.SourceId].Bytes)
                    $null = Invoke-GalGraph PATCH "$url/$($c.Id)" @{ singleValueExtendedProperties = @(@{ id = $script:GalProp.Photo; value = $Photos[$c.SourceId].Hash }) }; $res.Photos++
                } catch { $res.Failed++; $errors.Add("Photo: $($_.Exception.Message)") }
            }
            foreach ($c in @($plan.Delete) + @($plan.Duplicate)) {
                # Not DELETE: that would fill the user's Deleted Items with former colleagues.
                try { $null = Invoke-GalGraph POST "$url/$($c.id)/permanentDelete"; $res.Deleted++ }
                catch { if ($_.Exception.Data['Status'] -eq 404) { $res.Deleted++ } else { $res.Failed++; $errors.Add($_.Exception.Message) } }
            }
            if ($Remove -and $folder.Owned -and -not $res.Failed) {
                $left = @(Invoke-GalGraph GET "$url`?`$top=1&`$select=id").value.Count + @((Invoke-GalGraph GET "$($folder.Base)/$($folder.Id)/childFolders?`$top=1&`$select=id").value).Count
                # DELETE fails if Deleted Items already holds a folder of the same name.
                if (-not $left) { $null = Invoke-GalGraph POST "$($folder.Base)/$($folder.Id)/permanentDelete" }
            }
        }
        if ($plan.Blocked) { $res.Status = 'BLOCKED'; $res.Message = "Nothing deleted: $($plan.BlockReason)." }
    } catch { $res.Failed++; $errors.Add($_.Exception.Message) }
    if ($res.Failed) { $res.Status = 'ERROR'; $res.Message = (@($res.Message) + @($errors | Select-Object -Unique -First 3) | Where-Object { $_ }) -join ' | ' }
    return $res
}

# ---------------------------------------------------------------- source
# ---------------------------------------------------------------- groups
function Test-GalRule([hashtable]$Rule, $Recipient) {
    # All conditions of one rule must match. * is a wildcard, everything else is taken literally.
    foreach ($k in $Rule.Keys) {
        $pattern = [WildcardPattern]::Escape($Rule[$k]).Replace('`*', '*')
        if ("$($Recipient.($script:GalRuleFields[$k]))".Trim() -notlike $pattern) { return $false }
    }
    return $true
}

function Select-GalGroup {
    <#
      Recipients that belong to a group: All, or listed in Members, MembersOf, AddressLists, or matched by one of the Rules.
      Exclude wins over everything.
      Directory: all recipients of the tenant; MemberIds: address of a mail group -> ids of its members
    #>
    param([Parameter(Mandatory)][hashtable]$Group, [object[]]$Directory, [hashtable]$MemberIds = @{})
    $ids = @{}
    foreach ($g in $Group.MembersOf) { foreach ($i in $MemberIds[$g]) { $ids[$i] = $true } }
    $lists = @($Group.AddressLists | ForEach-Object { '\' + $_.TrimStart('\') })
    $seen = @{}
    foreach ($r in $Directory) {
        $smtp = "$($r.PrimarySmtpAddress)"
        if (@($Group.Exclude | Where-Object { $smtp -like $_ }).Count) { continue }
        $in = @($r.AddressListMembership | ForEach-Object { "$_" } | Where-Object { $_ -in $lists })
        foreach ($l in $in) { $seen[$l] = $true }
        if ($Group.All -or $in.Count -or $ids.ContainsKey("$($r.ExternalDirectoryObjectId)") -or
            ($Group.Members.Count -and (Test-GalMember $r $Group.Members)) -or
            @($Group.Rules | Where-Object { Test-GalRule $_ $r }).Count) { $r }
    }
    foreach ($l in $lists) { if (-not $seen[$l]) { throw "Group '$($Group.Name)': address list '$($l.TrimStart('\'))' not found or empty." } }
}

function Test-GalMember($Recipient, [string[]]$Members) {
    # Also by secondary address: a person whose name changes stays a member.
    if ("$($Recipient.PrimarySmtpAddress)" -in $Members) { return $true }
    foreach ($a in $Recipient.EmailAddresses) { if ("$a" -like 'smtp:*' -and "$a".Substring(5) -in $Members) { return $true } }
    return $false
}

function Resolve-GalAddress($Directory, [string]$Address) {
    # Any address of a mailbox -> its primary address, so a mailbox can be named the way people know it.
    $hit = @($Directory | Where-Object { Test-GalMember $_ @($Address) })
    if ($hit.Count -eq 1) { "$($hit[0].PrimarySmtpAddress)" } else { $Address }
}

function Get-GalGroupMembers {
    # Members of a mail group including nested groups. Works for distribution groups, security groups and dynamic Entra groups.
    param([Parameter(Mandatory)][string]$Address)
    $filter = [Uri]::EscapeDataString("mail eq '$($Address.Replace("'", "''"))'")
    $group = @(Get-GalPages "/groups?`$filter=$filter&`$select=id")
    if ($group.Count -ne 1) { throw "Mail group $Address not found." }
    return , @(Get-GalPages "/groups/$($group[0].id)/transitiveMembers?`$top=999&`$select=id" | ForEach-Object { "$($_.id)" })
}

function Get-GalProfileRecipients {
    # Union of several groups without duplicates
    param([Parameter(Mandatory)][string[]]$Names, [Parameter(Mandatory)][hashtable[]]$Groups, [object[]]$Directory, [hashtable]$MemberIds = @{})
    $seen = @{}
    foreach ($n in $Names) {
        foreach ($r in Select-GalGroup ($Groups | Where-Object Name -eq $n) $Directory $MemberIds) {
            $id = "$($r.ExternalDirectoryObjectId)"
            if ($id -and -not $seen[$id]) { $seen[$id] = $true; $r }
        }
    }
}

function Select-GalContacts {
    # Who may appear as a contact: right type and not hidden
    param([object[]]$Recipients, [Parameter(Mandatory)][string[]]$Types)
    foreach ($r in $Recipients) { if ($r -and "$($r.RecipientTypeDetails)" -in $Types -and -not $r.HiddenFromAddressListsEnabled) { $r } }
}

function Select-GalHidden {
    # Who is left out as a contact only because the address lists hide them
    param([object[]]$Recipients, [Parameter(Mandatory)][string[]]$Types)
    foreach ($r in $Recipients) { if ($r -and "$($r.RecipientTypeDetails)" -in $Types -and $r.HiddenFromAddressListsEnabled) { $r } }
}

function Select-GalMailboxes {
    # Who can receive contacts. Hidden mailboxes are allowed.
    param([object[]]$Recipients)
    foreach ($r in $Recipients) { if ($r -and "$($r.RecipientTypeDetails)" -in 'UserMailbox', 'SharedMailbox') { $r } }
}

function Get-GalSource {
    <#
      Exchange decides WHO is synchronised, Graph delivers the fields. They are linked by the Entra object id.
      A recipient that Graph does not know (yet) goes to KeepIds, so its contact is not deleted by mistake.
    #>
    param([Parameter(Mandatory)][hashtable]$ProfileConfig, [object[]]$Recipients, [Parameter(Mandatory)][hashtable]$Users, [Parameter(Mandatory)][hashtable]$OrgContacts)
    $records = @{}; $keep = [Collections.Generic.List[string]]::new()
    foreach ($r in Select-GalContacts $Recipients $ProfileConfig.Types) {
        $id = "$($r.ExternalDirectoryObjectId)"
        if ($Users.ContainsKey($id)) { $records[$id] = ConvertTo-GalRecord $Users[$id] U $ProfileConfig.Fields }
        elseif ($OrgContacts.ContainsKey($id)) { $records[$id] = ConvertTo-GalRecord $OrgContacts[$id] C $ProfileConfig.Fields }
        else { $keep.Add($id) }
    }
    [pscustomobject]@{ Records = $records; KeepIds = @($keep); Hidden = @(Select-GalHidden $Recipients $ProfileConfig.Types).Count }
}

# ---------------------------------------------------------------- mailboxes that no longer receive a profile
function Get-GalFormerTargets {
    <#
      Known:   mailbox id -> address of all mailboxes this profile was written to
      Current: ids that receive it now
      The rest loses the contacts. If that is suspiciously many, nothing is removed.
    #>
    param([hashtable]$Known = @{}, [string[]]$Current = @(), [double]$MinRatio = 0.9, [int]$FreeDeletes = 5, [switch]$AllowMassDelete)
    $gone = @($Known.Keys | Where-Object { $_ -notin $Current })
    $limit = [Math]::Max($FreeDeletes, [Math]::Floor($Known.Count * (1 - $MinRatio)))
    $reason = if ($gone.Count -and -not $Current.Count) { 'no recipients are left' } elseif ($gone.Count -gt $limit) { "$($gone.Count) of $($Known.Count) mailboxes would lose the contacts" }
    [pscustomobject]@{ Ids = $gone; Blocked = [bool]$reason -and -not $AllowMassDelete; Reason = $reason }
}

function Format-GalFolder([hashtable]$TargetFolder) {
    # The target folder as the user sees it in Outlook.
    $path = @($TargetFolder.Path | Where-Object { $_ }) -join '\'
    if ($TargetFolder.Below -eq 'Mailbox') { "$path (next to Contacts)" } elseif ($path) { "Contacts\$path" } else { 'Contacts' }
}
function ConvertTo-GalFolderKey([hashtable]$TargetFolder) { "$($TargetFolder.Below)|$(@($TargetFolder.Path) -join '\')" }
function ConvertFrom-GalFolderKey([string]$Key) { $b, $p = $Key.Split('|', 2); @{ Below = $b; Path = @($p.Split('\') | Where-Object { $_ }) } }

function Sync-GalTarget {
    <#
      Sync-GalMailbox plus the change of the target folder: contacts leave the old folder before the new one is filled.
      OldFolder: key of the folder that was used in this mailbox the last time, '' if none
    #>
    param([Parameter(Mandatory)][string]$Mailbox, [string]$OldFolder, [Parameter(Mandatory)][hashtable]$Options)
    $o = $Options.Clone()
    $moved = $OldFolder -and $OldFolder -ne (ConvertTo-GalFolderKey $o.ProfileConfig.TargetFolder)
    if (-not $moved) { return Sync-GalMailbox -Mailbox $Mailbox @o }
    $old = $Options.Clone(); $old.ProfileConfig = $o.ProfileConfig.Clone(); $old.ProfileConfig.TargetFolder = ConvertFrom-GalFolderKey $OldFolder
    if ($o['Remove']) { return Sync-GalMailbox -Mailbox $Mailbox @old }
    # An empty source must not delete anything, not even by moving.
    if (-not $o.Source.Count) { $o.ProfileConfig = $old.ProfileConfig; return Sync-GalMailbox -Mailbox $Mailbox @o }
    $old['Remove'] = $true
    $r = Sync-GalMailbox -Mailbox $Mailbox @old
    if ($r.Status -ne 'OK') { return $r }
    $text = "Folder changed from $($OldFolder.Replace('|', '\').TrimEnd('\'))."
    if ($o.Preview) { $r.Created = $o.Source.Count; $r.Message = $text; return $r }
    $n = Sync-GalMailbox -Mailbox $Mailbox @o
    $n.Deleted += $r.Deleted; $n.Message = (@($text, $n.Message) | Where-Object { $_ }) -join ' | '
    return $n
}

function Read-GalState([string]$Path) {
    # Profile -> (mailbox id -> Address, Folder). A damaged file must stop the run, otherwise former recipients would be forgotten.
    if (-not (Test-Path -LiteralPath $Path)) { return @{} }
    try { $h = Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json -AsHashtable } catch { $h = $null }
    if ($h -isnot [Collections.IDictionary]) { throw "The list of served mailboxes is damaged: $Path" }
    $r = @{}; foreach ($p in $h.Keys) { $r[$p] = @{}; foreach ($k in $h[$p].Keys) { $r[$p][$k] = $h[$p][$k] } }
    return $r
}

function Save-GalState([string]$Path, [hashtable]$State) {
    $new = "$Path.new"
    [IO.File]::WriteAllText($new, ($State | ConvertTo-Json -Depth 4))
    [IO.File]::Move($new, $Path, $true)
}

# ---------------------------------------------------------------- writing the configuration (user interface)
function ConvertTo-GalConfigText($Value, [int]$Level = 0) {
    $pad = '    ' * ($Level + 1); $end = '    ' * $Level
    if ($Value -is [Collections.IDictionary]) {
        if (-not $Value.Count) { return '@{}' }
        $lines = foreach ($k in $Value.Keys) { "$pad$k = $(ConvertTo-GalConfigText $Value[$k] ($Level + 1))" }
        return "@{`n$($lines -join "`n")`n$end}"
    }
    if ($Value -is [bool]) { return $(if ($Value) { '$true' } else { '$false' }) }
    if ($Value -is [int] -or $Value -is [double] -or $Value -is [decimal]) { return $Value.ToString([cultureinfo]::InvariantCulture) }
    if ($Value -is [Collections.IEnumerable] -and $Value -isnot [string]) {
        $items = @($Value | ForEach-Object { ConvertTo-GalConfigText $_ ($Level + 1) })
        if (-not $items.Count) { return '@()' }
        if (@($Value)[0] -is [Collections.IDictionary]) { return "@(`n$(($items | ForEach-Object { "$pad$_" }) -join "`n")`n$end)" }
        return "@($($items -join ', '))"
    }
    return "'" + [Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent("$Value") + "'"
}

function Save-GalConfig {
    <# Checks the new configuration before it replaces the old one; the old one stays as .bak #>
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)][Collections.IDictionary]$Config)
    $new = "$Path.new.psd1"
    $inner = { param($e) $x = $e.Exception; while ($x.InnerException) { $x = $x.InnerException }; $x.Message.Replace($new, $Path) }
    try {
        try { [IO.File]::WriteAllText($new, (ConvertTo-GalConfigText $Config) + "`n", [Text.UTF8Encoding]::new($true)) }
        catch { throw "$Path cannot be written. Check that the folder exists and that you may write there. ($(& $inner $_))" }
        $null = Read-GalConfig $new
        try { if (Test-Path -LiteralPath $Path) { Copy-Item -LiteralPath $Path "$Path.bak" -Force }; [IO.File]::Move($new, $Path, $true) }
        catch { throw "$Path cannot be replaced. Check that the file is not write-protected and that you may write there. ($(& $inner $_))" }
    } finally { Remove-Item -LiteralPath $new -ErrorAction SilentlyContinue }
}
