# Functions of GalContactSync. Dot-sourced by Sync-GalContacts.ps1 and by the tests.
# Decisions (what to create, change, delete) are separate from Graph, so they can be tested without a tenant.

# Own namespace for the markers. Never change it: contacts written earlier would no longer be recognised.
$script:GalNs = '{7c1d2f64-3c0e-4b0b-9a57-6d0f5f6b8e21}'
$script:GalProp = [ordered]@{
    SourceId = "String $GalNs Name GalSyncSourceId"
    Hash     = "String $GalNs Name GalSyncHash"
    Profile  = "String $GalNs Name GalSyncProfile"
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

# ---------------------------------------------------------------- configuration
function Assert-GalKeys([hashtable]$Table, [string[]]$Allowed, [string[]]$Required, [string]$Where) {
    foreach ($k in $Table.Keys) { if ($k -notin $Allowed) { throw "${Where}: unknown setting '$k'. Allowed: $($Allowed -join ', ')" } }
    foreach ($k in $Required) { if (-not $Table[$k]) { throw "${Where}: setting '$k' is missing." } }
}

function Read-GalConfig {
    param([Parameter(Mandatory)][string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { throw "Configuration not found: $Path" }
    $c = Import-PowerShellDataFile -LiteralPath $Path
    Assert-GalKeys $c @('TenantId', 'ClientId', 'CertificateThumbprint', 'Organization', 'Profiles', 'SafetyMinRatio', 'SafetyFreeDeletes', 'MaxParallelMailboxes', 'LogPath') `
        @('TenantId', 'ClientId', 'CertificateThumbprint', 'Organization', 'Profiles') 'Configuration'
    if (-not $c.ContainsKey('SafetyMinRatio')) { $c.SafetyMinRatio = 0.9 }
    if (-not $c.ContainsKey('SafetyFreeDeletes')) { $c.SafetyFreeDeletes = 5 }
    if (-not $c.ContainsKey('MaxParallelMailboxes')) { $c.MaxParallelMailboxes = 8 }
    if (-not $c.LogPath) { $c.LogPath = Join-Path $env:ProgramData 'GalContactSync\Logs' }
    if ($c.SafetyMinRatio -le 0 -or $c.SafetyMinRatio -gt 1) { throw 'SafetyMinRatio must be greater than 0 and at most 1.' }
    if ($c.SafetyFreeDeletes -lt 0) { throw 'SafetyFreeDeletes must not be negative.' }
    if ($c.MaxParallelMailboxes -lt 1 -or $c.MaxParallelMailboxes -gt 32) { throw 'MaxParallelMailboxes must be between 1 and 32.' }

    $c.Profiles = @($c.Profiles)
    $names = @{}
    foreach ($p in $c.Profiles) {
        $where = "Profile '$($p.Name)'"
        Assert-GalKeys $p @('Name', 'Source', 'Types', 'Exclude', 'TargetGroup', 'TargetMailboxes', 'TargetFolder', 'Fields', 'Category', 'DeleteMissing') @('Name', 'Source', 'TargetFolder') $where
        if ($names[$p.Name]) { throw "$where exists twice." }
        $names[$p.Name] = $true

        Assert-GalKeys $p.Source @('GAL', 'AddressList', 'Filter') @() "$where, Source"
        if (@($p.Source.Keys | Where-Object { $p.Source[$_] }).Count -ne 1) { throw "$where, Source: set exactly one of GAL, AddressList or Filter." }

        if (-not $p.TargetGroup -and -not @($p.TargetMailboxes | Where-Object { $_ }).Count) { throw "${where}: set TargetGroup or TargetMailboxes." }

        Assert-GalKeys $p.TargetFolder @('Below', 'Path') @('Below') "$where, TargetFolder"
        if ($p.TargetFolder.Below -notin 'Contacts', 'Mailbox') { throw "$where, TargetFolder: Below must be 'Contacts' or 'Mailbox'." }
        $p.TargetFolder.Path = @("$($p.TargetFolder.Path)".Split('\') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($p.TargetFolder.Below -eq 'Mailbox' -and -not $p.TargetFolder.Path.Count) { throw "$where, TargetFolder: Path is required when Below is 'Mailbox'." }

        if (-not $p.ContainsKey('DeleteMissing')) { $p.DeleteMissing = $true }
        if ($p.DeleteMissing -isnot [bool]) { throw "${where}: DeleteMissing must be `$true or `$false." }

        if (-not $p.Types) { $p.Types = @('UserMailbox', 'MailUser', 'MailContact') }
        $p.Types = @($p.Types)
        $p.Exclude = @($p.Exclude | Where-Object { $_ })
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
      A contact without the marker of THIS profile is never touched.
    #>
    param([Parameter(Mandatory)][hashtable]$Source, [object[]]$Existing = @(), [string[]]$KeepIds = @(),
          [Parameter(Mandatory)][string]$ProfileName, [Parameter(Mandatory)][string[]]$Fields,
          [double]$MinRatio = 0.9, [int]$FreeDeletes = 5, [switch]$AllowMassDelete, [switch]$KeepMissing)
    $plan = [pscustomobject]@{
        Create = [Collections.Generic.List[object]]::new(); Update = [Collections.Generic.List[object]]::new()
        Delete = [Collections.Generic.List[object]]::new(); Duplicate = [Collections.Generic.List[object]]::new()
        Unchanged = 0; Obsolete = 0; Foreign = 0; Blocked = $false; BlockReason = ''
    }
    $seen = @{}
    foreach ($c in @($Existing | Where-Object { $_ })) {
        $id = Get-GalMarker $c 'SourceId'
        if (-not $id -or (Get-GalMarker $c 'Profile') -cne $ProfileName) { $plan.Foreign++; continue }
        if ($seen[$id]) { $plan.Duplicate.Add($c); continue }
        $seen[$id] = $true
        if ($Source.ContainsKey($id)) {
            $want = Get-GalHash $Source[$id]
            # Second comparison: the user may have edited the contact while the stored hash stayed the same.
            if ((Get-GalMarker $c 'Hash') -ne $want -or (Get-GalHash (ConvertFrom-GalContact $c $Fields)) -ne $want) {
                $plan.Update.Add([pscustomobject]@{ Id = $c.id; SourceId = $id; Record = $Source[$id] })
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
        if ($plan.BlockReason) { $plan.Blocked = $true; $plan.Obsolete = $plan.Delete.Count; $plan.Delete.Clear() }
    }
    return $plan
}

# ---------------------------------------------------------------- Graph
function Get-GalToken {
    # App-only token with a certificate from the computer or user store. No secret.
    param([Parameter(Mandatory)][string]$TenantId, [Parameter(Mandatory)][string]$ClientId, [Parameter(Mandatory)][string]$Thumbprint)
    $cert = Get-Item "Cert:\LocalMachine\My\$Thumbprint", "Cert:\CurrentUser\My\$Thumbprint" -ErrorAction SilentlyContinue | Select-Object -First 1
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
    $r = Invoke-RestMethod -Method Post -Uri $uri -Body @{
        client_id = $ClientId; scope = 'https://graph.microsoft.com/.default'; grant_type = 'client_credentials'
        client_assertion_type = 'urn:ietf:params:oauth:client-assertion-type:jwt-bearer'; client_assertion = "$sign.$(& $b64 $sig)"
    }
    [pscustomobject]@{ Value = $r.access_token; Expires = (Get-Date).AddSeconds($r.expires_in) }
}

function Invoke-GalGraph {
    <#
      One Graph request. Repeats 429 and 5xx, honouring Retry-After. $script:GalContext holds the
      connection data and the counter of throttled requests.
      POST is not repeated after a 5xx: the contact may have been created although the answer was lost.
      The next run finds it by its marker.
    #>
    param([Parameter(Mandatory)][string]$Method, [Parameter(Mandatory)][string]$Path, $Body, [int]$MaxTries = 6)
    $ctx = $script:GalContext
    $uri = if ($Path -like 'https://*') { $Path } else { "https://graph.microsoft.com/v1.0$Path" }
    for ($try = 1; ; $try++) {
        if (-not $ctx.Token -or $ctx.Token.Expires -lt (Get-Date).AddMinutes(5)) { $ctx.Token = Get-GalToken $ctx.TenantId $ctx.ClientId $ctx.Thumbprint }
        $p = @{ Method = $Method; Uri = $uri; Headers = @{ Authorization = "Bearer $($ctx.Token.Value)" }; SkipHttpErrorCheck = $true; StatusCodeVariable = 'status'; ResponseHeadersVariable = 'headers' }
        if ($null -ne $Body) { $p.Body = [Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 8 -Compress)); $p.ContentType = 'application/json; charset=utf-8' }
        $r = Invoke-RestMethod @p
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
    @(Get-GalPages "$($Folder.Base)/$($Folder.Id)/contacts?`$top=500&`$select=$select&`$expand=$(Get-GalExpand 'SourceId', 'Hash', 'Profile')")
}

function Sync-GalMailbox {
    <#
      Brings one mailbox in line with the source. An error with one contact does not stop the others; it is counted.
      -Remove empties the profile: same path with an empty source, then the folder goes if it is ours and empty.
    #>
    param([Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][hashtable]$ProfileConfig, [Parameter(Mandatory)][hashtable]$Source,
          [string[]]$KeepIds = @(), [double]$MinRatio = 0.9, [int]$FreeDeletes = 5, [switch]$AllowMassDelete, [switch]$Preview, [switch]$Remove)
    $res = [pscustomobject]@{ Mailbox = $Mailbox; Profile = $ProfileConfig.Name; Created = 0; Updated = 0; Deleted = 0; Unchanged = 0; Obsolete = 0; Foreign = 0; Failed = 0; Status = 'OK'; Message = '' }
    $errors = [Collections.Generic.List[string]]::new()
    try {
        if ($Remove) { $Source = @{}; $KeepIds = @(); $AllowMassDelete = $true }
        # With -Remove the folder is only looked up, never created.
        $folder = Resolve-GalFolder $Mailbox $ProfileConfig.TargetFolder $ProfileConfig.Name -Preview:($Preview -or $Remove)
        $existing = if ($folder.Id) { Get-GalFolderContacts $folder } else { @() }
        $plan = Compare-GalContacts -Source $Source -Existing $existing -KeepIds $KeepIds -ProfileName $ProfileConfig.Name -Fields $ProfileConfig.Fields `
            -MinRatio $MinRatio -FreeDeletes $FreeDeletes -AllowMassDelete:$AllowMassDelete -KeepMissing:($ProfileConfig.DeleteMissing -eq $false -and -not $Remove)
        $res.Unchanged = $plan.Unchanged; $res.Obsolete = $plan.Obsolete; $res.Foreign = $plan.Foreign
        if ($Preview) {
            $res.Created = $plan.Create.Count; $res.Updated = $plan.Update.Count; $res.Deleted = $plan.Delete.Count + $plan.Duplicate.Count
        } else {
            $url = "$($folder.Base)/$($folder.Id)/contacts"
            foreach ($c in $plan.Create) {
                try { $null = Invoke-GalGraph POST $url (ConvertTo-GalBody $c.Record $c.SourceId $ProfileConfig.Name $ProfileConfig.Category); $res.Created++ }
                catch { $res.Failed++; $errors.Add($_.Exception.Message) }
            }
            foreach ($c in $plan.Update) {
                try { $null = Invoke-GalGraph PATCH "$url/$($c.Id)" (ConvertTo-GalBody $c.Record $c.SourceId $ProfileConfig.Name $ProfileConfig.Category); $res.Updated++ }
                catch { $res.Failed++; $errors.Add($_.Exception.Message) }
            }
            foreach ($c in @($plan.Delete) + @($plan.Duplicate)) {
                try { $null = Invoke-GalGraph DELETE "$url/$($c.id)"; $res.Deleted++ }
                catch { if ($_.Exception.Data['Status'] -eq 404) { $res.Deleted++ } else { $res.Failed++; $errors.Add($_.Exception.Message) } }
            }
            if ($Remove -and $folder.Owned -and -not $res.Failed) {
                $left = @(Invoke-GalGraph GET "$url`?`$top=1&`$select=id").value.Count + @((Invoke-GalGraph GET "$($folder.Base)/$($folder.Id)/childFolders?`$top=1&`$select=id").value).Count
                if (-not $left) { $null = Invoke-GalGraph DELETE "$($folder.Base)/$($folder.Id)" }
            }
        }
        if ($plan.Blocked) { $res.Status = 'BLOCKED'; $res.Message = "Nothing deleted: $($plan.BlockReason)." }
    } catch { $res.Failed++; $errors.Add($_.Exception.Message) }
    if ($res.Failed) { $res.Status = 'ERROR'; $res.Message = (@($res.Message) + @($errors | Select-Object -Unique -First 3) | Where-Object { $_ }) -join ' | ' }
    return $res
}

# ---------------------------------------------------------------- source
function Select-GalRecipients {
    # Which recipients belong to the profile: type, not hidden, not excluded.
    param([object[]]$Recipients, [Parameter(Mandatory)][hashtable]$ProfileConfig)
    foreach ($r in @($Recipients | Where-Object { $_ })) {
        if ("$($r.RecipientTypeDetails)" -notin $ProfileConfig.Types) { continue }
        if ($r.HiddenFromAddressListsEnabled) { continue }
        $smtp = "$($r.PrimarySmtpAddress)"
        if (@($ProfileConfig.Exclude | Where-Object { $smtp -like $_ }).Count) { continue }
        $r
    }
}

function Get-GalSource {
    <#
      Exchange decides WHO is synchronised, Graph delivers the fields. They are linked by the Entra object id.
      A recipient that Graph does not know (yet) goes to KeepIds, so its contact is not deleted by mistake.
    #>
    param([Parameter(Mandatory)][hashtable]$ProfileConfig, [Parameter(Mandatory)][hashtable]$Users, [Parameter(Mandatory)][hashtable]$OrgContacts)
    $q = @{ ResultSize = 'Unlimited'; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
    $src = $ProfileConfig.Source
    $found = if ($src.AddressList) {
        $list = Get-AddressList -Identity $src.AddressList -ErrorAction Stop
        if (-not $list.RecipientFilter) { throw "Address list '$($src.AddressList)' has no recipient filter." }
        Get-Recipient @q -RecipientPreviewFilter $list.RecipientFilter
    } elseif ($src.Filter) { Get-Recipient @q -Filter $src.Filter }
    else { Get-Recipient @q -RecipientTypeDetails $ProfileConfig.Types }

    $records = @{}; $keep = [Collections.Generic.List[string]]::new()
    foreach ($r in Select-GalRecipients $found $ProfileConfig) {
        $id = "$($r.ExternalDirectoryObjectId)"
        if (-not $id) { continue }
        if ($Users.ContainsKey($id)) { $records[$id] = ConvertTo-GalRecord $Users[$id] U $ProfileConfig.Fields }
        elseif ($OrgContacts.ContainsKey($id)) { $records[$id] = ConvertTo-GalRecord $OrgContacts[$id] C $ProfileConfig.Fields }
        else { $keep.Add($id) }
    }
    [pscustomobject]@{ Records = $records; KeepIds = @($keep) }
}
