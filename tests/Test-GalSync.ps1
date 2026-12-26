#Requires -Version 7.4
<#
.SYNOPSIS
    Tests GalContactSync without a tenant: configuration, source selection, comparison and the complete run
    against an in-memory mailbox that answers like Microsoft Graph.
.PARAMETER Functions
    Other functions file, for the rollback tests with a guard removed (-Mutate).
.PARAMETER Mutate
    Removes each guard from a copy of the functions; the tests must then fail at the named place.
#>
param([string]$Functions = (Join-Path (Split-Path $PSScriptRoot) 'GalSync-Functions.ps1'), [switch]$Mutate)
$ErrorActionPreference = 'Stop'

if ($Mutate) {
    # Name of the check that must fail, text to replace, replacement
    $cases = @(
        , @('hidden recipient', ' -and -not $r.HiddenFromAddressListsEnabled) { $r }', ') { $r }')
        , @('own contact without marker stays', '{ $plan.Foreign++; continue }', '{ $plan.Foreign++; if (-not $id) { $plan.Delete.Add($c) }; continue }')
        , @('other profile stays', ' -or (Get-GalMarker $c ''Profile'') -cne $ProfileName) {', ') {')
        , @('change by the user is overwritten', ' -or (Get-GalHash (ConvertFrom-GalContact $c $Fields)) -ne $want) {', ') {')
        , @('empty source deletes nothing', 'if (-not $Source.Count) { $plan.BlockReason = ''the source is empty'' }', 'if ($false) { }')
        , @('shrunken source deletes nothing', 'elseif ($plan.Delete.Count -gt $limit)', 'elseif ($false)')
        , @('DeleteMissing off keeps the contact', 'elseif ($KeepMissing) { $plan.Obsolete++ }', '')
        , @('remove profile ignores DeleteMissing off', '-eq $false -and -not $Remove)', '-eq $false)')
        , @('file without assignments is valid, without the setting it is not', 'if (-not $c.ContainsKey(''Profiles''))', 'if ($false)')
        , @('saving into a missing folder names the file and what to check', 'catch { throw "$Path cannot be written', 'catch { throw; "$Path cannot be written')
        , @('saving over a write-protected file names the file and what to check', 'catch { throw "$Path cannot be replaced', 'catch { throw; "$Path cannot be replaced')
        , @('preview says what changes at a contact', 'Name = "$($c.Record.displayName)"; Detail = $c.Detail })', 'Name = "$($c.Record.displayName)" })')
        , @('failed sign-in shows the reason without the trace of the module', '[Console]::SetOut([IO.TextWriter]::Null); ', '')
        , @('hidden recipient of a wanted type is counted', 'Hidden = @(Select-GalHidden $Recipients $ProfileConfig.Types).Count', 'Hidden = 0')
        , @('mail group must be an address, one per entry', 'foreach ($m in $g.MembersOf) { if (', 'foreach ($m in @()) { if (')
        , @('log folder must be a full path', 'if (-not [IO.Path]::IsPathFullyQualified(', 'if ($false -and -not [IO.Path]::IsPathFullyQualified(')
        , @('mailbox can be named by any of its addresses', 'if ($hit.Count -eq 1) { "$($hit[0].PrimarySmtpAddress)" } else { $Address }', '$Address')
        , @('DeleteMissing must be a boolean', 'if ($p.DeleteMissing -isnot [bool])', 'if ($false)')
        , @('PowerShell in an open folder is refused', 'foreach ($p in $Pwsh, (Split-Path $Pwsh)) {', 'foreach ($p in @()) {')
        , @('tool in an open folder is refused', 'foreach ($p in $Root, $ConfigPath,', 'foreach ($p in $ConfigPath,')
        , @('nothing goes to Deleted Items', 'Invoke-GalGraph POST "$url/$($c.id)/permanentDelete"', 'Invoke-GalGraph DELETE "$url/$($c.id)"')
        , @('network error: POST is not repeated', 'if ($Method -eq ''POST'' -or $try -ge $MaxTries) { throw }', 'if ($try -ge $MaxTries) { throw }')
        , @('network error: GET is repeated', 'if ($Method -eq ''POST'' -or $try -ge $MaxTries) { throw }', 'throw')
        , @('address list: only members', 'Where-Object { $_ -in $lists }', 'Where-Object { $true }')
        , @('address list: unknown name stops', 'if (-not $seen[$l]) { throw', 'if ($false) { throw')
        , @('certificate is not read through the Cert: drive', '$cert = Get-GalCertificate $Thumbprint', '$cert = Get-Item "Cert:\CurrentUser\My\$Thumbprint"')
        , @('empty rule value stops', 'Assert-GalKeys $r @($script:GalRuleFields.Keys) @($r.Keys)', 'Assert-GalKeys $r @($script:GalRuleFields.Keys) @()')
        , @('rule: all conditions must match', '-notlike $pattern) { return $false }', '-like $pattern) { return $true }')
        , @('rule: brackets are taken literally', '[WildcardPattern]::Escape($Rule[$k]).Replace(''`*'', ''*'')', '$Rule[$k]')
        , @('member is found by an old address', 'foreach ($a in $Recipient.EmailAddresses)', 'foreach ($a in @())')
        , @('exclusion wins', 'if (@($Group.Exclude | Where-Object { $smtp -like $_ }).Count) { continue }', '')
        , @('several groups without duplicates', 'if ($id -and -not $seen[$id])', 'if ($id)')
        , @('only mailboxes receive contacts', ' -in ''UserMailbox'', ''SharedMailbox''', ' -ne ''''')
        , @('many former recipients: blocked', 'elseif ($gone.Count -gt $limit)', 'elseif ($false)')
        , @('no recipients left: blocked', 'if ($gone.Count -and -not $Current.Count)', 'if ($false)')
        , @('saved configuration reads back the same', '[Management.Automation.Language.CodeGeneration]::EscapeSingleQuotedStringContent("$Value")', '"$Value".Replace("''", "''''")')
        , @('invalid configuration is not saved', '$null = Read-GalConfig $new', '')
        , @('damaged list of mailboxes stops', 'if ($h -isnot [Collections.IDictionary]) { throw', 'if ($false) { throw')
        , @('folder change moves the contacts', 'if (-not $moved)', 'if ($true)')
        , @('folder change with empty source deletes nothing', 'if (-not $o.Source.Count) { $o.ProfileConfig', 'if ($false) { $o.ProfileConfig')
        , @('photo removed in the GAL disappears', 'if ($has -and -not $new)', 'if ($false)')
        , @('photo unchanged is not uploaded again', 'if ($new -and $has -ne $new)', 'if ($new)')
        , @('unreadable photo is kept', 'if ($Photos -and $Photos.ContainsKey($id))', 'if ($Photos)')
        , @('photo error is not taken for no photo', 'if ($_.Exception.Data[''Status''] -eq 404) { $h', 'if ($true) { $h')
        , @('folder open to users is noticed', '($r.FileSystemRights -band $write)', '$false')
        , @('unreadable recipient keeps its contact', 'elseif ($id -in $KeepIds) { $plan.Unchanged++ }', '')
        , @('duplicate is removed', 'if ($seen[$id]) { $plan.Duplicate.Add($c); continue }', '')
        , @('renamed folder is found again', 'if ($last) { $hit = $children |', 'if ($false) { $hit = $children |')
        , @('preview writes nothing', 'if ($Preview) { return [pscustomobject]@{ Id = $null', 'if ($false) { return [pscustomobject]@{ Id = $null')
        , @('removed value is cleared', '$v = if ($Record[$f]) { $Record[$f] } else { $null }', '$v = $Record[$f]; if (-not $v) { continue }')
        , @('foreign folder is not deleted', 'if ($Remove -and $folder.Owned -and', 'if ($Remove -and')
        , @('one failing contact does not stop the others', 'catch { $res.Failed++; $errors.Add($_.Exception.Message) }
            }
            foreach ($c in $plan.Update)', 'catch { throw }
            }
            foreach ($c in $plan.Update)')
        , @('unknown setting', 'if ($k -notin $Allowed) { throw', 'if ($false) { throw')
        , @('throttling: request is repeated', '$again = $status -eq 429 -or', '$again = $false -or')
        , @('POST is not repeated after 503', ' -and $Method -ne ''POST'')', ')')
    )
    $text = [IO.File]::ReadAllText($Functions).Replace("`r`n", "`n"); $bad = 0
    $dir = Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid())"; $null = New-Item -ItemType Directory $dir
    try {
        $out = $cases | ForEach-Object -ThrottleLimit 6 -Parallel {
            $name = $_[0]; $old = $_[1]; $new = $_[2]; $text = $using:text; $old = $old.Replace("`r`n", "`n")
            $n = [regex]::Matches($text, [regex]::Escape($old)).Count
            if ($n -ne 1) { return "FAIL  $name`: guard found $n times" }
            $f = Join-Path $using:dir "$([guid]::NewGuid()).ps1"; [IO.File]::WriteAllText($f, $text.Replace($old, $new))
            $o = & (Get-Process -Id $PID).Path -NoProfile -File $using:PSCommandPath -Functions $f 2>&1
            if ($LASTEXITCODE -and ($o -match ('^\s*FAIL\s+' + [regex]::Escape($name)))) { "OK    $name" } else { "FAIL  $name`: test did not notice (exit $LASTEXITCODE) $(($o | Select-Object -Last 2) -join ' ')" }
        }
        $out; $bad = @($out -match '^FAIL').Count
    } finally { Remove-Item $dir -Recurse -Force }
    "Rollback tests: $($cases.Count - $bad) of $($cases.Count) noticed"
    exit [int][bool]$bad
}

. $Functions
$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) { if ($Ok) { $script:pass++; "  OK    $Name" } else { $script:fail++; "  FAIL  $Name" } }
function Get-Error([scriptblock]$B) { try { $null = & $B; '' } catch { $_.Exception.Message } }

# ---------------------------------------------------------------- configuration
$tmp = Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid()).psd1"
$head = "TenantId='t'; ClientId='c'; CertificateThumbprint='x'; Organization='o'"
function Test-Config([string]$Prof, [string]$More = '', [string]$Group = "Name='G'; All=`$true") { [IO.File]::WriteAllText($tmp, "@{ $head; Groups=@(@{ $Group }); $More Profiles=@(@{ $Prof }) }"); Read-GalConfig $tmp }
$ok = "Name='A'; Recipients='G'; Contacts='G'; TargetFolder=@{Below='Contacts';Path='X\Y'}"
try {
    $c = Test-Config $ok
    Check 'valid configuration with defaults' ($c.SafetyMinRatio -eq 0.9 -and $c.Profiles[0].Fields.Count -eq 15 -and ($c.Profiles[0].TargetFolder.Path -join '|') -eq 'X|Y')
    Check 'unknown setting' ((Get-Error { Test-Config "$ok; Foto=1" }) -match "unknown setting 'Foto'")
    Check 'unknown group' ((Get-Error { Test-Config $ok.Replace("Contacts='G'", "Contacts='X'") }) -match "group 'X' does not exist")
    Check 'group without members' ((Get-Error { Test-Config $ok '' "Name='G'" }) -match 'set All, Members')
    Check 'empty rule value stops' ((Get-Error { Test-Config $ok '' "Name='G'; Rules=@(@{Company=''})" }) -match "'Company' is missing")
    Check 'unknown rule field' ((Get-Error { Test-Config $ok '' "Name='G'; Rules=@(@{Firma='x'})" }) -match "unknown setting 'Firma'")
    Check 'unknown field' ((Get-Error { Test-Config "$ok; Fields='displayName','fax'" }) -match "unknown field 'fax'")
    Check 'separate folder needs a path' ((Get-Error { Test-Config $ok.Replace("Below='Contacts';Path='X\Y'", "Below='Mailbox'") }) -match 'Path is required')
    Check 'built-in Contacts folder needs no path' ((Test-Config $ok.Replace("Path='X\Y'", "Path=''")).Profiles[0].TargetFolder.Path.Count -eq 0)
    Check 'DeleteMissing is on by default' ((Test-Config $ok).Profiles[0].DeleteMissing -eq $true)
    Check 'DeleteMissing must be a boolean' ((Get-Error { Test-Config "$ok; DeleteMissing='false'" }) -match 'DeleteMissing must be')
    Check 'ratio out of range' ((Get-Error { Test-Config $ok 'SafetyMinRatio=1.5;' }) -match 'SafetyMinRatio')
} finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
$e = Read-GalConfig (Join-Path (Split-Path $PSScriptRoot) 'GalContactSync.config.example.psd1')
Check 'example configuration is valid' ($e.Profiles[0].Name -eq 'Company')

# ---------------------------------------------------------------- source
$all = @('displayName', 'mail', 'mobilePhone', 'businessPhone', 'city')
$prof = @{ Name = 'Firma'; Types = @('UserMailbox', 'MailContact'); Recipients = @('Alle'); Contacts = @('Alle'); Fields = $all; TargetFolder = @{ Below = 'Contacts'; Path = @('Firma') } }
function New-Recipient($Id, $Smtp, $Type = 'UserMailbox', $Hidden = $false) { [pscustomobject]@{ AddressListMembership = [Collections.ArrayList]@($(if ($Type -eq 'MailContact') { '\All Contacts' } else { '\All Users' }), '\All Recipients(VLV)'); ExternalDirectoryObjectId = $Id; PrimarySmtpAddress = $Smtp; RecipientTypeDetails = $Type; HiddenFromAddressListsEnabled = $Hidden } }
$recipients = @((New-Recipient 'u1' 'a@x'), (New-Recipient 'u2' 'h@x' 'UserMailbox' $true), (New-Recipient 'u3' 'svc-1@x'), (New-Recipient 'u4' 'r@x' 'RoomMailbox'), (New-Recipient 'c1' 'k@y' 'MailContact'), (New-Recipient 'u9' 'n@x'))
function New-Group([hashtable]$More) { $g = @{ Name = 'Alle'; All = $false; Members = @(); MembersOf = @(); AddressLists = @(); Rules = @(); Exclude = @() }; foreach ($k in $More.Keys) { $g[$k] = $More[$k] }; $g }
function Ids($Recipients) { (@($Recipients | ForEach-Object { $_.ExternalDirectoryObjectId }) | Sort-Object) -join ',' }
$gu = @{}; foreach ($i in 'u1', 'u2', 'u3', 'u4') { $gu[$i] = [pscustomobject]@{ id = $i; displayName = "Name $i "; mail = "$i@X.de"; mobilePhone = '1'; businessPhones = @('2'); city = 'Aachen' } }
$gc = @{ c1 = [pscustomobject]@{ id = 'c1'; displayName = 'Kontakt'; mail = 'k@y'; phones = @([pscustomobject]@{ type = 'mobile'; number = '7' }, [pscustomobject]@{ type = 'business'; number = '8' }); addresses = @([pscustomobject]@{ city = 'Bonn' }) } }
$s = Get-GalSource $prof @(Select-GalGroup (New-Group @{ All = $true; Exclude = @('svc-*') }) $recipients) $gu $gc
Check 'hidden recipient' (-not $s.Records.ContainsKey('u2') -and $s.Records.ContainsKey('u1'))
Check 'type and exclusion' (-not $s.Records.ContainsKey('u3') -and -not $s.Records.ContainsKey('u4') -and $s.Records.Count -eq 2)
Check 'mail contact: phones and address' ($s.Records.c1.mobilePhone -eq '7' -and $s.Records.c1.businessPhone -eq '8' -and $s.Records.c1.city -eq 'Bonn')
Check 'values are trimmed, mail in lower case' ($s.Records.u1.displayName -eq 'Name u1' -and $s.Records.u1.mail -ceq 'u1@x.de')
Check 'recipient unknown to Graph is kept aside' (($s.KeepIds -join ',') -eq 'u9')
Check 'hidden recipient of a wanted type is counted' ($s.Hidden -eq 1)


# ---------------------------------------------------------------- groups
function New-Person($Id, $Company, $Department, $Type = 'UserMailbox') { $r = New-Recipient $Id "$Id@x" $Type; $r | Add-Member Company $Company; $r | Add-Member Department $Department; $r | Add-Member EmailAddresses @("SMTP:$Id@x", "smtp:alt-$Id@x"); $r }
$people = @((New-Person p1 'Contoso' 'IT'), (New-Person p2 'Contoso' 'Sales'), (New-Person p3 'TailspinToys' 'Sales'), (New-Person p4 '' ''), (New-Person p5 'Contoso [EU]' 'IT' 'MailContact'), (New-Person p6 'ContosoX' 'IT' 'SharedMailbox'))
Check 'rule: exact value' ((Ids (Select-GalGroup (New-Group @{ Rules = @(@{ Company = 'Contoso' }) }) $people)) -eq 'p1,p2')
Check 'rule: all conditions must match' ((Ids (Select-GalGroup (New-Group @{ Rules = @(@{ Company = 'Contoso'; Department = 'Sales' }) }) $people)) -eq 'p2')
Check 'rule: several rules add up' ((Ids (Select-GalGroup (New-Group @{ Rules = @(@{ Company = 'TailspinToys' }, @{ Department = 'IT' }) }) $people)) -eq 'p1,p3,p5,p6')
Check 'rule: wildcard' ((Ids (Select-GalGroup (New-Group @{ Rules = @(@{ Company = 'contoso*' }) }) $people)) -eq 'p1,p2,p5,p6')
Check 'rule: brackets are taken literally' ((Ids (Select-GalGroup (New-Group @{ Rules = @(@{ Company = 'Contoso [EU]' }) }) $people)) -eq 'p5')
Check 'fixed members and rule together' ((Ids (Select-GalGroup (New-Group @{ Members = @('p4@x'); Rules = @(@{ Company = 'TailspinToys' }) }) $people)) -eq 'p3,p4')
Check 'member is found by an old address' ((Ids (Select-GalGroup (New-Group @{ Members = @('alt-p4@x') }) $people)) -eq 'p4')
Check 'members of a mail group' ((Ids (Select-GalGroup (New-Group @{ MembersOf = @('dl@x') }) $people @{ 'dl@x' = @('p3', 'fremd') })) -eq 'p3')
Check 'exclusion wins' ((Ids (Select-GalGroup (New-Group @{ All = $true; Members = @('p1@x'); Exclude = @('p1@*') }) $people)) -eq 'p2,p3,p4,p5,p6')
Check 'address list: only members' ((Ids (Select-GalGroup (New-Group @{ AddressLists = @('All Contacts') }) $people)) -eq 'p5')
Check 'address list: unknown name stops' ((Get-Error { Select-GalGroup (New-Group @{ AddressLists = @('Gibt es nicht') }) $people }) -match 'not found or empty')
$two = @((New-Group @{ Name = 'A'; Rules = @(@{ Company = 'Contoso' }) }), (New-Group @{ Name = 'B'; Rules = @(@{ Department = 'Sales' }) }))
Check 'several groups without duplicates' ((Ids (Get-GalProfileRecipients @('A', 'B') $two $people)) -eq 'p1,p2,p3')
Check 'only mailboxes receive contacts' ((Ids (Select-GalMailboxes $people)) -eq 'p1,p2,p3,p4,p6')

$known = @{}; foreach ($i in 1..20) { $known["m$i"] = @{} }; $still = @($known.Keys | Where-Object { $_ -notin 'm1', 'm2' })
$f = Get-GalFormerTargets $known $still
Check 'former recipient is found' (($f.Ids | Sort-Object) -join ',' -eq 'm1,m2' -and -not $f.Blocked)
Check 'many former recipients: blocked' ((Get-GalFormerTargets $known @('m1')).Blocked -and -not (Get-GalFormerTargets $known @('m1') -AllowMassDelete).Blocked)
Check 'no recipients left: blocked' ((Get-GalFormerTargets @{ m1 = @{} } @()).Blocked)

# The drive is not reliable with several runspaces starting at once.
Check 'certificate is not read through the Cert: drive' (-not [regex]::Matches([IO.File]::ReadAllText($Functions), 'Cert:\\').Count)

# ---------------------------------------------------------------- configuration written by the user interface
$tmp = Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid()).psd1"
try {
    $odd = "O'Brien ‘x’ `$(1) ä"
    $w = [ordered]@{ TenantId = 't'; ClientId = 'c'; CertificateThumbprint = 'x'; Organization = 'o'; SafetyMinRatio = 0.85
        Groups = @([ordered]@{ Name = $odd; Rules = @([ordered]@{ Company = $odd; City = 'Köln' }, [ordered]@{ Title = 'x' }) }, [ordered]@{ Name = 'B'; All = $true })
        Profiles = @([ordered]@{ Name = 'P'; Recipients = @($odd); Contacts = @('B', $odd); TargetFolder = [ordered]@{ Below = 'Contacts'; Path = 'Firmenkontakte' }; Photos = $true }) }
    $r = $null; try { Save-GalConfig $tmp $w; $r = Read-GalConfig $tmp } catch { }
    Check 'saved configuration reads back the same' ($r -and $r.Groups[0].Name -ceq $odd -and $r.Groups[0].Rules.Count -eq 2 -and $r.Groups[0].Rules[0].Company -ceq $odd -and $r.Profiles[0].Contacts.Count -eq 2 -and $r.Profiles[0].Photos -and $r.SafetyMinRatio -eq 0.85)
    $before = Get-Content $tmp -Raw -ErrorAction SilentlyContinue; $w.Profiles[0].Contacts = @('fehlt')
    Check 'invalid configuration is not saved' ((Get-Error { Save-GalConfig $tmp $w }) -match 'does not exist' -and (Get-Content $tmp -Raw) -ceq $before)
    [IO.File]::WriteAllText($tmp, '{ kaputt'); Check 'damaged list of mailboxes stops' ((Get-Error { Read-GalState $tmp }) -match 'damaged')
    Save-GalState $tmp @{ P = @{ m1 = @{ Address = 'a@x'; Folder = 'Contacts|X' } } }
    Check 'list of mailboxes reads back the same' ((Read-GalState $tmp).P.m1.Folder -eq 'Contacts|X')
} finally { Remove-Item $tmp, "$tmp.bak" -ErrorAction SilentlyContinue }

# ---------------------------------------------------------------- in-memory mailbox
$realGraph = ${function:Invoke-GalGraph}
$script:next = 0
function New-Store { $script:folders = [ordered]@{ contacts = @{ id = 'contacts'; name = 'Kontakte'; parent = 'msgfolderroot'; props = @() } }; $script:contacts = [ordered]@{}; $script:writes = [Collections.Generic.List[string]]::new(); $script:failPost = '' }
function ConvertTo-Answer($o) { $o | ConvertTo-Json -Depth 9 | ConvertFrom-Json }
function Invoke-GalGraph {
    param([string]$Method, [string]$Path, $Body, [int]$MaxTries)
    if ($Method -ne 'GET') { $script:writes.Add("$Method $Path") }
    $p = ($Path -split '\?')[0] -replace '^/users/[^/]+/contactFolders/', ''
    $folder, $kind, $id, $photo = $p.Split('/')
    if ($kind -eq 'permanentDelete') { $script:folders.Remove($folder); return }
    if ($photo -eq 'permanentDelete') { $script:contacts.Remove($id); return }
    if ($photo) { $script:contacts[$id].photo = $Body; return }
    if ($kind -eq 'childFolders') {
        if ($Method -eq 'POST') { $n = "f$((++$script:next))"; $script:folders[$n] = @{ id = $n; name = $Body.displayName; parent = $folder; props = @($Body.singleValueExtendedProperties) }; return ConvertTo-Answer @{ id = $n } }
        return ConvertTo-Answer @{ value = @($script:folders.Values | Where-Object { $_.parent -eq $folder } | ForEach-Object { @{ id = $_.id; displayName = $_.name; singleValueExtendedProperties = $_.props } }) }
    }
    if ($Method -eq 'DELETE') { $script:softDeletes++; if ($id) { $script:contacts.Remove($id) } else { $script:folders.Remove($folder) }; return }
    if ($Method -eq 'GET') { return ConvertTo-Answer @{ value = @($script:contacts.Values | Where-Object { $_.folder -eq $folder } | ForEach-Object { $_.data }) } }
    if ($Method -eq 'POST') {
        if ($script:failPost -and $Body.displayName -in $script:failPost) { throw 'Graph 400 test' }
        $id = "k$((++$script:next))"; $script:contacts[$id] = @{ folder = $folder; data = @{ id = $id } }
    }
    foreach ($k in $Body.Keys) {
        # Extended properties are merged, not replaced
        if ($k -eq 'singleValueExtendedProperties') { $ids = @($Body[$k].id); $script:contacts[$id].data[$k] = @(@($script:contacts[$id].data[$k]) | Where-Object { $_ -and $_.id -notin $ids }) + @($Body[$k]) }
        else { $script:contacts[$id].data[$k] = $Body[$k] }
    }
    ConvertTo-Answer @{ id = $id }
}
function New-Source([int]$Count) { $h = @{}; foreach ($i in 1..$Count) { $h["s$i"] = [ordered]@{ displayName = "Person $i"; mail = "p$i@x.de"; businessPhone = "0$i"; mobilePhone = "1$i"; city = 'Köln' } }; $h }
function Sync([hashtable]$Source, [hashtable]$More = @{}) { $script:writes.Clear(); Sync-GalMailbox -Mailbox 'a@x' -ProfileConfig $prof -Source $Source @More }
function Find-Contact([string]$Name) { , @($script:contacts.Values | Where-Object { $_.data.displayName -eq $Name }) }

New-Store; $src = New-Source 20
$r = Sync $src @{ Preview = $true }
Check 'preview writes nothing' ($writes.Count -eq 0 -and $r.Created -eq 20)
Check 'preview names who would be created' ($r.Changes.Count -eq 20 -and @($r.Changes | Where-Object { $_.Action -eq 'Create' -and $_.Name -eq 'Person 3' }).Count -eq 1)
$r = Sync $src
Check 'first run creates all' ($r.Created -eq 20 -and $contacts.Count -eq 20 -and $r.Status -eq 'OK')
$r = Sync $src
Check 'second run changes nothing' ($writes.Count -eq 0 -and $r.Unchanged -eq 20)

$src.s3.mobilePhone = '999'; $r = Sync $src
Check 'changed phone number: exactly one PATCH' ($writes.Count -eq 1 -and $writes[0] -like 'PATCH*' -and (Find-Contact 'Person 3')[0].data.mobilePhone -eq '999')
$src.s3.mobilePhone = ''; $r = Sync $src
Check 'removed value is cleared' ($r.Updated -eq 1 -and $null -eq (Find-Contact 'Person 3')[0].data.mobilePhone -and (Sync $src).Unchanged -eq 20)
(Find-Contact 'Person 4')[0].data.city = $null; (Find-Contact 'Person 4')[0].data.businessAddress = @{ city = 'Falsch' }
$r = Sync $src
Check 'change by the user is overwritten' ($r.Updated -eq 1 -and (Find-Contact 'Person 4')[0].data.businessAddress.city -eq 'Köln')

$src.Remove('s5'); $src.s7.mobilePhone = '777'; $r = Sync $src @{ Preview = $true }
Check 'preview says what changes at a contact' (@($r.Changes | Where-Object Action -eq 'Update')[0].Detail -eq "mobilePhone: '17' -> '777'")
Check 'folder is named as Outlook shows it' ((Format-GalFolder @{ Below = 'Contacts'; Path = @('Firma', 'Köln') }) -eq 'Contacts\Firma\Köln' -and (Format-GalFolder @{ Below = 'Contacts'; Path = @() }) -eq 'Contacts' -and (Format-GalFolder @{ Below = 'Mailbox'; Path = @('Firma') }) -eq 'Firma (next to Contacts)')
$sw = [IO.StringWriter]::new(); $before = [Console]::Out; [Console]::SetOut($sw)
function Connect-ExchangeOnline { [Console]::Out.WriteLine('Error Acquiring Token: trace'); Write-Host 'more'; throw 'AADSTS700016: Application was not found in the directory' }
$text = Get-Error { Connect-GalExchange @{ ClientId = 'c'; CertificateThumbprint = 't'; Organization = 'o' } }
[Console]::Out.Write('after'); [Console]::SetOut($before); Remove-Item function:Connect-ExchangeOnline
Check 'failed sign-in shows the reason without the trace of the module' ($text -match '^Sign-in to Exchange Online failed\. The application' -and "$sw" -eq 'after')
Check 'preview names who would be deleted and changed' ((($r.Changes | ForEach-Object { "$($_.Action) $($_.Name)" } | Sort-Object) -join ', ') -eq 'Delete Person 5, Update Person 7' -and $writes.Count -eq 0)
$src.s7.mobilePhone = '17'; $r = Sync $src
Check 'recipient gone: exactly one deletion' ($writes.Count -eq 1 -and $writes[0] -like '*/permanentDelete' -and -not (Find-Contact 'Person 5').Count)
$contacts.Remove((Find-Contact 'Person 6')[0].data.id); $r = Sync $src
Check 'contact deleted by the user is created again' ($r.Created -eq 1 -and (Find-Contact 'Person 6').Count -eq 1)

$fid = ($folders.Values | Where-Object { $_.name -eq 'Firma' }).id
$contacts['own'] = @{ folder = $fid; data = @{ id = 'own'; displayName = 'Eigener Kontakt' } }
$contacts['other'] = @{ folder = $fid; data = @{ id = 'other'; displayName = 'Anderes Profil'; singleValueExtendedProperties = @(@{ id = $GalProp.SourceId; value = 'z1' }, @{ id = $GalProp.Profile; value = 'Andere' }) } }
$r = Sync $src
Check 'own contact without marker stays' ($contacts.Contains('own') -and $r.Foreign -eq 2)
Check 'other profile stays' ($contacts.Contains('other') -and $writes.Count -eq 0)

$folders[$fid].name = 'Umbenannt'; $r = Sync $src
Check 'renamed folder is found again' ($folders.Count -eq 2 -and $writes.Count -eq 0)

$r = Sync @{}
Check 'empty source deletes nothing' ($r.Status -eq 'BLOCKED' -and $r.Deleted -eq 0 -and $contacts.Count -eq 21)
Check 'safety brake names whom it holds back' (@($r.Changes | Where-Object Action -eq 'Blocked').Count -eq $r.Obsolete -and $r.Obsolete -gt 0 -and @($r.Changes | Where-Object Action -eq 'Delete').Count -eq 0)
$small = @{}; foreach ($k in 's1', 's2', 's3') { $small[$k] = $src[$k] }
$r = Sync $small
Check 'shrunken source deletes nothing' ($r.Status -eq 'BLOCKED' -and $contacts.Count -eq 21)
$r = Sync $small @{ KeepIds = @($src.Keys | Where-Object { $_ -notin 's1', 's2', 's3', 's7' }) }
Check 'unreadable recipient keeps its contact' ($r.Deleted -eq 1 -and $contacts.Count -eq 20)
$r = Sync $src

$copy = (Find-Contact 'Person 8')[0].data.Clone(); $copy.id = 'dup'; $contacts['dup'] = @{ folder = $fid; data = $copy }
$r = Sync $src
Check 'duplicate is removed' ($r.Deleted -eq 1 -and (Find-Contact 'Person 8').Count -eq 1)

$r = Sync $small @{ AllowMassDelete = $true }
Check 'mass deletion on request' ($r.Status -eq 'OK' -and $r.Deleted -eq 16)
$r = Sync @{} @{ Remove = $true }
Check 'remove profile: only own contacts, folder stays while in use' ($contacts.Count -eq 2 -and $folders.Contains($fid))
$contacts.Clear(); $r = Sync @{} @{ Remove = $true }
Check 'remove profile: empty own folder is deleted' (-not $folders.Contains($fid) -and $folders.Contains('contacts'))
$r = Sync @{} @{ Remove = $true }
Check 'remove profile twice creates nothing' ($writes.Count -eq 0 -and $r.Status -eq 'OK')

New-Store; $folders['x1'] = @{ id = 'x1'; name = 'Firma'; parent = 'contacts'; props = @() }
$null = Sync $small; $r = Sync @{} @{ Remove = $true }
Check 'foreign folder is not deleted' ($folders.Contains('x1') -and $contacts.Count -eq 0)

New-Store; $null = Sync $small; $r = Sync @{}
Check 'empty source deletes nothing, also with few contacts' ($r.Status -eq 'BLOCKED' -and $contacts.Count -eq 3)

New-Store; $null = Sync $src; $gone = @{}; foreach ($k in $src.Keys) { if ($k -ne 's1') { $gone[$k] = $src[$k] } }
$prof.DeleteMissing = $false; $r = Sync $gone
Check 'DeleteMissing off keeps the contact' ($r.Status -eq 'OK' -and $r.Obsolete -eq 1 -and $writes.Count -eq 0 -and (Find-Contact 'Person 1').Count -eq 1)
$prof.DeleteMissing = $true; $r = Sync $gone
Check 'DeleteMissing on again removes it' ($r.Deleted -eq 1 -and $r.Obsolete -eq 0 -and -not (Find-Contact 'Person 1').Count)
$prof.DeleteMissing = $false; $r = Sync @{} @{ Remove = $true }
Check 'remove profile ignores DeleteMissing off' ($contacts.Count -eq 0)
$prof.Remove('DeleteMissing')

# ---------------------------------------------------------------- changed target folder
$prof.Remove('DeleteMissing'); New-Store; $null = Sync $small
$opt = @{ ProfileConfig = $prof.Clone(); Source = $small }; $opt.ProfileConfig.TargetFolder = @{ Below = 'Contacts'; Path = @('Firmenkontakte') }
$r = Sync-GalTarget 'a@x' 'Contacts|Firma' ($opt + @{ Preview = $true })
Check 'folder change: preview writes nothing' ($r.Created -eq 3 -and $r.Deleted -eq 3 -and ($folders.Values.name -contains 'Firma') -and $contacts.Count -eq 3)
$e0 = $opt.Clone(); $e0.Source = @{}; $r = Sync-GalTarget 'a@x' 'Contacts|Firma' $e0
Check 'folder change with empty source deletes nothing' ($contacts.Count -eq 3 -and $r.Status -eq 'BLOCKED')
$r = Sync-GalTarget 'a@x' 'Contacts|Firma' $opt
Check 'folder change moves the contacts' ($r.Status -eq 'OK' -and $contacts.Count -eq 3 -and ($folders.Values.name -contains 'Firmenkontakte') -and ($folders.Values.name -notcontains 'Firma'))
$script:writes.Clear(); $r = Sync-GalTarget 'a@x' 'Contacts|Firmenkontakte' $opt
Check 'same folder: nothing to do' ($writes.Count -eq 0 -and $r.Unchanged -eq 3)

# ---------------------------------------------------------------- photos
$prof.Remove('DeleteMissing'); New-Store
$ph = @{}; foreach ($k in $small.Keys) { $ph[$k] = [pscustomobject]@{ Hash = "H$k"; Bytes = [byte[]](1, 2) } }; $ph.s3 = [pscustomobject]@{ Hash = ''; Bytes = $null }
$r = Sync $small @{ Photos = $ph }
Check 'photos are uploaded with new contacts' ($r.Photos -eq 2 -and $r.Failed -eq 0 -and @($contacts.Values | Where-Object { $_.photo }).Count -eq 2)
$r = Sync $small @{ Photos = $ph }
Check 'photo unchanged is not uploaded again' ($writes.Count -eq 0 -and $r.Unchanged -eq 3)
$ph.s1 = [pscustomobject]@{ Hash = 'neu'; Bytes = [byte[]](3, 4) }; $r = Sync $small @{ Photos = $ph }
Check 'changed photo is replaced' ($r.Photos -eq 1 -and (Find-Contact 'Person 1')[0].photo[0] -eq 3)
$ph.s1 = [pscustomobject]@{ Hash = ''; Bytes = $null }; $r = Sync $small @{ Photos = $ph }
Check 'photo removed in the GAL disappears' ((Find-Contact 'Person 1').Count -eq 1 -and -not (Find-Contact 'Person 1')[0].photo -and $contacts.Count -eq 3)
$ph.Remove('s2'); $r = Sync $small @{ Photos = $ph }
Check 'unreadable photo is kept' ($r.Failed -eq 0 -and $writes.Count -eq 0 -and (Find-Contact 'Person 2')[0].photo)

New-Store; $script:failPost = 'Person 2', 'Person 3'; $r = Sync $src
Check 'one failing contact does not stop the others' ($r.Status -eq 'ERROR' -and $r.Failed -eq 2 -and $contacts.Count -eq $src.Count - 2)
$script:failPost = ''; $r = Sync $src
Check 'next run completes without duplicates' ($r.Created -eq 2 -and $contacts.Count -eq $src.Count)

New-Store; $prof.TargetFolder = @{ Below = 'Contacts'; Path = @() }; $null = Sync $small
Check 'target: built-in Contacts folder' (@($contacts.Values | Where-Object folder -EQ 'contacts').Count -eq 3 -and $folders.Count -eq 1)
$r = Sync @{} @{ Remove = $true }
Check 'built-in Contacts folder is never deleted' ($folders.Contains('contacts') -and $contacts.Count -eq 0)
New-Store; $prof.TargetFolder = @{ Below = 'Mailbox'; Path = @('GAL', 'Intern') }; $null = Sync $small
$leaf = $folders.Values | Where-Object { $_.name -eq 'Intern' }
Check 'target: separate folder with two levels' ($folders[$leaf.parent].name -eq 'GAL' -and $folders[$leaf.parent].parent -eq 'msgfolderroot' -and $contacts.Count -eq 3)

# ---------------------------------------------------------------- requests
${function:Invoke-GalGraph} = $realGraph
$script:GalContext = @{ Token = [pscustomobject]@{ Value = 'x'; Expires = (Get-Date).AddHours(1) }; Throttled = 0 }
function Start-Sleep { param($Seconds) $script:slept += $Seconds }
function Invoke-RestMethod {
    param($Method, $Uri, $Headers, [switch]$SkipHttpErrorCheck, $StatusCodeVariable, $ResponseHeadersVariable, $Body, $ContentType)
    $script:calls++; $st = $script:answers[[Math]::Min($script:calls, $script:answers.Count) - 1]
    if ($st -eq 0) { throw [Net.Http.HttpRequestException]::new('network') }
    Set-Variable -Scope 1 -Name $StatusCodeVariable -Value $st
    Set-Variable -Scope 1 -Name $ResponseHeadersVariable -Value $(if ($st -eq 429) { @{ 'Retry-After' = @('7') } } else { @{} })
    [pscustomobject]@{ status = $st; error = [pscustomobject]@{ code = 'E'; message = 'M' } }
}
function Request($Method, $Answers) { $script:calls = 0; $script:slept = 0; $script:answers = $Answers; Get-Error { Invoke-GalGraph $Method '/x' } }
$err = Request GET @(429, 429, 200)
Check 'throttling: request is repeated' (-not $err -and $calls -eq 3 -and $slept -eq 14 -and $GalContext.Throttled -eq 2)
$err = Request POST @(503, 200)
Check 'POST is not repeated after 503' ($err -match '503' -and $calls -eq 1)
$err = Request GET @(0, 200)
Check 'network error: GET is repeated' (-not $err -and $calls -eq 2)
$err = Request POST @(0, 200)
Check 'network error: POST is not repeated' ($err -match 'network' -and $calls -eq 1)
$err = Request GET @(403)
Check 'missing permission is reported at once' ($err -match 'Graph 403 E: M' -and $calls -eq 1)

Check 'nothing goes to Deleted Items' (-not $script:softDeletes)
function Invoke-GalGraph { param($Method, $Path, [switch]$Binary) if ($Path -like '*/ok/*') { return , [byte[]](1, 2, 3) }; $e = [InvalidOperationException]::new('x'); $e.Data['Status'] = $(if ($Path -like '*/none/*') { 404 } else { 403 }); throw $e }
$h = Get-GalPhotos 'ok', 'none', 'denied'
Check 'photo error is not taken for no photo' ($h.ok.Bytes.Count -eq 3 -and $h.none.Hash -eq '' -and -not $h.ContainsKey('denied'))

# ---------------------------------------------------------------- folder rights for the scheduled task
$d = New-Item -ItemType Directory (Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid())")
try {
    $sid = [Security.Principal.SecurityIdentifier]'S-1-5-32-545'; $adm = [Security.Principal.SecurityIdentifier]'S-1-5-32-544'; $me = [Security.Principal.WindowsIdentity]::GetCurrent().User
    $acl = Get-Acl -LiteralPath $d.FullName; $acl.SetAccessRuleProtection($true, $false)
    foreach ($x in $adm, $me) { $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($x, 'FullControl', 'Allow')) }
    $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($sid, 'ReadAndExecute', 'Allow')); Set-Acl -LiteralPath $d.FullName -AclObject $acl
    Check 'folder read-only for users is accepted' (-not @(Get-GalWeakWriters $d.FullName).Count)
    $acl.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($sid, 'Modify', 'Allow')); Set-Acl -LiteralPath $d.FullName -AclObject $acl
    Check 'folder open to users is noticed' (@(Get-GalWeakWriters $d.FullName).Count -eq 1)
    # The open folder once holds the tool and once PowerShell; the closed one lies next to it
    $shut = New-Item -ItemType Directory "$($d.FullName)-shut"
    $acl.RemoveAccessRuleAll([Security.AccessControl.FileSystemAccessRule]::new($sid, 'Modify', 'Allow')); Set-Acl -LiteralPath $shut.FullName -AclObject $acl
    foreach ($x in $d, $shut) {
        foreach ($n in 'pwsh.exe', 'c.psd1', 'Sync-GalContacts.ps1', 'GalSync-Functions.ps1') {
            $null = New-Item -ItemType File (Join-Path $x $n); Set-Acl -LiteralPath (Join-Path $x $n) -AclObject $(
                $a = [Security.AccessControl.FileSecurity]::new(); $a.SetAccessRuleProtection($true, $false); $a.AddAccessRule([Security.AccessControl.FileSystemAccessRule]::new($me, 'FullControl', 'Allow')); $a)
        }
    }
    $try = { param($r, $p) try { Assert-GalTaskFiles $r "$r\c.psd1" "$p\pwsh.exe"; '' } catch { "$_" } }
    Check 'closed folders are accepted for the task' ((& $try $shut.FullName $shut.FullName) -eq '')
    Check 'PowerShell in an open folder is refused' ((& $try $shut.FullName $d.FullName) -like '*change PowerShell itself*')
    Check 'tool in an open folder is refused' ((& $try $d.FullName $shut.FullName) -like '*Move the folder*')
    Remove-Item $shut -Recurse -Force
} finally { Remove-Item $d -Recurse -Force }

# ---------------------------------------------------------------- sign-in errors
Check 'unknown application is named in plain words' ((Format-GalError "Case when Message contains:AADSTS70011 Invalid scope. Mitigation: change the scope to be as expectedAADSTS700016: Application with identifier 'x' was not found in the directory") -eq 'The application (client) ID is not known in this tenant. Check the ID and the tenant. (AADSTS700016)')
Check 'certificate that the app does not know is named' ((Format-GalError 'AADSTS700027: The certificate with identifier used to sign the client assertion is not registered on application.') -match '^The certificate is not registered at the app')
Check 'other messages stay as they are' ((Format-GalError 'Graph 403 ErrorAccessDenied') -eq 'Graph 403 ErrorAccessDenied')
Check 'connection format: wrong values are named, good and empty ones are not' (@(Test-GalConnectionFormat @{ TenantId = 'keine-guid'; ClientId = ''; CertificateThumbprint = ('A' * 39); Organization = 'contoso' }).Count -eq 3 -and @(Test-GalConnectionFormat @{ TenantId = [guid]::NewGuid().ToString(); ClientId = [guid]::NewGuid().ToString(); CertificateThumbprint = ('A' * 40); Organization = 'contoso.onmicrosoft.com' }).Count -eq 0)

# ---------------------------------------------------------------- scripts as the administrator starts them
$root = Split-Path $PSScriptRoot; $exe = (Get-Process -Id $PID).Path
$bad = Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid()).psd1"
try {
    [IO.File]::WriteAllText($bad, "@{ $head; SaftyMinRatio = 0.5; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }")
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String); $code = $LASTEXITCODE
    Check 'command line names the misspelled setting' ($out -match "unknown setting 'SaftyMinRatio'" -and $out -notmatch 'Complete-GalRun' -and $code -eq 1 -and @($out.Trim() -split "`n").Count -le 3)
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath "$bad.missing" -WhatIf 2>&1 | Out-String)
    Check 'command line names a missing configuration' ($out -match 'Configuration not found' -and $out -notmatch 'Complete-GalRun')
    $logs = Join-Path ([IO.Path]::GetTempPath()) "galsync-$([guid]::NewGuid())"
    [IO.File]::WriteAllText($bad, "@{ $head; LogPath = '$logs'; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }")
    foreach ($more in @('-ProfileName', 'Nirgends'), @('-RemoveProfile', 'Nirgends')) {
        $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad @more -WhatIf 2>&1 | Out-String); $code = $LASTEXITCODE
        Check "command line names a profile that does not exist ($($more[0]))" ($out -match "Profile 'Nirgends' is not in" -and $out -notmatch 'Complete-GalRun' -and $code -eq 1 -and @($out.Trim() -split "`n").Count -le 3 -and -not (Test-Path $logs))
    }
    [IO.File]::WriteAllText($bad, "@{ $head; LogPath = '$logs'; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }".Replace("='x'", "='$('0' * 40)'"))
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String); $code = $LASTEXITCODE
    Check 'certificate that is not on the computer is named before any sign-in' ($out -match 'Certificate 0{40} not found in the computer or user store' -and $out -notmatch 'Acquiring|ExchangeOnlineManagement|Line \|' -and @($out.Trim() -split "`n").Count -le 2 -and $code -eq 1 -and (Get-Content (Get-ChildItem $logs -Filter *.json)[0].FullName -Raw) -match 'not found in the computer')
    Remove-Item $logs -Recurse -Force -ErrorAction SilentlyContinue
    [IO.File]::WriteAllText($bad, "@{ $head; LogPath = '$bad\Logs'; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }")
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String); $code = $LASTEXITCODE
    Check 'command line names a log folder that cannot be created' ($out -match 'log folder' -and $out -match 'LogPath' -and $out -notmatch 'Complete-GalRun' -and $code -eq 1)
    [IO.File]::WriteAllText($bad, "@{ $head; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }".Replace('CertificateThumbprint', 'Thumb'))
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String)
    [IO.File]::WriteAllText($bad, "@{ $head; Groups=@(@{ Name='G'; All=`$true }); Profiles=@() }")
    Check 'file without assignments is valid, without the setting it is not' (@((Read-GalConfig $bad).Profiles).Count -eq 0 -and $(try { [IO.File]::WriteAllText($bad, "@{ $head; Groups=@(@{ Name='G'; All=`$true }) }"); $null = Read-GalConfig $bad; $false } catch { "$_" -match "'Profiles' is missing" }))
    Check 'mail group must be an address, one per entry' ((Get-Error { Test-Config $ok '' "Name='G'; MembersOf=@('Vertrieb Nord')" }) -match "MembersOf: 'Vertrieb Nord' is not the address" -and (Get-Error { Test-Config $ok '' "Name='G'; MembersOf=@('a@contoso.com, b@contoso.com')" }) -match 'One address per entry' -and -not (Get-Error { Test-Config $ok '' "Name='G'; MembersOf=@('a@contoso.com', 'b@contoso.com')" }))
    Check 'log folder must be a full path' ((Get-Error { Test-Config $ok "LogPath='logs';" }) -match "LogPath 'logs' must be a full path" -and -not (Get-Error { Test-Config $ok "LogPath='D:\Logs';" }))
    $dir2 = @((New-Person 'p1' 'Contoso' 'Sales'), (New-Person 'p2' 'Contoso' 'Sales'))
    Check 'mailbox can be named by any of its addresses' ((Resolve-GalAddress $dir2 'alt-p1@x') -eq 'p1@x' -and (Resolve-GalAddress $dir2 'p2@x') -eq 'p2@x' -and (Resolve-GalAddress $dir2 'fremd@x') -eq 'fremd@x')
    [IO.File]::WriteAllText($bad, "@{ $head; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }")
    $text = (& $exe -NoProfile -File (Join-Path $root 'Install-GalSyncTask.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String); $code = $LASTEXITCODE
    Check 'setting up the task without the certificate ends in one line' ($text -match '^Not set up\. Certificate x is not in the computer store' -and $text -notmatch 'Line \|' -and @($text.Trim() -split "`n").Count -le 2 -and $code -eq 1)
    Check 'command line says Configuration once' ($out -match 'Configuration: ' -and $out -notmatch 'Configuration: Configuration')
    [IO.File]::WriteAllText($bad, "@{`n TenantId = 't'`n ClientId 'c'`n}")
    $out = (& $exe -NoProfile -File (Join-Path $root 'Sync-GalContacts.ps1') -ConfigPath $bad -WhatIf 2>&1 | Out-String)
    Check 'command line names the line of a syntax error' ($out -match 'line 3' -and @($out.Trim() -split "`n").Count -le 3)
    [IO.File]::WriteAllText($bad, "@{ $head; Groups=@(@{ Name='G'; All=`$true }); Profiles=@(@{ $ok }) }"); $c = Read-GalConfig $bad
    $text = try { Save-GalConfig (Join-Path "$bad.dir" 'c.psd1') $c; '' } catch { "$_" }
    Check 'saving into a missing folder names the file and what to check' ($text -match 'c\.psd1 cannot be written\. Check' -and $text -notmatch 'Exception calling|new\.psd1')
    (Get-Item $bad).IsReadOnly = $true
    $text = try { Save-GalConfig $bad $c; '' } catch { "$_" }
    Check 'saving over a write-protected file names the file and what to check' ($text -match 'cannot be replaced\. Check that the file is not write-protected' -and $text -notmatch 'Exception calling|new\.psd1' -and -not (Test-Path "$bad.new.psd1"))
    (Get-Item $bad).IsReadOnly = $false
} finally { Remove-Item $bad, "$bad.bak" -ErrorAction SilentlyContinue }
foreach ($s in 'Sync-GalContacts.ps1', 'Install-GalSyncTask.ps1', 'GalContactSync-UI.ps1') {
    $h = Get-Help (Join-Path $root $s)
    Check "Get-Help shows the help of $s" ("$($h.Synopsis)".Trim() -and "$($h.Synopsis)" -notmatch '<CommonParameters>')
}

"  $pass passed, $fail failed"
exit [int][bool]$fail
