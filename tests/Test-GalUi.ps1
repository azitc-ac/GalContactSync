#Requires -Version 7.4
<#
.SYNOPSIS
    Drives the window without showing it: clicks, input, saving. No tenant, no network.
.PARAMETER Script
    Other window script, for the rollback tests.
.PARAMETER Mutate
    Removes each guard from a copy; the tests must then fail at the named place.
.PARAMETER Pictures
    Folder for screenshots of all pages.
#>
param([string]$Script = (Join-Path (Split-Path $PSScriptRoot) 'GalContactSync-UI.ps1'), [switch]$Mutate, [string]$Pictures)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot

if ($Mutate) {
    $cases = @(
        , @('renamed group stays assigned', 'if ($_ -eq $g.Name) { $new } else { $_ }', '$_')
        , @('used group is not deleted', 'if ($used.Count) { Set-UiStatus', 'if ($false) { Set-UiStatus')
        , @('name of a saved assignment is locked', '$ui.ProfileName.IsEnabled = -not $saved', '$ui.ProfileName.IsEnabled = $true')
        , @('run asks first', 'to see what would change.") -ne ''Yes'') { return }', 'to see what would change.") -eq ''x'') { return }')
        , @('deleting an assignment offers to remove the contacts', 'if ($a -eq ''Yes'') {', 'if ($false) {')
        , @('assignment removed with its contacts is gone from the file too', '; if (Save-Ui) { Set-UiStatus "Contacts removed', '; if ($false) { Set-UiStatus "Contacts removed')
        , @('preview is the highlighted button, not run', '<Button x:Name="Preview" Style="{StaticResource Main}"', '<Button x:Name="Preview"')
        , @('log folder can be set in the window, empty leaves it out of the file', 'if ($t) { $app.Config.LogPath = $t }', 'if ($false) { $app.Config.LogPath = $t }')
        , @('changed log folder takes the list of served mailboxes along', 'Copy-Item -LiteralPath $old -Destination $new; $true', '$true')
        , @('refused configuration copies nothing and speaks of the log folder', '"Not saved. $(ConvertTo-UiMessage $_.Exception.Message)"', '"Not saved. $($_.Exception.Message)"')
        , @('messages use the words of the window', '$m = $m -replace $pair[0], $pair[1]', '')
        , @('name of a built-in folder next to Contacts gets a hint', '-and $first -in $script:UiBuiltInFolders)', '-and $false)')
        , @('certificate list shows name and expiry, the field takes the thumbprint', ' TextSearch.TextPath="Thumbprint"', '')
        , @('blocked run names the way out, other runs do not', '$blocked = $r -and @($rows | Where-Object Status -EQ ''BLOCKED'').Count', '$blocked = $false')
        , @('file that cannot be read gets no preview', 'if ($app.Unreadable) { Set-UiStatus "No preview.', 'if ($false) { Set-UiStatus "No preview.')
        , @('assignment stays if removing the contacts failed', 'if ($Code -eq 0) { Remove-UiProfileEntry', 'if ($true) { Remove-UiProfileEntry')
        , @('unsaved changes: closing asks', 'if ($app.Dirty) { $a = Confirm-Ui', 'if ($false) { $a = Confirm-Ui')
        , @('two conditions for the same field are refused', 'if ($r.Contains($new))', 'if ($false)')
        , @('registration asks before it changes anything', 'if ((Confirm-Ui $text) -ne ''Yes'') { Set-UiStatus ''Nothing was changed.''; return }', '$null = Confirm-Ui $text')
        , @('registration warns about another tenant', 'if ($app.Config.TenantId -and $p.TenantId -ne $app.Config.TenantId)', 'if ($false)')
        , @('window stays open while the app is registered', '-or $app.Job.Keep)', ')')
        , @('schedule saves the configuration first', 'if (($app.Dirty -or -not (Test-Path -LiteralPath $ConfigPath)) -and -not (Save-Ui)) { return }', '')
        , @('wrong time is refused', 'if ($a.Time -notmatch', 'if ($false -and $a.Time -notmatch')
        , @('removing the schedule asks', 'are no longer updated.'') -ne ''Yes'')', 'are no longer updated.'') -eq ''x'')')
        , @('without administrator rights the schedule cannot be changed', '$ui[$b].IsEnabled = $app.Admin }', '$ui[$b].IsEnabled = $true }')
        , @('schedule of another configuration is noticed', 'if ($s.ConfigPath -and $s.ConfigPath -ne', 'if ($false -and $s.ConfigPath -ne')
        , @('problems are listed first', 'Sort-Object { $_.Status -eq ''OK'' }, Mailbox', 'Sort-Object Mailbox')
        , @('refused group name is not saved', 'if ($problem) { Set-UiStatus "Not saved. $problem" Error; return $false }', '')
        , @('entry that is not an address gets an answer', '{ Set-UiStatus "''$a'' is not an address', '{ return; Set-UiStatus "''$a'' is not an address')
        , @('folder path is saved the way the run uses it', '| ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join ''\'' }', ') -join ''\'' }')
        , @('wrong value in the file is reported when it is read', 'catch { $app.LoadProblem = $_.Exception.Message }', 'catch { if ($_.Exception.Message -match ''unknown setting'') { $app.LoadProblem = $_.Exception.Message } }')
        , @('hidden person is marked and counted in the group', '$(if ($_.HiddenFromAddressListsEnabled) { ''hidden from the address lists'' })', '$null')
        , @('sentence names hidden people and mail groups that are not loaded yet', '$(if ($h) { " $h hidden from the address lists', '$(if ($false) { " $h hidden from the address lists')
        , @('sentence names hidden people and mail groups that are not loaded yet', ' | Where-Object { $_ -and -not $app.MemberIds.ContainsKey($_) } | Sort-Object -Unique)', ' | Where-Object { $false })')
        , @('previews can be left out of the run list', ' -and (-not $ui.RunsNoPreview.IsChecked -or $_.Kind -ne ''Preview'')', '')
        , @('file that cannot be read is not overwritten', 'if ($app.Unreadable) { Set-UiStatus "Not saved.', 'if ($false) { Set-UiStatus "Not saved.')
    )
    $text = [IO.File]::ReadAllText($Script); $made = [Collections.Generic.List[string]]::new()
    try {
        $jobs = foreach ($c in $cases) { $f = Join-Path $root "mut-$([guid]::NewGuid()).ps1"; $n = [regex]::Matches($text, [regex]::Escape($c[1])).Count; [IO.File]::WriteAllText($f, $text.Replace($c[1], $c[2]), [Text.UTF8Encoding]::new($true)); $made.Add($f); @{ Name = $c[0]; File = $f; Hits = $n } }
        $out = $jobs | ForEach-Object -ThrottleLimit 4 -Parallel {
            if ($_.Hits -ne 1) { return "FAIL  $($_.Name): guard found $($_.Hits) times" }
            $o = & (Get-Process -Id $PID).Path -NoProfile -STA -File $using:PSCommandPath -Script $_.File 2>&1
            if ($LASTEXITCODE -and ($o -match ('^\s*FAIL\s+' + [regex]::Escape($_.Name)))) { "OK    $($_.Name)" } else { "FAIL  $($_.Name): test did not notice $(($o | Select-Object -Last 2) -join ' ')" }
        }
    } finally { $made | ForEach-Object { Remove-Item -LiteralPath $_ } }
    $out; $bad = @($out -match '^FAIL').Count; "Rollback tests: $($cases.Count - $bad) of $($cases.Count) noticed"; exit [int][bool]$bad
}

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) { if ($Ok) { $script:pass++; "  OK    $Name" } else { $script:fail++; "  FAIL  $Name" } }
$tmp = Join-Path ([IO.Path]::GetTempPath()) "galui-$([guid]::NewGuid()).psd1"
. $Script -ConfigPath $tmp -NoShow

function Click($Button) { $Button.RaiseEvent([Windows.RoutedEventArgs]::new([Windows.Controls.Primitives.ButtonBase]::ClickEvent)) }
function Tick($Box, [bool]$On) { $Box.IsChecked = $On; Click $Box }
function All($Element, [type]$Type) { foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($Element)) { if ($c -is $Type) { $c }; if ($c -is [Windows.DependencyObject]) { All $c $Type } } }
function Picture([string]$Name) {
    if (-not $Pictures) { return }
    $w = $ui.Window; $root2 = $w.Content; $size = [Windows.Size]::new(1104, 741)
    $root2.Measure($size); $root2.Arrange([Windows.Rect]::new($size)); $root2.UpdateLayout(); $w.Dispatcher.Invoke([Action] { }, 'ContextIdle'); $root2.InvalidateMeasure(); $root2.Measure($size); $root2.Arrange([Windows.Rect]::new($size))
    $v = [Windows.Media.DrawingVisual]::new(); $d = $v.RenderOpen(); $d.DrawRectangle($w.Background, $null, [Windows.Rect]::new($size)); $brush = [Windows.Media.VisualBrush]::new($root2); $brush.ViewboxUnits = 'Absolute'; $brush.Viewbox = [Windows.Rect]::new(16, 16, 1072, 709); $d.DrawRectangle($brush, $null, [Windows.Rect]::new(16, 16, 1072, 709)); $d.Close()
    $b = [Windows.Media.Imaging.RenderTargetBitmap]::new(1104, 741, 96, 96, 'Pbgra32'); $b.Render($v)
    $e = [Windows.Media.Imaging.PngBitmapEncoder]::new(); $e.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $s = [IO.File]::Create((Join-Path $Pictures "$Name.png")); try { $e.Save($s) } finally { $s.Dispose() }
}
$script:asked = [Collections.Generic.List[string]]::new(); $script:answer = 'Yes'; $app.Ask = { param($Text) $script:asked.Add($Text); $script:answer }
$script:started = $null
function Start-UiSync($Title, $More, $Path, $Done) { $script:started = @{ Title = $Title; More = $More; Path = $Path; Done = $Done } }

try {
    Check 'first start opens the connection page' ($ui.Tabs.SelectedItem -eq $ui.TabConnection)
    Picture '1-connection'
    $ui.Organization.Text = 'contoso.onmicrosoft.com'; $ui.TenantId.Text = 't'; $ui.ClientId.Text = 'c'; $ui.CertificateThumbprint.Text = 'AB CD 12'
    Check 'thumbprint without blanks' ($app.Config.CertificateThumbprint -eq 'ABCD12')
    Check 'connection says what does not look right' ($ui.ConnectionHint.Text -match 'Tenant ID does not look like a GUID' -and $ui.ConnectionHint.Text -match 'Application \(client\) ID' -and $ui.ConnectionHint.Text -match 'has 6 characters; expected are 40')
    $ui.TenantId.Text = '11111111-2222-3333-4444-555555555555'; $ui.ClientId.Text = '66666666-7777-8888-9999-000000000000'; $ui.CertificateThumbprint.Text = '0123456789ABCDEF0123456789ABCDEF01234567'
    Check 'well-formed connection has no remark' ($ui.ConnectionHint.Text -eq '')
    $ui.TenantId.Text = 't'; $ui.ClientId.Text = 'c'; $ui.CertificateThumbprint.Text = 'AB CD 12'

    $people = foreach ($x in @('Anna Albers', 'Contoso', 'IT'), @('Bert Brandt', 'Contoso', 'Sales'), @('Carla Conrad', 'Contoso', 'Sales'), @('Dirk Dorn', 'TailspinToys', 'Sales'), @('Eva Ernst', 'TailspinToys', 'Support'), @('Franz Frei', 'Fabrikam', 'IT'), @('Gerd Gruber', 'Fabrikam', 'IT')) {
        $a = $x[0].Split(' ')[0].ToLower() + '@contoso.com'
        [pscustomobject]@{ DisplayName = $x[0]; PrimarySmtpAddress = $a; EmailAddresses = @("SMTP:$a"); ExternalDirectoryObjectId = $a; RecipientTypeDetails = $(if ($x[1] -eq 'Fabrikam') { 'MailContact' } else { 'UserMailbox' }); HiddenFromAddressListsEnabled = ($x[0] -eq 'Gerd Gruber'); AddressListMembership = @(); Company = $x[1]; Department = $x[2] }
    }
    Complete-UiLoad ([pscustomobject]@{ People = $people; Ids = @{}; Problems = @() })

    $ui.Tabs.SelectedItem = $ui.TabGroups
    Click $ui.GroupAdd; $ui.GroupName.Text = 'Contoso'
    (All $ui.GroupRules ([Windows.Controls.ComboBox]))[1].Text = 'Contoso'
    Check 'rule shows the people it matches' ($ui.GroupCount.Text -eq '3 matches' -and $ui.GroupPeople.Items.Count -eq 3)
    Click $ui.GroupAdd; $ui.GroupName.Text = 'Toys'
    (All $ui.GroupRules ([Windows.Controls.ComboBox]))[1].Text = 'Tailspin*'
    Click (@(All $ui.GroupRules ([Windows.Controls.Button])) | Where-Object Content -EQ 'and ...')
    $boxes = @(All $ui.GroupRules ([Windows.Controls.ComboBox])); $boxes[3].Text = 'Sales'
    Check 'second condition narrows the rule' ($ui.GroupCount.Text -eq '1 match')
    $boxes[2].SelectedItem = 'Company'
    Check 'two conditions for the same field are refused' ((Get-UiGroup).Rules[0].Count -eq 2 -and $ui.Status.Text -match 'already has')
    Add-UiMember 'franz@contoso.com'; Add-UiMember 'nobody@contoso.com'
    Check 'fixed people are added to the rule' ($ui.GroupCount.Text -eq '2 matches' -and @((Get-UiGroup).Members).Count -eq 2)
    Check 'unknown address is marked' (@(All $ui.GroupMembers ([Windows.Controls.Button]) | Where-Object { $_.Content -match 'not found' }).Count -eq 1)
    Click (@(All $ui.GroupMembers ([Windows.Controls.Button])) | Where-Object { $_.Tag -eq 'nobody@contoso.com' })
    Check 'click removes a fixed person' (@((Get-UiGroup).Members) -join ',' -eq 'franz@contoso.com')
    Add-UiMember 'gerd@contoso.com'
    Check 'hidden person is marked and counted in the group' ($ui.GroupCountHint.Text -match '1 hidden from the address lists' -and @($ui.GroupPeople.Items | Where-Object Sub -Match 'hidden from the address lists').Count -eq 1)
    Click (@(All $ui.GroupMembers ([Windows.Controls.Button])) | Where-Object { $_.Tag -eq 'gerd@contoso.com' })
    Picture '2-groups'

    $ui.Tabs.SelectedItem = $ui.TabProfiles
    Click $ui.ProfileAdd; $ui.ProfileName.Text = 'Firmenkontakte'; $ui.FolderPath.Text = 'Firmenkontakte'
    Tick (@($ui.ProfileRecipients.Children)[0]) $true; Tick (@($ui.ProfileContacts.Children)[1]) $true
    Check 'sentence says who gets what where' ($ui.ProfileSentence.Text -eq '3 mailboxes get 2 contacts in the folder Contacts\Firmenkontakte.')
    Picture '3-assignments'
    $toys = $app.Config.Groups[1]; $fixedBefore = $toys.Members; $toys.Members = @($fixedBefore) + 'gerd@contoso.com'; $toys.MembersOf = @('team@contoso.com'); Update-UiSentence
    Check 'sentence names hidden people and mail groups that are not loaded yet' ($ui.ProfileSentence.Text -match '2 contacts in the folder .*1 hidden from the address lists is left out' -and $ui.ProfileSentence.Text -match 'Not counted until people are loaded again: team@contoso.com')
    $toys.Members = $fixedBefore; $toys.MembersOf = @(); Update-UiSentence

    $ui.GroupList.SelectedIndex = 1; $ui.GroupName.Text = 'Spielzeug'
    Check 'renamed group stays assigned' (@($app.Config.Profiles[0].Contacts) -join ',' -eq 'Spielzeug')
    Click $ui.GroupDelete
    Check 'used group is not deleted' ($app.Config.Groups.Count -eq 2 -and $ui.Status.Text -match 'is used by')
    Check 'name can be changed before saving' $ui.ProfileName.IsEnabled

    $e = [ComponentModel.CancelEventArgs]::new(); $script:answer = 'Cancel'; $script:asked.Clear()
    $ui.Window.GetType().GetMethod('OnClosing', [Reflection.BindingFlags]'NonPublic,Instance').Invoke($ui.Window, @($e))
    Check 'unsaved changes: closing asks' ($e.Cancel -and $script:asked.Count -eq 1)

    Click $ui.Save
    $c = Read-GalConfig $tmp
    Check 'saved file is valid for the sync script' ($c.Profiles[0].Recipients -eq 'Contoso' -and $c.Groups[1].Rules[0].Department -eq 'Sales' -and $c.Groups[1].Members -eq 'franz@contoso.com' -and $c.Profiles[0].DeleteMissing)
    Check 'name of a saved assignment is locked' (-not $ui.ProfileName.IsEnabled)
    $before = [IO.File]::ReadAllText($tmp); Read-UiConfig; Show-UiAll; Click $ui.Save
    Check 'open and save changes nothing' ([IO.File]::ReadAllText($tmp) -ceq $before)

    $la = Join-Path ([IO.Path]::GetTempPath()) "galui-$([guid]::NewGuid())"; $lb = "$la-b"; $null = New-Item -ItemType Directory $la; [IO.File]::WriteAllText("$la\served-mailboxes.json", '{}')
    $app.SavedLogPath = $la; $ui.LogPath.Text = $lb; $done = Save-Ui
    Check 'changed log folder takes the list of served mailboxes along' ($done -and (Test-Path "$lb\served-mailboxes.json") -and $ui.Status.Text -match 'copied to the new log folder')
    $ui.LogPath.Text = 'logs'; $done = Save-Ui
    Check 'refused configuration copies nothing and speaks of the log folder' (-not $done -and $ui.Status.Text -match "^Not saved\. Log folder 'logs' must be" -and -not (Test-Path (Join-Path (Get-Location) 'logs')))
    $ui.LogPath.Text = ''; $app.SavedLogPath = Get-UiLogPath; $null = Save-Ui; Remove-Item $la, $lb -Recurse -Force -ErrorAction SilentlyContinue
    Check 'messages use the words of the window' ((ConvertTo-UiMessage "Profile 'A': setting 'Recipients' is missing.") -eq "Assignment 'A': choose at least one group under ""These people get contacts""." -and (ConvertTo-UiMessage "Group 'G': set All, Members, MembersOf, AddressLists or Rules.") -match '^Group ''G'': choose "Everybody" or fill in' -and (ConvertTo-UiMessage "Configuration: setting 'Organization' is missing.") -match 'field "Tenant" is empty' -and (ConvertTo-UiMessage "TargetFolder: Path is required when Below is 'Mailbox'.") -match '^"Next to Contacts" needs a folder name' -and (ConvertTo-UiMessage "Group 'G', Rules: setting 'Department' is missing.") -match "^Group 'G': a rule has the field Department without a value")
    $ui.FolderBelow.SelectedIndex = @($ui.FolderBelow.Items | ForEach-Object Tag).IndexOf('Mailbox'); $ui.FolderPath.Text = 'Inbox\Firma'; $hint = $ui.FolderHint.Text
    $ui.FolderPath.Text = 'Firma'; $other = $ui.FolderHint.Text; $ui.FolderBelow.SelectedIndex = @($ui.FolderBelow.Items | ForEach-Object Tag).IndexOf('Contacts'); $ui.FolderPath.Text = 'Firmenkontakte'; $null = Save-Ui
    Check 'name of a built-in folder next to Contacts gets a hint' ($hint -match "already has a folder 'Inbox'" -and $other -notmatch 'already has')
    $realCerts = ${function:Get-UiCertificates}
    function Get-UiCertificates { foreach ($s in 'computer', 'user') { [pscustomobject]@{ Thumbprint = 'AB' * 20; Text = "CN=GalContactSync, valid until 2027-05-01, $s store" } }; [pscustomobject]@{ Thumbprint = 'CD' * 20; Text = 'CN=Other, valid until 2027-06-01, user store' } }
    $was = $app.Config.CertificateThumbprint; Show-UiConnection; $items = @($ui.CertificateThumbprint.Items); $ui.CertificateThumbprint.SelectedIndex = 1
    Check 'certificate list shows name and expiry, the field takes the thumbprint' ($items.Count -eq 2 -and $items[0].Text -match 'CN=GalContactSync, valid until 2027-05-01' -and $ui.CertificateThumbprint.Text -eq ('CD' * 20))
    ${function:Get-UiCertificates} = $realCerts; $ui.CertificateThumbprint.SelectedIndex = -1; $app.Config.CertificateThumbprint = $was; Show-UiConnection; $null = Save-Ui

    $ui.ProfileList.SelectedIndex = 0; $script:answer = 'No'; Click $ui.Run
    Check 'run asks first' (-not $script:started)
    $ui.LogPath.Text = ' D:\Logs\GalSync '; $with = (Get-UiConfigToSave).LogPath; $ui.LogPath.Text = ''; $without = (Get-UiConfigToSave).Contains('LogPath'); $app.Dirty = $false
    Check 'log folder can be set in the window, empty leaves it out of the file' ($with -eq 'D:\Logs\GalSync' -and -not $without)
    Check 'preview is the highlighted button, not run' ([object]::ReferenceEquals($ui.Preview.Style, $ui.Preview.FindResource('Main')) -and -not [object]::ReferenceEquals($ui.Run.Style, $ui.Run.FindResource('Main')))
    Click $ui.Preview
    Check 'preview never writes' ($script:started.More -contains '-WhatIf' -and $script:started.Path -ne $tmp); Remove-Item $script:started.Path
    $script:answer = 'Yes'; $script:started = $null; Click $ui.Run
    Check 'run uses the saved file' ($script:started.Path -eq $tmp -and -not $script:started.More.Count)
    $script:started = $null; Click $ui.ProfileDelete
    Check 'deleting an assignment offers to remove the contacts' ($script:started -and $script:started.More[0] -eq '-RemoveProfile' -and $app.Config.Profiles.Count -eq 1)
    if ($script:started) { & $script:started.Done 1 }
    Check 'assignment stays if removing the contacts failed' ($app.Config.Profiles.Count -eq 1)
    if ($script:started) { & $script:started.Done 0 }
    Check 'assignment is gone after removing the contacts' ($app.Config.Profiles.Count -eq 0)
    Check 'assignment removed with its contacts is gone from the file too' (-not $app.Dirty -and @((Import-PowerShellDataFile $tmp).Profiles).Count -eq 0 -and $ui.Status.Text -match 'deleted and saved')

    # ---- registration. Nothing runs in the background here, only what would be started is recorded.
    function Start-UiShell($Title, $Text, $Script, $With, $Done, $Failed, [switch]$Keep) { $script:shell = @{ Title = $Title; With = $With; Done = $Done; Failed = $Failed; Keep = [bool]$Keep } }
    $ui.Tabs.SelectedItem = $ui.TabConnection; $script:shell = $null; Click $ui.Register
    & $script:shell.Done ([pscustomobject]@{ user_code = 'ABCD1234'; verification_uri = 'https://login.microsoft.com/device'; device_code = 'd'; interval = 5; expires_in = 900 })
    Check 'the code is shown' ($ui.Code.Text -eq 'ABCD1234' -and $ui.CodePanel.Visibility -eq 'Visible' -and $ui.CodeText.Text -match 'login.microsoft.com')
    Picture '4-register'
    $found = { param($Tenant) [pscustomobject]@{ Token = 't'; Plan = [pscustomobject]@{ TenantId = $Tenant; TenantName = 'Contoso'; Organization = 'contoso.onmicrosoft.com'; App = $null } } }
    $signedIn = $script:shell.Done; $script:shell = $null; $script:asked.Clear(); $script:answer = 'No'; & $signedIn (& $found 't')
    Check 'registration asks before it changes anything' ($script:asked.Count -eq 1 -and -not $script:shell -and $script:asked[0] -match 'Contoso' -and $script:asked[0] -match 'all mailboxes')
    Check 'the code is gone after the sign-in' ($ui.CodePanel.Visibility -eq 'Collapsed')
    & $signedIn (& $found 'other')
    Check 'registration warns about another tenant' ($script:asked[1] -match '^ATTENTION' -and $script:asked[0] -notmatch 'ATTENTION')
    Tick $ui.AllMailboxes $false; & $signedIn (& $found 't'); Tick $ui.AllMailboxes $true
    Check 'limited registration does not ask for all mailboxes' ($script:asked[2] -notmatch 'all mailboxes')
    $script:answer = 'Yes'; & $signedIn (& $found 't')
    $app.Job = @{ Kind = 'Shell'; Keep = $script:shell.Keep }; $e = [ComponentModel.CancelEventArgs]::new(); $script:answer = 'No'
    $ui.Window.GetType().GetMethod('OnClosing', [Reflection.BindingFlags]'NonPublic,Instance').Invoke($ui.Window, @($e)); $app.Job = $null
    Check 'window stays open while the app is registered' $e.Cancel
    & $script:shell.Done ([pscustomobject]@{ TenantId = 't2'; Organization = 'fabrikam.onmicrosoft.com'; ClientId = 'c2'; Thumbprint = 'EE11'; Done = @('app created'); Note = 'Note' })
    Check 'registration fills in the connection' ($app.Config.TenantId -eq 't2' -and $app.Config.ClientId -eq 'c2' -and $app.Config.Organization -eq 'fabrikam.onmicrosoft.com' -and $app.Config.CertificateThumbprint -eq 'EE11' -and $app.Dirty)
    Check 'registration says what it did' ($ui.RegisterHint.Text -eq 'Done: app created. Note')

    # ---- schedule and runs
    $script:task = $null; function Get-GalSchedule { $script:task }
    $logs = New-Item -ItemType Directory (Join-Path ([IO.Path]::GetTempPath()) "galruns-$([guid]::NewGuid())"); $app.Config.LogPath = $logs.FullName
    $row = { param($m, $s, $n) [pscustomobject]@{ Mailbox = $m; Profile = 'Company'; Created = $n; Updated = 1; Deleted = 0; Unchanged = 40; Status = $s; Message = $(if ($s -ne 'OK') { 'Graph 403 ErrorAccessDenied' }) } }
    $file = { param($n, $Kind, $Code, $Rows, $Err = '') @{ Kind = $Kind; Finished = '2026-05-04T02:10:00'; ExitCode = $Code; Error = $Err; ProcessId = 0 } | ConvertTo-Json | Set-Content "$logs\GalContactSync_$n.json"; if ($Rows) { $Rows | Export-Csv "$logs\GalContactSync_$n.csv" } }
    & $file '20260501_100000' Preview 0 @(, (& $row 'anna@contoso.com' OK 0))
    & $file '20260502_020000' Scheduled 0 @((& $row 'anna@contoso.com' OK 41), (& $row 'bert@contoso.com' OK 41))
    & $file '20260503_020000' Scheduled 1 $null 'Certificate not found'
    & $file '20260503_091500' Manual 0 @(, (& $row 'anna@contoso.com' OK 0))
    & $file '20260504_020000' Scheduled 1 @((& $row 'anna@contoso.com' OK 0), (& $row 'bert@contoso.com' ERROR 0), (& $row 'carla@contoso.com' OK 2))
    $app.Admin = $false; $ui.Tabs.SelectedItem = $ui.TabRuns
    Check 'without administrator rights the schedule cannot be changed' (-not $ui.ScheduleSave.IsEnabled -and -not $ui.ScheduleRemove.IsEnabled -and $ui.Elevate.Visibility -eq 'Visible' -and $ui.ScheduleText.Text -match 'administrators')
    Check 'runs are shown, newest first' ($ui.RunList.Items.Count -eq 5 -and $ui.RunList.Items[0].Title -eq '2026-05-04 02:00  ERRORS' -and $ui.RunText.Text -match '1 with errors')
    Check 'problems are listed first' ($ui.RunRows.Items.Count -eq 3 -and $ui.RunRows.Items[0].Mailbox -eq 'bert@contoso.com')
    $ui.RunList.SelectedIndex = 1
    Check 'run with a single mailbox is shown' ($ui.RunRows.Items.Count -eq 1 -and $ui.RunRows.Items[0].Mailbox -eq 'anna@contoso.com')
    $ui.RunList.SelectedIndex = 2
    Check 'stopped run names the reason' ($ui.RunText.Text -eq 'Stopped: Certificate not found' -and $ui.RunRows.Items.Count -eq 0)
    Tick $ui.RunsScheduled $true
    Check 'only scheduled runs, selection stays' ($ui.RunList.Items.Count -eq 3 -and $ui.RunText.Text -match 'Certificate')
    Tick $ui.RunsScheduled $false
    Tick $ui.RunsNoPreview $true
    Check 'previews can be left out of the run list' ($ui.RunList.Items.Count -eq 4 -and -not @($ui.RunList.Items | Where-Object Sub -Match '^preview').Count)
    Tick $ui.RunsNoPreview $false

    $app.Admin = $true; Click $ui.RunsRefresh
    Check 'administrator can create a schedule' ($ui.ScheduleSave.IsEnabled -and $ui.ScheduleSave.Content -eq 'Create schedule' -and $ui.Elevate.Visibility -eq 'Collapsed' -and -not $ui.ScheduleRemove.IsEnabled)
    $realSave = ${function:Save-Ui}; $script:saved = 0; function Save-Ui { $script:saved++; $true }
    $script:shell = $null; $ui.ScheduleTime.Text = '25:00'; Click $ui.ScheduleSave
    Check 'wrong time is refused' (-not $script:shell -and $ui.Status.Text -match '02:00')
    $ui.ScheduleTime.Text = '03:30'; $app.Dirty = $true; Click $ui.ScheduleSave
    Check 'schedule saves the configuration first' ($script:saved -eq 1)
    Check 'schedule is created with time and account' ($script:shell.With[1].Time -eq '03:30' -and $script:shell.With[1].Account -eq 'SYSTEM' -and $script:shell.With[1].ConfigPath -eq $tmp)
    $script:task = [pscustomobject]@{ Time = '03:30'; Account = 'SYSTEM'; ConfigPath = $tmp; Enabled = $true; Running = $false; NextRun = [datetime]'2026-05-05T03:30'; LastRun = [datetime]'2026-05-04T03:30'; LastResult = 'with errors' }
    & $script:shell.Done "Task 'GalContactSync' created"
    Check 'schedule shows next and last run' ($ui.ScheduleText.Text -match '03:30 as SYSTEM.*2026-05-05 03:30' -and $ui.ScheduleHint.Text -match '2026-05-04 03:30, with errors' -and $ui.ScheduleSave.Content -eq 'Change schedule')
    $ui.RunList.SelectedIndex = 0; Picture '5-runs'
    $script:shell = $null; $script:answer = 'No'; Click $ui.ScheduleRemove
    Check 'removing the schedule asks' (-not $script:shell)
    $script:answer = 'Yes'; Click $ui.ScheduleRemove
    Check 'schedule can be removed' ($script:shell.With[1].Remove)
    $script:task.ConfigPath = 'D:\other.psd1'; Click $ui.RunsRefresh
    Check 'schedule of another configuration is noticed' ($ui.ScheduleHint.Text -match 'other.psd1')
    $keep = $app.Runs; $list = $ui.RunList.ItemsSource
    $app.Runs = @([pscustomobject]@{ Name = 'b'; Text = 'blocked'; Rows = @([pscustomobject]@{ Mailbox = 'anna@contoso.com'; Status = 'BLOCKED' }) }, [pscustomobject]@{ Name = 'o'; Text = 'ok'; Rows = @([pscustomobject]@{ Mailbox = 'anna@contoso.com'; Status = 'OK' }) })
    $ui.RunList.ItemsSource = [object[]]@((New-UiRow 'b' ''), (New-UiRow 'o' '')); $ui.RunList.SelectedIndex = 0; Show-UiRun; $hint = $ui.RunHint.Text; $shown = $ui.RunHint.Visibility
    $ui.RunList.SelectedIndex = 1; Show-UiRun
    Check 'blocked run names the way out, other runs do not' ($hint -match '-AllowMassDelete' -and $hint.Contains($tmp) -and "$shown" -eq 'Visible' -and "$($ui.RunHint.Visibility)" -eq 'Collapsed')
    $app.Runs = $keep; $ui.RunList.ItemsSource = $list

    # ---- new group with fixed people only, file with a misspelled setting
    $ui.Tabs.SelectedItem = $ui.TabGroups
    Click $ui.GroupAdd; $ui.GroupName.Text = 'Fixed only'; Add-UiMember 'anna@contoso.com'
    $fixed = @((Get-UiConfigToSave).Groups | Where-Object { $_.Name -eq 'Fixed only' })[0]
    Check 'untouched empty rule of a new group is not saved' ($fixed -and -not $fixed.Contains('Rules') -and @($fixed.Members).Count -eq 1)
    Click $ui.RuleAdd; (All $ui.GroupRules ([Windows.Controls.ComboBox]))[-1].Text = 'Contoso'
    $fixed = @((Get-UiConfigToSave).Groups | Where-Object { $_.Name -eq 'Fixed only' })[0]
    Check 'a rule with a value is saved' (@($fixed.Rules).Count -eq 1 -and $fixed.Rules[0].Company -eq 'Contoso')
    # ---- input the window refuses
    $ui.GroupName.Text = ''; $done = & $realSave
    Check 'refused group name is not saved' (-not $done -and $ui.Status.Text -eq 'Not saved. A group needs a name.')
    $ui.GroupName.Text = 'Fixed only'
    Set-UiStatus ''; Add-UiMember 'no-at-sign'
    Check 'entry that is not an address gets an answer' ($ui.Status.Text -match "^'no-at-sign' is not an address")
    $app.Config.Profiles = @([ordered]@{ Name = 'Path'; Recipients = @('Fixed only'); Contacts = @('Fixed only'); TargetFolder = [ordered]@{ Below = 'Contacts'; Path = '\Company\\ Sub \' } })
    Check 'folder path is saved the way the run uses it' ((Get-UiConfigToSave).Profiles[0].TargetFolder.Path -eq 'Company\Sub')

    # ---- files that are wrong
    [IO.File]::WriteAllText($tmp, "@{ TenantId='t'; ClientId='c'; CertificateThumbprint='AB'; Organization='o'; SaftyMinRatio = 0.5 }")
    Read-UiConfig
    Check 'misspelled setting is reported when the file is read' ($app.LoadProblem -match "unknown setting 'SaftyMinRatio'")
    [IO.File]::WriteAllText($tmp, "@{ TenantId='t'; ClientId='c'; CertificateThumbprint='AB'; Organization='o'; Groups=@(@{ Name='A'; All=`$true }); Profiles=@(@{ Name='P'; Recipients='A'; Contacts='A'; TargetFolder=@{ Below='Contacts' }; DeleteMissing='no' }) }")
    Read-UiConfig
    Check 'wrong value in the file is reported when it is read' ($app.LoadProblem -match 'DeleteMissing must be')
    $brokenText = "@{`n TenantId='t'`n ClientId='c'"; [IO.File]::WriteAllText($tmp, $brokenText)
    Read-UiConfig; $script:started = $null; Start-UiPreview
    Check 'file that cannot be read gets no preview' (-not $script:started -and $ui.Status.Text -match '^No preview\..*cannot be read \(line')
    $done = & $realSave
    Check 'file that cannot be read names the line' ($app.Unreadable -and $app.LoadProblem -match '^line \d+: ')
    Check 'file that cannot be read is not overwritten' (-not $done -and $ui.Status.Text -match 'cannot be read' -and [IO.File]::ReadAllText($tmp) -eq $brokenText)
} catch { Check "no error: $($_.Exception.Message) $($_.ScriptStackTrace)" $false }
finally { Remove-Item $tmp, "$tmp.bak" -ErrorAction SilentlyContinue; if ($logs) { Remove-Item $logs -Recurse -Force } }
"  $pass passed, $fail failed"
exit [int][bool]$fail
