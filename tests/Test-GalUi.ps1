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
        , @('assignment stays if removing the contacts failed', 'if ($Code -eq 0) { Remove-UiProfileEntry', 'if ($true) { Remove-UiProfileEntry')
        , @('unsaved changes: closing asks', 'if ($app.Dirty) { $a = Confirm-Ui', 'if ($false) { $a = Confirm-Ui')
        , @('two conditions for the same field are refused', 'if ($r.Contains($new))', 'if ($false)')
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
    $root2.Measure($size); $root2.Arrange([Windows.Rect]::new($size)); $root2.UpdateLayout(); $w.Dispatcher.Invoke([Action] { }, 'ContextIdle'); $root2.UpdateLayout()
    $v = [Windows.Media.DrawingVisual]::new(); $d = $v.RenderOpen(); $d.DrawRectangle($w.Background, $null, [Windows.Rect]::new($size)); $d.DrawRectangle([Windows.Media.VisualBrush]::new($root2), $null, [Windows.Rect]::new(16, 16, 1072, 709)); $d.Close()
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

    $people = foreach ($x in @('Anna Albers', 'Contoso', 'IT'), @('Bert Brandt', 'Contoso', 'Sales'), @('Carla Conrad', 'Contoso', 'Sales'), @('Dirk Dorn', 'TailspinToys', 'Sales'), @('Eva Ernst', 'TailspinToys', 'Support'), @('Franz Frei', 'Fabrikam', 'IT')) {
        $a = $x[0].Split(' ')[0].ToLower() + '@contoso.com'
        [pscustomobject]@{ DisplayName = $x[0]; PrimarySmtpAddress = $a; EmailAddresses = @("SMTP:$a"); ExternalDirectoryObjectId = $a; RecipientTypeDetails = $(if ($x[1] -eq 'Fabrikam') { 'MailContact' } else { 'UserMailbox' }); HiddenFromAddressListsEnabled = $false; AddressListMembership = @(); Company = $x[1]; Department = $x[2] }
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
    Picture '2-groups'

    $ui.Tabs.SelectedItem = $ui.TabProfiles
    Click $ui.ProfileAdd; $ui.ProfileName.Text = 'Firmenkontakte'; $ui.FolderPath.Text = 'Firmenkontakte'
    Tick (@($ui.ProfileRecipients.Children)[0]) $true; Tick (@($ui.ProfileContacts.Children)[1]) $true
    Check 'sentence says who gets what where' ($ui.ProfileSentence.Text -eq '3 mailboxes get 2 contacts in the folder Contacts\Firmenkontakte.')
    Picture '3-assignments'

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

    $ui.ProfileList.SelectedIndex = 0; $script:answer = 'No'; Click $ui.Run
    Check 'run asks first' (-not $script:started)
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
} catch { Check "no error: $($_.Exception.Message) $($_.ScriptStackTrace)" $false }
finally { Remove-Item $tmp, "$tmp.bak" -ErrorAction SilentlyContinue }
"  $pass passed, $fail failed"
exit [int][bool]$fail
