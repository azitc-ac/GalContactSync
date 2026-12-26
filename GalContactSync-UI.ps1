#Requires -Version 7.4

<#
.SYNOPSIS
    Window for GalContactSync: groups of people, who gets which contacts, preview and run.
.DESCRIPTION
    Edits the same configuration file that Sync-GalContacts.ps1 uses. Loading people only reads from the tenant.
    Contacts are only written by "Run now" and by the scheduled task, which can be set up here as administrator.
    "Register app" signs in an administrator and creates the app registration.
.PARAMETER ConfigPath
    Configuration file, default GalContactSync.config.psd1 next to the script. It is created if it does not exist.
.PARAMETER NoShow
    Builds the window without showing it (tests).
#>
[CmdletBinding()]
param([string]$ConfigPath = (Join-Path $PSScriptRoot 'GalContactSync.config.psd1'), [switch]$NoShow)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
. (Join-Path $PSScriptRoot 'GalSync-Functions.ps1')
. (Join-Path $PSScriptRoot 'GalSync-Setup.ps1')

[xml]$xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="GalContactSync" Width="1120" Height="780" MinWidth="940" MinHeight="620" WindowStartupLocation="CenterScreen"
        Background="#F4F5F7" FontFamily="Segoe UI" FontSize="14" UseLayoutRounding="True">
  <Window.Resources>
    <Style TargetType="Button">
      <Setter Property="Padding" Value="14,6"/><Setter Property="Background" Value="White"/><Setter Property="BorderBrush" Value="#B9BEC7"/>
      <Setter Property="Foreground" Value="#1F2937"/><Setter Property="Cursor" Value="Hand"/>
      <Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button">
        <Border x:Name="b" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}">
          <ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Border>
        <ControlTemplate.Triggers>
          <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="b" Property="Opacity" Value="0.85"/></Trigger>
          <Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="b" Property="BorderBrush" Value="#111827"/></Trigger>
          <Trigger Property="IsEnabled" Value="False"><Setter TargetName="b" Property="Opacity" Value="0.45"/></Trigger>
        </ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter>
    </Style>
    <Style x:Key="Main" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
      <Setter Property="Background" Value="#1D5FBF"/><Setter Property="BorderBrush" Value="#1D5FBF"/><Setter Property="Foreground" Value="White"/>
    </Style>
    <Style TargetType="TextBox"><Setter Property="Padding" Value="6,5"/><Setter Property="BorderBrush" Value="#B9BEC7"/><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
    <Style TargetType="ComboBox"><Setter Property="Padding" Value="8,5"/></Style>
    <Style TargetType="CheckBox"><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="Margin" Value="0,4"/></Style>
    <Style x:Key="H" TargetType="TextBlock"><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Margin" Value="0,16,0,4"/></Style>
    <Style x:Key="Hint" TargetType="TextBlock"><Setter Property="Foreground" Value="#5B6472"/><Setter Property="FontSize" Value="12.5"/><Setter Property="TextWrapping" Value="Wrap"/><Setter Property="Margin" Value="0,2,0,4"/></Style>
    <Style TargetType="TabItem"><Setter Property="Padding" Value="18,8"/><Setter Property="FontSize" Value="15"/></Style>
    <DataTemplate x:Key="Row"><StackPanel Margin="6,7"><TextBlock Text="{Binding Title}" FontWeight="SemiBold" TextTrimming="CharacterEllipsis"/>
      <TextBlock Text="{Binding Sub}" Foreground="#5B6472" FontSize="12.5" TextWrapping="Wrap"/></StackPanel></DataTemplate>
  </Window.Resources>
  <Grid Margin="16">
    <Grid.RowDefinitions><RowDefinition/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
    <TabControl x:Name="Tabs" Background="White" BorderBrush="#D5D9E0">
      <TabItem Header="Who gets what" x:Name="TabProfiles">
        <Grid Margin="14"><Grid.ColumnDefinitions><ColumnDefinition Width="300"/><ColumnDefinition/></Grid.ColumnDefinitions>
          <DockPanel Margin="0,0,18,0">
            <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="0,10,0,0"><Button x:Name="ProfileAdd" Content="New assignment" Margin="0,0,8,0"/><Button x:Name="ProfileDelete" Content="Delete"/></StackPanel>
            <ListBox x:Name="ProfileList" ItemTemplate="{StaticResource Row}" BorderBrush="#D5D9E0" HorizontalContentAlignment="Stretch" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
          </DockPanel>
          <TextBlock x:Name="ProfileEmpty" Grid.Column="1" Style="{StaticResource Hint}" FontSize="14" VerticalAlignment="Center" HorizontalAlignment="Center" Text="Create groups first, then an assignment: who gets which contacts."/>
          <ScrollViewer x:Name="ProfileEdit" Grid.Column="1" VerticalScrollBarVisibility="Auto"><StackPanel Margin="0,0,12,0">
            <Border Background="#EAF1FB" CornerRadius="4" Padding="12,9"><TextBlock x:Name="ProfileSentence" TextWrapping="Wrap"/></Border>
            <TextBlock Style="{StaticResource H}" Text="Name"/><TextBox x:Name="ProfileName" MaxWidth="420" HorizontalAlignment="Left" Width="420"/>
            <TextBlock x:Name="ProfileNameHint" Style="{StaticResource Hint}" Text="Cannot be changed after saving: it marks the contacts in the mailboxes."/>
            <Grid><Grid.ColumnDefinitions><ColumnDefinition/><ColumnDefinition Width="18"/><ColumnDefinition/></Grid.ColumnDefinitions>
              <StackPanel><TextBlock Style="{StaticResource H}" Text="These people get contacts"/><Border BorderBrush="#D5D9E0" BorderThickness="1" CornerRadius="4" Padding="10,4"><ScrollViewer MaxHeight="190" MinHeight="60" VerticalScrollBarVisibility="Auto"><StackPanel x:Name="ProfileRecipients"/></ScrollViewer></Border></StackPanel>
              <StackPanel Grid.Column="2"><TextBlock Style="{StaticResource H}" Text="These people are the contacts"/><Border BorderBrush="#D5D9E0" BorderThickness="1" CornerRadius="4" Padding="10,4"><ScrollViewer MaxHeight="190" MinHeight="60" VerticalScrollBarVisibility="Auto"><StackPanel x:Name="ProfileContacts"/></ScrollViewer></Border></StackPanel>
            </Grid>
            <TextBlock Style="{StaticResource H}" Text="Folder in the mailbox"/>
            <StackPanel Orientation="Horizontal"><ComboBox x:Name="FolderBelow" Width="220" Margin="0,0,8,0"><ComboBoxItem Content="Subfolder of Contacts" Tag="Contacts"/><ComboBoxItem Content="Next to Contacts" Tag="Mailbox"/></ComboBox><TextBox x:Name="FolderPath" Width="300"/></StackPanel>
            <TextBlock x:Name="FolderHint" Style="{StaticResource Hint}"/>
            <TextBlock Style="{StaticResource H}" Text="Options"/>
            <CheckBox x:Name="DeleteMissing" Content="Remove contacts again when somebody leaves a group"/>
            <CheckBox x:Name="Photos" Content="Copy profile photos"/>
            <StackPanel Orientation="Horizontal" Margin="0,6,0,0"><TextBlock Text="Outlook category (optional)" VerticalAlignment="Center" Margin="0,0,10,0"/><TextBox x:Name="Category" Width="200"/></StackPanel>
          </StackPanel></ScrollViewer>
        </Grid>
      </TabItem>
      <TabItem Header="Groups" x:Name="TabGroups">
        <Grid Margin="14"><Grid.ColumnDefinitions><ColumnDefinition Width="260"/><ColumnDefinition/><ColumnDefinition Width="270"/></Grid.ColumnDefinitions>
          <DockPanel Margin="0,0,18,0">
            <StackPanel DockPanel.Dock="Bottom" Orientation="Horizontal" Margin="0,10,0,0"><Button x:Name="GroupAdd" Content="New group" Margin="0,0,8,0"/><Button x:Name="GroupDelete" Content="Delete"/></StackPanel>
            <ListBox x:Name="GroupList" ItemTemplate="{StaticResource Row}" BorderBrush="#D5D9E0" HorizontalContentAlignment="Stretch" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
          </DockPanel>
          <TextBlock x:Name="GroupEmpty" Grid.Column="1" Style="{StaticResource Hint}" FontSize="14" VerticalAlignment="Center" HorizontalAlignment="Center" Text="A group collects people. It can receive contacts or be the contacts."/>
          <ScrollViewer x:Name="GroupEdit" Grid.Column="1" VerticalScrollBarVisibility="Auto"><StackPanel Margin="0,0,16,0">
            <TextBlock Style="{StaticResource H}" Margin="0,0,0,4" Text="Name"/><TextBox x:Name="GroupName"/>
            <CheckBox x:Name="GroupAll" Margin="0,12,0,0" Content="Everybody"/>
            <StackPanel x:Name="GroupParts">
              <TextBlock Style="{StaticResource H}" Text="By rule (follows changes automatically)"/>
              <StackPanel x:Name="GroupRules"/>
              <Button x:Name="RuleAdd" Content="Add rule" HorizontalAlignment="Left" Margin="0,4,0,0"/>
              <TextBlock Style="{StaticResource Hint}" Text="* is a wildcard, for example Contoso*"/>
              <TextBlock Style="{StaticResource H}" Text="Fixed people"/>
              <WrapPanel x:Name="GroupMembers"/>
              <ComboBox x:Name="MemberSearch" IsEditable="True" IsTextSearchEnabled="False" StaysOpenOnEdit="True" Margin="0,4,0,0"/>
              <TextBlock Style="{StaticResource Hint}" Text="Type part of a name or address and choose, or enter a full address and press Enter."/>
              <TextBlock Style="{StaticResource H}" Text="Members of mail groups (one address per line)"/><TextBox x:Name="GroupMembersOf" AcceptsReturn="True" MinHeight="34" VerticalContentAlignment="Top"/>
              <TextBlock Style="{StaticResource H}" Text="Address lists (one name per line)"/><TextBox x:Name="GroupLists" AcceptsReturn="True" MinHeight="34" VerticalContentAlignment="Top"/>
            </StackPanel>
            <TextBlock Style="{StaticResource H}" Text="Never include"/><TextBox x:Name="GroupExclude" AcceptsReturn="True" MinHeight="34" VerticalContentAlignment="Top"/>
            <TextBlock Style="{StaticResource Hint}" Text="One address per line, * is a wildcard, for example svc-*@contoso.com"/>
          </StackPanel></ScrollViewer>
          <DockPanel Grid.Column="2"><TextBlock x:Name="GroupCount" DockPanel.Dock="Top" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,6"/>
            <TextBlock x:Name="GroupCountHint" DockPanel.Dock="Top" Style="{StaticResource Hint}"/>
            <ListBox x:Name="GroupPeople" ItemTemplate="{StaticResource Row}" BorderBrush="#D5D9E0" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/></DockPanel>
        </Grid>
      </TabItem>
      <TabItem Header="Connection" x:Name="TabConnection">
        <ScrollViewer VerticalScrollBarVisibility="Auto"><StackPanel Margin="18" MaxWidth="640" HorizontalAlignment="Left">
          <Border Background="#EAF1FB" CornerRadius="4" Padding="14,10"><StackPanel>
            <TextBlock TextWrapping="Wrap" Text="No app registration yet? This creates it in Entra with certificate and permissions, or completes an existing one, and fills in the fields below."/>
            <CheckBox x:Name="AllMailboxes" Content="The app may write contacts in all mailboxes" IsChecked="True" Margin="0,8,0,0"/>
            <TextBlock Style="{StaticResource Hint}" Text="Contacts only, no mail and no calendar. Without it you grant the right for a group of mailboxes yourself, see the README."/>
            <StackPanel Orientation="Horizontal" Margin="0,4,0,0"><Button x:Name="Register" Content="Register app"/><Button x:Name="RegisterCancel" Content="Cancel" Margin="8,0,0,0" Visibility="Collapsed"/></StackPanel>
            <TextBlock x:Name="RegisterHint" Style="{StaticResource Hint}"/>
            <StackPanel x:Name="CodePanel" Visibility="Collapsed" Margin="0,6,0,0">
              <TextBlock x:Name="CodeText" TextWrapping="Wrap"/>
              <StackPanel Orientation="Horizontal" Margin="0,6,0,0"><TextBox x:Name="Code" IsReadOnly="True" FontFamily="Consolas" FontSize="22" Width="190" HorizontalContentAlignment="Center"/><Button x:Name="CodeOpen" Content="Copy code and open page" Margin="8,0,0,0"/></StackPanel>
            </StackPanel>
          </StackPanel></Border>
          <TextBlock Style="{StaticResource H}" Text="Tenant (for example contoso.onmicrosoft.com)"/><TextBox x:Name="Organization"/>
          <TextBlock Style="{StaticResource H}" Text="Tenant ID"/><TextBox x:Name="TenantId"/>
          <TextBlock Style="{StaticResource H}" Text="Application (client) ID"/><TextBox x:Name="ClientId"/>
          <TextBlock Style="{StaticResource H}" Text="Certificate thumbprint"/><ComboBox x:Name="CertificateThumbprint" IsEditable="True" TextSearch.TextPath="Thumbprint"><ComboBox.ItemTemplate><DataTemplate><StackPanel Margin="0,2"><TextBlock Text="{Binding Text}"/><TextBlock Text="{Binding Thumbprint}" Foreground="#667085" FontSize="11.5"/></StackPanel></DataTemplate></ComboBox.ItemTemplate></ComboBox>
          <TextBlock x:Name="CertHint" Style="{StaticResource Hint}"/>
          <TextBlock x:Name="ConnectionHint" Style="{StaticResource Hint}" Foreground="#B42318" TextWrapping="Wrap"/>
          <Button x:Name="Load" Style="{StaticResource Main}" Content="Load people" HorizontalAlignment="Left" Margin="0,18,0,0"/>
          <TextBlock Style="{StaticResource Hint}" Text="Reads names, companies and departments from Exchange Online so that groups can be checked here. Changes nothing."/>
        </StackPanel></ScrollViewer>
      </TabItem>
      <TabItem Header="Schedule and runs" x:Name="TabRuns">
        <DockPanel Margin="14">
          <Border DockPanel.Dock="Top" Background="#EAF1FB" CornerRadius="4" Padding="14,10" Margin="0,0,0,14"><StackPanel>
            <TextBlock x:Name="ScheduleText" FontWeight="SemiBold" TextWrapping="Wrap"/>
            <TextBlock x:Name="ScheduleHint" Style="{StaticResource Hint}"/>
            <StackPanel Orientation="Horizontal" Margin="0,6,0,0">
              <TextBlock Text="Every day at" VerticalAlignment="Center" Margin="0,0,8,0"/><TextBox x:Name="ScheduleTime" Width="70" Text="02:00"/>
              <TextBlock Text="as" VerticalAlignment="Center" Margin="10,0,8,0"/><ComboBox x:Name="ScheduleAccount" IsEditable="True" Width="210" Text="SYSTEM" ToolTip="SYSTEM or a gMSA such as CONTOSO\galsync$"/>
              <Button x:Name="ScheduleSave" Content="Create schedule" Margin="12,0,0,0"/><Button x:Name="ScheduleRemove" Content="Remove" Margin="8,0,0,0"/>
              <Button x:Name="Elevate" Content="Restart as administrator" Margin="12,0,0,0"/>
            </StackPanel>
          </StackPanel></Border>
          <DockPanel DockPanel.Dock="Top" Margin="0,0,0,10">
            <TextBlock Text="Log folder" VerticalAlignment="Center" Margin="0,0,8,0"/>
            <TextBlock DockPanel.Dock="Right" Style="{StaticResource Hint}" VerticalAlignment="Center" Margin="10,0,0,0" Text="Empty: C:\ProgramData\GalContactSync\Logs. Every run writes here; the list below reads from here."/>
            <TextBox x:Name="LogPath"/>
          </DockPanel>
          <Grid><Grid.ColumnDefinitions><ColumnDefinition Width="330"/><ColumnDefinition/></Grid.ColumnDefinitions>
            <DockPanel Margin="0,0,18,0">
              <DockPanel DockPanel.Dock="Top" Margin="0,0,0,8"><Button x:Name="RunsRefresh" DockPanel.Dock="Right" Content="Refresh" Padding="10,3"/><StackPanel Orientation="Horizontal"><CheckBox x:Name="RunsScheduled" Content="Scheduled only"/><CheckBox x:Name="RunsNoPreview" Content="No previews" Margin="12,0,0,0"/></StackPanel></DockPanel>
              <ListBox x:Name="RunList" ItemTemplate="{StaticResource Row}" BorderBrush="#D5D9E0" HorizontalContentAlignment="Stretch" ScrollViewer.HorizontalScrollBarVisibility="Disabled"/>
            </DockPanel>
            <DockPanel Grid.Column="1">
              <TextBlock x:Name="RunText" DockPanel.Dock="Top" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8"/>
              <TextBox x:Name="RunHint" DockPanel.Dock="Top" IsReadOnly="True" BorderThickness="0" Background="Transparent" Foreground="#8A5A00" TextWrapping="Wrap" Margin="0,0,0,8" Visibility="Collapsed"/>
              <DataGrid x:Name="RunRows" AutoGenerateColumns="False" IsReadOnly="True" HeadersVisibility="Column" GridLinesVisibility="Horizontal" HorizontalGridLinesBrush="#E5E8ED" BorderBrush="#D5D9E0" Background="White" MinRowHeight="28">
                <DataGrid.Columns>
                  <DataGridTextColumn Header="Mailbox" Binding="{Binding Mailbox}" Width="2*" MinWidth="170"/><DataGridTextColumn Header="Assignment" Binding="{Binding Profile}" Width="*" MinWidth="100"/>
                  <DataGridTextColumn Header="New" Binding="{Binding Created}"/><DataGridTextColumn Header="Changed" Binding="{Binding Updated}"/><DataGridTextColumn Header="Deleted" Binding="{Binding Deleted}"/><DataGridTextColumn Header="Same" Binding="{Binding Unchanged}"/>
                  <DataGridTextColumn Header="Status" Binding="{Binding Status}"/><DataGridTextColumn Header="Message" Binding="{Binding Message}" Width="2*" MinWidth="120"><DataGridTextColumn.ElementStyle><Style TargetType="TextBlock"><Setter Property="TextWrapping" Value="Wrap"/></Style></DataGridTextColumn.ElementStyle></DataGridTextColumn>
                </DataGrid.Columns>
              </DataGrid>
            </DockPanel>
          </Grid>
        </DockPanel>
      </TabItem>
      <TabItem Header="Result" x:Name="TabResult">
        <DockPanel Margin="14"><TextBlock x:Name="ResultTitle" DockPanel.Dock="Top" FontWeight="SemiBold" TextWrapping="Wrap" Margin="0,0,0,8" Text="Preview or Run now shows the result here."/>
          <TextBox x:Name="Output" IsReadOnly="True" FontFamily="Consolas" FontSize="12.5" VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto" VerticalContentAlignment="Top"/></DockPanel>
      </TabItem>
    </TabControl>
    <DockPanel Grid.Row="1" Margin="0,12,0,0">
      <StackPanel DockPanel.Dock="Right" Orientation="Horizontal"><Button x:Name="Save" Content="Save" Margin="0,0,8,0"/><Button x:Name="Preview" Style="{StaticResource Main}" Content="Preview" Margin="0,0,8,0"/><Button x:Name="Run" Content="Run now"/></StackPanel>
      <TextBlock x:Name="Status" VerticalAlignment="Center" TextWrapping="Wrap" Margin="0,0,16,0"/>
    </DockPanel>
  </Grid>
</Window>
'@

$ui = @{ Window = [Windows.Markup.XamlReader]::Load([Xml.XmlNodeReader]::new($xaml)) }
foreach ($n in $xaml.SelectNodes('//*[@*[local-name()="Name" and namespace-uri()="http://schemas.microsoft.com/winfx/2006/xaml"]]')) {
    $name = $n.GetAttribute('Name', 'http://schemas.microsoft.com/winfx/2006/xaml'); $c = $ui.Window.FindName($name); if ($c) { $ui[$name] = $c }
}
# Typed and chosen text of an editable list
$comboText = [ComponentModel.DependencyPropertyDescriptor]::FromProperty([Windows.Controls.ComboBox]::TextProperty, [Windows.Controls.ComboBox])
# Directory: $null = not loaded. Filling: controls are being filled, their events do not mean input by the user.
$app = @{ Config = $null; Directory = $null; MemberIds = @{}; Dirty = $false; Filling = $false; SavedProfiles = @(); Job = $null; Ask = $null; Schedule = $null; Admin = (Test-GalAdministrator); Runs = @() }

#region ------------------------------------------------------------ model
function Read-UiConfig {
    $app.Config = [ordered]@{ TenantId = ''; ClientId = ''; CertificateThumbprint = ''; Organization = ''; Groups = @(); Profiles = @() }
    $app.LoadProblem = ''; $app.Unreadable = $false
    if (Test-Path -LiteralPath $ConfigPath) {
        $raw = $null
        try { $raw = Import-PowerShellDataFile -LiteralPath $ConfigPath }
        catch {
            # A file that cannot be read stays as it is: the window opens empty, says where the file breaks and does not save.
            $broken = $null; $null = [Management.Automation.Language.Parser]::ParseFile($ConfigPath, [ref]$null, [ref]$broken)
            $app.Unreadable = $true
            $app.LoadProblem = if ($broken) { "line $($broken[0].Extent.StartLineNumber): $($broken[0].Message)" } else { $_.Exception.Message }
        }
        if ($raw) {
            foreach ($k in $raw.Keys | Sort-Object) { $app.Config[$k] = $raw[$k] }
            # A misspelled setting or a wrong value would be shown with a default; the window says so when it opens.
            try { $null = Read-GalConfig $ConfigPath } catch { $app.LoadProblem = $_.Exception.Message }
        }
    }
    $app.Config.Groups = @($app.Config.Groups | Where-Object { $_ } | ForEach-Object {
            $g = [ordered]@{ Name = $_.Name; All = [bool]$_.All }
            foreach ($k in 'Rules', 'Members', 'MembersOf', 'AddressLists', 'Exclude') { $g[$k] = @($_[$k] | Where-Object { $_ }) }
            # The file is read without order; a fixed order keeps it comparable.
            $g.Rules = @($g.Rules | ForEach-Object { $r = [ordered]@{}; foreach ($k in $script:GalRuleFields.Keys) { if ($_.ContainsKey($k)) { $r[$k] = $_[$k] } }; $r })
            $g })
    $app.Config.Profiles = @($app.Config.Profiles | Where-Object { $_ } | ForEach-Object {
            $p = [ordered]@{ Name = $_.Name; Recipients = @($_.Recipients | Where-Object { $_ }); Contacts = @($_.Contacts | Where-Object { $_ }) }
            $f = $_.TargetFolder; $p.TargetFolder = [ordered]@{ Below = $(if ($f.Below) { $f.Below } else { 'Contacts' }); Path = "$($f.Path)" }
            foreach ($k in $_.Keys | Sort-Object) { if (-not $p.Contains($k)) { $p[$k] = $_[$k] } }
            $p })
    $app.SavedProfiles = @($app.Config.Profiles | ForEach-Object { $_.Name }); $app.Dirty = $false
}

function Get-UiLogPath { if ($app.Config.LogPath) { "$($app.Config.LogPath)" } else { Join-Path $env:ProgramData 'GalContactSync\Logs' } }
function Test-UiConfig([Collections.IDictionary]$Config) {
    # Checks what would be saved without touching the file, so nothing is copied for a configuration that is refused.
    $probe = Join-Path ([IO.Path]::GetTempPath()) "galsync-check-$([guid]::NewGuid()).psd1"
    try { [IO.File]::WriteAllText($probe, (ConvertTo-GalConfigText $Config)); Read-GalConfig $probe } finally { Remove-Item -LiteralPath $probe -ErrorAction SilentlyContinue }
}
function Get-UiConfigToSave {
    # Empty settings are left out so that the file stays readable.
    $c = [ordered]@{}
    foreach ($k in $app.Config.Keys) { if ($k -notin 'Groups', 'Profiles') { $c[$k] = $app.Config[$k] } }
    $c.Groups = @($app.Config.Groups | ForEach-Object {
            $g = [ordered]@{ Name = $_.Name }
            if ($_.All) { $g.All = $true }
            # A rule in which no value was entered is the empty row of a new group, not a rule.
            $own = @{ Members = $_.Members; MembersOf = $_.MembersOf; AddressLists = $_.AddressLists }
            $own.Rules = @($_.Rules | Where-Object { $rule = $_; @($rule.Keys | Where-Object { "$($rule[$_])".Trim() }).Count })
            foreach ($k in 'Rules', 'Members', 'MembersOf', 'AddressLists') { if (-not $_.All -and @($own[$k]).Count) { $g[$k] = @($own[$k]) } }
            if ($_.Exclude.Count) { $g.Exclude = $_.Exclude }
            $g })
    $c.Profiles = @($app.Config.Profiles | ForEach-Object { $p = [ordered]@{}; foreach ($k in $_.Keys) { if ($k -ne 'Category' -or $_[$k]) { $p[$k] = $_[$k] } }
            # The file gets the folder path the way the run uses it: without empty levels.
            $p.TargetFolder = [ordered]@{ Below = $p.TargetFolder.Below; Path = @("$($p.TargetFolder.Path)".Split('\') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) -join '\' }
            $p })
    return $c
}

function Get-UiGroup { $i = $ui.GroupList.SelectedIndex; if ($i -ge 0) { $app.Config.Groups[$i] } }
function Get-UiProfile { $i = $ui.ProfileList.SelectedIndex; if ($i -ge 0) { $app.Config.Profiles[$i] } }
function ConvertTo-UiGroup($Group) { $h = @{}; foreach ($k in $Group.Keys) { $h[$k] = $Group[$k] }; $h.Rules = @($Group.Rules | ForEach-Object { $r = @{}; foreach ($k in $_.Keys) { if ("$($_[$k])") { $r[$k] = "$($_[$k])" } }; if ($r.Count) { $r } }); $h }

function Get-UiPeople([string[]]$Names) {
    # People of these groups according to the loaded directory, with the same functions as the real run
    $groups = @($app.Config.Groups | ForEach-Object { ConvertTo-UiGroup $_ })
    @(if ($Names) { Get-GalProfileRecipients $Names $groups $app.Directory $app.MemberIds })
}

function Get-UiGroupText($Group) {
    if ($Group.All) { return 'Everybody' }
    $t = @()
    foreach ($r in $Group.Rules) { $s = @($r.Keys | Where-Object { "$($r[$_])" } | ForEach-Object { "$_ = $($r[$_])" }) -join ' and '; if ($s) { $t += $s } }
    if ($Group.Members.Count) { $t += "$($Group.Members.Count) fixed" }
    if ($Group.MembersOf.Count) { $t += "members of $($Group.MembersOf -join ', ')" }
    if ($Group.AddressLists.Count) { $t += "list $($Group.AddressLists -join ', ')" }
    if ($t.Count) { $t -join ' or ' } else { 'Nobody yet' }
}
#endregion

#region ------------------------------------------------------------ display
function Set-UiStatus([string]$Text, [string]$Kind = 'Info') {
    $ui.Status.Text = $Text
    $ui.Status.Foreground = switch ($Kind) { 'Error' { '#A4161A' } 'Ok' { '#186A2B' } default { '#374151' } }
}
function Set-UiDirty { if (-not $app.Filling) { $app.Dirty = $true; Set-UiStatus 'Not saved yet.' } }
function New-UiRow([string]$Title, [string]$Sub) { [pscustomobject]@{ Title = $Title; Sub = $Sub } }

function Update-UiLists {
    # Refreshes the texts of both lists without changing the selection
    $was = $app.Filling; $app.Filling = $true
    foreach ($l in 'GroupList', 'ProfileList') {
        $i = $ui[$l].SelectedIndex
        $rows = if ($l -eq 'GroupList') { @($app.Config.Groups | ForEach-Object { New-UiRow $_.Name (Get-UiGroupText $_) }) }
        else { @($app.Config.Profiles | ForEach-Object { New-UiRow $_.Name $(if ($_.Recipients.Count -and $_.Contacts.Count) { "$($_.Contacts -join ', ') for $($_.Recipients -join ', ')" } else { 'Not complete yet' }) }) }
        $ui[$l].ItemsSource = [object[]]$rows
        $ui[$l].SelectedIndex = [Math]::Min($i, $rows.Count - 1)
    }
    $app.Filling = $was
}

function Update-UiGroupPeople {
    $g = Get-UiGroup
    if (-not $g) { $ui.GroupCount.Text = ''; $ui.GroupCountHint.Text = ''; $ui.GroupPeople.ItemsSource = $null; return }
    if ($null -eq $app.Directory) { $ui.GroupCount.Text = 'People not loaded'; $ui.GroupCountHint.Text = 'Use "Load people" on the Connection page to see who belongs to this group.'; $ui.GroupPeople.ItemsSource = $null; return }
    try {
        $people = @(Get-UiPeople $g.Name | Sort-Object DisplayName)
        $new = @($g.MembersOf | Where-Object { -not $app.MemberIds.ContainsKey($_) })
        $types = @('UserMailbox', 'MailUser', 'MailContact')
        $mbx = @(Select-GalMailboxes $people).Count; $con = @(Select-GalContacts $people $types).Count; $hid = @(Select-GalHidden $people $types).Count
        $ui.GroupCount.Text = "$($people.Count) $(if ($people.Count -eq 1) { 'match' } else { 'matches' })"
        $ui.GroupCountHint.Text = "$mbx can receive contacts, $con can be contacts.$(if ($hid) { " $hid hidden from the address lists: never a contact." })$(if ($people.Count -gt 200) { ' The first 200 are shown.' })$(if ($new.Count) { " Not counted until people are loaded again: $($new -join ', ')" })"
        $ui.GroupPeople.ItemsSource = [object[]]@($people | Select-Object -First 200 | ForEach-Object { New-UiRow $_.DisplayName ((@("$($_.PrimarySmtpAddress)", $_.Company, $_.Department, $(if ($_.HiddenFromAddressListsEnabled) { 'hidden from the address lists' })) | Where-Object { $_ }) -join ', ') })
    } catch { $ui.GroupCount.Text = 'Cannot be checked'; $ui.GroupCountHint.Text = $_.Exception.Message; $ui.GroupPeople.ItemsSource = $null }
}

$script:UiBuiltInFolders = 'Inbox', 'Contacts', 'Calendar', 'Drafts', 'Sent Items', 'Deleted Items', 'Tasks', 'Notes', 'Outbox', 'Junk Email', 'Archive',
    'Posteingang', 'Kontakte', 'Kalender', 'Entwürfe', 'Gesendete Elemente', 'Gelöschte Elemente', 'Aufgaben', 'Notizen', 'Postausgang', 'Junk-E-Mail', 'Archiv'
function Update-UiSentence {
    $p = Get-UiProfile; if (-not $p) { return }
    $path = "$($p.TargetFolder.Path)".Trim('\'); $folder = if ($p.TargetFolder.Below -eq 'Mailbox') { $path } elseif ($path) { "Contacts\$path" } else { 'Contacts' }
    $first = "$path".Split('\')[0].Trim()
    $ui.FolderHint.Text = if ($p.TargetFolder.Below -eq 'Mailbox' -and $first -in $script:UiBuiltInFolders) { "Every mailbox already has a folder '$first' of its own. Choose another name." }
    elseif ($path) { "The folder is created if it does not exist. Several levels: Company\Germany. After a change the contacts move." }
    elseif ($p.TargetFolder.Below -eq 'Mailbox') { 'Please enter a folder name.' } else { 'Empty: directly in the built-in Contacts folder.' }
    if (-not $p.Recipients.Count -or -not $p.Contacts.Count) { $ui.ProfileSentence.Text = 'Choose at least one group on each side.'; return }
    if ($null -eq $app.Directory) { $ui.ProfileSentence.Text = "$($p.Recipients -join ', ') get the contacts of $($p.Contacts -join ', ') in the folder $folder."; return }
    try {
        $m = @(Select-GalMailboxes (Get-UiPeople $p.Recipients)).Count
        $types = if ($p.Types) { @($p.Types) } else { @('UserMailbox', 'MailUser', 'MailContact') }; $from = Get-UiPeople $p.Contacts
        $c = @(Select-GalContacts $from $types).Count; $h = @(Select-GalHidden $from $types).Count
        # A mail group entered after the last "Load people" has no members here yet.
        $new = @($app.Config.Groups | Where-Object { $_.Name -in @($p.Recipients) + @($p.Contacts) } | ForEach-Object { $_.MembersOf } | Where-Object { $_ -and -not $app.MemberIds.ContainsKey($_) } | Sort-Object -Unique)
        $ui.ProfileSentence.Text = "$m $(if ($m -eq 1) { 'mailbox gets' } else { 'mailboxes get' }) $c $(if ($c -eq 1) { 'contact' } else { 'contacts' }) in the folder $folder.$(if ($h) { " $h hidden from the address lists $(if ($h -eq 1) { 'is' } else { 'are' }) left out." })$(if ($new.Count) { " Not counted until people are loaded again: $($new -join ', ')" })"
    } catch { $ui.ProfileSentence.Text = $_.Exception.Message }
}

function Show-UiProfile {
    $p = Get-UiProfile; $app.Filling = $true
    $ui.ProfileEdit.Visibility = if ($p) { 'Visible' } else { 'Collapsed' }; $ui.ProfileEmpty.Visibility = if ($p) { 'Collapsed' } else { 'Visible' }; $ui.ProfileDelete.IsEnabled = [bool]$p
    if ($p) {
        $saved = $p.Name -in $app.SavedProfiles
        $ui.ProfileName.Text = $p.Name; $ui.ProfileName.IsEnabled = -not $saved
        foreach ($side in 'Recipients', 'Contacts') {
            $panel = $ui["Profile$side"]; $panel.Children.Clear()
            foreach ($g in $app.Config.Groups) {
                $b = [Windows.Controls.CheckBox]::new(); $b.Content = $g.Name.Replace('_', '__'); $b.Tag = @{ Side = $side; Group = $g.Name }; $b.IsChecked = $g.Name -in $p[$side]; $b.ToolTip = Get-UiGroupText $g
                $b.Add_Click({
                        $p = Get-UiProfile; $s = $this.Tag.Side; $n = $this.Tag.Group
                        $p[$s] = @(@($p[$s] | Where-Object { $_ -ne $n }) + @(if ($this.IsChecked) { $n })); Set-UiDirty; Update-UiLists; Update-UiSentence
                    })
                $null = $panel.Children.Add($b)
            }
            if (-not $app.Config.Groups.Count) { $x = [Windows.Controls.TextBlock]::new(); $x.Text = 'No groups yet. Create them on the Groups page.'; $x.TextWrapping = 'Wrap'; $null = $panel.Children.Add($x) }
        }
        $ui.FolderBelow.SelectedIndex = if ($p.TargetFolder.Below -eq 'Mailbox') { 1 } else { 0 }; $ui.FolderPath.Text = "$($p.TargetFolder.Path)"
        $ui.DeleteMissing.IsChecked = -not $p.Contains('DeleteMissing') -or $p.DeleteMissing; $ui.Photos.IsChecked = [bool]$p.Photos; $ui.Category.Text = "$($p.Category)"
        Update-UiSentence
    }
    $app.Filling = $false
}

function Show-UiRules {
    # One box per rule; conditions inside a box are joined by "and", the boxes by "or"
    $g = Get-UiGroup; $ui.GroupRules.Children.Clear(); if (-not $g) { return }
    for ($i = 0; $i -lt $g.Rules.Count; $i++) {
        if ($i) { $o = [Windows.Controls.TextBlock]::new(); $o.Text = 'or'; $o.Margin = '4,2'; $null = $ui.GroupRules.Children.Add($o) }
        $box = [Windows.Controls.Border]::new(); $box.BorderBrush = '#D5D9E0'; $box.BorderThickness = 1; $box.CornerRadius = 4; $box.Padding = '8,4'; $stack = [Windows.Controls.StackPanel]::new(); $box.Child = $stack
        foreach ($k in @($g.Rules[$i].Keys)) {
            $row = [Windows.Controls.DockPanel]::new(); $row.Margin = '0,3'
            $f = [Windows.Controls.ComboBox]::new(); $f.Width = 150; $f.ItemsSource = [string[]]@($script:GalRuleFields.Keys); $f.SelectedItem = $k; $f.Tag = @{ Rule = $i; Field = $k }
            $e = [Windows.Controls.TextBlock]::new(); $e.Text = '='; $e.Margin = '8,0'; $e.VerticalAlignment = 'Center'
            $x = [Windows.Controls.Button]::new(); $x.Content = 'Remove'; $x.Padding = '8,4'; $x.Margin = '8,0,0,0'; $x.Tag = $f.Tag; [Windows.Controls.DockPanel]::SetDock($x, 'Right')
            # Editable list: known values help against typing errors
            $v = [Windows.Controls.ComboBox]::new(); $v.IsEditable = $true; $v.IsTextSearchEnabled = $false; $v.Tag = $f.Tag
            if ($app.Directory) { $prop = $script:GalRuleFields[$k]; $v.ItemsSource = [string[]]@($app.Directory | ForEach-Object { "$($_.$prop)".Trim() } | Where-Object { $_ } | Sort-Object -Unique | Select-Object -First 500) }
            $v.Text = "$($g.Rules[$i][$k])"
            foreach ($c in $x, $f, $e, $v) { $null = $row.Children.Add($c) }
            $f.Add_SelectionChanged({
                    $g = Get-UiGroup; $t = $this.Tag; $new = "$($this.SelectedItem)"; $r = $g.Rules[$t.Rule]
                    if ($new -eq $t.Field) { return }
                    if ($r.Contains($new)) { Set-UiStatus "This rule already has a condition for $new. Use Add rule for an alternative." Error; $this.SelectedItem = $t.Field; return }
                    $n = [ordered]@{}; foreach ($q in $r.Keys) { if ($q -eq $t.Field) { $n[$new] = '' } else { $n[$q] = $r[$q] } }
                    $g.Rules[$t.Rule] = $n; Set-UiDirty; Show-UiRules; Update-UiLists; Update-UiGroupPeople
                })
            $comboText.AddValueChanged($v, [EventHandler] {
                    param($s) $g = Get-UiGroup; $t = $s.Tag; if ($g -and $t -and $s.Text -cne "$($g.Rules[$t.Rule][$t.Field])") { $g.Rules[$t.Rule][$t.Field] = $s.Text.Trim(); Set-UiDirty; Update-UiLists; Update-UiGroupPeople }
                })
            $x.Add_Click({
                    $g = Get-UiGroup; $t = $this.Tag; $n = [ordered]@{}; foreach ($q in $g.Rules[$t.Rule].Keys) { if ($q -ne $t.Field) { $n[$q] = $g.Rules[$t.Rule][$q] } }
                    $all = [Collections.Generic.List[object]]::new(); for ($j = 0; $j -lt $g.Rules.Count; $j++) { if ($j -ne $t.Rule) { $all.Add($g.Rules[$j]) } elseif ($n.Count) { $all.Add($n) } }
                    $g.Rules = $all.ToArray(); Set-UiDirty; Show-UiRules; Update-UiLists; Update-UiGroupPeople
                })
            $null = $stack.Children.Add($row)
        }
        $a = [Windows.Controls.Button]::new(); $a.Content = 'and ...'; $a.Padding = '8,3'; $a.HorizontalAlignment = 'Left'; $a.Margin = '0,3'; $a.Tag = $i
        $a.Add_Click({ $r = (Get-UiGroup).Rules[$this.Tag]; $k = @($script:GalRuleFields.Keys | Where-Object { -not $r.Contains($_) })[0]; $r[$k] = ''; Set-UiDirty; Show-UiRules })
        $null = $stack.Children.Add($a); $null = $ui.GroupRules.Children.Add($box)
    }
}

function Show-UiMembers {
    $g = Get-UiGroup; $ui.GroupMembers.Children.Clear(); if (-not $g) { return }
    foreach ($m in $g.Members) {
        $who = if ($app.Directory) { @($app.Directory | Where-Object { Test-GalMember $_ $m })[0] }
        $b = [Windows.Controls.Button]::new(); $b.Padding = '8,3'; $b.Margin = '0,3,6,3'; $b.Tag = $m; $b.ToolTip = "$m - click to remove"
        $b.Content = "$(if ($who) { $who.DisplayName } else { $m })$(if ($app.Directory -and -not $who) { ' (not found)' })  x".Replace('_', '__')
        $b.Add_Click({ $g = Get-UiGroup; $n = $this.Tag; $g.Members = @($g.Members | Where-Object { $_ -ne $n }); Set-UiDirty; Show-UiMembers; Update-UiLists; Update-UiGroupPeople })
        $null = $ui.GroupMembers.Children.Add($b)
    }
}

function Show-UiGroup {
    $g = Get-UiGroup; $app.Filling = $true
    $ui.GroupEdit.Visibility = if ($g) { 'Visible' } else { 'Collapsed' }; $ui.GroupEmpty.Visibility = if ($g) { 'Collapsed' } else { 'Visible' }; $ui.GroupDelete.IsEnabled = [bool]$g
    if ($g) {
        $ui.GroupName.Text = $g.Name; $ui.GroupAll.IsChecked = $g.All; $ui.GroupParts.Visibility = if ($g.All) { 'Collapsed' } else { 'Visible' }
        $ui.GroupMembersOf.Text = $g.MembersOf -join "`r`n"; $ui.GroupLists.Text = $g.AddressLists -join "`r`n"; $ui.GroupExclude.Text = $g.Exclude -join "`r`n"; $ui.MemberSearch.Text = ''
    }
    Show-UiRules; Show-UiMembers; Update-UiGroupPeople; $app.Filling = $false
}

function Get-UiCertificates {
    foreach ($place in 'LocalMachine', 'CurrentUser') {
        $s = [Security.Cryptography.X509Certificates.X509Store]::new('My', $place)
        try { $s.Open('ReadOnly'); foreach ($c in $s.Certificates) { if ($c.HasPrivateKey -and $c.NotAfter -gt (Get-Date)) { [pscustomobject]@{ Thumbprint = $c.Thumbprint; Text = "$($c.Subject), valid until $($c.NotAfter.ToString('yyyy-MM-dd')), $(if ($place -eq 'LocalMachine') { 'computer' } else { 'user' }) store" } } } } catch { } finally { $s.Dispose() }
    }
}
function Show-UiConnection {
    $app.Filling = $true
    # The list shows whose certificate it is and until when it is valid; the field takes the thumbprint.
    $seen = @{}; $app.Certificates = @(Get-UiCertificates); $ui.CertificateThumbprint.ItemsSource = [object[]]@($app.Certificates | Where-Object { -not $seen[$_.Thumbprint] -and ($seen[$_.Thumbprint] = $true) })
    foreach ($k in 'Organization', 'TenantId', 'ClientId', 'CertificateThumbprint', 'LogPath') { $ui[$k].Text = "$($app.Config[$k])" }
    $app.Filling = $false; Update-UiCertHint
}
function Update-UiConnectionHint {
    # Says at the fields what does not look right; saving stays possible.
    $ui.ConnectionHint.Text = @(Test-GalConnectionFormat @{ TenantId = $app.Config.TenantId; ClientId = $app.Config.ClientId; CertificateThumbprint = $app.Config.CertificateThumbprint; Organization = $app.Config.Organization }) -join ' '
}
function Update-UiCertHint {
    Update-UiConnectionHint
    $t = "$($ui.CertificateThumbprint.Text)".Trim(); $c = @($app.Certificates | Where-Object Thumbprint -EQ $t)
    $ui.CertHint.Text = if ($c.Count) { $c[0].Text } elseif ($t) { 'Not found on this computer.' } else { 'Choose a certificate of this computer or paste the thumbprint.' }
}

function Show-UiAll { Update-UiLists; Show-UiConnection; Show-UiGroup; Show-UiProfile }
function Confirm-Ui([string]$Text, [string]$Buttons = 'YesNo') {
    if ($app.Ask) { return & $app.Ask $Text $Buttons }      # tests answer here
    "$([Windows.MessageBox]::Show($ui.Window, $Text, 'GalContactSync', $Buttons, 'Question'))"
}
#endregion

#region ------------------------------------------------------------ actions
function Get-UiGroupNameProblem($Group, [string]$New) {
    if (-not $New) { 'A group needs a name.' }
    elseif (@($app.Config.Groups | Where-Object { $_ -ne $Group -and $_.Name -eq $New }).Count) { "There is already a group '$New'." }
}

function ConvertTo-UiMessage([string]$Message) {
    # The check speaks in the names of the file; the window shows what the user sees on the pages.
    $m = $Message
    foreach ($pair in @(
            @("^Profile '(.*?)': setting 'Recipients' is missing\.", "Assignment '`$1': choose at least one group under ""These people get contacts""."),
            @("^Profile '(.*?)': setting 'Contacts' is missing\.", "Assignment '`$1': choose at least one group under ""These people are the contacts""."),
            @("^Profile '.*?': setting 'Name' is missing\.", 'An assignment has no name.'),
            @("^Profile '(.*?)'", "Assignment '`$1'"),
            @("TargetFolder: Path is required when Below is 'Mailbox'\.", '"Next to Contacts" needs a folder name.'),
            @('set All, Members, MembersOf, AddressLists or Rules\.', 'choose "Everybody" or fill in at least one of "By rule", "Fixed people", "Members of mail groups", "Address lists".'),
            @(", Rules: setting '(.*?)' is missing\.", ': a rule has the field $1 without a value. Enter a value or remove the row.'),
            @("^Configuration: setting 'Organization' is missing\.", 'Page Connection: the field "Tenant" is empty.'),
            @("^Configuration: setting 'TenantId' is missing\.", 'Page Connection: the field "Tenant ID" is empty.'),
            @("^Configuration: setting 'ClientId' is missing\.", 'Page Connection: the field "Application (client) ID" is empty.'),
            @("^Configuration: setting 'CertificateThumbprint' is missing\.", 'Page Connection: no certificate is chosen.'),
            @(', MembersOf: ', ', Members of mail groups: '),
            @("^LogPath '(.*?)' must be", "Log folder '`$1' must be"))) { $m = $m -replace $pair[0], $pair[1] }
    $m
}

function Copy-UiState([string]$From, [string]$To) {
    # The log folder also holds the list of mailboxes that were served; without it a run cannot clean up after former recipients.
    $file = 'served-mailboxes.json'; $old = Join-Path $From $file; $new = Join-Path $To $file
    if ($From -eq $To -or -not (Test-Path -LiteralPath $old) -or (Test-Path -LiteralPath $new)) { return $false }
    $null = New-Item -ItemType Directory -Path $To -Force; Copy-Item -LiteralPath $old -Destination $new; $true
}

function Save-Ui {
    if ($app.Unreadable) { Set-UiStatus "Not saved. $ConfigPath cannot be read ($($app.LoadProblem)). Correct the file or move it away, then open the window again." Error; return $false }
    # A name the window refused is still in the field; saving would keep the old name without saying so.
    $g = Get-UiGroup; $problem = if ($g) { Get-UiGroupNameProblem $g $ui.GroupName.Text.Trim() }
    if ($problem) { Set-UiStatus "Not saved. $problem" Error; return $false }
    try {
        $new = Get-UiConfigToSave; $null = Test-UiConfig $new
        $moved = Copy-UiState $app.SavedLogPath (Get-UiLogPath)
        Save-GalConfig $ConfigPath $new
        $app.SavedProfiles = @($app.Config.Profiles | ForEach-Object { $_.Name }); $app.SavedLogPath = Get-UiLogPath; $app.Dirty = $false; Show-UiProfile
        Set-UiStatus "Saved: $ConfigPath$(if ($moved) { '. The list of served mailboxes was copied to the new log folder.' })" Ok; return $true
    } catch { Set-UiStatus "Not saved. $(ConvertTo-UiMessage $_.Exception.Message)" Error; return $false }
}

function Set-UiBusy([bool]$Busy) { foreach ($b in 'Load', 'Preview', 'Run', 'Save', 'ProfileDelete', 'Register', 'AllMailboxes', 'ScheduleSave', 'ScheduleRemove', 'Elevate') { $ui[$b].IsEnabled = -not $Busy }; if (-not $Busy) { $ui.ProfileDelete.IsEnabled = [bool](Get-UiProfile); Update-UiScheduleButtons } }

$timer = [Windows.Threading.DispatcherTimer]::new(); $timer.Interval = [timespan]::FromMilliseconds(400)
$timer.Add_Tick({ Update-UiJob })

function Start-UiShell([string]$Title, [string]$Text, [scriptblock]$Script, [object[]]$With, [scriptblock]$Done, [scriptblock]$Failed, [switch]$Keep) {
    # Work in the background; the window stays usable. Keep: the window must not be closed meanwhile.
    $ps = [PowerShell]::Create(); $null = $ps.AddScript($Script); foreach ($a in $With) { $null = $ps.AddArgument($a) }
    $app.Job = @{ Kind = 'Shell'; Shell = $ps; Handle = $ps.BeginInvoke(); Title = $Title; Done = $Done; Failed = $Failed; Keep = [bool]$Keep }
    Set-UiBusy $true; Set-UiStatus $Text; $timer.Start()
}

function Start-UiLoad {
    foreach ($k in 'Organization', 'TenantId', 'ClientId', 'CertificateThumbprint') { if (-not "$($app.Config[$k])") { $ui.Tabs.SelectedItem = $ui.TabConnection; Set-UiStatus 'Please fill in all fields of the connection.' Error; return } }
    Start-UiShell 'Loading' 'Loading people from Exchange Online ...' {
            param($Functions, $Config, $MailGroups)
            $ErrorActionPreference = 'Stop'; . $Functions
            Import-Module ExchangeOnlineManagement -MinimumVersion 3.6.0
            Connect-GalExchange $Config
            try {
                $fields = @('DisplayName', 'PrimarySmtpAddress', 'EmailAddresses', 'ExternalDirectoryObjectId', 'RecipientTypeDetails', 'HiddenFromAddressListsEnabled', 'AddressListMembership') + @($script:GalRuleFields.Values)
                $people = @(Get-Recipient -ResultSize Unlimited -WarningAction SilentlyContinue | Select-Object $fields)
            } finally { Disconnect-ExchangeOnline -Confirm:$false }
            $script:GalContext = @{ TenantId = $Config.TenantId; ClientId = $Config.ClientId; Thumbprint = $Config.CertificateThumbprint; Token = $null; Throttled = 0 }
            $ids = @{}; $problems = @()
            foreach ($m in $MailGroups) { try { $ids[$m] = Get-GalGroupMembers $m } catch { $problems += $_.Exception.Message } }
            [pscustomobject]@{ People = $people; Ids = $ids; Problems = $problems }
        } @((Join-Path $PSScriptRoot 'GalSync-Functions.ps1'), @{ TenantId = $app.Config.TenantId; ClientId = $app.Config.ClientId; CertificateThumbprint = $app.Config.CertificateThumbprint; Organization = $app.Config.Organization }, [string[]]@($app.Config.Groups | ForEach-Object { $_.MembersOf } | Sort-Object -Unique)) { param($r) Complete-UiLoad $r }
}

function Complete-UiLoad($Result) {
    $app.Directory = @($Result.People); $app.MemberIds = $Result.Ids
    Show-UiGroup; Show-UiProfile
    if ($Result.Problems.Count) { Set-UiStatus "$($app.Directory.Count) recipients loaded. $($Result.Problems -join ' ')" Error } else { Set-UiStatus "$($app.Directory.Count) recipients loaded." Ok }
}

function Start-UiSync([string]$Title, [string[]]$More, [string]$Path, [scriptblock]$Done) {
    $out = [IO.Path]::GetTempFileName(); $err = [IO.Path]::GetTempFileName()
    $list = @('-NoProfile', '-NonInteractive', '-File', "`"$(Join-Path $PSScriptRoot 'Sync-GalContacts.ps1')`"", '-ConfigPath', "`"$Path`"") + $More
    $p = Start-Process -FilePath (Get-Process -Id $PID).Path -ArgumentList $list -NoNewWindow -PassThru -RedirectStandardOutput $out -RedirectStandardError $err
    $null = $p.Handle      # otherwise ExitCode stays empty
    $app.Job = @{ Kind = 'Sync'; Process = $p; Out = $out; Err = $err; Title = $Title; Temp = $(if ($Path -ne $ConfigPath) { $Path }); Done = $Done }
    $ui.Tabs.SelectedItem = $ui.TabResult; $ui.ResultTitle.Text = "$Title is running ..."; $ui.Output.Text = ''; Set-UiBusy $true; Set-UiStatus "$Title is running ..."; $timer.Start()
}

function Read-UiFile([string]$Path) {
    $s = [IO.FileStream]::new($Path, 'Open', 'Read', 'ReadWrite'); try { [IO.StreamReader]::new($s).ReadToEnd() -replace "`e\[[\d;]*m" } finally { $s.Dispose() }
}

function Update-UiJob {
    $j = $app.Job; if (-not $j) { $timer.Stop(); return }
    if ($j.Kind -eq 'Shell') {
        if (-not $j.Handle.IsCompleted) { return }
        $timer.Stop(); $app.Job = $null; Set-UiBusy $false
        try { $r = @($j.Shell.EndInvoke($j.Handle)); & $j.Done $(if ($r.Count) { $r[-1] }) } catch { if ($j.Failed) { & $j.Failed }; Set-UiStatus "$($j.Title) failed. $($_.Exception.InnerException.Message ?? $_.Exception.Message)" Error } finally { $j.Shell.Dispose() }
        return
    }
    $ended = $j.Process.HasExited; $text = Read-UiFile $j.Out
    if ($text -ne $ui.Output.Text) { $ui.Output.Text = $text; $ui.Output.ScrollToEnd() }
    if (-not $ended) { return }
    $timer.Stop(); $app.Job = $null; $code = $j.Process.ExitCode; $e = Read-UiFile $j.Err
    if ($e.Trim()) { $ui.Output.Text += "`r`n$e" }
    Remove-Item $j.Out, $j.Err -ErrorAction SilentlyContinue; if ($j.Temp) { Remove-Item $j.Temp -ErrorAction SilentlyContinue }
    Set-UiBusy $false
    $say = switch ($code) { 0 { "$($j.Title) finished without errors." } 2 { "$($j.Title) finished. The safety brake prevented deletions, see below." } default { "$($j.Title) finished with errors, see below." } }
    $ui.ResultTitle.Text = $say; Set-UiStatus $say $(if ($code) { 'Error' } else { 'Ok' })
    if ($j.Done) { & $j.Done $code }
    Update-UiRuns
}

# ---- app registration: code, sign-in, question, then the changes
function Start-UiRegister {
    $ui.RegisterCancel.Visibility = 'Visible'
    Start-UiShell 'Registration' 'Requesting a code ...' { param($Files) $ErrorActionPreference = 'Stop'; foreach ($f in $Files) { . $f }; Start-GalSignIn } @(, (Get-UiSetupFiles)) { param($c) Wait-UiRegister $c } { Stop-UiRegister }
}
function Get-UiSetupFiles { foreach ($f in 'GalSync-Functions.ps1', 'GalSync-Setup.ps1') { Join-Path $PSScriptRoot $f } }
function Wait-UiRegister($Code) {
    $ui.CodeText.Text = "Sign in as administrator on $($Code.verification_uri) with this code:"; $ui.Code.Text = $Code.user_code; $app.CodeUri = $Code.verification_uri; $ui.CodePanel.Visibility = 'Visible'
    Start-UiShell 'Registration' 'Waiting for the sign-in ...' {
        param($Files, $Code, $ClientId) $ErrorActionPreference = 'Stop'; foreach ($f in $Files) { . $f }
        $t = Wait-GalSignIn $Code; [pscustomobject]@{ Token = $t; Plan = Get-GalSetupPlan $t $ClientId }
    } @((Get-UiSetupFiles), $Code, "$($app.Config.ClientId)") { param($r) Confirm-UiRegister $r } { Stop-UiRegister }
}
function Confirm-UiRegister($Result) {
    Stop-UiRegister; $p = $Result.Plan; $all = [bool]$ui.AllMailboxes.IsChecked
    $text = "Tenant: $($p.TenantName) ($($p.Organization))`n`n$(if ($p.App) { "The app '$($p.App.displayName)' exists and is completed." } else { "The app 'GalContactSync' is created." })`n`nIt may read all users, contacts and groups$(if ($all) { ' and write contacts in all mailboxes' }). It gets the role Global Reader. The certificate stays on this computer.`n`nContinue?"
    if ($app.Config.TenantId -and $p.TenantId -ne $app.Config.TenantId) { $text = "ATTENTION: this is not the tenant entered below.`n`n$text" }
    if ((Confirm-Ui $text) -ne 'Yes') { Set-UiStatus 'Nothing was changed.'; return }
    Start-UiShell 'Registration' 'Registering the app. This takes up to a minute ...' {
        param($Files, $Token, $Plan, $Thumbprint, $All) $ErrorActionPreference = 'Stop'; foreach ($f in $Files) { . $f }
        Register-GalApp $Token $Plan (Get-GalSetupCertificate $Thumbprint) -AllMailboxes $All
    } @((Get-UiSetupFiles), $Result.Token, $p, "$($app.Config.CertificateThumbprint)", $all) { param($r) Complete-UiRegister $r } -Keep
}
function Complete-UiRegister($Result) {
    Show-UiConnection       # the new certificate belongs in the list
    foreach ($k in 'Organization', 'TenantId', 'ClientId') { $ui[$k].Text = $Result.$k }
    $ui.CertificateThumbprint.Text = $Result.Thumbprint
    $what = if ($Result.Done.Count) { "Done: $($Result.Done -join ', ')." } else { 'Everything was already in place.' }
    $ui.RegisterHint.Text = "$what $($Result.Note)".Trim(); Set-UiStatus 'The app is registered. Wait a few minutes, then use "Load people". Not saved yet.' Ok
}
function Stop-UiRegister { $ui.CodePanel.Visibility = 'Collapsed'; $ui.RegisterCancel.Visibility = 'Collapsed'; $ui.Code.Text = '' }
function Undo-UiRegister {
    $j = $app.Job; if (-not $j -or $j.Keep) { return }
    $timer.Stop(); $app.Job = $null; $null = $j.Shell.BeginStop($null, $null); Stop-UiRegister; Set-UiBusy $false; Set-UiStatus 'Cancelled. Nothing was changed.'
}

# ---- schedule and runs
function Update-UiScheduleButtons {
    foreach ($b in 'ScheduleSave', 'ScheduleTime', 'ScheduleAccount') { $ui[$b].IsEnabled = $app.Admin }
    $ui.ScheduleRemove.IsEnabled = $app.Admin -and [bool]$app.Schedule; $ui.Elevate.Visibility = if ($app.Admin) { 'Collapsed' } else { 'Visible' }
}
function Show-UiSchedule {
    $s = $app.Schedule = Get-GalSchedule; $ui.ScheduleSave.Content = if ($s) { 'Change schedule' } else { 'Create schedule' }
    if ($s) {
        $ui.ScheduleTime.Text = $s.Time; $ui.ScheduleAccount.Text = $s.Account
        $ui.ScheduleText.Text = if (-not $s.Enabled) { 'The scheduled task is disabled.' } elseif ($s.Running) { 'The scheduled task is running now.' } else { "Runs every day at $($s.Time) as $($s.Account). Next run: $(if ($s.NextRun) { $s.NextRun.ToString('yyyy-MM-dd HH:mm') } else { 'not planned' })." }
        $ui.ScheduleHint.Text = if ($s.ConfigPath -and $s.ConfigPath -ne [IO.Path]::GetFullPath($ConfigPath)) { "Attention: the task uses another configuration, $($s.ConfigPath)" }
        elseif ($s.LastRun) { "Last run: $($s.LastRun.ToString('yyyy-MM-dd HH:mm')), $($s.LastResult)." } else { 'It has not run yet.' }
    } elseif ($app.Admin) { $ui.ScheduleText.Text = 'There is no schedule yet.'; $ui.ScheduleHint.Text = 'The scheduled task starts all assignments once a day, also when nobody is signed in. SYSTEM or a gMSA, no password.' }
    else { $ui.ScheduleText.Text = 'The schedule is only visible to administrators.'; $ui.ScheduleHint.Text = 'Restart the window as administrator to see, create or change it. The runs below are shown anyway.' }
    if (-not $app.Job) { Update-UiScheduleButtons }
}
function Update-UiRuns {
    $path = Get-UiLogPath
    $was = if ($ui.RunList.SelectedIndex -ge 0) { $app.Runs[$ui.RunList.SelectedIndex].Name }
    # With a filter more files are read, so the list stays as long as without.
    $filtered = $ui.RunsScheduled.IsChecked -or $ui.RunsNoPreview.IsChecked
    $app.Runs = @(Get-GalRuns $path -First $(if ($filtered) { 240 } else { 60 }) | Where-Object { (-not $ui.RunsScheduled.IsChecked -or $_.Kind -eq 'Scheduled') -and (-not $ui.RunsNoPreview.IsChecked -or $_.Kind -ne 'Preview') } | Select-Object -First 60)
    $kinds = @{ Scheduled = 'scheduled'; Manual = 'started by hand'; Preview = 'preview, nothing written'; Removal = 'contacts removed'; Unknown = 'older version' }
    $marks = @{ OK = 'OK'; Errors = 'ERRORS'; Blocked = 'BLOCKED'; Aborted = 'STOPPED'; Running = 'RUNNING'; Interrupted = 'INTERRUPTED' }
    $ui.RunList.ItemsSource = [object[]]@($app.Runs | ForEach-Object { New-UiRow "$($_.Started.ToString('yyyy-MM-dd HH:mm'))  $($marks[$_.State])" "$($kinds[$_.Kind]). $($_.Text)" })
    $i = [Array]::IndexOf([string[]]@($app.Runs | ForEach-Object Name), "$was"); $ui.RunList.SelectedIndex = if ($app.Runs.Count) { [Math]::Max(0, $i) } else { -1 }
    Show-UiRun
}
function Show-UiRun {
    $r = if ($ui.RunList.SelectedIndex -ge 0) { $app.Runs[$ui.RunList.SelectedIndex] }
    # Problems first
    # Assigned as an array: a run with a single mailbox must stay a list.
    [object[]]$rows = if ($r) { @($r.Rows | Sort-Object { $_.Status -eq 'OK' }, Mailbox) } else { @() }
    $ui.RunRows.ItemsSource = $rows
    $blocked = $r -and @($rows | Where-Object Status -EQ 'BLOCKED').Count
    $ui.RunHint.Text = if ($blocked) { "The safety brake held deletions back. Check with Preview who is missing. If the decrease is correct, run once in PowerShell: .\Sync-GalContacts.ps1 -ConfigPath ""$ConfigPath"" -AllowMassDelete" } else { '' }
    $ui.RunHint.Visibility = if ($blocked) { 'Visible' } else { 'Collapsed' }
    $ui.RunText.Text = if ($r) { $r.Text } elseif ($ui.RunsScheduled.IsChecked) { 'No scheduled run yet.' } else { 'No runs yet.' }
}
function Set-UiSchedule([switch]$Remove) {
    $a = @{ ConfigPath = $ConfigPath }
    if ($Remove) { if ((Confirm-Ui 'Remove the scheduled task? The contacts in the mailboxes stay, but are no longer updated.') -ne 'Yes') { return }; $a.Remove = $true }
    else {
        $a.Time = $ui.ScheduleTime.Text.Trim(); $a.Account = $ui.ScheduleAccount.Text.Trim()
        if ($a.Time -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') { Set-UiStatus 'Please enter the time as hours and minutes, for example 02:00.' Error; return }
        if (-not $a.Account) { Set-UiStatus 'Please enter SYSTEM or a gMSA.' Error; return }
        if (($app.Dirty -or -not (Test-Path -LiteralPath $ConfigPath)) -and -not (Save-Ui)) { return }
    }
    Start-UiTask $a
}
function Start-UiTask([hashtable]$Arguments) {
    Start-UiShell 'Changing the schedule' 'Changing the schedule ...' { param($Script, $With) $ErrorActionPreference = 'Stop'; & $Script @With } @((Join-Path $PSScriptRoot 'Install-GalSyncTask.ps1'), $Arguments) { param($r) Show-UiSchedule; Set-UiStatus "$r" Ok } -Keep
}
function Restart-UiElevated {
    if ($app.Dirty) { Set-UiStatus 'Please save your changes first.' Error; return }
    try { Start-Process -FilePath (Get-Process -Id $PID).Path -Verb RunAs -ArgumentList "-NoProfile -STA -File `"$(Join-Path $PSScriptRoot 'GalContactSync-UI.ps1')`" -ConfigPath `"$([IO.Path]::GetFullPath($ConfigPath))`""; $ui.Window.Close() }
    catch { Set-UiStatus 'The restart as administrator was not allowed.' Error }
}

function Start-UiPreview {
    # Also shows changes that are not saved yet
    if ($app.Unreadable) { Set-UiStatus "No preview. $ConfigPath cannot be read ($($app.LoadProblem)). Correct the file or move it away, then open the window again." Error; return }
    $tmp = Join-Path ([IO.Path]::GetTempPath()) "galsync-preview-$([guid]::NewGuid()).psd1"
    try { Save-GalConfig $tmp (Get-UiConfigToSave) } catch { Set-UiStatus (ConvertTo-UiMessage $_.Exception.Message) Error; return }
    Start-UiSync 'Preview' @('-WhatIf') $tmp
}

function Start-UiRun {
    if ((Confirm-Ui "Write the contacts of all assignments to the mailboxes now?`n`nUse Preview first to see what would change.") -ne 'Yes') { return }
    if ($app.Dirty -and -not (Save-Ui)) { return }
    Start-UiSync 'Run' @() $ConfigPath
}

function Remove-UiProfile {
    $p = Get-UiProfile; if (-not $p) { return }
    if ($p.Name -in $app.SavedProfiles) {
        $a = Confirm-Ui "Delete the assignment '$($p.Name)'.`n`nAlso remove its contacts from the mailboxes?`n`nYes: remove the contacts now, then delete the assignment`nNo: only delete the assignment, the contacts stay" 'YesNoCancel'
        if ($a -notin 'Yes', 'No') { return }
        if ($a -eq 'Yes') {
            if ($app.Dirty) { Set-UiStatus 'Please save your changes first.' Error; return }
            $app.Deleting = $p.Name
            Start-UiSync 'Removing the contacts' @('-RemoveProfile', "`"$($p.Name)`"") $ConfigPath { param($Code) if ($Code -eq 0) { Remove-UiProfileEntry $app.Deleting; if (Save-Ui) { Set-UiStatus "Contacts removed, assignment '$($app.Deleting)' deleted and saved: $ConfigPath" Ok } } }
            return
        }
    }
    Remove-UiProfileEntry $p.Name
}
function Remove-UiProfileEntry([string]$Name) {
    $app.Config.Profiles = @($app.Config.Profiles | Where-Object { $_.Name -ne $Name }); $app.Dirty = $true
    Update-UiLists; Show-UiProfile; Set-UiStatus "Assignment '$Name' deleted. Not saved yet."
}

function New-UiName([string]$Base, [string[]]$Used) { $n = $Base; $i = 1; while ($n -in $Used) { $n = "$Base $((++$i))" }; $n }
function Add-UiMember([string]$Address) {
    $g = Get-UiGroup; $a = $Address.Trim(); if (-not $g -or -not $a) { return }
    if ($a -notmatch '^[^@\s]+@[^@\s]+$') { Set-UiStatus "'$a' is not an address like anna@contoso.com.$(if ($null -eq $app.Directory) { ' Names can be searched after "Load people".' } else { ' Pick a person from the list or enter the address.' })" Error; return }
    if ($a -notin $g.Members) { $g.Members = @($g.Members) + $a; Set-UiDirty }
    $app.Filling = $true; $ui.MemberSearch.IsDropDownOpen = $false; $ui.MemberSearch.ItemsSource = $null; $ui.MemberSearch.Text = ''; $app.Filling = $false
    Show-UiMembers; Update-UiLists; Update-UiGroupPeople
}
#endregion

#region ------------------------------------------------------------ events
$ui.ProfileList.Add_SelectionChanged({ if (-not $app.Filling) { Show-UiProfile } })
$ui.GroupList.Add_SelectionChanged({ if (-not $app.Filling) { Show-UiGroup } })
$ui.Tabs.Add_SelectionChanged({ param($s, $e) if ($e.OriginalSource -eq $ui.Tabs -and $ui.Tabs.SelectedItem -eq $ui.TabProfiles) { Show-UiProfile } elseif ($e.OriginalSource -eq $ui.Tabs -and $ui.Tabs.SelectedItem -eq $ui.TabRuns) { Show-UiSchedule; Update-UiRuns } })
$ui.ProfileAdd.Add_Click({
        $n = New-UiName 'Company contacts' @($app.Config.Profiles | ForEach-Object { $_.Name })
        $app.Config.Profiles = @($app.Config.Profiles) + @([ordered]@{ Name = $n; Recipients = @(); Contacts = @(); TargetFolder = [ordered]@{ Below = 'Contacts'; Path = 'Company contacts' }; DeleteMissing = $true; Photos = $false })
        Set-UiDirty; Update-UiLists; $ui.ProfileList.SelectedIndex = $app.Config.Profiles.Count - 1; Show-UiProfile
    })
$ui.ProfileDelete.Add_Click({ Remove-UiProfile })
$ui.ProfileName.Add_TextChanged({ $p = Get-UiProfile; if (-not $app.Filling -and $p) { $p.Name = $ui.ProfileName.Text.Trim(); Set-UiDirty; Update-UiLists } })
$ui.FolderBelow.Add_SelectionChanged({ $p = Get-UiProfile; if (-not $app.Filling -and $p) { $p.TargetFolder = [ordered]@{ Below = $ui.FolderBelow.SelectedItem.Tag; Path = $ui.FolderPath.Text.Trim() }; Set-UiDirty; Update-UiSentence } })
$ui.FolderPath.Add_TextChanged({ $p = Get-UiProfile; if (-not $app.Filling -and $p) { $p.TargetFolder = [ordered]@{ Below = $ui.FolderBelow.SelectedItem.Tag; Path = $ui.FolderPath.Text.Trim() }; Set-UiDirty; Update-UiSentence } })
$ui.DeleteMissing.Add_Click({ (Get-UiProfile).DeleteMissing = [bool]$ui.DeleteMissing.IsChecked; Set-UiDirty })
$ui.Photos.Add_Click({ (Get-UiProfile).Photos = [bool]$ui.Photos.IsChecked; Set-UiDirty })
$ui.Category.Add_TextChanged({ $p = Get-UiProfile; if (-not $app.Filling -and $p) { $p.Category = $ui.Category.Text.Trim(); Set-UiDirty } })

$ui.GroupAdd.Add_Click({
        $n = New-UiName 'New group' @($app.Config.Groups | ForEach-Object { $_.Name })
        $app.Config.Groups = @($app.Config.Groups) + @([ordered]@{ Name = $n; All = $false; Rules = @([ordered]@{ Company = '' }); Members = @(); MembersOf = @(); AddressLists = @(); Exclude = @() })
        Set-UiDirty; Update-UiLists; $ui.GroupList.SelectedIndex = $app.Config.Groups.Count - 1; Show-UiGroup; $null = $ui.GroupName.Focus(); $ui.GroupName.SelectAll()
    })
$ui.GroupDelete.Add_Click({
        $g = Get-UiGroup; $used = @($app.Config.Profiles | Where-Object { $g.Name -in $_.Recipients -or $g.Name -in $_.Contacts } | ForEach-Object { $_.Name })
        if ($used.Count) { Set-UiStatus "'$($g.Name)' is used by: $($used -join ', '). Remove it there first." Error; return }
        $app.Config.Groups = @($app.Config.Groups | Where-Object { $_ -ne $g }); Set-UiDirty; Update-UiLists; Show-UiGroup
    })
$ui.GroupName.Add_TextChanged({
        $g = Get-UiGroup; $new = $ui.GroupName.Text.Trim(); if ($app.Filling -or -not $g -or $new -ceq $g.Name) { return }
        $problem = Get-UiGroupNameProblem $g $new; if ($problem) { Set-UiStatus $problem Error; return }
        # Assignments refer to the name
        foreach ($p in $app.Config.Profiles) { foreach ($s in 'Recipients', 'Contacts') { $p[$s] = @($p[$s] | ForEach-Object { if ($_ -eq $g.Name) { $new } else { $_ } }) } }
        $g.Name = $new; Set-UiDirty; Update-UiLists
    })
$ui.GroupAll.Add_Click({ $g = Get-UiGroup; $g.All = [bool]$ui.GroupAll.IsChecked; $ui.GroupParts.Visibility = if ($g.All) { 'Collapsed' } else { 'Visible' }; Set-UiDirty; Update-UiLists; Update-UiGroupPeople })
$ui.RuleAdd.Add_Click({ $g = Get-UiGroup; $g.Rules = @($g.Rules) + @([ordered]@{ Company = '' }); Set-UiDirty; Show-UiRules; Update-UiLists })
foreach ($pair in @('GroupMembersOf', 'MembersOf'), @('GroupLists', 'AddressLists'), @('GroupExclude', 'Exclude')) {
    $ui[$pair[0]].Tag = $pair[1]
    $ui[$pair[0]].Add_TextChanged({ $g = Get-UiGroup; if (-not $app.Filling -and $g) { $g[$this.Tag] = @($this.Text -split '[\r\n;]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ }); Set-UiDirty; Update-UiLists; Update-UiGroupPeople } })
}
$ui.MemberSearch.AddHandler([Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent, [Windows.Controls.TextChangedEventHandler] {
        if ($app.Filling -or $null -eq $app.Directory -or $ui.MemberSearch.SelectedItem) { return }
        $t = $ui.MemberSearch.Text.Trim(); if ($t.Length -lt 2) { $ui.MemberSearch.IsDropDownOpen = $false; return }
        $hits = @($app.Directory | Where-Object { "$($_.DisplayName)".Contains($t, 'OrdinalIgnoreCase') -or "$($_.PrimarySmtpAddress)".Contains($t, 'OrdinalIgnoreCase') } | Select-Object -First 15 | ForEach-Object { "$($_.DisplayName) <$($_.PrimarySmtpAddress)>" })
        $app.Filling = $true; $ui.MemberSearch.ItemsSource = [string[]]$hits; $ui.MemberSearch.IsDropDownOpen = $hits.Count -gt 0 -and $ui.Window.IsVisible; $app.Filling = $false
    })
$ui.MemberSearch.Add_DropDownClosed({ if ("$($ui.MemberSearch.SelectedItem)" -match '<([^>]+)>$') { Add-UiMember $Matches[1] } })
$ui.MemberSearch.Add_KeyDown({ param($s, $e) if ($e.Key -eq 'Return') { if ("$($ui.MemberSearch.Text)" -match '<([^>]+)>$') { Add-UiMember $Matches[1] } else { Add-UiMember $ui.MemberSearch.Text } } })

# An empty log folder is not written to the file; the run then uses its standard folder.
$ui.LogPath.Add_TextChanged({ if (-not $app.Filling) { $t = $ui.LogPath.Text.Trim(); if ($t) { $app.Config.LogPath = $t } else { $app.Config.Remove('LogPath') }; Set-UiDirty } })
$ui.LogPath.Add_LostFocus({ Update-UiRuns })
foreach ($k in 'Organization', 'TenantId', 'ClientId') { $ui[$k].Tag = $k; $ui[$k].Add_TextChanged({ if (-not $app.Filling) { $app.Config[$this.Tag] = $this.Text.Trim(); Set-UiDirty; Update-UiConnectionHint } }) }
$comboText.AddValueChanged($ui.CertificateThumbprint, [EventHandler] { if (-not $app.Filling) { $app.Config.CertificateThumbprint = $ui.CertificateThumbprint.Text -replace '[^0-9A-Fa-f]'; Set-UiDirty; Update-UiCertHint } })
$ui.Register.Add_Click({ Start-UiRegister }); $ui.RegisterCancel.Add_Click({ Undo-UiRegister })
$ui.CodeOpen.Add_Click({ [Windows.Clipboard]::SetText($ui.Code.Text); Start-Process $app.CodeUri })
$ui.ScheduleAccount.ItemsSource = [string[]]@('SYSTEM'); $ui.ScheduleSave.Add_Click({ Set-UiSchedule }); $ui.ScheduleRemove.Add_Click({ Set-UiSchedule -Remove }); $ui.Elevate.Add_Click({ Restart-UiElevated })
$ui.RunsRefresh.Add_Click({ Show-UiSchedule; Update-UiRuns }); $ui.RunsScheduled.Add_Click({ Update-UiRuns }); $ui.RunsNoPreview.Add_Click({ Update-UiRuns }); $ui.RunList.Add_SelectionChanged({ Show-UiRun })
$ui.Load.Add_Click({ Start-UiLoad }); $ui.Save.Add_Click({ $null = Save-Ui }); $ui.Preview.Add_Click({ Start-UiPreview }); $ui.Run.Add_Click({ Start-UiRun })
$ui.Window.Add_Closing({
        param($s, $e)
        if ($app.Job -and ($app.Job.Kind -eq 'Sync' -or $app.Job.Keep)) { Set-UiStatus 'Please wait until this has finished.' Error; $e.Cancel = $true; return }
        if ($app.Dirty) { $a = Confirm-Ui 'Save your changes?' 'YesNoCancel'; if ($a -eq 'Cancel' -or ($a -eq 'Yes' -and -not (Save-Ui))) { $e.Cancel = $true } }
    })
#endregion

if (-not $app.Admin) { $ui.RegisterHint.Text = 'This window does not run as administrator. The certificate then goes into your user store, where the scheduled task cannot use it.' }
Read-UiConfig
$app.SavedLogPath = Get-UiLogPath
$ui.GroupList.SelectedIndex = -1; Show-UiAll
if ($app.Config.Groups.Count) { $ui.GroupList.SelectedIndex = 0 }
if ($app.Config.Profiles.Count) { $ui.ProfileList.SelectedIndex = 0 }
if (-not $app.Config.TenantId) { $ui.Tabs.SelectedItem = $ui.TabConnection; Set-UiStatus 'Start here: enter the connection and load the people.' }
elseif (-not $app.Config.Groups.Count) { $ui.Tabs.SelectedItem = $ui.TabGroups }
else { Set-UiStatus $ConfigPath }
if ($app.Unreadable) { Set-UiStatus "The file cannot be read, $($app.LoadProblem) The window is empty and does not save until the file is corrected or moved away." Error }
elseif ($app.LoadProblem -match 'unknown setting') { Set-UiStatus "The file has a setting this version does not know; the window shows the default instead. $($app.LoadProblem)" Error }
elseif ($app.LoadProblem) { Set-UiStatus "The file has a problem; the window may show a default instead of what the file says. $($app.LoadProblem)" Error }
if (-not $NoShow) { $null = $ui.Window.ShowDialog() }
