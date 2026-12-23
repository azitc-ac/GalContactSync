#Requires -Version 7.4
<#
.SYNOPSIS
    Prüfung vor jedem Push: Syntax, Encoding, README, Tests und Gegenproben.
    Bei Erfolg steht der geprüfte Commit in .vorab_ok; nur diesen lässt die Push-Sperre durch.
#>
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
Set-Location $root
if (git status --porcelain) { Write-Host 'Arbeitsbaum nicht sauber, erst committen.'; exit 2 }
$head = (git rev-parse HEAD).Trim()
$errors = [Collections.Generic.List[string]]::new()
function Step([string]$Name, [scriptblock]$Block) {
    try { & $Block; Write-Host "ok      $Name" } catch { $errors.Add($Name); Write-Host "FEHLER  ${Name}: $($_.Exception.Message)" }
}

Step 'Syntax und Encoding (UTF-8 mit BOM, LF)' {
    $files = @(git ls-files '*.ps1' '*.psd1')
    if ($files.Count -lt 5) { throw "nur $($files.Count) Dateien gefunden" }
    foreach ($f in $files) {
        $tokens = $null; $parseErrors = $null
        $null = [Management.Automation.Language.Parser]::ParseFile((Join-Path $root $f), [ref]$tokens, [ref]$parseErrors)
        if ($parseErrors) { throw "${f}: $($parseErrors[0].Message)" }
        $b = [IO.File]::ReadAllBytes((Join-Path $root $f))
        if ($b[0] -ne 0xEF -or $b[1] -ne 0xBB -or $b[2] -ne 0xBF) { throw "$f ohne BOM" }
        if ($b -contains 13) { throw "$f mit CRLF" }
    }
}

Step 'Jede Einstellung und jeder Parameter steht in der README' {
    $readme = Get-Content README.md -Raw
    $lib = Get-Content GalSync-Functions.ps1 -Raw
    $keys = @([regex]::Matches($lib, 'Assert-GalKeys \S+ @\(([^)]*)\)') | ForEach-Object { [regex]::Matches($_.Groups[1].Value, "'(\w+)'") } | ForEach-Object { $_.Groups[1].Value })
    if ($keys.Count -lt 20) { throw "nur $($keys.Count) Einstellungen erkannt, die Suche greift nicht" }
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $root 'Sync-GalContacts.ps1'), [ref]$null, [ref]$null)
    $params = @($ast.ParamBlock.Parameters | ForEach-Object { "-$($_.Name.VariablePath.UserPath)" })
    $missing = $keys + $params | Sort-Object -Unique | Where-Object { -not $readme.Contains("``$_``") }
    if ($missing) { throw "fehlt: $($missing -join ', ')" }
}

$pwsh = (Get-Process -Id $PID).Path
# Independent of each other, so they run at the same time
$runs = @(
    @{ Name = 'Tests'; Args = @('-File', 'tests/Test-GalSync.ps1') }
    @{ Name = 'Gegenproben'; Args = @('-File', 'tests/Test-GalSync.ps1', '-Mutate') }
    @{ Name = 'Einrichtung'; Args = @('-File', 'tests/Test-GalSetup.ps1') }
    @{ Name = 'Gegenproben Einrichtung'; Args = @('-File', 'tests/Test-GalSetup.ps1', '-Mutate') }
    @{ Name = 'Fenster'; Args = @('-STA', '-File', 'tests/Test-GalUi.ps1') }
    @{ Name = 'Gegenproben Fenster'; Args = @('-STA', '-File', 'tests/Test-GalUi.ps1', '-Mutate') }
)
$done = $runs | ForEach-Object -ThrottleLimit 4 -Parallel {
    Set-Location $using:root; $a = $_.Args
    $o = & $using:pwsh -NoProfile @a 2>&1
    [pscustomobject]@{ Name = $_.Name; Code = $LASTEXITCODE; Text = ($o | Select-Object -Last 40 | Out-String); Last = "$($o[-1])" }
}
foreach ($r in $runs) {
    Step $r.Name {
        $d = @($done | Where-Object Name -EQ $r.Name)
        if ($d.Count -ne 1 -or $d[0].Code) { throw $d.Text }
        Write-Host "  $($d[0].Last.Trim())"
    }
}

if ($errors.Count) { Remove-Item .vorab_ok -ErrorAction SilentlyContinue; Write-Host 'VORAB-PRÜFUNG ROT'; exit 1 }
Set-Content .vorab_ok $head -Encoding ascii
Write-Host "VORAB-PRÜFUNG GRÜN für $head"
