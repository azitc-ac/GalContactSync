# Richtet die repo-eigene pre-push-Sperre ein (wird vom globalen Hook zuerst aufgerufen).
$root = Split-Path -Parent $PSScriptRoot
$ziel = Join-Path (git -C $root rev-parse --git-common-dir) 'hooks'
if (-not [IO.Path]::IsPathRooted($ziel)) { $ziel = Join-Path $root $ziel }
New-Item -ItemType Directory -Force $ziel | Out-Null
Copy-Item (Join-Path $PSScriptRoot 'hooks\pre-push') (Join-Path $ziel 'pre-push') -Force
"pre-push-Sperre eingerichtet: $ziel\pre-push"
