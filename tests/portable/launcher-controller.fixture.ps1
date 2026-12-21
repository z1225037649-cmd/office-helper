param([string]$Action)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=New-Object Text.UTF8Encoding($false)
[IO.File]::AppendAllText((Join-Path $PSScriptRoot '../calls.txt'),$Action)
$mode=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../mode.txt'))
if ($mode -eq 'success') { @{ok=$true;removed=$true}|ConvertTo-Json -Compress;exit 0 }
if ($mode -eq 'unknown') { @{ok=$false;error='OWNERSHIP_INVALID: fixture';ownershipKnown=$false;cleanupPending=$false}|ConvertTo-Json -Compress;exit 1 }
@{ok=$false;error='OWNERSHIP_CONFLICT: fixture';ownershipKnown=$true;cleanupPending=($mode -eq 'owned')}|ConvertTo-Json -Compress
exit 1
