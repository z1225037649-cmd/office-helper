param([string]$Action)
$ErrorActionPreference='Stop'
[Console]::OutputEncoding=New-Object Text.UTF8Encoding($false)
[IO.File]::AppendAllText((Join-Path $PSScriptRoot '../calls.txt'),$Action)
$mode=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../mode.txt'))
if ($mode -in @('prepare-invalid','prepare-crash')) {
  if ($Action -eq 'Inspect' -and -not [IO.File]::Exists((Join-Path $PSScriptRoot '../prepare-started.txt'))) {
    @{ok=$true;mounted=$false;ownershipKnown=$true;cleanupPending=$false}|ConvertTo-Json -Compress;exit 0
  }
  if ($Action -eq 'Prepare') {
    [IO.File]::WriteAllText((Join-Path $PSScriptRoot '../prepare-started.txt'),'1')
    if ($mode -eq 'prepare-invalid') { Write-Output '{invalid-json'; exit 0 }
    exit 17
  }
  if ($Action -eq 'Inspect') {
    @{ok=$true;mounted=$true;ownershipKnown=$true;cleanupPending=$true}|ConvertTo-Json -Compress;exit 0
  }
  if ($Action -eq 'Remove') {
    @{ok=$true;removed=$true}|ConvertTo-Json -Compress;exit 0
  }
}
if ($mode -in @('success','local-pending')) { @{ok=$true;removed=$true}|ConvertTo-Json -Compress;exit 0 }
if ($mode -eq 'unknown') { @{ok=$false;error='OWNERSHIP_INVALID: fixture';ownershipKnown=$false;cleanupPending=$false}|ConvertTo-Json -Compress;exit 1 }
@{ok=$false;error='OWNERSHIP_CONFLICT: fixture';ownershipKnown=$true;cleanupPending=($mode -eq 'owned')}|ConvertTo-Json -Compress
exit 1
