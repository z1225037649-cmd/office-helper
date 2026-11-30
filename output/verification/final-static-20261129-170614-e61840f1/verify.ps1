$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../..'))
Set-Location -LiteralPath $root
$startedAt = (Get-Date).ToString('o')
$commands = [Collections.Generic.List[object]]::new()
$invocations = [Collections.Generic.List[object]]::new()

function Save-Json($value, [string]$name) {
  $value | ConvertTo-Json -Depth 30 | Set-Content -LiteralPath (Join-Path $PSScriptRoot $name) -Encoding UTF8
}

function Invoke-LoggedCommand([string]$executable, [string[]]$arguments, [string]$logName) {
  $previousPreference = $ErrorActionPreference
  try {
    # Windows PowerShell 5.1 wraps native stderr as NativeCommandError.
    # Preserve all output and record the actual process exit code without
    # aborting the remaining read-only checks on a formatting warning.
    $ErrorActionPreference = 'Continue'
    & $executable @arguments *> (Join-Path $PSScriptRoot $logName)
    $nativeExit = $LASTEXITCODE
  } finally {
    $ErrorActionPreference = $previousPreference
  }
  $invocations.Add([pscustomobject]@{executable = $executable; arguments = @($arguments); workingDirectory = $root; log = $logName; exitCode = $nativeExit})
  Save-Json ($invocations.ToArray()) 'command-invocations.json'
  return $nativeExit
}

function Get-Hashes($paths) {
  @($paths | Sort-Object -Unique | ForEach-Object {
    $absolute = [IO.Path]::GetFullPath((Join-Path $root $_))
    if (-not (Test-Path -LiteralPath $absolute -PathType Leaf)) {
      throw "Expected file missing: $_"
    }
    $item = Get-Item -LiteralPath $absolute
    [pscustomobject]@{
      path = $absolute.Substring($root.Length + 1).Replace('\', '/')
      bytes = $item.Length
      sha256 = (Get-FileHash -LiteralPath $absolute -Algorithm SHA256).Hash.ToLowerInvariant()
    }
  })
}

function Compare-Hashes($before, $after) {
  $left = @{}; $right = @{}
  foreach ($item in $before) { $left[$item.path] = $item }
  foreach ($item in $after) { $right[$item.path] = $item }
  @(@($left.Keys) + @($right.Keys) | Sort-Object -Unique | ForEach-Object {
    if (-not $left.ContainsKey($_)) {
      [pscustomobject]@{path = $_; kind = 'added'}
    } elseif (-not $right.ContainsKey($_)) {
      [pscustomobject]@{path = $_; kind = 'removed'}
    } elseif ($left[$_].sha256 -ne $right[$_].sha256 -or $left[$_].bytes -ne $right[$_].bytes) {
      [pscustomobject]@{path = $_; kind = 'changed'}
    }
  })
}

$sourceScope = @(
  'src', 'tests', 'scripts', 'manifests', 'public', 'portable',
  'package.json', 'package-lock.json', 'tsconfig.json', 'tsconfig.node.json',
  'tsconfig.app.json', 'vite.config.ts', 'vitest.config.ts',
  '.prettierignore', '.prettierrc.json'
)
$sourcePaths = @(& git -c core.quotepath=false ls-files --cached --others --exclude-standard -- @sourceScope | Sort-Object -Unique)
if ($LASTEXITCODE -ne 0 -or $sourcePaths.Count -eq 0) { throw 'Cannot enumerate source baseline.' }
$protectedPaths = @(
  Get-ChildItem -LiteralPath (Join-Path $root 'dist') -Recurse -File | ForEach-Object { $_.FullName.Substring($root.Length + 1) }
  Get-ChildItem -LiteralPath (Join-Path $root 'output/portable'), (Join-Path $root 'portable') -Recurse -File -Filter '*.zip' | ForEach-Object { $_.FullName.Substring($root.Length + 1) }
) | Sort-Object -Unique
$sourceBefore = Get-Hashes $sourcePaths
$protectedBefore = Get-Hashes $protectedPaths
Save-Json $sourceBefore 'source-hashes-before.json'
Save-Json $protectedBefore 'dist-and-package-hashes-before.json'
(& git status --short --untracked-files=all -- @sourceScope) | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'source-git-status-before.txt') -Encoding UTF8
Save-Json ([ordered]@{
  startedAt = $startedAt
  workingDirectory = $root
  node = (& node --version)
  npm = (& npm.cmd --version)
  powershell = $PSVersionTable.PSVersion.ToString()
  gitHead = (& git rev-parse HEAD)
  gitBranch = (& git branch --show-current)
  sourceFileCount = $sourceBefore.Count
  protectedDistAndPackageFileCount = $protectedBefore.Count
  restrictions = @('Static checks only', 'No production edits', 'No docs or old evidence edits', 'No build or packaging', 'No UI or service operations', 'No token values archived')
}) 'environment.json'

$testStart = Get-Date
$vitestPath = Join-Path $PSScriptRoot 'vitest.json'
$testExit = Invoke-LoggedCommand -executable 'npm.cmd' -arguments @('test', '--', '--reporter=default', '--reporter=json', "--outputFile=$vitestPath") -logName 'npm-test.log'
$commands.Add([pscustomobject]@{command = 'npm test -- --reporter=default --reporter=json --outputFile=<evidence-dir>/vitest.json'; log = 'npm-test.log'; exitCode = $testExit; startedAt = $testStart.ToString('o'); completedAt = (Get-Date).ToString('o')})
Save-Json ($commands.ToArray()) 'commands.json'

$typeStart = Get-Date
$typeExit = Invoke-LoggedCommand -executable 'npm.cmd' -arguments @('run', 'typecheck') -logName 'typecheck.log'
$commands.Add([pscustomobject]@{command = 'npm run typecheck'; log = 'typecheck.log'; exitCode = $typeExit; startedAt = $typeStart.ToString('o'); completedAt = (Get-Date).ToString('o')})
Save-Json ($commands.ToArray()) 'commands.json'

$scoped = @(
  'src/adapters/office/adapter.ts',
  'src/adapters/office/heading-ooxml.ts',
  'src/adapters/office/heading-ooxml.test.ts',
  'src/adapters/office/heading-ooxml.test-support.ts',
  'src/adapters/office/document-styles.test.ts',
  'src/core/contracts.ts',
  'src/core/runner.ts',
  'tests/unit/runner.test.ts',
  'src/adapters/wps/adapter.ts',
  'src/adapters/wps/document-styles.ts',
  'src/adapters/wps/document-styles.test.ts',
  'src/adapters/wps/bridge.ts',
  'src/adapters/wps/tasks.ts',
  'src/adapters/wps/tasks.test.ts',
  'src/adapters/wps/print-preview.ts',
  'src/adapters/wps/print-preview.test.ts',
  'src/dev/extended-check-session.ts',
  'src/dev/extended-check-spec.ts',
  'src/dev/extended-check.ts',
  'src/dev/extended-check-host.ts',
  'src/dev/extended-check-batch.ts',
  'src/dev/word-heading-check.ts',
  'src/dev/word-heading-check.test.ts',
  'tests/unit/extended-check.test.ts',
  'tests/unit/extended-check-batch.test.ts',
  'src/features/check-records/feature.ts',
  'src/features/sheet-batch/records.ts',
  'src/features/sheet-batch/records.test.ts',
  'src/features/sheet-batch/validate.ts',
  'src/features/sheet-batch/index.test.ts',
  'src/ui/SheetBatchTool.tsx',
  'src/ui/App.tsx',
  'vite.config.ts'
)
Save-Json $scoped 'scoped-files.json'
$prettierStart = Get-Date
$prettierExit = Invoke-LoggedCommand -executable (Join-Path $root 'node_modules/.bin/prettier.cmd') -arguments (@('--check') + $scoped) -logName 'scoped-prettier.log'
$commands.Add([pscustomobject]@{command = 'node_modules/.bin/prettier --check <files listed in scoped-files.json>'; log = 'scoped-prettier.log'; exitCode = $prettierExit; startedAt = $prettierStart.ToString('o'); completedAt = (Get-Date).ToString('o')})
Save-Json ($commands.ToArray()) 'commands.json'

$diffStart = Get-Date
$diffExit = Invoke-LoggedCommand -executable 'git' -arguments (@('diff', '--check', '--') + $scoped) -logName 'scoped-diff-check.log'
$commands.Add([pscustomobject]@{command = 'git diff --check -- <files listed in scoped-files.json>'; log = 'scoped-diff-check.log'; exitCode = $diffExit; startedAt = $diffStart.ToString('o'); completedAt = (Get-Date).ToString('o')})
Save-Json ($commands.ToArray()) 'commands.json'
$whitespace = @()
foreach ($file in $scoped) {
  $lines = [IO.File]::ReadAllLines((Join-Path $root $file))
  for ($line = 0; $line -lt $lines.Length; $line++) {
    if ($lines[$line] -match '[ \t]+$') { $whitespace += [pscustomobject]@{path = $file; line = $line + 1; kind = 'trailing-space-or-tab'} }
  }
  if ($lines.Length -gt 0 -and $lines[$lines.Length - 1] -eq '') {
    $whitespace += [pscustomobject]@{path = $file; line = $lines.Length; kind = 'extra-blank-line-at-eof'}
  }
}
Save-Json ([ordered]@{scope = $scoped; violations = @($whitespace); violationCount = $whitespace.Count; includesUntrackedFiles = $true; checks = @('trailing spaces or tabs on every physical line', 'extra blank line at EOF')}) 'scoped-whitespace-check.json'

$sourcePathsAfter = @(& git -c core.quotepath=false ls-files --cached --others --exclude-standard -- @sourceScope | Sort-Object -Unique)
$sourceAfter = Get-Hashes $sourcePathsAfter
$protectedPathsAfter = @(
  Get-ChildItem -LiteralPath (Join-Path $root 'dist') -Recurse -File | ForEach-Object { $_.FullName.Substring($root.Length + 1) }
  Get-ChildItem -LiteralPath (Join-Path $root 'output/portable'), (Join-Path $root 'portable') -Recurse -File -Filter '*.zip' | ForEach-Object { $_.FullName.Substring($root.Length + 1) }
) | Sort-Object -Unique
$protectedAfter = Get-Hashes $protectedPathsAfter
Save-Json $sourceAfter 'source-hashes-after.json'
Save-Json $protectedAfter 'dist-and-package-hashes-after.json'
(& git status --short --untracked-files=all -- @sourceScope) | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'source-git-status-after.txt') -Encoding UTF8
$sourceChanges = @(Compare-Hashes $sourceBefore $sourceAfter)
$protectedChanges = @(Compare-Hashes $protectedBefore $protectedAfter)
Save-Json ([ordered]@{sourceChanges = @($sourceChanges); protectedDistAndPackageChanges = @($protectedChanges)}) 'preservation-check.json'
Save-Json ($commands.ToArray()) 'commands.json'

$testSummary = $null
if (Test-Path -LiteralPath $vitestPath) {
  $vitest = Get-Content -LiteralPath $vitestPath -Raw -Encoding UTF8 | ConvertFrom-Json
  $files = @($vitest.testResults)
  $focused = @($files | Where-Object { $_.name -match 'heading-ooxml\.test\.ts$|adapters[/\\]office[/\\]document-styles\.test\.ts$|adapters[/\\]wps[/\\](tasks|print-preview|document-styles)\.test\.ts$|tests[/\\]unit[/\\](runner|extended-check|extended-check-batch)\.test\.ts$|word-heading-check\.test\.ts$|sheet-batch[/\\](records|index)\.test\.ts$' } | ForEach-Object {
    [pscustomobject]@{
      path = $_.name.Substring($root.Length + 1).Replace('\', '/')
      status = $_.status
      total = @($_.assertionResults).Count
      passed = @($_.assertionResults | Where-Object {$_.status -eq 'passed'}).Count
    }
  })
  $testSummary = [ordered]@{
    success = $vitest.success
    files = [ordered]@{total = $files.Count; passed = @($files | Where-Object {$_.status -eq 'passed'}).Count; failed = @($files | Where-Object {$_.status -eq 'failed'}).Count}
    tests = [ordered]@{total = $vitest.numTotalTests; passed = $vitest.numPassedTests; failed = $vitest.numFailedTests; pending = $vitest.numPendingTests; todo = $vitest.numTodoTests}
    focusedFiles = $focused
  }
}
$passed = $testExit -eq 0 -and $typeExit -eq 0 -and $prettierExit -eq 0 -and $diffExit -eq 0 -and $whitespace.Count -eq 0 -and $sourceChanges.Count -eq 0 -and $protectedChanges.Count -eq 0 -and $null -ne $testSummary -and $testSummary.success
$summary = [ordered]@{
  scope = 'Final static regression only; not native host acceptance or a release build.'
  startedAt = $startedAt
  completedAt = (Get-Date).ToString('o')
  overallPassed = $passed
  tests = $testSummary
  exitCodes = [ordered]@{npmTest = $testExit; typecheck = $typeExit; scopedPrettier = $prettierExit; scopedDiffCheck = $diffExit}
  scopedFileCount = $scoped.Count
  scopedWhitespaceViolations = $whitespace.Count
  sourceFilesChecked = $sourceBefore.Count
  sourceChanges = @($sourceChanges)
  protectedDistAndPackageFilesChecked = $protectedBefore.Count
  protectedDistAndPackageChanges = @($protectedChanges)
  productionEditedByThisRun = $false
  nativeUiOperated = $false
  servicesOperated = $false
  buildExecuted = $false
  packagingExecuted = $false
  tokenValuesArchived = $false
}
Save-Json $summary 'summary.json'
$summary | ConvertTo-Json -Depth 12
if (-not $passed) { exit 1 }
