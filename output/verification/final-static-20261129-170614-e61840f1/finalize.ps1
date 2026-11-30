$ErrorActionPreference = 'Stop'
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../../..'))
Set-Location -LiteralPath $root

function Read-Json([string]$name) {
  $value = Get-Content -LiteralPath (Join-Path $PSScriptRoot $name) -Raw -Encoding UTF8 | ConvertFrom-Json
  foreach ($item in $value) { $item }
}

function Save-Json($value, [string]$name) {
  $value | ConvertTo-Json -Depth 40 | Set-Content -LiteralPath (Join-Path $PSScriptRoot $name) -Encoding UTF8
}

function Check-CurrentHashes($manifest) {
  @($manifest | ForEach-Object {
    $absolute = Join-Path $root $_.path
    if (-not (Test-Path -LiteralPath $absolute -PathType Leaf)) {
      [pscustomobject]@{path = $_.path; reason = 'missing'}
    } else {
      $item = Get-Item -LiteralPath $absolute
      $hash = (Get-FileHash -LiteralPath $absolute -Algorithm SHA256).Hash.ToLowerInvariant()
      if ($item.Length -ne $_.bytes -or $hash -ne $_.sha256) {
        [pscustomobject]@{path = $_.path; reason = 'changed'}
      }
    }
  })
}

$summary = Read-Json 'summary.json'
$commands = @(Read-Json 'commands.json')
$invocations = @(Read-Json 'command-invocations.json')
$scope = @(Read-Json 'scoped-files.json')
$source = @(Read-Json 'source-hashes-after.json')
$packages = @(Read-Json 'dist-and-package-hashes-after.json')
$whitespace = Read-Json 'scoped-whitespace-check.json'
$vitest = Read-Json 'vitest.json'
if ($commands.Count -ne 4 -or $invocations.Count -ne 4) { throw 'Expected exactly four command records.' }
if (@($vitest.testResults).Count -ne $summary.tests.files.total -or $vitest.numTotalTests -ne $summary.tests.tests.total) {
  throw 'Raw Vitest totals do not match the summary.'
}

$scopeGroups = [ordered]@{
  officeHeading = @('src/adapters/office/heading-ooxml.ts', 'src/adapters/office/heading-ooxml.test.ts', 'src/adapters/office/document-styles.test.ts')
  developmentDiagnostics = @('src/dev/extended-check.ts', 'src/dev/word-heading-check.ts', 'src/dev/word-heading-check.test.ts')
  reportLabels = @('src/features/sheet-batch/records.ts', 'src/features/sheet-batch/records.test.ts')
  ambiguousSourceGuard = @('src/features/sheet-batch/validate.ts', 'src/ui/SheetBatchTool.tsx', 'src/features/sheet-batch/index.test.ts')
  revertedNormalEntry = @('src/ui/App.tsx', 'vite.config.ts')
}
$missingScope = @($scopeGroups.Values | ForEach-Object { $_ } | Where-Object {$_ -notin $scope})
Save-Json ([ordered]@{groups = $scopeGroups; allFiles = $scope; missingRequiredFiles = $missingScope; fileCount = $scope.Count}) 'scope-coverage.json'
if ($missingScope.Count -ne 0) { throw 'Required final regression scope is incomplete.' }

$prettierLog = Get-Content -LiteralPath (Join-Path $PSScriptRoot 'scoped-prettier.log') -Raw
$formatFiles = @([regex]::Matches($prettierLog, '\[warn\]\s+([^\r\n]+)') | ForEach-Object {
  $candidate = $_.Groups[1].Value.Trim()
  if ($candidate -in $scope) { $candidate }
} | Sort-Object -Unique)
Save-Json ([ordered]@{
  check = 'Scoped Prettier --check; no formatting writes performed'
  exitCode = $summary.exitCodes.scopedPrettier
  sourceLog = 'scoped-prettier.log'
  files = $formatFiles
  count = $formatFiles.Count
  action = 'Recorded only; source remains frozen and unchanged by this verification run.'
}) 'format-findings.json'

$sourceFailures = @(Check-CurrentHashes $source)
$packageFailures = @(Check-CurrentHashes $packages)
$integrityPassed = $sourceFailures.Count + $packageFailures.Count -eq 0
$resultText = if ($summary.overallPassed) { '全部通过' } else { '未全部通过（格式检查失败，其余检查结果见下表）' }
$formatText = ($formatFiles | ForEach-Object { '`' + $_ + '`' }) -join '、'
$start = [DateTimeOffset]::Parse($summary.startedAt).ToString('yyyy-MM-dd HH:mm:ss zzz')
$end = [DateTimeOffset]::Parse($summary.completedAt).ToString('yyyy-MM-dd HH:mm:ss zzz')
$readme = @"
# 最终静态回归与证据归档

执行时间：$start 至 $end。结论：**$resultText**。

本轮仅在此新证据目录写入检查脚本、日志和归档材料。全量测试、类型检查及限定范围检查均基于当时已冻结源码；没有进行格式化写入、源码修复、UI/服务操作、构建、打包或旧证据及登记表改写。

| 检查 | 实际结果 |
| --- | --- |
| 完整单元回归 | $($summary.tests.files.passed)/$($summary.tests.files.total) 个测试文件、$($summary.tests.tests.passed)/$($summary.tests.tests.total) 项测试通过；失败 $($summary.tests.tests.failed)、跳过 $($summary.tests.tests.pending)、待办 $($summary.tests.tests.todo) |
| 类型检查 | 退出码 $($summary.exitCodes.typecheck) |
| $($scope.Count) 文件 Prettier 检查 | 退出码 $($summary.exitCodes.scopedPrettier)；$($formatFiles.Count) 个文件存在代码风格问题 |
| $($scope.Count) 文件 git diff --check | 退出码 $($summary.exitCodes.scopedDiffCheck)；日志中的 LF/CRLF 提示另行保留 |
| 实际文件空白检查（含未跟踪文件） | 尾随空格/制表符和额外空白 EOF 共 $($whitespace.violationCount) 个违规 |
| 源码前后保护 | $($summary.sourceFilesChecked) 个文件；变化 $(@($summary.sourceChanges).Count) 个 |
| dist 与历史 ZIP 前后保护 | $($summary.protectedDistAndPackageFilesChecked) 个文件；变化 $(@($summary.protectedDistAndPackageChanges).Count) 个 |
| 归档时再次核对 | 源码偏差 $($sourceFailures.Count) 个，dist/包偏差 $($packageFailures.Count) 个 |

格式问题文件：$formatText。按源码冻结约束，仅记录，没有修复；因此不得将本轮总体静态结论记为全部通过。其他未纳入这 $($scope.Count) 文件的全仓库格式状态没有在本轮作出结论。

检查范围较上一轮 18 文件扩大，包含 Office heading 三文件、dev 诊断三文件、records 两文件、来源歧义拒绝的 validate/UI/index 测试三文件、App/Vite 及相关支撑文件。机器可核验分组见 [范围覆盖](scope-coverage.json)。源码和保护产物散列覆盖范围详见环境与前后清单。

本结论只覆盖当前源码静态回归。原生 Office/WPS、导出文件窗口抽查、发布构建及发布包不能由此推定通过；原生验收由对应独立证据决定。历史证据保持原状，不以本轮结果覆盖。

## 证据入口

- [机器摘要](summary.json)、[执行环境](environment.json)、[建立来源](run-origin.json)
- [命令与时间记录](commands.json)、[精确命令参数](command-invocations.json)
- [全量测试日志](npm-test.log)、[完整 Vitest JSON](vitest.json)、[类型检查日志](typecheck.log)
- [格式检查日志](scoped-prettier.log)、[格式问题文件](format-findings.json)、[diff 检查日志](scoped-diff-check.log)
- [实际文件空白检查](scoped-whitespace-check.json)、[33 文件明细](scoped-files.json)
- [源码前散列](source-hashes-before.json)、[源码后散列](source-hashes-after.json)、[源码前状态](source-git-status-before.txt)、[源码后状态](source-git-status-after.txt)
- [dist/包前散列](dist-and-package-hashes-before.json)、[dist/包后散列](dist-and-package-hashes-after.json)、[保护比较](preservation-check.json)
- [最终完整性结果](final-integrity-check.json)、[归档 SHA-256 清单](archive-sha256.json)
- [回归脚本](verify.ps1)、[归档复核脚本](finalize.ps1)

归档清单包含本目录所有普通文件，只有该清单自身除外。封存时已逐文件回读校验，并复核全部本地链接。后续复验必须另建新目录；本目录脚本仅作原始证据留存，复跑会改写证据。
"@
$readme | Set-Content -LiteralPath (Join-Path $PSScriptRoot 'README.md') -Encoding UTF8
$links = @([regex]::Matches($readme, '\]\(([^)]+)\)') | ForEach-Object {$_.Groups[1].Value})
$expectedLater = @('final-integrity-check.json', 'archive-sha256.json')
$broken = @($links | Where-Object {$_ -notin $expectedLater -and -not (Test-Path -LiteralPath (Join-Path $PSScriptRoot $_) -PathType Leaf)})
if ($broken.Count -ne 0) { throw "Broken evidence links: $($broken -join ', ')" }
Save-Json ([ordered]@{
  checkedAt = (Get-Date).ToString('o')
  archiveIntegrityPassed = $integrityPassed
  staticRegressionOverallPassed = $summary.overallPassed
  sourceFilesRechecked = $source.Count
  sourceMismatches = $sourceFailures
  distAndPackageFilesRechecked = $packages.Count
  distAndPackageMismatches = $packageFailures
  requiredScopeComplete = $missingScope.Count -eq 0
  rawVitestTotalsMatchSummary = $true
  readmeLocalLinksChecked = $links.Count
  brokenLocalLinks = $broken
  archiveManifestExcludesOnlyItself = $true
  sourceEditsByThisRun = $false
  servicesOrUiOperatedByThisRun = $false
  buildOrPackagingExecuted = $false
}) 'final-integrity-check.json'

$manifest = @(Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File | Where-Object {$_.FullName -ne (Join-Path $PSScriptRoot 'archive-sha256.json')} | Sort-Object FullName | ForEach-Object {
  [pscustomobject]@{
    path = $_.FullName.Substring($PSScriptRoot.Length + 1).Replace('\', '/')
    bytes = $_.Length
    sha256 = (Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
  }
})
Save-Json $manifest 'archive-sha256.json'
$savedManifest = @(Read-Json 'archive-sha256.json')
$manifestFailures = @($savedManifest | Where-Object {
  $item = Get-Item -LiteralPath (Join-Path $PSScriptRoot $_.path)
  $hash = (Get-FileHash -LiteralPath $item.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
  $hash -ne $_.sha256 -or $item.Length -ne $_.bytes
})
$actualPaths = @(Get-ChildItem -LiteralPath $PSScriptRoot -Recurse -File | Where-Object {$_.FullName -ne (Join-Path $PSScriptRoot 'archive-sha256.json')} | ForEach-Object {$_.FullName.Substring($PSScriptRoot.Length + 1).Replace('\', '/')} | Sort-Object)
$manifestPaths = @($savedManifest.path | Sort-Object)
$pathDifferences = @(Compare-Object $actualPaths $manifestPaths)
$brokenAfter = @($links | Where-Object {-not (Test-Path -LiteralPath (Join-Path $PSScriptRoot $_) -PathType Leaf)})
if ($manifestFailures.Count + $pathDifferences.Count + $brokenAfter.Count -ne 0) { throw 'Final archive read-back failed.' }
[ordered]@{
  directory = $PSScriptRoot
  staticPassed = $summary.overallPassed
  testFiles = $summary.tests.files.total
  tests = $summary.tests.tests.total
  scopeFiles = $scope.Count
  prettierIssueFiles = $formatFiles
  sourceFiles = $source.Count
  protectedFiles = $packages.Count
  sourceMismatches = $sourceFailures.Count
  packageMismatches = $packageFailures.Count
  manifestFiles = $savedManifest.Count
  manifestMismatches = $manifestFailures.Count
  manifestPathDifferences = $pathDifferences.Count
  manifestSha256 = (Get-FileHash -LiteralPath (Join-Path $PSScriptRoot 'archive-sha256.json') -Algorithm SHA256).Hash.ToLowerInvariant()
  localLinksChecked = $links.Count
  brokenLocalLinks = $brokenAfter.Count
} | ConvertTo-Json -Depth 8
if (-not $integrityPassed) { exit 1 }
