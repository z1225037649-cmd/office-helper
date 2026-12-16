$ErrorActionPreference='Stop'
$testRoot=Join-Path $env:TEMP ('WpsControllerTests-'+[Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testRoot)
$source=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../../portable/controller.ps1'))
$source=$source.Replace('function Assert-WpsSourceUnchanged(', 'function Assert-WpsSourceUnchangedCore(')
$stubs=@'
function Find-Application { return 'C:/test/wps.exe' }
function Assert-PortFree {}
function Assert-WpsSourceUnchanged($Source) {
 $script:wpsSourceChecks++
 $scenarioRoot=[IO.Path]::GetDirectoryName($StateDirectory)
 $marker=Join-Path $scenarioRoot 'concurrent-change.json'
 if ([IO.File]::Exists($marker)) {
  $change=[IO.File]::ReadAllText($marker)|ConvertFrom-Json
  if ($script:wpsSourceChecks -eq $change.at) {
   if ($change.kind -eq 'delete') { [IO.File]::Delete($wpsPublishPath) }
   elseif ($change.kind -eq 'whitespace') {
    $bytes=[IO.File]::ReadAllBytes($wpsPublishPath)
    [IO.File]::WriteAllBytes($wpsPublishPath,[byte[]](@($bytes)+@(13,10)))
   } else {
    $latest=New-Object Xml.XmlDocument
    $latest.PreserveWhitespace=$true
    if ([IO.File]::Exists($wpsPublishPath)) { $latest.Load($wpsPublishPath) } else { $latest.LoadXml('<jsplugins/>') }
    $entry=$latest.CreateElement('jspluginonline');$entry.SetAttribute('name','ConcurrentUserAddin')
    [void]$latest.DocumentElement.AppendChild($entry)
    $latest.Save($wpsPublishPath)
   }
   if ([IO.File]::Exists($wpsPublishPath)) {
    [IO.File]::WriteAllBytes((Join-Path $scenarioRoot 'concurrent-latest.bin'),[IO.File]::ReadAllBytes($wpsPublishPath))
   }
   [IO.File]::WriteAllText((Join-Path $scenarioRoot 'concurrent-triggered'),$change.kind)
  }
 }
 Assert-WpsSourceUnchangedCore $Source
}

'@
$source=$source.Replace('$configurationMutex = $null',($stubs+'$configurationMutex = $null'))
$fixture=Join-Path $testRoot 'controller.ps1'
[IO.File]::WriteAllText($fixture,$source,(New-Object Text.UTF8Encoding($true)))
$script:passed=0
function Assert-True([bool]$value,[string]$message){if(-not $value){throw $message}}
function Scenario {
 $dir=Join-Path $testRoot ([Guid]::NewGuid().ToString('N'))
 foreach($file in @('site/index.html','runtime/node.exe','app/server.mjs','app/local-office.mjs','app/local-office.ps1','app/site-policy.mjs','site/wps/writer/ribbon.xml','site/wps/sheet/ribbon.xml')){
  $path=Join-Path (Join-Path $dir 'package') $file
  [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path));[IO.File]::WriteAllText($path,'fixture')
 }
 return $dir
}
function Run([string]$dir,[string]$action){
 $env:APPDATA=Join-Path $dir 'roaming';$env:LOCALAPPDATA=Join-Path $dir 'local'
 $result=& (Join-Path $env:WINDIR 'System32/WindowsPowerShell/v1.0/powershell.exe') -NoProfile -NonInteractive -File $fixture -Action $action -PackageRoot (Join-Path $dir 'package') -StateDirectory (Join-Path $dir 'state')
 return ($result|ConvertFrom-Json)
}
function PublishPath([string]$dir){return (Join-Path $dir 'roaming/kingsoft/wps/jsaddons/publish.xml')}
function SaveXml([string]$dir,[xml]$xml){$path=PublishPath $dir;[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path));$xml.Save($path)}
function FileBytes([string]$path){return [Convert]::ToBase64String([IO.File]::ReadAllBytes($path))}
function SimulateChange([string]$dir,[string]$kind,[int]$at=2){
 [IO.File]::WriteAllText((Join-Path $dir 'concurrent-change.json'),(@{kind=$kind;at=$at}|ConvertTo-Json),(New-Object Text.UTF8Encoding($true)))
}
function AssertLatestUnchanged([string]$dir){
 Assert-True ([IO.File]::Exists((Join-Path $dir 'concurrent-triggered'))) 'concurrent mutation did not execute'
 Assert-True ((FileBytes (PublishPath $dir)) -ceq (FileBytes (Join-Path $dir 'concurrent-latest.bin'))) 'concurrent user configuration was overwritten'
 Assert-True (@(Get-ChildItem -LiteralPath ([IO.Path]::GetDirectoryName((PublishPath $dir))) -Filter 'publish.xml.*.tmp' -Force).Count -eq 0) 'failed save left a temporary file'
}
function Backups([string]$dir){return @(Get-ChildItem -LiteralPath (Join-Path $dir 'state/backups') -Filter 'publish-*.xml' -File -ErrorAction SilentlyContinue)}
function Case([string]$name,[scriptblock]$body){& $body;$script:passed++;Write-Output ('PASS: '+$name)}
$savedAppData=$env:APPDATA;$savedLocal=$env:LOCALAPPDATA
try {
 Case 'prepare and remove preserve foreign add-in' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="Other"/></jsplugins>')
  $original=FileBytes (PublishPath $dir)
  Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  Assert-True (@(Backups $dir|Where-Object {(FileBytes $_.FullName) -ceq $original}).Count -eq 1) 'prepare did not preserve the exact original bytes in a backup'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 3) 'expected two owned entries'
  Assert-True (Run $dir 'Inspect').mounted 'inspection lost mount'
  Assert-True (Run $dir 'Prepare').ok 'idempotent prepare failed'
  Assert-True (Run $dir 'Remove').ok 'remove failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 1 -and $xml.jsplugins.FirstChild.GetAttribute('name') -eq 'Other') 'foreign entry changed'
  Assert-True (Run $dir 'Remove').ok 'repeat remove failed'
  Assert-True (@(Backups $dir|Where-Object {(FileBytes $_.FullName) -ceq $original}).Count -ge 1) 'later operations removed the original backup'
 }
 Case 'unowned same-name entries are preserved' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="OfficeHelperPortableWriter" url="other"/></jsplugins>')
  $before=[IO.File]::ReadAllText((PublishPath $dir));$result=Run $dir 'Prepare'
  Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP*') 'collision accepted'
  Assert-True ([IO.File]::ReadAllText((PublishPath $dir)) -ceq $before) 'collision overwrote config'
  Assert-True (-not (Run $dir 'Remove').ok) 'unowned removal accepted'
 }
 Case 'modified mount is preserved while unchanged sibling is removed' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir));$xml.jsplugins.FirstChild.SetAttribute('url','changed');SaveXml $dir $xml
  Assert-True (-not (Run $dir 'Remove').ok) 'modified entry not rejected'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 1 -and $xml.jsplugins.FirstChild.GetAttribute('url') -eq 'changed') 'modified entry changed'
 }
 Case 'invalid XML and missing package stop before mount writes' {
  $dir=Scenario;$path=PublishPath $dir;[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path));[IO.File]::WriteAllText($path,'broken xml')
  Assert-True (-not (Run $dir 'Prepare').ok) 'invalid XML accepted'
  Assert-True ([IO.File]::ReadAllText($path) -eq 'broken xml') 'invalid XML overwritten'
  $dir=Scenario;[IO.File]::Delete((Join-Path $dir 'package/site/index.html'))
  Assert-True (-not (Run $dir 'Prepare').ok) 'incomplete package accepted'
  Assert-True (-not [IO.File]::Exists((PublishPath $dir))) 'incomplete package mutated mount'
 }
 Case 'prepare rejects a concurrent user add-in without overwriting latest bytes' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="Other"/></jsplugins>')
  SimulateChange $dir 'append' 1
  $result=Run $dir 'Prepare'
  Assert-True (-not $result.ok -and $result.error -like '*WPS_CONFIG_CHANGED*') 'prepare accepted a stale source snapshot'
  AssertLatestUnchanged $dir
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 2) 'failed prepare added owned entries or removed foreign entries'
  Assert-True (-not (Run $dir 'Inspect').mounted) 'failed prepare left a false mount receipt'
 }
 Case 'prepare rejects a shared configuration created after an absent snapshot' {
  $dir=Scenario;SimulateChange $dir 'append'
  $result=Run $dir 'Prepare'
  Assert-True (-not $result.ok -and $result.error -like '*WPS_CONFIG_CHANGED*') 'prepare did not detect the changed existence state'
  AssertLatestUnchanged $dir
 }
 Case 'remove rejects concurrent changes and keeps ownership for a safe retry' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="Other"/></jsplugins>')
  $original=FileBytes (PublishPath $dir)
  Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  SimulateChange $dir 'append'
  $result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.error -like '*WPS_CONFIG_CHANGED*') 'remove accepted a stale source snapshot'
  AssertLatestUnchanged $dir
  Assert-True (Run $dir 'Inspect').mounted 'failed removal discarded the mount receipt'
  Assert-True (@(Backups $dir|Where-Object {(FileBytes $_.FullName) -ceq $original}).Count -eq 1) 'failed removal lost the existing original backup'
  [IO.File]::Delete((Join-Path $dir 'concurrent-change.json'))
  Assert-True (Run $dir 'Remove').ok 'safe retry failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 2 -and @($xml.jsplugins.ChildNodes|Where-Object {$_.GetAttribute('name') -eq 'ConcurrentUserAddin'}).Count -eq 1) 'retry lost the concurrent user add-in'
 }
 Case 'byte-only changes are detected even when XML meaning is unchanged' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  SimulateChange $dir 'whitespace'
  $result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.error -like '*WPS_CONFIG_CHANGED*') 'byte-only source change was ignored'
  AssertLatestUnchanged $dir
 }
 Case 'remove does not recreate a concurrently deleted shared configuration' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  SimulateChange $dir 'delete'
  $result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.error -like '*WPS_CONFIG_CHANGED*') 'remove did not detect concurrent deletion'
  Assert-True ([IO.File]::Exists((Join-Path $dir 'concurrent-triggered'))) 'concurrent deletion did not execute'
  Assert-True (-not [IO.File]::Exists((PublishPath $dir))) 'remove recreated the deleted user configuration'
  Assert-True (Run $dir 'Inspect').mounted 'concurrent deletion discarded the retry receipt'
 }
 Case 'failed prepare rollback also refuses to overwrite concurrent updates' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="Other"/></jsplugins>')
  $original=FileBytes (PublishPath $dir)
  [void][IO.Directory]::CreateDirectory((Join-Path $dir 'state/runtime.json'))
  SimulateChange $dir 'append' 4
  $result=Run $dir 'Prepare'
  Assert-True (-not $result.ok -and $result.error -like '*CLEANUP_PENDING*' -and $result.error -like '*WPS_CONFIG_CHANGED*') 'rollback did not report its concurrent update conflict'
  AssertLatestUnchanged $dir
  Assert-True (Run $dir 'Inspect').mounted 'failed rollback lost ownership needed for cleanup'
  Assert-True (@(Backups $dir|Where-Object {(FileBytes $_.FullName) -ceq $original}).Count -eq 1) 'rollback lost the pre-mount backup'
  [IO.File]::Delete((Join-Path $dir 'concurrent-change.json'))
  Assert-True (Run $dir 'Remove').ok 'rollback cleanup retry failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 2) 'rollback retry removed foreign configuration'
 }
 Write-Output ('PASS: '+$script:passed+' isolated WPS lifecycle cases')
} finally {
 $env:APPDATA=$savedAppData;$env:LOCALAPPDATA=$savedLocal
 $absolute=[IO.Path]::GetFullPath($testRoot)
 if ([IO.Path]::GetDirectoryName($absolute) -ne [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\')) { throw 'Unsafe test cleanup path' }
 Remove-Item -LiteralPath $absolute -Recurse -Force
}
