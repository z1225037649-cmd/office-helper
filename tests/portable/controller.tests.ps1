$ErrorActionPreference='Stop'
$testRoot=Join-Path $env:TEMP ('WpsControllerTests-'+[Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testRoot)
$source=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '../../portable/controller.ps1'))
$source=$source.Replace('function Write-Json(', 'function Write-JsonCore(')
$source=$source.Replace('function Assert-WpsSourceUnchanged(', 'function Assert-WpsSourceUnchangedCore(')
$stubs=@'
function Find-Application { return 'C:/test/wps.exe' }
function Assert-PortFree {}
function Write-Json($Path,$Value) {
 if ($Action -eq 'Remove' -and $Path -ceq $ownershipPath -and [IO.File]::Exists((Join-Path ([IO.Path]::GetDirectoryName($StateDirectory)) 'fail-receipt-write'))) { throw 'FIXTURE_RECEIPT_WRITE_FAILED' }
 Write-JsonCore $Path $Value
}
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
$script:assertions=0
function Assert-True([bool]$value,[string]$message){$script:assertions++;if(-not $value){throw $message}}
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
 $result=& (Join-Path $env:WINDIR 'System32/WindowsPowerShell/v1.0/powershell.exe') -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $fixture -Action $action -PackageRoot (Join-Path $dir 'package') -StateDirectory (Join-Path $dir 'state')
 return ($result|ConvertFrom-Json)
}
function PublishPath([string]$dir){return (Join-Path $dir 'roaming/kingsoft/wps/jsaddons/publish.xml')}
function SaveXml([string]$dir,[xml]$xml){$path=PublishPath $dir;[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path));$xml.Save($path)}
function FileBytes([string]$path){return [Convert]::ToBase64String([IO.File]::ReadAllBytes($path))}
# Exact self-owned nodes emitted by real WPS 12.1.0.30321 in
# lifecycle/11-stop-mount-inconsistency/state.json (2026-12-30).
# The rejected foreign sentinel's enable=false is retained as foreign data;
# it must never become an allowed normalization of our own enable_dev value.
$wpsWriterXml='<jspluginonline enable="enable_dev" debug="" url="http://127.0.0.1:18765/wps/writer/" install="null" type="wps" name="OfficeHelperPortableWriter"/>'
$wpsSheetXml='<jspluginonline enable="enable_dev" debug="" url="http://127.0.0.1:18765/wps/sheet/" install="null" type="et" name="OfficeHelperPortableSheet"/>'
$wpsForeignXml='<jsplugin enable="false" url="file:///C:/Results/acceptance-benign-do-not-load/" type="wps" name="AcceptanceBenignRetain"/>'
function SaveWpsFixture([string]$dir,[string]$writer=$wpsWriterXml,[string]$sheet=$wpsSheetXml){
 $xml=New-Object Xml.XmlDocument;$xml.PreserveWhitespace=$true
 $xml.LoadXml('<jsplugins>'+$wpsForeignXml+$writer+$sheet+'</jsplugins>')
 SaveXml $dir $xml
}
function SaveReceipt([string]$dir,$receipt){[IO.File]::WriteAllText((Join-Path $dir 'state/ownership.json'),($receipt|ConvertTo-Json -Depth 8),(New-Object Text.UTF8Encoding($false)))}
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
 Case 'real WPS attribute reordering remains inspectable, preparable and removable' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  SaveWpsFixture $dir
  $before=FileBytes (PublishPath $dir);$receipt=FileBytes (Join-Path $dir 'state/ownership.json')
  $inspection=Run $dir 'Inspect'
  Assert-True ($inspection.ok -and $inspection.mounted -and $inspection.cleanupPending) 'real WPS serialized nodes were rejected'
  Assert-True ((FileBytes (PublishPath $dir)) -ceq $before -and (FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receipt) 'inspection rewrote equivalent WPS data'
  Assert-True (Run $dir 'Prepare').ok 'prepare rejected equivalent WPS nodes'
  # Also accept explicit empty start/end tags, single quotes and equivalent
  # character references; decoded values and the complete structure stay exact.
  $writer=$wpsWriterXml.Replace('/>','></jspluginonline>').Replace('enable="enable_dev"',"enable='enable&#x5f;dev'")
  SaveWpsFixture $dir $writer
  Assert-True (Run $dir 'Inspect').ok 'equivalent empty-element serialization was rejected'
  Assert-True (Run $dir 'Remove').ok 'remove rejected equivalent WPS nodes'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.DocumentElement.ChildNodes.Count -eq 1 -and $xml.DocumentElement.FirstChild.OuterXml -ceq ([xml]$wpsForeignXml).DocumentElement.OuterXml) 'remove changed the rejected foreign sentinel'
  $inspection=Run $dir 'Inspect'
  Assert-True ($inspection.ok -and -not $inspection.mounted -and -not $inspection.cleanupPending) 'equivalent nodes left stale ownership'
 }
 Case 'ownership receipts allow only the same complete element after serialization changes' {
  foreach($action in @('Inspect','Prepare','Remove')) {
   $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
   $receipt=[IO.File]::ReadAllText((Join-Path $dir 'state/ownership.json'))|ConvertFrom-Json
   $receipt.wps.entries[0].xml=$wpsWriterXml.Replace('/>','></jspluginonline>')
   $receipt.wps.entries[1].xml=$wpsSheetXml
   SaveReceipt $dir $receipt
   Assert-True (Run $dir $action).ok ($action+' rejected semantically exact reordered receipt XML')
  }
 }
 $changedEntries=@(
  @{label='URL value';xml=$wpsWriterXml.Replace('/wps/writer/','/wps/writer')},
  @{label='type value case';xml=$wpsWriterXml.Replace('type="wps"','type="WPS"')},
  @{label='enable value';xml=$wpsWriterXml.Replace('enable="enable_dev"','enable="false"')},
  @{label='missing empty attribute';xml=$wpsWriterXml.Replace(' debug=""','')},
  @{label='extra empty attribute';xml=$wpsWriterXml.Replace(' debug=""',' debug="" extra=""')},
  @{label='attribute name case';xml=$wpsWriterXml.Replace('debug=""','Debug=""')},
  @{label='element name';xml=$wpsWriterXml.Replace('<jspluginonline ','<jsplugin ')},
  @{label='element namespace';xml=$wpsWriterXml.Replace('<jspluginonline ','<jspluginonline xmlns="urn:foreign" ')},
  @{label='attribute namespace';xml=$wpsWriterXml.Replace(' enable=',' xmlns:x="urn:foreign" x:enable=')},
  @{label='child element';xml=$wpsWriterXml.Replace('/>','><foreign/></jspluginonline>')},
  @{label='child text';xml=$wpsWriterXml.Replace('/>','>changed</jspluginonline>')},
  @{label='child comment';xml=$wpsWriterXml.Replace('/>','><!--changed--></jspluginonline>')},
  @{label='child whitespace';xml=$wpsWriterXml.Replace('/>','> </jspluginonline>')}
 )
 foreach($change in $changedEntries) {
  Case ('owned mount rejects changed '+$change.label) {
   $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
   SaveWpsFixture $dir $change.xml ''
   $before=FileBytes (PublishPath $dir);$receipt=FileBytes (Join-Path $dir 'state/ownership.json')
   foreach($action in @('Inspect','Prepare')) {
    $result=Run $dir $action
    Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP_CONFLICT*') ($action+' accepted changed '+$change.label)
    Assert-True ((FileBytes (PublishPath $dir)) -ceq $before -and (FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receipt) ($action+' rewrote conflicting data')
   }
   $result=Run $dir 'Remove'
   Assert-True (-not $result.ok -and $result.cleanupPending -and $result.error -like '*OWNERSHIP_CONFLICT*') ('remove accepted changed '+$change.label)
   Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) 'remove changed a conflicting mount or foreign node'
  }
 }
 # Tampering both the receipt and actual node must not redefine what we own.
 $invalidReceipts=@($changedEntries)+@(
  @{label='name value';xml=$wpsWriterXml.Replace('OfficeHelperPortableWriter','Other')},
  @{label='additional root';xml=($wpsWriterXml+$wpsSheetXml)},
  @{label='outer comment';xml=('<!--changed-->'+$wpsWriterXml)},
  @{label='DTD';xml=('<!DOCTYPE jspluginonline [<!ENTITY same "enable_dev">]>'+$wpsWriterXml.Replace('enable_dev','&same;'))}
 )
 foreach($change in $invalidReceipts) {
  Case ('ownership receipt rejects changed '+$change.label) {
   $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
   if($change.label -notin @('additional root','outer comment','DTD')) { SaveWpsFixture $dir $change.xml }
   $receipt=[IO.File]::ReadAllText((Join-Path $dir 'state/ownership.json'))|ConvertFrom-Json
   $receipt.wps.entries[0].xml=$change.xml;SaveReceipt $dir $receipt
   $before=FileBytes (PublishPath $dir);$receiptBefore=FileBytes (Join-Path $dir 'state/ownership.json')
   foreach($action in @('Inspect','Prepare','Remove')) {
    $result=Run $dir $action
    Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP_INVALID*') ($action+' accepted a redefined receipt: '+$change.label)
    Assert-True ((FileBytes (PublishPath $dir)) -ceq $before -and (FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receiptBefore) ($action+' changed data with an invalid receipt')
   }
  }
 }
 Case 'equivalent duplicate nodes are ambiguous and never adopted without ownership' {
  foreach($owned in @($false,$true)) {
   $dir=Scenario
   if($owned) { Assert-True (Run $dir 'Prepare').ok 'prepare failed' }
   SaveWpsFixture $dir ($wpsWriterXml+$wpsWriterXml) ''
   $before=FileBytes (PublishPath $dir)
   foreach($action in @('Inspect','Prepare','Remove')) {
    $result=Run $dir $action
    Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP_CONFLICT*') ($action+' accepted equivalent duplicate nodes')
    Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) ($action+' changed equivalent duplicate nodes')
   }
  }
 }
 Case 'an exact serialized self-name node without a receipt is never owned' {
  $dir=Scenario;SaveWpsFixture $dir
  $before=FileBytes (PublishPath $dir)
  foreach($action in @('Inspect','Prepare','Remove')) {
   $result=Run $dir $action
   Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP_CONFLICT*') ($action+' adopted nodes merely matching our desired XML')
   Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) ($action+' changed unowned exact nodes')
  }
 }
 Case 'duplicate ownership records remain invalid after semantic XML comparison' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $receipt=[IO.File]::ReadAllText((Join-Path $dir 'state/ownership.json'))|ConvertFrom-Json
  $receipt.wps.entries=@($receipt.wps.entries[0],$receipt.wps.entries[0]);SaveReceipt $dir $receipt
  $before=FileBytes (PublishPath $dir);$receiptBefore=FileBytes (Join-Path $dir 'state/ownership.json')
  foreach($action in @('Inspect','Prepare','Remove')) {
   $result=Run $dir $action
   Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP_INVALID*') ($action+' accepted duplicate receipt records')
   Assert-True ((FileBytes (PublishPath $dir)) -ceq $before -and (FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receiptBefore) ($action+' changed data with duplicate receipts')
  }
 }
 Case 'publish backups have age and count limits while keeping the latest source copy' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="Other"/></jsplugins>')
  $original=FileBytes (PublishPath $dir)
  [IO.File]::SetLastWriteTimeUtc((PublishPath $dir),[DateTime]::UtcNow.AddDays(-120))
  $backupDir=Join-Path $dir 'state/backups';[void][IO.Directory]::CreateDirectory($backupDir)
  for($i=0;$i -lt 24;$i++) {
   $path=Join-Path $backupDir ('publish-fixture-'+$i+'.xml')
   [IO.File]::WriteAllText($path,'retention fixture')
   $ageDays=if($i -eq 23){100}else{$i+1}
   [IO.File]::SetLastWriteTimeUtc($path,[DateTime]::UtcNow.AddDays(-$ageDays))
  }
  Assert-True (Run $dir 'Prepare').ok 'prepare failed with older snapshots present'
  $remaining=@(Backups $dir)
  Assert-True ($remaining.Count -le 20) 'backup count exceeded the retention limit'
  Assert-True (-not [IO.File]::Exists((Join-Path $backupDir 'publish-fixture-23.xml'))) 'backup older than 90 days was retained'
  $current=@($remaining|Where-Object {(FileBytes $_.FullName) -ceq $original})
  Assert-True ($current.Count -eq 1) 'latest configuration snapshot was not retained'
  Assert-True ($current[0].LastWriteTimeUtc -gt [DateTime]::UtcNow.AddMinutes(-2)) 'new archive inherited the old source timestamp'
 }
 Case 'unowned same-name entries are preserved' {
  $dir=Scenario;SaveXml $dir ([xml]'<jsplugins><jspluginonline name="OfficeHelperPortableWriter" url="other"/></jsplugins>')
  $before=[IO.File]::ReadAllText((PublishPath $dir));$result=Run $dir 'Prepare'
  Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP*') 'collision accepted'
  Assert-True ([IO.File]::ReadAllText((PublishPath $dir)) -ceq $before) 'collision overwrote config'
  Assert-True (-not (Run $dir 'Remove').ok) 'unowned removal accepted'
  $result=Run $dir 'Inspect'
  Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP*' -and $result.ownershipKnown -and -not $result.cleanupPending) 'inspection accepted an unowned mount or reported owned cleanup'
  Assert-True ([IO.File]::ReadAllText((PublishPath $dir)) -ceq $before) 'inspection changed an unowned mount'
 }
 Case 'cleared ownership receipts do not hide later foreign same-name entries' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  Assert-True (Run $dir 'Remove').ok 'remove failed'
  SaveXml $dir ([xml]'<jsplugins><jspluginonline name="OfficeHelperPortableSheet" url="other"/></jsplugins>')
  $before=FileBytes (PublishPath $dir);$receipt=FileBytes (Join-Path $dir 'state/ownership.json')
  foreach($action in @('Inspect','Remove')) {
   $result=Run $dir $action
   Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP*' -and $result.ownershipKnown -and -not $result.cleanupPending) ($action+' accepted a foreign mount with a cleared receipt')
   Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) ($action+' changed foreign configuration')
   Assert-True ((FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receipt) ($action+' rewrote a cleared receipt')
  }
 }
 Case 'inspection distinguishes missing mounts from pending ownership cleanup' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $receipt=FileBytes (Join-Path $dir 'state/ownership.json')
  [IO.File]::Delete((PublishPath $dir))
  $result=Run $dir 'Inspect'
  Assert-True ($result.ok -and -not $result.mounted -and $result.cleanupPending) 'missing mount was reported as mounted or discarded cleanup state'
  Assert-True ((FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receipt) 'inspection changed pending ownership'
  Assert-True (-not [IO.File]::Exists((PublishPath $dir))) 'inspection recreated a missing shared configuration'
  Assert-True (Run $dir 'Remove').ok 'stale ownership cleanup failed'
  $result=Run $dir 'Inspect'
  Assert-True ($result.ok -and -not $result.mounted -and -not $result.cleanupPending) 'stale ownership remained after cleanup'
 }
 Case 'modified mount is preserved while unchanged sibling is removed' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir));$xml.jsplugins.FirstChild.SetAttribute('url','changed');SaveXml $dir $xml
  $before=FileBytes (PublishPath $dir);$result=Run $dir 'Inspect'
  Assert-True (-not $result.ok -and $result.cleanupPending -and $result.ownershipKnown) 'inspection reported a changed mount as healthy'
  Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) 'inspection changed a modified mount'
  Assert-True (-not (Run $dir 'Remove').ok) 'modified entry not rejected'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 1 -and $xml.jsplugins.FirstChild.GetAttribute('url') -eq 'changed') 'modified entry changed'
 }
 Case 'ambiguous duplicate names are preserved and remain retryable' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  $foreign=$xml.jsplugins.FirstChild.CloneNode($true);$foreign.SetAttribute('url','foreign')
  [void]$xml.DocumentElement.AppendChild($foreign);SaveXml $dir $xml
  Assert-True (-not (Run $dir 'Inspect').ok) 'inspection accepted ambiguous duplicate names'
  $result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.cleanupPending) 'duplicate removal lost cleanup state'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir))
  Assert-True ($xml.jsplugins.ChildNodes.Count -eq 2 -and @($xml.jsplugins.ChildNodes|Where-Object {$_.GetAttribute('name') -eq 'OfficeHelperPortableWriter'}).Count -eq 2) 'ambiguous entries were modified or intact sibling was not removed'
  [void]$xml.DocumentElement.RemoveChild(@($xml.jsplugins.ChildNodes|Where-Object {$_.GetAttribute('url') -eq 'foreign'})[0]);SaveXml $dir $xml
  Assert-True (Run $dir 'Remove').ok 'cleanup could not retry after duplicate conflict was resolved'
 }
 Case 'partial ownership cannot hide foreign entries under the removed sibling name' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $xml=[xml][IO.File]::ReadAllText((PublishPath $dir));$xml.jsplugins.FirstChild.SetAttribute('url','changed');SaveXml $dir $xml
  Assert-True (-not (Run $dir 'Remove').ok) 'changed mount was not retained'
  SaveXml $dir ([xml]'<jsplugins><jspluginonline name="OfficeHelperPortableSheet" url="foreign"/></jsplugins>')
  $before=FileBytes (PublishPath $dir);$result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.error -like '*OWNERSHIP*' -and -not $result.cleanupPending) 'partial receipt hid a foreign sibling or kept absent owned cleanup'
  Assert-True ((FileBytes (PublishPath $dir)) -ceq $before) 'foreign sibling was changed'
  Assert-True (-not (Run $dir 'Inspect').ok) 'inspection accepted the surviving foreign sibling'
 }
 Case 'invalid XML and missing package stop before mount writes' {
  $dir=Scenario;$path=PublishPath $dir;[void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($path));[IO.File]::WriteAllText($path,'broken xml')
  Assert-True (-not (Run $dir 'Prepare').ok) 'invalid XML accepted'
  Assert-True ([IO.File]::ReadAllText($path) -eq 'broken xml') 'invalid XML overwritten'
  $dir=Scenario;[IO.File]::Delete((Join-Path $dir 'package/site/index.html'))
  Assert-True (-not (Run $dir 'Prepare').ok) 'incomplete package accepted'
  Assert-True (-not [IO.File]::Exists((PublishPath $dir))) 'incomplete package mutated mount'
 }
 Case 'failed ownership receipt persistence retains cleanup state for retry' {
  $dir=Scenario;Assert-True (Run $dir 'Prepare').ok 'prepare failed'
  $receipt=FileBytes (Join-Path $dir 'state/ownership.json')
  [IO.File]::WriteAllText((Join-Path $dir 'fail-receipt-write'),'fixture')
  $result=Run $dir 'Remove'
  Assert-True (-not $result.ok -and $result.error -like '*FIXTURE_RECEIPT_WRITE_FAILED*' -and $result.cleanupPending) 'failed receipt write discarded pending cleanup state'
  Assert-True ((FileBytes (Join-Path $dir 'state/ownership.json')) -ceq $receipt) 'failed receipt write changed the persisted receipt'
  $inspection=Run $dir 'Inspect'
  Assert-True ($inspection.ok -and -not $inspection.mounted -and $inspection.cleanupPending) 'inspection did not expose the remaining receipt after mounts were removed'
  [IO.File]::Delete((Join-Path $dir 'fail-receipt-write'))
  Assert-True (Run $dir 'Remove').ok 'receipt cleanup retry failed'
  Assert-True (-not (Run $dir 'Inspect').cleanupPending) 'retry left pending ownership state'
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
  $inspection=Run $dir 'Inspect'
  Assert-True ($inspection.ok -and -not $inspection.mounted -and $inspection.cleanupPending) 'concurrent deletion lost the retry receipt or reported a nonexistent mount'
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
 Write-Output ('PASS: '+$script:passed+' isolated WPS lifecycle cases; '+$script:assertions+' assertions')
} finally {
 $env:APPDATA=$savedAppData;$env:LOCALAPPDATA=$savedLocal
 $absolute=[IO.Path]::GetFullPath($testRoot)
 if ([IO.Path]::GetDirectoryName($absolute) -ne [IO.Path]::GetFullPath($env:TEMP).TrimEnd('\')) { throw 'Unsafe test cleanup path' }
 Remove-Item -LiteralPath $absolute -Recurse -Force
}
