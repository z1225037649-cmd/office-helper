param(
  [ValidateSet('Inspect','Prepare','Remove','OpenWord','OpenExcel','OpenWps')][string]$Action = 'Inspect',
  [ValidateSet('Wps','Office','Both')][string]$Hosts = 'Both',
  [switch]$AllowTrust,
  [string]$PackageRoot = (Split-Path -Parent $PSScriptRoot),
  [string]$StateDirectory = (Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable')
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
. (Join-Path $PSScriptRoot 'certificates.ps1')
$officeId = 'f5202c69-1f59-4e09-b510-829a3748a31b'
$wpsNames = @('OfficeHelperPortableWriter','OfficeHelperPortableSheet')
$registryPath = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$StateDirectory = [IO.Path]::GetFullPath($StateDirectory).TrimEnd('\')
$settingsPath = Join-Path $StateDirectory 'settings.json'
$certificateDirectory = Join-Path $StateDirectory 'certificates'
$ownershipPath = Join-Path $StateDirectory 'ownership.json'
$officeManifestPath = Join-Path $StateDirectory 'office-manifest.xml'
$wpsPublishPath = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'kingsoft\wps\jsaddons\publish.xml'))

function Read-Settings {
  if (Test-Path -LiteralPath $settingsPath) { return Get-Content -LiteralPath $settingsPath -Raw | ConvertFrom-Json }
  return [PSCustomObject]@{ allowCertificateMaintenance=$false; hosts='Both' }
}
function Write-Json($Path,$Value) {
  $temp = $Path + '.' + [Guid]::NewGuid().ToString('N') + '.tmp'
  $backup = $temp + '.previous'
  try {
    [IO.File]::WriteAllText($temp,($Value | ConvertTo-Json -Depth 8), (New-Object Text.UTF8Encoding($false)))
    if ([IO.File]::Exists($Path)) { [IO.File]::Replace($temp,$Path,$backup) } else { [IO.File]::Move($temp,$Path) }
  } finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    if ([IO.File]::Exists($backup)) { [IO.File]::Delete($backup) }
  }
}
function Assert-NotReparsePoint([string]$Path) {
  if ((Test-Path -LiteralPath $Path) -and ((Get-Item -LiteralPath $Path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'OWNERSHIP_INVALID: Configuration paths cannot be reparse points.' }
}
function Get-FileDigest([string]$Path) {
  Assert-NotReparsePoint $Path
  $stream = [IO.File]::OpenRead($Path)
  $sha = [Security.Cryptography.SHA256]::Create()
  try { return [BitConverter]::ToString($sha.ComputeHash($stream)).Replace('-','').ToLowerInvariant() }
  finally { $sha.Dispose(); $stream.Dispose() }
}
function Read-SampleSource([string]$Path) {
  $marker = $Path + '.source'
  foreach ($item in @($Path,$marker)) {
    Assert-NotReparsePoint $item
    if ([IO.Directory]::Exists($item)) { throw 'SAMPLE_CONFLICT' }
  }
  if (-not [IO.File]::Exists($marker)) { return $null }
  $saved = [IO.File]::ReadAllText($marker)
  if ($saved -cnotmatch '\A[0-9a-f]{64}\z') { throw 'SAMPLE_CONFLICT' }
  return $saved
}
function Resolve-PortableSample([ValidateSet('docx','xlsx')][string]$Extension, [switch]$Prepare) {
  $directory = Join-Path $StateDirectory 'samples'
  $packageSamples = Join-Path $PackageRoot 'samples'
  foreach ($folder in @($StateDirectory,$directory,$packageSamples)) { Assert-NotReparsePoint $folder }
  $file = "OfficeHelper-Sample.$Extension"
  $source = Join-Path $packageSamples $file
  if (-not [IO.File]::Exists($source)) { throw 'PACKAGE_INCOMPLETE' }
  $digest = Get-FileDigest $source
  $original = Join-Path $directory $file
  $alternate = Join-Path $directory ("OfficeHelper-Sample-" + $digest.Substring(0,16) + ".$Extension")

  # The marker describes the original package bytes, never the editable copy.
  # Look up a previous upgrade first, even if the legacy file has since moved.
  $path = $alternate
  $bound = Read-SampleSource $alternate
  if ($bound -and $bound -cne $digest) { throw 'SAMPLE_CONFLICT' }
  if (-not $bound) {
    $firstSource = Read-SampleSource $original
    $useOriginal = $firstSource -ceq $digest
    if ($Prepare -and -not $firstSource -and -not [IO.File]::Exists($alternate)) {
      $useOriginal = -not [IO.File]::Exists($original) -or (Get-FileDigest $original) -ceq $digest
    }
    if ($useOriginal) {
      $path = $original
      $bound = $firstSource
    }
  }
  if ($bound -and [IO.File]::Exists($path)) { return $path }
  if (-not $Prepare) { throw 'START_HELPER_FIRST' }
  $temp = Join-Path $directory ([Guid]::NewGuid().ToString('N') + '.tmp')
  try {
    if ([IO.File]::Exists($path)) {
      # Only an exact orphaned copy may be adopted after an interrupted write.
      if ((Get-FileDigest $path) -cne $digest) { throw 'SAMPLE_CONFLICT' }
    } else {
      [IO.File]::Copy($source,$temp,$false)
      if ((Get-FileDigest $temp) -cne $digest) { throw 'SAMPLE_CONFLICT' }
      [IO.File]::Move($temp,$path)
    }
    if (-not $bound) {
      [IO.File]::WriteAllText($temp,$digest,[Text.Encoding]::ASCII)
      [IO.File]::Move($temp,($path + '.source'))
    }
  } finally { if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) } }
  return $path
}
function New-WpsEntry($Document,[string]$Name) {
  $i = [Array]::IndexOf($wpsNames,$Name)
  if ($i -lt 0) { throw 'OWNERSHIP_INVALID: Unexpected WPS entry.' }
  $entry = $Document.CreateElement('jspluginonline')
  $entry.SetAttribute('name',$Name); $entry.SetAttribute('type',@('wps','et')[$i])
  $entry.SetAttribute('url',('http://127.0.0.1:18765/wps/' + @('writer','sheet')[$i] + '/'))
  $entry.SetAttribute('enable','enable_dev'); $entry.SetAttribute('install','null'); $entry.SetAttribute('debug','')
  return ,$entry
}
function Read-Ownership {
  Assert-NotReparsePoint $StateDirectory
  Assert-NotReparsePoint $ownershipPath
  if (-not [IO.File]::Exists($ownershipPath)) { return $null }
  try {
    $owned = [IO.File]::ReadAllText($ownershipPath) | ConvertFrom-Json -ErrorAction Stop
    if (($owned.schemaVersion -isnot [int] -and $owned.schemaVersion -isnot [long]) -or $owned.schemaVersion -ne 1 -or $owned.instanceId -isnot [string] -or $owned.instanceId -cnotmatch '^[a-f0-9]{32}$' -or $owned.stateDirectory -isnot [string] -or $owned.stateDirectory -cne $StateDirectory -or $owned.certificates -isnot [bool] -or $null -eq $owned.PSObject.Properties['office'] -or $null -eq $owned.PSObject.Properties['wps']) { throw 'Invalid ownership header.' }
    if($null -eq $owned.PSObject.Properties['certificateOwnership']){throw 'Certificate ownership record missing; explicit migration is required.'}
    if($owned.certificates -and $null -eq $owned.certificateOwnership){throw 'Certificate resources have no exact ownership record.'}
    if($null -ne $owned.certificateOwnership){Assert-CertificateOwnershipRecord $owned.certificateOwnership}
    if ($null -ne $owned.office) {
      if ($owned.office.registryKind -isnot [string] -or $owned.office.registryKind -cne 'String' -or $owned.office.registryData -isnot [string] -or $owned.office.registryData -cne $officeManifestPath) { throw 'Invalid Office ownership target.' }
      $hashes = @($owned.office.manifestHashes)
      if ($hashes.Count -lt 1 -or $hashes.Count -gt 2) { throw 'Invalid Office manifest history.' }
      foreach ($hash in $hashes) { if ($hash -isnot [string] -or $hash -cnotmatch '^[a-f0-9]{64}$') { throw 'Invalid Office manifest digest.' } }
    }
    if ($null -ne $owned.wps) {
      if ($owned.wps.publishPath -isnot [string] -or $owned.wps.publishPath -cne $wpsPublishPath -or @($owned.wps.entries).Count -lt 1 -or @($owned.wps.entries).Count -gt 2) { throw 'Invalid WPS ownership target.' }
      $names = @{}
      $document = New-Object Xml.XmlDocument
      foreach ($entry in @($owned.wps.entries)) {
        if ($entry.name -isnot [string] -or $entry.xml -isnot [string] -or $entry.name -cnotin $wpsNames -or $names.ContainsKey($entry.name) -or $entry.xml -cne (New-WpsEntry $document $entry.name).OuterXml) { throw 'Invalid WPS ownership entry.' }
        $names[$entry.name] = $true
      }
    }
    return $owned
  } catch { throw ('OWNERSHIP_INVALID: ' + $_.Exception.Message) }
}
function New-Ownership {
  return [pscustomobject]@{schemaVersion=1;instanceId=[Guid]::NewGuid().ToString('N');stateDirectory=$StateDirectory;office=$null;wps=$null;certificates=$false;certificateOwnership=$null}
}
function Read-OfficeRegistration {
  try { $key = Get-Item -LiteralPath $registryPath -ErrorAction Stop }
  catch { if ($_.CategoryInfo.Category -eq 'ObjectNotFound') { return $null }; throw }
  if (-not $key) { return $null }
  try {
    if ($key.GetValueNames() -notcontains $officeId) { return $null }
    return [pscustomobject]@{kind=$key.GetValueKind($officeId).ToString();data=$key.GetValue($officeId,$null,[Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames)}
  } finally { $key.Dispose() }
}
function Test-OfficeRegistration($Current,$Record) {
  return $null -ne $Record -and $Current.kind -ceq $Record.registryKind -and $Current.data -is [string] -and [string]::Equals($Current.data,$Record.registryData,[StringComparison]::Ordinal)
}
function Ensure-OfficeRegistryKey {
  # New-Item -Force may replace an existing registry key. Create missing keys
  # one level at a time, without permission to overwrite another add-in's key.
  $parent = 'HKCU:\'
  foreach ($name in @('Software','Microsoft','Office','16.0','WEF','Developer')) {
    $path = Join-Path $parent $name
    $key = $null
    try { $key = Get-Item -LiteralPath $path -ErrorAction Stop }
    catch { if ($_.CategoryInfo.Category -ne 'ObjectNotFound') { throw } }
    if ($key) { $key.Dispose() }
    else { New-Item -Path $parent -Name $name -ErrorAction Stop | Out-Null }
    $parent = $path
  }
}
function Assert-OfficeOwnership($Owned) {
  $current = Read-OfficeRegistration
  if ($current -and -not (Test-OfficeRegistration $current $Owned.office)) { throw 'OWNERSHIP_CONFLICT: Office registration is not owned or has changed.' }
  Assert-NotReparsePoint $officeManifestPath
  $hash = $null
  if (Test-Path -LiteralPath $officeManifestPath) {
    $hash = Get-FileDigest $officeManifestPath
    if (-not $Owned.office -or @($Owned.office.manifestHashes) -cnotcontains $hash) { throw 'OWNERSHIP_CONFLICT: Office manifest is not owned or has changed.' }
  }
  return [pscustomobject]@{registration=$current;manifestHash=$hash}
}
function Read-WpsDocument {
  Assert-NotReparsePoint ([IO.Path]::GetDirectoryName($wpsPublishPath))
  Assert-NotReparsePoint $wpsPublishPath
  $xml = New-Object Xml.XmlDocument
  $xml.PreserveWhitespace = $true
  $xml.XmlResolver = $null
  try { if ([IO.File]::Exists($wpsPublishPath)) { $xml.Load($wpsPublishPath) } else { $xml.LoadXml('<jsplugins/>') } }
  catch { throw 'WPS_CONFIG_UNEXPECTED' }
  if ($xml.DocumentElement.Name -ne 'jsplugins') { throw 'WPS_CONFIG_UNEXPECTED' }
  return ,$xml
}
function Get-WpsNamedEntries($Document,[string]$Name) {
  return @($Document.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.GetAttribute('name') -ceq $Name })
}
function Assert-WpsOwnership($Owned,$Document) {
  foreach ($name in $wpsNames) {
    $entries = @(Get-WpsNamedEntries $Document $name)
    $records = @($Owned.wps.entries | Where-Object { $_.name -ceq $name })
    if ($entries.Count -gt 0 -and ($records.Count -ne 1 -or $entries.Count -ne 1 -or $entries[0].OuterXml -cne $records[0].xml)) { throw ('OWNERSHIP_CONFLICT: WPS entry is not owned or has changed: ' + $name) }
  }
}
function Save-WpsDocument($Document) {
  $directory = [IO.Path]::GetDirectoryName($wpsPublishPath)
  $backup = Join-Path $StateDirectory 'backups'
  [void][IO.Directory]::CreateDirectory($backup)
  if ([IO.File]::Exists($wpsPublishPath)) { Copy-Item -LiteralPath $wpsPublishPath -Destination (Join-Path $backup ('publish-' + [Guid]::NewGuid().ToString('N') + '.xml')) }
  [void][IO.Directory]::CreateDirectory($directory)
  $temp = $wpsPublishPath + '.' + [Guid]::NewGuid().ToString('N') + '.tmp'
  $previous = $temp + '.previous'
  try {
    $Document.Save($temp)
    if ([IO.File]::Exists($wpsPublishPath)) { [IO.File]::Replace($temp,$wpsPublishPath,$previous) } else { [IO.File]::Move($temp,$wpsPublishPath) }
  } finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    if ([IO.File]::Exists($previous)) { [IO.File]::Delete($previous) }
  }
}
function Prepare-Wps($Previous,$Owned) {
  $xml = Read-WpsDocument
  Assert-WpsOwnership $Previous $xml
  foreach ($record in @($Owned.wps.entries)) {
    foreach ($entry in @(Get-WpsNamedEntries $xml $record.name)) { [void]$xml.DocumentElement.RemoveChild($entry) }
    [void]$xml.DocumentElement.AppendChild((New-WpsEntry $xml $record.name))
  }
  Save-WpsDocument $xml
}
function Remove-Wps($Owned) {
  if (-not $Owned.wps) { return }
  $xml = Read-WpsDocument
  $remaining = @(); $conflicts = @(); $changed = $false
  foreach ($record in @($Owned.wps.entries)) {
    $entries = @(Get-WpsNamedEntries $xml $record.name)
    $matches = @($entries | Where-Object { $_.OuterXml -ceq $record.xml })
    if ($matches.Count -eq 1) { [void]$xml.DocumentElement.RemoveChild($matches[0]); $changed = $true }
    elseif ($entries.Count -gt 0) { $remaining += $record; $conflicts += $record.name }
  }
  if ($changed) { Save-WpsDocument $xml }
  if ($remaining.Count) { $Owned.wps.entries = $remaining } else { $Owned.wps = $null }
  Write-Json $ownershipPath $Owned
  if ($conflicts.Count) { throw ('OWNERSHIP_CONFLICT: WPS entries changed or are ambiguous: ' + ($conflicts -join ', ')) }
}
function Write-OfficeManifest([string]$Source,[string]$ExpectedHash) {
  $temp = $officeManifestPath + '.' + [Guid]::NewGuid().ToString('N') + '.tmp'
  $previous = $temp + '.previous'
  try {
    [IO.File]::Copy($Source,$temp)
    if ((Get-FileDigest $temp) -cne $ExpectedHash) { throw 'OWNERSHIP_CONFLICT: Package manifest changed during preparation.' }
    if ([IO.File]::Exists($officeManifestPath)) { [IO.File]::Replace($temp,$officeManifestPath,$previous) } else { [IO.File]::Move($temp,$officeManifestPath) }
  } finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
    if ([IO.File]::Exists($previous)) { [IO.File]::Delete($previous) }
  }
}
function Remove-Office($Owned) {
  if (-not $Owned.office) { return }
  $current = Assert-OfficeOwnership $Owned
  if ($current.registration) { Remove-ItemProperty -Path $registryPath -Name $officeId }
  if ($current.manifestHash) { [IO.File]::Delete($officeManifestPath) }
  $Owned.office = $null
  Write-Json $ownershipPath $Owned
}
function ConvertTo-CertificateInventoryJson($Inventory){return ($Inventory|ConvertTo-Json -Depth 8 -Compress)}
function Assert-CertificateOwnershipRecord($Record){
  if($Record.stateDirectory -isnot [string] -or $Record.stateDirectory -cne $certificateDirectory -or @($Record.states).Count -lt 1 -or @($Record.states).Count -gt 2){throw 'Invalid exact certificate ownership target.'}
  foreach($state in @($Record.states)){
    if($null -eq $state.PSObject.Properties['directories'] -or $null -eq $state.PSObject.Properties['files']){throw 'Invalid certificate inventory.'}
    $seen=@{}
    foreach($directory in @($state.directories)){if($directory -isnot [string] -or $directory -cnotmatch '^[a-f0-9]{32}$' -or $seen.ContainsKey($directory)){throw 'Invalid owned certificate directory.'};$seen[$directory]=$true}
    foreach($file in @($state.files)){
      if($file.path -isnot [string] -or $file.path -cnotmatch '^(operation\.lock|manifest\.json|pending\.json|[a-f0-9]{32}\\localhost\.(crt|key))$' -or $file.sha256 -isnot [string] -or $file.sha256 -cnotmatch '^[a-f0-9]{64}$' -or $seen.ContainsKey($file.path)){throw 'Invalid owned certificate file.'}
      $seen[$file.path]=$true
    }
  }
}
function Get-MatchingCertificateInventory($Owned){
  $current=Get-HelperCertificateInventory $certificateDirectory
  $currentJson=ConvertTo-CertificateInventoryJson $current
  if($null -eq $Owned.certificateOwnership){
    if(@($current.directories).Count -or @($current.files).Count){throw 'OWNERSHIP_CONFLICT: Existing certificate state has no exact installation ownership record.'}
    return $current
  }
  Assert-CertificateOwnershipRecord $Owned.certificateOwnership
  foreach($state in @($Owned.certificateOwnership.states)){if((ConvertTo-CertificateInventoryJson $state) -ceq $currentJson){return $current}}
  throw 'OWNERSHIP_CONFLICT: Certificate files, manifest or pending journal are not owned or have changed.'
}
function Assert-NoUnrecordedCertificate($Owned){Get-MatchingCertificateInventory $Owned|Out-Null}
function Update-CertificateOwnership($Phase,$Changes){
  $current=Get-MatchingCertificateInventory $owned
  if($Phase -eq 'Assert'){return}
  if($Phase -eq 'Before'){
    $directories=@($current.directories);$files=@($current.files)
    foreach($change in @($Changes)){
      if($change.kind -ceq 'directory'){
        $directories=@($directories|Where-Object {$_ -cne $change.path})
        if(-not $change.remove){$directories += $change.path}
      }elseif($change.kind -ceq 'file'){
        $files=@($files|Where-Object {$_.path -cne $change.path})
        if($null -ne $change.sha256){$files += [pscustomobject]@{path=$change.path;sha256=$change.sha256}}
      }else{throw 'Invalid certificate mutation plan.'}
    }
    $next=[pscustomobject]@{directories=@($directories|Sort-Object -CaseSensitive);files=@($files|Sort-Object -Property path -CaseSensitive)}
    $owned.certificateOwnership=[pscustomobject]@{stateDirectory=$certificateDirectory;states=@($current,$next)}
    Assert-CertificateOwnershipRecord $owned.certificateOwnership
    Write-Json $ownershipPath $owned
  }elseif($Phase -eq 'After'){
    $expected=@($owned.certificateOwnership.states)[-1]
    if((ConvertTo-CertificateInventoryJson $current) -cne (ConvertTo-CertificateInventoryJson $expected)){throw 'OWNERSHIP_CONFLICT: Certificate mutation did not produce its recorded state.'}
    $owned.certificateOwnership.states=@($current)
    Write-Json $ownershipPath $owned
  }else{throw 'Invalid certificate ownership event.'}
}
function Assert-NoUnrecordedConfiguration {
  $empty = New-Ownership
  Assert-OfficeOwnership $empty | Out-Null
  Assert-WpsOwnership $empty (Read-WpsDocument)
  Assert-NoUnrecordedCertificate $empty
}
function Find-Application([string]$Executable) {
  foreach ($base in @('HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths','HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths','HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths')) {
    $key = Get-Item -LiteralPath (Join-Path $base $Executable) -ErrorAction SilentlyContinue
    if ($key) { $value = $key.GetValue(''); if ($value -and (Test-Path -LiteralPath $value)) { return $value } }
  }
  if ($Executable -in @('WINWORD.EXE','EXCEL.EXE')) {
    foreach ($base in @($env:ProgramFiles,${env:ProgramFiles(x86)})) {
      if (-not $base) { continue }
      $value = Join-Path $base "Microsoft Office\root\Office16\$Executable"
      if (Test-Path -LiteralPath $value) { return $value }
    }
  }
  if ($Executable -ieq 'wps.exe') {
    # Custom WPS installations may omit App Paths. Use the executable of an
    # already-running writer, rather than guessing a location or a file association.
    try { $processes = @(Get-Process -Name wps -ErrorAction SilentlyContinue) } catch { $processes = @() }
    foreach ($process in $processes) {
      try {
        $value = $process.Path
        if ($value -and [IO.Path]::IsPathRooted($value) -and [IO.Path]::GetFullPath($value) -eq $value -and [IO.Path]::GetFileName($value) -ieq $Executable -and (Test-Path -LiteralPath $value -PathType Leaf)) { return $value }
      } catch { continue } # Exited or inaccessible processes must not block inspection.
    }
  }
  return $null
}
function Assert-PortFree([int]$Port,[string]$Address) {
  $listener = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Parse($Address),$Port)
  try { $listener.Start() } catch { throw "PORT_IN_USE:$Port" } finally { $listener.Stop() }
}
function Assert-Package([bool]$UseWps,[bool]$UseOffice) {
  $required = @('site\index.html','runtime\node.exe','app\server.mjs','app\site-policy.mjs','app\local-office.mjs','app\local-office.ps1','samples\OfficeHelper-Sample.docx','samples\OfficeHelper-Sample.xlsx')
  if ($UseOffice) { $required += 'manifests\office.xml' }
  if ($UseWps) { $required += @('site\wps\writer\ribbon.xml','site\wps\sheet\ribbon.xml') }
  foreach ($file in $required) { if (-not (Test-Path -LiteralPath (Join-Path $PackageRoot $file) -PathType Leaf)) { throw 'PACKAGE_INCOMPLETE' } }
  if ($UseOffice) {
    $manifest = New-Object Xml.XmlDocument
    $manifest.Load((Join-Path $PackageRoot 'manifests\office.xml'))
    if ($manifest.DocumentElement.LocalName -ne 'OfficeApp' -or $manifest.DocumentElement.Id -ne $officeId) { throw 'PACKAGE_INCOMPLETE' }
  }
  if ($UseWps) {
    $publish = Join-Path $env:APPDATA 'kingsoft\wps\jsaddons\publish.xml'
    if (Test-Path -LiteralPath $publish) {
      $xml = New-Object Xml.XmlDocument
      try { $xml.Load($publish) } catch { throw 'WPS_CONFIG_UNEXPECTED' }
      if ($xml.DocumentElement.Name -ne 'jsplugins') { throw 'WPS_CONFIG_UNEXPECTED' }
    }
  }
}
$configurationMutex = $null
$configurationLocked = $false
try {
  if ($Action -in @('Prepare','Remove')) {
    # Different portable state directories still share HKCU and WPS configuration.
    # Serialize this product's changes for the current Windows user.
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $configurationMutex = New-Object Threading.Mutex($false,('Local\OfficeHelperPortable.Configuration.' + $sid))
    try { $configurationLocked = $configurationMutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $configurationLocked = $true }
    if (-not $configurationLocked) { throw 'CONFIGURATION_BUSY: Another portable configuration operation is running.' }
  }
  $settings = if ($Action -eq 'Remove') { $null } else { Read-Settings }
  $applications = @{ word=(Find-Application 'WINWORD.EXE'); excel=(Find-Application 'EXCEL.EXE'); wps=(Find-Application 'wps.exe') }
  if ($Action -eq 'Inspect') {
    $result = @{ ok=$true; applications=$applications; hosts=$settings.hosts; allowCertificateMaintenance=[bool]$settings.allowCertificateMaintenance; certificate=(Get-HelperCertificateStatus -StateDirectory $certificateDirectory) }
  } elseif ($Action -eq 'Prepare') {
    $useOffice = $Hosts -in @('Office','Both')
    $useWps = $Hosts -in @('Wps','Both')
    if ($useOffice -and -not ($applications.word -or $applications.excel)) { throw 'OFFICE_NOT_FOUND' }
    if ($useWps -and -not $applications.wps) { throw 'WPS_NOT_FOUND' }
    Assert-Package $useWps $useOffice
    Assert-PortFree 18765 '127.0.0.1'
    if ($useOffice) { Assert-PortFree 18766 '127.0.0.1'; Assert-PortFree 18766 '::1' }
    $previous = Read-Ownership
    if (-not $previous) { $previous = New-Ownership }
    # Complete every selected-host collision check before trust, manifest or
    # registration writes. Missing receipts never authorize adopting old entries.
    $officeBefore = $null
    if ($useOffice) { $officeBefore = Assert-OfficeOwnership $previous; Assert-NoUnrecordedCertificate $previous }
    if ($useWps) { Assert-WpsOwnership $previous (Read-WpsDocument) }
    $owned = ($previous | ConvertTo-Json -Depth 8) | ConvertFrom-Json
    $sourceManifest = Join-Path $PackageRoot 'manifests\office.xml'
    $sourceHash = $null
    if ($useOffice) {
      $sourceHash = Get-FileDigest $sourceManifest
      # Retain both sides of a manifest update until the registration succeeds.
      # A retry/removal can then recognize a crash before or after replacement.
      $hashes = @($sourceHash)
      if ($officeBefore.manifestHash -and $officeBefore.manifestHash -cne $sourceHash) { $hashes += $officeBefore.manifestHash }
      $owned.office = [pscustomobject]@{registryKind='String';registryData=$officeManifestPath;manifestHashes=$hashes}
      $owned.certificates = $true
      $certificateBefore=Get-MatchingCertificateInventory $previous
      $owned.certificateOwnership=[pscustomobject]@{stateDirectory=$certificateDirectory;states=@($certificateBefore)}
    }
    if ($useWps) {
      $document = New-Object Xml.XmlDocument
      $entries = @($wpsNames | ForEach-Object { [pscustomobject]@{name=$_;xml=(New-WpsEntry $document $_).OuterXml} })
      $owned.wps = [pscustomobject]@{publishPath=$wpsPublishPath;entries=$entries}
    }
    New-Item -ItemType Directory -Path $StateDirectory -Force | Out-Null
    Write-Json $ownershipPath $owned
    $cert = $null
    if ($useOffice) {
      $permitted = $AllowTrust -or $settings.allowCertificateMaintenance
      $cert = Ensure-HelperCertificate -StateDirectory $certificateDirectory -AllowTrust:$permitted -OwnershipObserver ${function:Update-CertificateOwnership}
      Assert-OfficeOwnership $previous | Out-Null
      Write-OfficeManifest $sourceManifest $sourceHash
      Ensure-OfficeRegistryKey
      $registrationBefore = Assert-OfficeOwnership $owned
      # The stable manifest path needs no rewrite when registration already
      # matches. Without -Force, a competing newly-created value is preserved.
      if (-not $registrationBefore.registration) { New-ItemProperty -Path $registryPath -Name $officeId -Value $officeManifestPath -PropertyType String -ErrorAction Stop | Out-Null }
      $owned.office.manifestHashes = @($sourceHash)
      Write-Json $ownershipPath $owned
    }
    if ($useWps) { Prepare-Wps $previous $owned }
    $sampleDirectory = Join-Path $StateDirectory 'samples'
    Assert-NotReparsePoint $sampleDirectory
    New-Item -ItemType Directory -Path $sampleDirectory -Force | Out-Null
    foreach ($extension in 'docx','xlsx') { Resolve-PortableSample $extension -Prepare | Out-Null }
    Write-Json $settingsPath @{ allowCertificateMaintenance=([bool]$settings.allowCertificateMaintenance -or [bool]$AllowTrust); hosts=$Hosts }
    $config = @{ siteDirectory=(Join-Path $PackageRoot 'site'); httpPort=18765; httpsPort=18766; office=$useOffice; certificatePath=$null; privateKeyPath=$null }
    if ($useOffice) { $config.certificatePath=$cert.certificatePath; $config.privateKeyPath=$cert.privateKeyPath }
    $configPath = Join-Path $StateDirectory 'runtime.json'
    Write-Json $configPath $config
    $result = @{ ok=$true; configPath=$configPath; certificate=$cert; hosts=$Hosts }
  } elseif ($Action -eq 'Remove') {
    $owned = Read-Ownership
    if (-not $owned) {
      # A clean first run is a no-op. Legacy or copied configuration requires
      # explicit migration; fixed IDs/names are never proof of ownership.
      try { Assert-NoUnrecordedConfiguration } catch { throw ('OWNERSHIP_REQUIRED: No valid installation record; existing configuration was left unchanged. ' + $_.Exception.Message) }
      $result = @{ ok=$true; removed=$true }
      $result | ConvertTo-Json -Depth 8 -Compress
      return
    }
    $removeErrors = @()
    try { Remove-Wps $owned } catch { $removeErrors += 'WPS: ' + $_.Exception.Message }
    try { Remove-Office $owned } catch { $removeErrors += 'Office: ' + $_.Exception.Message }
    if ($owned.certificates) {
      try {
        Assert-NoUnrecordedCertificate $owned
        Remove-HelperCertificate -StateDirectory $certificateDirectory -OwnershipObserver ${function:Update-CertificateOwnership} | Out-Null
        $owned.certificates = $false
        Write-Json $ownershipPath $owned
      } catch { $removeErrors += 'Certificate: ' + $_.Exception.Message }
    }
    try { Write-Json $settingsPath @{ allowCertificateMaintenance=$false; hosts='Both' } } catch { $removeErrors += 'Settings: ' + $_.Exception.Message }
    if ($removeErrors.Count -gt 0) { throw ('REMOVE_PARTIAL: ' + ($removeErrors -join '; ')) }
    $result = @{ ok=$true; removed=$true }
  } else {
    $name = @{ OpenWord='word'; OpenExcel='excel'; OpenWps='wps' }[$Action]
    $executable = $applications[$name]
    if (-not $executable) { throw 'APPLICATION_NOT_FOUND' }
    if ($name -eq 'wps') { Start-Process -FilePath $executable -WindowStyle Normal }
    else {
      $extension = if ($name -eq 'word') { 'docx' } else { 'xlsx' }
      $sample = Resolve-PortableSample $extension
      # /x limits Word's DDE startup and creates a separate Excel instance.
      # Keep the sample visible without touching existing Office processes.
      Start-Process -FilePath $executable -ArgumentList @('/x', ('"' + $sample + '"')) -WindowStyle Normal
    }
    $result = @{ ok=$true }
  }
  $result | ConvertTo-Json -Depth 8 -Compress
} catch {
  @{ ok=$false; error=$_.Exception.Message } | ConvertTo-Json -Compress
  exit 1
} finally {
  if ($configurationLocked) { $configurationMutex.ReleaseMutex() }
  if ($configurationMutex) { $configurationMutex.Dispose() }
}
