param(
  [ValidateSet('Inspect','Prepare','Remove','OpenWps')][string]$Action = 'Inspect',
  [string]$PackageRoot = (Split-Path -Parent $PSScriptRoot),
  [string]$StateDirectory = (Join-Path $env:LOCALAPPDATA 'OfficeHelperWpsPortable')
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = New-Object Text.UTF8Encoding($false)
$PackageRoot = [IO.Path]::GetFullPath($PackageRoot).TrimEnd('\')
$StateDirectory = [IO.Path]::GetFullPath($StateDirectory).TrimEnd('\')
$ownershipPath = Join-Path $StateDirectory 'ownership.json'
$wpsNames = @('OfficeHelperPortableWriter','OfficeHelperPortableSheet')
$wpsPublishPath = [IO.Path]::GetFullPath((Join-Path $env:APPDATA 'kingsoft\wps\jsaddons\publish.xml'))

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
function Get-BytesDigest([byte[]]$Bytes) {
  $sha = [Security.Cryptography.SHA256]::Create()
  try { return [BitConverter]::ToString($sha.ComputeHash($Bytes)).Replace('-','').ToLowerInvariant() }
  finally { $sha.Dispose() }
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
function Test-WpsEntryXml([Xml.XmlElement]$Entry,[string]$ExpectedXml) {
  # WPS rewrites attribute order and empty-element syntax. Compare the complete
  # empty element and attribute set, never a selected subset of mount fields.
  $document = New-Object Xml.XmlDocument
  $document.PreserveWhitespace = $true
  $document.XmlResolver = $null
  $settings = New-Object Xml.XmlReaderSettings
  $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
  $settings.XmlResolver = $null
  $text = New-Object IO.StringReader($ExpectedXml)
  $reader = $null
  try {
    $reader = [Xml.XmlReader]::Create($text,$settings)
    $document.Load($reader)
  } catch { return $false }
  finally { if ($reader) { $reader.Dispose() }; $text.Dispose() }
  $expected = $document.DocumentElement
  if ($document.ChildNodes.Count -ne 1 -or $null -eq $Entry -or $null -eq $expected -or
      $Entry.get_Name() -cne $expected.get_Name() -or $Entry.get_NamespaceURI() -cne $expected.get_NamespaceURI() -or
      $Entry.get_HasChildNodes() -or $expected.get_HasChildNodes() -or $Entry.get_Attributes().Count -ne $expected.get_Attributes().Count) { return $false }
  foreach ($attribute in $expected.get_Attributes()) {
    $actual = $Entry.GetAttributeNode($attribute.get_Name())
    if ($null -eq $actual -or $actual.get_NamespaceURI() -cne $attribute.get_NamespaceURI() -or $actual.get_Value() -cne $attribute.get_Value()) { return $false }
  }
  return $true
}
function Read-Ownership {
  Assert-NotReparsePoint $StateDirectory
  Assert-NotReparsePoint $ownershipPath
  if (-not [IO.File]::Exists($ownershipPath)) { return $null }
  try {
    $owned = [IO.File]::ReadAllText($ownershipPath) | ConvertFrom-Json -ErrorAction Stop
    if ($owned.schemaVersion -ne 2 -or $owned.instanceId -isnot [string] -or $owned.instanceId -cnotmatch '^[a-f0-9]{32}$' -or $owned.stateDirectory -cne $StateDirectory -or $null -eq $owned.PSObject.Properties['wps']) { throw 'Invalid ownership header.' }
    if ($null -ne $owned.wps) {
      if ($owned.wps.publishPath -cne $wpsPublishPath -or @($owned.wps.entries).Count -lt 1 -or @($owned.wps.entries).Count -gt 2) { throw 'Invalid WPS ownership target.' }
      $names = @{}
      $document = New-Object Xml.XmlDocument
      foreach ($entry in @($owned.wps.entries)) {
        if ($entry.name -isnot [string] -or $entry.xml -isnot [string] -or $entry.name -cnotin $wpsNames -or $names.ContainsKey($entry.name) -or -not (Test-WpsEntryXml (New-WpsEntry $document $entry.name) $entry.xml)) { throw 'Invalid WPS ownership entry.' }
        $names[$entry.name] = $true
      }
    }
    return $owned
  } catch { throw ('OWNERSHIP_INVALID: ' + $_.Exception.Message) }
}
function New-Ownership {
  return [pscustomobject]@{schemaVersion=2;instanceId=[Guid]::NewGuid().ToString('N');stateDirectory=$StateDirectory;wps=$null}
}

function Read-WpsSource {
  Assert-NotReparsePoint ([IO.Path]::GetDirectoryName($wpsPublishPath))
  Assert-NotReparsePoint $wpsPublishPath
  $exists = [IO.File]::Exists($wpsPublishPath)
  $bytes = if ($exists) { ,[IO.File]::ReadAllBytes($wpsPublishPath) } else { $null }
  $hash = if ($exists) { Get-BytesDigest $bytes } else { $null }
  return [pscustomobject]@{exists=$exists;bytes=$bytes;sha256=$hash}
}
function Read-WpsDocument([ref]$Source) {
  $current = Read-WpsSource
  $xml = New-Object Xml.XmlDocument
  $xml.PreserveWhitespace = $true
  $xml.XmlResolver = $null
  try {
    if ($current.exists) {
      $stream = [IO.MemoryStream]::new([byte[]]$current.bytes, $false)
      try { $xml.Load($stream) } finally { $stream.Dispose() }
    } else { $xml.LoadXml('<jsplugins/>') }
  }
  catch { throw 'WPS_CONFIG_UNEXPECTED' }
  if ($xml.DocumentElement.Name -ne 'jsplugins') { throw 'WPS_CONFIG_UNEXPECTED' }
  if ($null -ne $Source) { $Source.Value = $current }
  return ,$xml
}
function Assert-WpsSourceUnchanged($Source) {
  try { $current = Read-WpsSource }
  catch { throw ('WPS_CONFIG_CHANGED: Cannot recheck the shared WPS configuration. ' + $_.Exception.Message) }
  if ($null -eq $Source -or $current.exists -ne $Source.exists -or $current.sha256 -cne $Source.sha256) {
    throw 'WPS_CONFIG_CHANGED: The shared WPS configuration changed; the latest file was left unchanged. Retry the operation.'
  }
}
function Get-WpsNamedEntries($Document,[string]$Name) {
  return @($Document.DocumentElement.ChildNodes | Where-Object { $_.NodeType -eq 'Element' -and $_.GetAttribute('name') -ceq $Name })
}
function Assert-WpsOwnership($Owned,$Document) {
  foreach ($name in $wpsNames) {
    $entries = @(Get-WpsNamedEntries $Document $name)
    $ownedEntries = if ($null -ne $Owned -and $null -ne $Owned.wps) { @($Owned.wps.entries) } else { @() }
    $records = @($ownedEntries | Where-Object { $_.name -ceq $name })
    if ($entries.Count -gt 0 -and ($records.Count -ne 1 -or $entries.Count -ne 1 -or -not (Test-WpsEntryXml $entries[0] $records[0].xml))) { throw ('OWNERSHIP_CONFLICT: WPS entry is not owned or has changed: ' + $name) }
  }
}
function Save-WpsDocument($Document,$Source) {
  Assert-WpsSourceUnchanged $Source
  $directory = [IO.Path]::GetDirectoryName($wpsPublishPath)
  $backup = Join-Path $StateDirectory 'backups'
  [void][IO.Directory]::CreateDirectory($backup)
  [void][IO.Directory]::CreateDirectory($directory)
  $temp = $wpsPublishPath + '.' + [Guid]::NewGuid().ToString('N') + '.tmp'
  $previous = $temp + '.previous'
  $archive = Join-Path $backup ('publish-' + [Guid]::NewGuid().ToString('N') + '.xml')
  $currentArchive = $null
  try {
    $Document.Save($temp)
    if ($Source.exists) {
      [IO.File]::WriteAllBytes($archive,[byte[]]$Source.bytes)
      $currentArchive = $archive
      # Copying a previous file preserves its old LastWriteTime. Set the
      # archive timestamp for this save explicitly so retention measures the
      # snapshot's creation time rather than the source file's age.
      [IO.File]::SetLastWriteTimeUtc($currentArchive,[DateTime]::UtcNow)
    }
    # Recheck after serialization: WPS and other add-ins do not share our mutex.
    Assert-WpsSourceUnchanged $Source
    if ($Source.exists) {
      [IO.File]::Replace($temp,$wpsPublishPath,$previous)
      # Roaming APPDATA and local state may be on different volumes. Keep the
      # replacement backup beside publish.xml until its exact bytes are archived.
      [IO.File]::Copy($previous,$archive,$true)
      $currentArchive = $archive
      [IO.File]::SetLastWriteTimeUtc($currentArchive,[DateTime]::UtcNow)
      [IO.File]::Delete($previous)
    } else { [IO.File]::Move($temp,$wpsPublishPath) }
    # Keep local recovery copies useful while bounding persistent state. Retain
    # at most 20 recent snapshots and discard copies older than 90 days.
    try {
      $cutoff = [DateTime]::UtcNow.AddDays(-90)
      $archives = @(Get-ChildItem -LiteralPath $backup -Filter 'publish-*.xml' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTimeUtc -Descending)
      foreach ($item in $archives) {
        if ($item.FullName -cne $currentArchive -and $item.LastWriteTimeUtc -lt $cutoff) { Remove-Item -LiteralPath $item.FullName -Force }
      }
      $recent = @($archives | Where-Object { $_.FullName -ceq $currentArchive -or $_.LastWriteTimeUtc -ge $cutoff })
      if ($recent.Count -gt 20) {
        foreach ($item in $recent[20..($recent.Count - 1)]) {
          if ($item.FullName -cne $currentArchive) { Remove-Item -LiteralPath $item.FullName -Force }
        }
      }
    } catch { }
  } finally {
    if ([IO.File]::Exists($temp)) { [IO.File]::Delete($temp) }
  }
}
function Prepare-Wps($Previous,$Owned) {
  $source = $null
  $xml = Read-WpsDocument ([ref]$source)
  Assert-WpsOwnership $Previous $xml
  foreach ($record in @($Owned.wps.entries)) {
    foreach ($entry in @(Get-WpsNamedEntries $xml $record.name)) { [void]$xml.DocumentElement.RemoveChild($entry) }
    [void]$xml.DocumentElement.AppendChild((New-WpsEntry $xml $record.name))
  }
  Save-WpsDocument $xml $source
}
function Remove-Wps($Owned) {
  $source = $null
  $xml = Read-WpsDocument ([ref]$source)
  $remaining = @(); $conflicts = @(); $changed = $false
  $records = if ($null -ne $Owned -and $null -ne $Owned.wps) { @($Owned.wps.entries) } else { @() }
  foreach ($name in $wpsNames) {
    $entries = @(Get-WpsNamedEntries $xml $name)
    $record = @($records | Where-Object { $_.name -ceq $name })
    if ($record.Count -eq 0) {
      if ($entries.Count -gt 0) { $conflicts += $name }
    } elseif ($entries.Count -eq 1 -and (Test-WpsEntryXml $entries[0] $record[0].xml)) {
      [void]$xml.DocumentElement.RemoveChild($entries[0]); $changed = $true
    } elseif ($entries.Count -gt 0) { $remaining += $record[0]; $conflicts += $name }
  }
  if ($changed) { Save-WpsDocument $xml $source } else { Assert-WpsSourceUnchanged $source }
  if ($null -ne $Owned -and $null -ne $Owned.wps) {
    $updated = ($Owned | ConvertTo-Json -Depth 8) | ConvertFrom-Json
    if ($remaining.Count) { $updated.wps.entries = @($remaining) } else { $updated.wps = $null }
    Write-Json $ownershipPath $updated
    $Owned.wps = $updated.wps
  }
  if ($conflicts.Count) { throw ('OWNERSHIP_CONFLICT: WPS entries changed or are ambiguous: ' + ($conflicts -join ', ')) }
}
function Find-Application([string]$Executable) {
  foreach ($base in @('HKCU:\Software\Microsoft\Windows\CurrentVersion\App Paths','HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths','HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths')) {
    $key = Get-Item -LiteralPath (Join-Path $base $Executable) -ErrorAction SilentlyContinue
    if ($key) { $value = $key.GetValue(''); if ($value -and (Test-Path -LiteralPath $value)) { return $value } }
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
function Assert-Package {
  foreach ($file in @('site\index.html','runtime\node.exe','app\server.mjs','app\local-office.mjs','app\local-office.ps1','app\site-policy.mjs','site\wps\writer\ribbon.xml','site\wps\sheet\ribbon.xml')) {
    if (-not (Test-Path -LiteralPath (Join-Path $PackageRoot $file) -PathType Leaf)) { throw 'PACKAGE_INCOMPLETE' }
  }
}
$configurationMutex = $null
$configurationLocked = $false
$ownershipInspected = $false
try {
  if ($Action -in @('Prepare','Remove')) {
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $configurationMutex = New-Object Threading.Mutex($false,('Local\OfficeHelperPortable.Configuration.' + $sid))
    try { $configurationLocked = $configurationMutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $configurationLocked = $true }
    if (-not $configurationLocked) { throw 'CONFIGURATION_BUSY' }
  }
  $applications = @{ wps=(Find-Application 'wps.exe') }
  if ($Action -eq 'Inspect') {
    $owned = Read-Ownership
    $ownershipInspected = $true
    $xml = Read-WpsDocument
    Assert-WpsOwnership $owned $xml
    $mounted = $false
    if ($null -ne $owned -and $null -ne $owned.wps) {
      foreach ($record in @($owned.wps.entries)) {
        if (@(Get-WpsNamedEntries $xml $record.name).Count -eq 1) { $mounted = $true }
      }
    }
    $result = @{ok=$true;applications=$applications;mounted=$mounted;ownershipKnown=$true;cleanupPending=($null -ne $owned -and $null -ne $owned.wps)}
  } elseif ($Action -eq 'Prepare') {
    if (-not $applications.wps) { throw 'WPS_NOT_FOUND' }
    Assert-Package
    Assert-PortFree 18765 '127.0.0.1'
    $previous = Read-Ownership
    if (-not $previous) { $previous = New-Ownership }
    Assert-WpsOwnership $previous (Read-WpsDocument)
    $owned = ($previous | ConvertTo-Json -Depth 8) | ConvertFrom-Json
    $document = New-Object Xml.XmlDocument
    $entries = @($wpsNames | ForEach-Object { [pscustomobject]@{name=$_;xml=(New-WpsEntry $document $_).OuterXml} })
    $owned.wps = [pscustomobject]@{publishPath=$wpsPublishPath;entries=$entries}
    Assert-NotReparsePoint $StateDirectory
    [void][IO.Directory]::CreateDirectory($StateDirectory)
    Write-Json $ownershipPath $owned
    try {
      Prepare-Wps $previous $owned
      $configPath = Join-Path $StateDirectory 'runtime.json'
      Assert-NotReparsePoint $configPath
      Write-Json $configPath @{siteDirectory=(Join-Path $PackageRoot 'site');httpPort=18765}
    } catch {
      $problem = $_.Exception.Message
      try { Remove-Wps $owned } catch { $problem += '; CLEANUP_PENDING: ' + $_.Exception.Message }
      throw $problem
    }
    $result = @{ok=$true;configPath=$configPath;mounted=$true}
  } elseif ($Action -eq 'Remove') {
    $owned = Read-Ownership
    $ownershipInspected = $true
    Remove-Wps $owned
    if ($owned) {
      $configPath = Join-Path $StateDirectory 'runtime.json'
      Assert-NotReparsePoint $configPath
      if ([IO.File]::Exists($configPath)) { [IO.File]::Delete($configPath) }
    }
    $result = @{ok=$true;removed=$true}
  } else {
    if (-not $applications.wps) { throw 'WPS_NOT_FOUND' }
    Start-Process -FilePath $applications.wps -WindowStyle Normal
    $result = @{ok=$true}
  }
  $result | ConvertTo-Json -Depth 8 -Compress
} catch {
  @{ok=$false;error=$_.Exception.Message;ownershipKnown=$ownershipInspected;cleanupPending=($ownershipInspected -and $null -ne $owned -and $null -ne $owned.wps)} | ConvertTo-Json -Compress
  exit 1
} finally {
  if ($configurationLocked) { $configurationMutex.ReleaseMutex() }
  if ($configurationMutex) { $configurationMutex.Dispose() }
}
