# Windows PowerShell 5.1. Run the actual controller and certificate lifecycle in
# a child process, mocking only OS trust/issuance, registry and host boundaries.
# All filesystem writes go to a unique TEMP tree. No OS registry/trust changes.
$ErrorActionPreference='Stop'
# npm may inherit PowerShell Core modules. Use the desktop version for Get-FileHash.
Import-Module (Join-Path $PSHOME 'Modules\Microsoft.PowerShell.Utility\Microsoft.PowerShell.Utility.psd1') -ErrorAction Stop
$controllerSource=Join-Path $PSScriptRoot '..\..\portable\controller.ps1'
$controllerText=[IO.File]::ReadAllText($controllerSource)
$certificateText=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\portable\certificates.ps1'))
$sampleHelperText=[IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\scripts\open-office-samples.ps1'))
$testRoot=Join-Path $env:TEMP ('OfficeHelperControllerTests-'+[Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory($testRoot)
$script:passed=0
$script:failures=New-Object 'Collections.Generic.List[string]'
function Assert-True { param([bool]$Condition,[string]$Message) if(-not $Condition){throw $Message} }
function Write-TestFile { param([string]$Path,[string]$Content) [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($Path)); [IO.File]::WriteAllText($Path,$Content,(New-Object Text.UTF8Encoding($false))) }
function Test-Case { param([string]$Name,[scriptblock]$Body) try { & $Body; $script:passed++; Write-Output ('PASS: '+$Name) } catch { $script:failures.Add($Name+': '+$_.Exception.Message); Write-Output ('FAIL: '+$Name+': '+$_.Exception.Message) } }
function Invoke-DesktopPowerShell {
  param([string[]]$ArgumentList)
  $info=New-Object Diagnostics.ProcessStartInfo
  $info.FileName=Join-Path ([Environment]::GetFolderPath('System')) 'WindowsPowerShell\v1.0\powershell.exe'
  $info.Arguments=(@($ArgumentList|ForEach-Object {'"'+($_ -replace '(\\*)"','$1$1\"' -replace '(\\+)$','$1$1')+'"'}) -join ' ')
  $info.UseShellExecute=$false;$info.CreateNoWindow=$true;$info.RedirectStandardOutput=$true;$info.RedirectStandardError=$true
  $info.StandardOutputEncoding=New-Object Text.UTF8Encoding($false);$info.StandardErrorEncoding=$info.StandardOutputEncoding
  $info.EnvironmentVariables['PSModulePath']=Join-Path ([IO.Path]::GetDirectoryName($info.FileName)) 'Modules'
  $process=New-Object Diagnostics.Process
  $process.StartInfo=$info
  try {
    [void]$process.Start()
    $output=$process.StandardOutput.ReadToEndAsync();$errors=$process.StandardError.ReadToEndAsync()
    $process.WaitForExit();[Threading.Tasks.Task]::WaitAll(@($output,$errors))
    return [pscustomobject]@{exitCode=$process.ExitCode;output=$output.Result;errors=$errors.Result}
  } finally {$process.Dispose()}
}

$fakeCertificates=@'
$script:realEnsureCertificate=${function:Ensure-HelperCertificate}
$script:realRemoveCertificate=${function:Remove-HelperCertificate}
function Get-HelperCertificateClock {
  $path=Join-Path $env:HELPER_TEST_ROOT 'clock.txt'
  if([IO.File]::Exists($path)){return [DateTime]::Parse([IO.File]::ReadAllText($path)).ToUniversalTime()}
  return [DateTime]::UtcNow
}
function Get-HelperTrustedCertificate {
  param([string]$Thumbprint)
  $path=Join-Path $env:HELPER_TEST_ROOT ('trust\'+$Thumbprint+'.cer')
  if([IO.File]::Exists($path)){return New-Object Security.Cryptography.X509Certificates.X509Certificate2 -ArgumentList @(,[IO.File]::ReadAllBytes($path))}
  return $null
}
function Add-HelperCertificateTrust {
  param([Security.Cryptography.X509Certificates.X509Certificate2]$Certificate)
  [void][IO.Directory]::CreateDirectory((Join-Path $env:HELPER_TEST_ROOT 'trust'))
  [IO.File]::WriteAllBytes((Join-Path $env:HELPER_TEST_ROOT ('trust\'+$Certificate.Thumbprint+'.cer')),$Certificate.RawData)
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'store-trace.txt'),('add:'+$Certificate.Thumbprint+"`n"))
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'tamper-after-store-add'))){[IO.File]::WriteAllText((Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\certificates\external.empty'),'');throw 'Injected external change after store write.'}
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-store-add'))){throw 'Injected store add failure.'}
}
function Remove-HelperCertificateTrust {
  param([string]$Thumbprint)
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'store-trace.txt'),('remove:'+$Thumbprint+"`n"))
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-store-remove'))){throw 'Injected store removal failure.'}
  [IO.File]::Delete((Join-Path $env:HELPER_TEST_ROOT ('trust\'+$Thumbprint+'.cer')))
}
function New-HelperCertificateMaterial {
  param([string]$VersionDirectory)
  $rsa=[Security.Cryptography.RSA]::Create(2048);$certificate=$null
  try {
    $clock=Get-HelperCertificateClock
    $request=[Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=Office Helper Portable localhost',$rsa,[Security.Cryptography.HashAlgorithmName]::SHA256,[Security.Cryptography.RSASignaturePadding]::Pkcs1)
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509BasicConstraintsExtension]::new($false,$false,0,$true))
    $oids=Microsoft.PowerShell.Utility\New-Object Security.Cryptography.OidCollection;[void]$oids.Add((Microsoft.PowerShell.Utility\New-Object Security.Cryptography.Oid('1.3.6.1.5.5.7.3.1')))
    $request.CertificateExtensions.Add([Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension]::new($oids,$false))
    $san=[Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder]::new();$san.AddDnsName('localhost');$san.AddIpAddress([Net.IPAddress]::Parse('127.0.0.1'));$request.CertificateExtensions.Add($san.Build())
    $certificate=$request.CreateSelfSigned([DateTimeOffset]$clock.AddMinutes(-5),[DateTimeOffset]$clock.AddDays(30))
    [OfficeHelperPortable.CertificateCrypto]::WriteMaterial($certificate,(Join-Path $VersionDirectory 'localhost.crt'),(Join-Path $VersionDirectory 'localhost.key'))
    return $certificate.Thumbprint
  }finally{if($certificate){$certificate.Dispose()};$rsa.Dispose()}
}
function Ensure-HelperCertificate {
  param([string]$StateDirectory,[switch]$AllowTrust,[switch]$ForceRenew,[scriptblock]$OwnershipObserver)
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'trace.txt'),('ensure:'+ [bool]$AllowTrust+"`n"))
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-certificate-before'))){throw 'Injected certificate setup failure before mutation.'}
  $value=& $script:realEnsureCertificate -StateDirectory $StateDirectory -AllowTrust:$AllowTrust -ForceRenew:$ForceRenew -OwnershipObserver $OwnershipObserver
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-certificate-after'))){throw 'Injected certificate setup failure after mutation.'}
  return $value
}
function Remove-HelperCertificate {
  param([string]$StateDirectory,[scriptblock]$OwnershipObserver)
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'trace.txt'),"remove-certificate`n")
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-certificate-remove'))){throw 'Injected certificate removal failure.'}
  return & $script:realRemoveCertificate -StateDirectory $StateDirectory -OwnershipObserver $OwnershipObserver
}
'@

$wrapper=@'
param([string]$TestRoot,[string]$PackageRoot,[string]$Action,[string]$Hosts,[switch]$AllowTrust,[switch]$AllowAppLaunch)
$ErrorActionPreference='Stop'
$env:HELPER_TEST_ROOT=$TestRoot
$env:HELPER_TEST_ALLOW_LAUNCH=[string][bool]$AllowAppLaunch
$env:APPDATA=Join-Path $TestRoot 'roaming'
$env:LOCALAPPDATA=Join-Path $TestRoot 'local'
$env:ProgramFiles=Join-Path $TestRoot 'programs'
${env:ProgramFiles(x86)}=Join-Path $TestRoot 'programs-x86'
$global:apps=Get-Content -LiteralPath (Join-Path $TestRoot 'apps.json') -Raw | ConvertFrom-Json
function Read-TestRegistry { $p=Join-Path $env:HELPER_TEST_ROOT 'registry.json'; if(Test-Path -LiteralPath $p){return Get-Content -LiteralPath $p -Raw|ConvertFrom-Json}; return [pscustomobject]@{} }
function Save-TestRegistry($Value){[IO.File]::WriteAllText((Join-Path $env:HELPER_TEST_ROOT 'registry.json'),($Value|ConvertTo-Json -Depth 5))}
function Get-Item {
  [CmdletBinding()]param([string]$LiteralPath,[string]$Path,[switch]$Force)
  $p=if($LiteralPath){$LiteralPath}else{$Path}
  if($p -eq 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'){
    if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'office-key-missing'))){Write-Error -Message 'Test registry key does not exist.' -Category ObjectNotFound;return}
    if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'lock-ownership-after-manifest')) -and -not $global:receiptLock){
      $receiptPath=Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\ownership.json';$manifestPath=Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\office-manifest.xml'
      if([IO.File]::Exists($receiptPath) -and [IO.File]::Exists($manifestPath)){
        $receipt=Get-Content -LiteralPath $receiptPath -Raw|ConvertFrom-Json
        if(@($receipt.office.manifestHashes).Count -eq 2 -and (Get-FileHash -LiteralPath $manifestPath -Algorithm SHA256).Hash.ToLowerInvariant() -ceq $receipt.office.manifestHashes[0]){$global:receiptLock=[IO.File]::Open($receiptPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)}
      }
    }
    $key=[pscustomobject]@{Values=(Read-TestRegistry)}
    $key|Add-Member ScriptMethod GetValueNames {return @($this.Values.PSObject.Properties.Name)}
    $key|Add-Member ScriptMethod GetValueKind {param($name) return [Microsoft.Win32.RegistryValueKind]$this.Values.$name.kind}
    $key|Add-Member ScriptMethod GetValue {param($name,$default,$options) return $this.Values.$name.data}
    $key|Add-Member ScriptMethod Dispose {}
    return $key
  }
  if($p -in @('HKCU:\Software','HKCU:\Software\Microsoft','HKCU:\Software\Microsoft\Office','HKCU:\Software\Microsoft\Office\16.0','HKCU:\Software\Microsoft\Office\16.0\WEF')){
    $key=[pscustomobject]@{};$key|Add-Member ScriptMethod Dispose {};return $key
  }
  if($p -match '^HK(CU|LM):'){
    $name=Split-Path -Leaf $p; $property=$global:apps.PSObject.Properties[$name]
    if($property -and $property.Value){$item=[pscustomobject]@{AppPath=[string]$property.Value}; $item|Add-Member ScriptMethod GetValue {param($name) return $this.AppPath}; return $item}; return $null
  }
  return Microsoft.PowerShell.Management\Get-Item @PSBoundParameters
}
function New-Item {
  [CmdletBinding()]param([string]$Path,[string]$Name,[string]$ItemType,[switch]$Force)
  if($Path -match '^HK(CU|LM):'){
    if($Force){throw 'Registry keys must never be recreated with Force.'}
    if($Path -ne 'HKCU:\Software\Microsoft\Office\16.0\WEF' -or $Name -ne 'Developer' -or -not [IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'office-key-missing'))){throw 'Existing or unexpected registry key creation.'}
    [IO.File]::Delete((Join-Path $env:HELPER_TEST_ROOT 'office-key-missing'))
    [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'trace.txt'),"office-key-create`n")
    return
  }
  if($ItemType -eq 'Directory' -and $Path -eq (Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\samples') -and [IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-samples-directory'))){throw 'Injected failure after host configuration writes.'}
  return Microsoft.PowerShell.Management\New-Item @PSBoundParameters
}
function New-ItemProperty {
  [CmdletBinding()]param([string]$Path,[string]$Name,$Value,[string]$PropertyType,[switch]$Force)
  if($Path -ne 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'){throw 'Unexpected registry target'}
  if($Force){throw 'A registry value must never overwrite a competing value with Force.'}
  $receipt=Get-Content -LiteralPath (Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\ownership.json') -Raw|ConvertFrom-Json
  if(-not $receipt.office -or $receipt.office.registryKind -cne $PropertyType -or $receipt.office.registryData -cne $Value){throw 'Registry mutation preceded durable ownership recording.'}
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-register-before'))){throw 'Injected registry failure before write.'}
  $r=Read-TestRegistry
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'race-register'))){$r|Add-Member NoteProperty $Name ([pscustomobject]@{kind='String';data='C:\external-race.xml'}) -Force;Save-TestRegistry $r}
  if($r.PSObject.Properties[$Name]){throw 'A competing registry value already exists.'}
  $r|Add-Member NoteProperty $Name ([pscustomobject]@{kind=$PropertyType;data=$Value}) -Force; Save-TestRegistry $r
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'trace.txt'),"office-register`n")
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'lock-ownership-after-register'))){$global:receiptLock=[IO.File]::Open((Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\ownership.json'),[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)}
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-register-after'))){throw 'Injected registry failure after write.'}
}
function Remove-ItemProperty {
  [CmdletBinding()]param([string]$Path,[string]$Name)
  if($Path -ne 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'){throw 'Unexpected registry target'}
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-office-remove'))){throw 'Injected registry removal failure.'}
  $r=Read-TestRegistry; $r.PSObject.Properties.Remove($Name); Save-TestRegistry $r
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'trace.txt'),"office-remove`n")
}
function Get-ItemProperty {
  [CmdletBinding()]param([string]$Path,[string]$Name)
  if($Path -ne 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'){throw 'Unexpected registry read'}
  $r=Read-TestRegistry
  if($r.PSObject.Properties[$Name]){return $r};return $null
}
function Copy-Item {
  [CmdletBinding()]param([string]$LiteralPath,[string]$Destination,[switch]$Force,[switch]$Recurse)
  if($LiteralPath -eq (Join-Path $env:APPDATA 'kingsoft\wps\jsaddons\publish.xml')){
    $receipt=Get-Content -LiteralPath (Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable\ownership.json') -Raw|ConvertFrom-Json
    if(-not $receipt.wps){throw 'WPS mutation preceded durable ownership recording.'}
    if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'fail-wps-save'))){throw 'Injected WPS save failure.'}
    if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'lock-wps-replace'))){$global:publishLock=[IO.File]::Open($LiteralPath,[IO.FileMode]::Open,[IO.FileAccess]::Read,[IO.FileShare]::Read)}
  }
  return Microsoft.PowerShell.Management\Copy-Item @PSBoundParameters
}
function Get-Process {
  [CmdletBinding()]param([string]$Name)
  [IO.File]::AppendAllText((Join-Path $env:HELPER_TEST_ROOT 'process-queries.txt'),($Name+"`n"))
  if($Name -ne 'wps'){throw 'Unexpected process discovery target'}
  if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'process-query-error'))){throw 'Injected process discovery error'}
  $path=Join-Path $env:HELPER_TEST_ROOT 'processes.json'
  $entries=Get-Content -LiteralPath $path -Raw|ConvertFrom-Json
  foreach($entry in $entries){
    if($entry.denied){$p=[pscustomobject]@{};$p|Add-Member ScriptProperty Path {throw 'Injected inaccessible process'}; $p}
    else{[pscustomobject]@{Path=$entry.path}}
  }
}
function New-Object {
  [CmdletBinding()]param([Parameter(Position=0)][string]$TypeName,[Parameter(Position=1)][object[]]$ArgumentList)
  if($TypeName -eq 'Net.Sockets.TcpListener'){
    $v=[pscustomobject]@{}
    $v|Add-Member ScriptMethod Start {if([IO.File]::Exists((Join-Path $env:HELPER_TEST_ROOT 'port-busy'))){throw 'Injected port conflict'}}
    $v|Add-Member ScriptMethod Stop {}; return $v
  }
  return Microsoft.PowerShell.Utility\New-Object @PSBoundParameters
}
function Start-Process {
  [CmdletBinding()]param([string]$FilePath,[string[]]$ArgumentList,[string]$WindowStyle)
  if($env:HELPER_TEST_ALLOW_LAUNCH -ne 'True'){throw 'Tests must not start real applications.'}
  $capture=@{filePath=$FilePath;arguments=$ArgumentList;windowStyle=$WindowStyle;windowStyleSpecified=$PSBoundParameters.ContainsKey('WindowStyle')}
  [IO.File]::WriteAllText((Join-Path $env:HELPER_TEST_ROOT 'launch.json'),($capture|ConvertTo-Json -Compress))
}
function Stop-Process { throw 'Opening a sample must not stop existing application processes.' }
& (Join-Path $TestRoot 'controller\controller.ps1') -Action $Action -Hosts $Hosts -AllowTrust:$AllowTrust -PackageRoot $PackageRoot -StateDirectory (Join-Path $env:LOCALAPPDATA 'OfficeHelperPortable')
exit $LASTEXITCODE
'@

$sampleHelperWrapper=@'
param([string]$TestRoot,[ValidateSet('Word','Excel')][string]$App)
$ErrorActionPreference='Stop'
$env:ProgramFiles=Join-Path $TestRoot 'programs'
function Start-Process {
  [CmdletBinding()]param([string]$FilePath,[string[]]$ArgumentList,[string]$WindowStyle)
  $capture=@{filePath=$FilePath;arguments=$ArgumentList;windowStyle=$WindowStyle;windowStyleSpecified=$PSBoundParameters.ContainsKey('WindowStyle')}
  [IO.File]::WriteAllText((Join-Path $TestRoot 'helper-launch.json'),($capture|ConvertTo-Json -Compress))
}
function Stop-Process { throw 'Opening a sample must not stop existing application processes.' }
& (Join-Path $TestRoot 'helper project\scripts\open-office-samples.ps1') -App $App
'@

function New-Scenario {
  $root=Join-Path $testRoot ([Guid]::NewGuid().ToString('N'))
  $package=Join-Path $root 'package one'
  foreach($path in @('site\index.html','runtime\node.exe','app\server.mjs','app\site-policy.mjs','app\local-office.mjs','app\local-office.ps1','site\wps\writer\ribbon.xml','site\wps\sheet\ribbon.xml','samples\OfficeHelper-Sample.docx','samples\OfficeHelper-Sample.xlsx')){Write-TestFile (Join-Path $package $path) ('fixture:'+ $path)}
  Write-TestFile (Join-Path $package 'manifests\office.xml') '<OfficeApp><Id>f5202c69-1f59-4e09-b510-829a3748a31b</Id></OfficeApp>'
  Write-TestFile (Join-Path $root 'controller\controller.ps1') $controllerText
  Write-TestFile (Join-Path $root 'controller\certificates.ps1') ($certificateText+"`n"+$fakeCertificates)
  Write-TestFile (Join-Path $root 'wrapper.ps1') $wrapper
  $apps=@{}
  foreach($name in @('WINWORD.EXE','EXCEL.EXE','wps.exe')){$file=Join-Path $root ('fake-apps\'+$name);Write-TestFile $file ''; $apps[$name]=$file}
  Write-TestFile (Join-Path $root 'apps.json') ($apps|ConvertTo-Json)
  Write-TestFile (Join-Path $root 'processes.json') '[]'
  Write-TestFile (Join-Path $root 'registry.json') (@{'existing-addon'=@{kind='String';data='C:\existing.xml'};'26b5f5ec-853a-4c06-9c1c-8ac9ea33421a'=@{kind='String';data='C:\dev.xml'}}|ConvertTo-Json -Depth 5)
  $publish=Join-Path $root 'roaming\kingsoft\wps\jsaddons\publish.xml'
  Write-TestFile $publish '<jsplugins><!--keep-comment--><jspluginonline name="ExistingPlugin" url="https://example.test/"/><jspluginonline name="OfficeHelperWriter" url="http://127.0.0.1:5173/wps/writer/"/><jspluginonline name="OfficeHelperSheet" url="http://127.0.0.1:5173/wps/sheet/"/></jsplugins>'
  return [pscustomobject]@{root=$root;package=$package;publish=$publish;state=(Join-Path $root 'local\OfficeHelperPortable')}
}
function Invoke-ControllerTest {
  param($Scenario,[string]$Action='Prepare',[string]$Hosts='Both',[switch]$AllowTrust,[switch]$AllowAppLaunch,[string]$PackageRoot)
  if(-not $PackageRoot){$PackageRoot=$Scenario.package}
  $arguments=@('-NoProfile','-File',(Join-Path $Scenario.root 'wrapper.ps1'),'-TestRoot',$Scenario.root,'-PackageRoot',$PackageRoot,'-Action',$Action,'-Hosts',$Hosts)
  if($AllowTrust){$arguments+='-AllowTrust'}
  if($AllowAppLaunch){$arguments+='-AllowAppLaunch'}
  $child=Invoke-DesktopPowerShell $arguments
  try{$result=$child.output|ConvertFrom-Json}catch{throw ('Controller did not return JSON: '+$child.output+' '+$child.errors)}
  return [pscustomobject]@{exitCode=$child.exitCode;data=$result}
}
function Read-Trace($Scenario){$p=Join-Path $Scenario.root 'trace.txt';if([IO.File]::Exists($p)){return [IO.File]::ReadAllText($p)};return ''}
function Read-Registry($Scenario){return [IO.File]::ReadAllText((Join-Path $Scenario.root 'registry.json'))|ConvertFrom-Json}
function Set-TestRegistration($Scenario,[string]$Kind,$Data){$registry=Read-Registry $Scenario;$registry|Add-Member NoteProperty $portableId ([pscustomobject]@{kind=$Kind;data=$Data}) -Force;Write-TestFile (Join-Path $Scenario.root 'registry.json') ($registry|ConvertTo-Json -Depth 5)}
function Read-TestOwnership($Scenario){return [IO.File]::ReadAllText((Join-Path $Scenario.state 'ownership.json'))|ConvertFrom-Json}
function Write-TestOwnership($Scenario,$Value){Write-TestFile (Join-Path $Scenario.state 'ownership.json') ($Value|ConvertTo-Json -Depth 8)}
function Add-TestWpsEntry($Scenario,[string]$Xml){$document=New-Object Xml.XmlDocument;$document.PreserveWhitespace=$true;$document.Load($Scenario.publish);$fragment=$document.CreateDocumentFragment();$fragment.InnerXml=$Xml;[void]$document.DocumentElement.AppendChild($fragment);$document.Save($Scenario.publish)}
function Read-ConfigurationSnapshot($Scenario){return [pscustomobject]@{registry=[IO.File]::ReadAllText((Join-Path $Scenario.root 'registry.json'));publish=[IO.File]::ReadAllText($Scenario.publish);trace=(Read-Trace $Scenario)}}
function Assert-ConfigurationUnchanged($Scenario,$Snapshot){Assert-True ([IO.File]::ReadAllText((Join-Path $Scenario.root 'registry.json')) -ceq $Snapshot.registry -and [IO.File]::ReadAllText($Scenario.publish) -ceq $Snapshot.publish -and (Read-Trace $Scenario) -ceq $Snapshot.trace) 'Existing registry, WPS XML and certificate operations must remain unchanged.'}
function Assert-NoTemporaryFiles($Scenario){Assert-True (@(Get-ChildItem -LiteralPath $Scenario.root -Recurse -File|Where-Object {$_.Name -like '*.tmp' -or $_.Name -like '*.previous'}).Count -eq 0) 'Interrupted writes must not leave temporary files.'}
function Read-TestCertificateTree($Scenario){$root=Join-Path $Scenario.state 'certificates';return (@(Get-ChildItem -LiteralPath $root -Recurse -Force|Sort-Object -Property FullName|ForEach-Object {if($_.PSIsContainer){'D|'+$_.FullName.Substring($root.Length+1)}else{'F|'+$_.FullName.Substring($root.Length+1)+'|'+(Get-FileHash -LiteralPath $_.FullName -Algorithm SHA256).Hash}}) -join "`n")}
function Read-TestStoreTrace($Scenario){$path=Join-Path $Scenario.root 'store-trace.txt';if([IO.File]::Exists($path)){return [IO.File]::ReadAllText($path)};return ''}
$portableId='f5202c69-1f59-4e09-b510-829a3748a31b'
try {
  Test-Case 'Read-only child uses Desktop modules without changing the parent environment' {
    $modulePathBefore=$env:PSModulePath
    $probe='$ErrorActionPreference="Stop";Import-Module Microsoft.PowerShell.Security -ErrorAction Stop;Import-Module PKI -ErrorAction Stop;[pscustomobject]@{edition=$PSVersionTable.PSEdition;modulePath=$env:PSModulePath;security=(Get-Module Microsoft.PowerShell.Security).Path;pki=(Get-Module PKI).Path;policy=[string](Get-ExecutionPolicy)}|ConvertTo-Json -Compress'
    $child=Invoke-DesktopPowerShell @('-NoProfile','-NonInteractive','-Command',$probe)
    Assert-True ($child.exitCode -eq 0) ('Desktop module import should succeed: '+$child.errors)
    $value=$child.output|ConvertFrom-Json
    $expected=Join-Path (Join-Path ([Environment]::GetFolderPath('System')) 'WindowsPowerShell\v1.0') 'Modules'
    Assert-True ($value.edition -eq 'Desktop' -and @($value.modulePath -split ';') -contains $expected) 'The child must use the system Desktop module directory.'
    Assert-True ($value.security -eq (Join-Path $expected 'Microsoft.PowerShell.Security\Microsoft.PowerShell.Security.psd1') -and $value.pki -eq (Join-Path $expected 'PKI\PKI.psd1')) 'Security and PKI must resolve to system Desktop module manifests.'
    Assert-True ($env:PSModulePath -ceq $modulePathBefore) 'The parent module path must remain unchanged.'
  }
  Test-Case 'Inspect is read-only and reports discovered applications' {
    $s=New-Scenario; $result=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($result.data.ok -and $result.data.applications.word -and $result.data.applications.wps) 'Installed apps should be reported.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Inspect must not mutate state or trust.'
  }
  Test-Case 'Registered WPS takes priority over running process discovery' {
    $s=New-Scenario
    Write-TestFile (Join-Path $s.root 'process-query-error') ''
    $r=Invoke-ControllerTest $s -Action Inspect
    $registered=(Get-Content -LiteralPath (Join-Path $s.root 'apps.json') -Raw|ConvertFrom-Json).'wps.exe'
    Assert-True ($r.data.ok -and $r.data.applications.wps -eq $registered) 'Registered WPS must retain priority.'
    Assert-True (-not [IO.File]::Exists((Join-Path $s.root 'process-queries.txt'))) 'Process discovery must not run when the registered WPS exists.'
  }
  Test-Case 'Custom running WPS is detected and opened without inventing Office installations' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'apps.json') '{}'
    $wps=Join-Path $s.root 'custom apps\WPS Office\12.1.0.29690\office6\wps.exe';Write-TestFile $wps ''
    Write-TestFile (Join-Path $s.root 'processes.json') (@(@{path=$wps})|ConvertTo-Json -Compress)
    $r=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($r.data.ok -and $r.data.applications.wps -eq $wps) 'Custom running WPS should be discovered.'
    Assert-True (-not $r.data.applications.word -and -not $r.data.applications.excel) 'WPS must not be mistaken for Word or Excel.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Inspect remains read-only.'
    $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True ($r.data.ok -and (Read-Trace $s) -eq '') ('Discovered WPS should prepare without Office or certificates: '+$r.data.error)
    $r=Invoke-ControllerTest $s -Action OpenWps -Hosts Wps -AllowAppLaunch
    $launch=Get-Content -LiteralPath (Join-Path $s.root 'launch.json') -Raw|ConvertFrom-Json
    Assert-True ($r.data.ok -and $launch.filePath -eq $wps -and $launch.windowStyle -eq 'Normal') 'OpenWps must launch the discovered executable visibly.'
    $queries=[IO.File]::ReadAllLines((Join-Path $s.root 'process-queries.txt'))
    Assert-True (@($queries|Where-Object {$_ -ne 'wps'}).Count -eq 0) 'Only WPS processes may supply this fallback.'
  }
  Test-Case 'Inaccessible and stale WPS processes are skipped before a valid process' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'apps.json') '{}'
    $wps=Join-Path $s.root 'custom apps\wps.exe';Write-TestFile $wps ''
    $processes=@(@{denied=$true},@{path=(Join-Path $s.root 'removed\wps.exe')},@{path=$wps})
    Write-TestFile (Join-Path $s.root 'processes.json') ($processes|ConvertTo-Json -Compress)
    $r=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($r.data.ok -and $r.data.applications.wps -eq $wps) ('One inaccessible or exited process must not prevent another valid WPS process from being used: '+($r.data|ConvertTo-Json -Compress))
  }
  Test-Case 'Invalid process paths cannot identify a WPS installation' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'apps.json') '{}'
    $other=Join-Path $s.root 'custom apps\not-wps.exe';Write-TestFile $other ''
    $directory=Join-Path $s.root 'directory\wps.exe';[void][IO.Directory]::CreateDirectory($directory)
    $existing=Join-Path $s.root 'actual\wps.exe';Write-TestFile $existing ''
    $rootRelative=$existing.Substring(2);$driveRelative=$existing.Substring(0,2)+$existing.Substring(3)
    $processes=@(@{denied=$true},@{path=$null},@{path=(Join-Path $s.root 'missing\wps.exe')},@{path=$other},@{path=$directory},@{path='relative\wps.exe'},@{path=$rootRelative},@{path=$driveRelative})
    Write-TestFile (Join-Path $s.root 'processes.json') ($processes|ConvertTo-Json -Compress)
    $r=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($r.data.ok -and -not $r.data.applications.wps) 'Only an existing absolute executable file named wps.exe is valid.'
    $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True (-not $r.data.ok -and $r.data.error -eq 'WPS_NOT_FOUND') 'Invalid paths must retain the explicit missing-host error.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Invalid process paths must not trigger preparation.'
  }
  Test-Case 'Unavailable process discovery does not break application inspection' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'apps.json') '{}'
    Write-TestFile (Join-Path $s.root 'process-query-error') ''
    $r=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($r.data.ok -and -not $r.data.applications.wps) 'An inaccessible process list should be treated as no discovered WPS.'
    $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True (-not $r.data.ok -and $r.data.error -eq 'WPS_NOT_FOUND') 'Preparation should keep a clear missing-host error.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Discovery failure must not alter configuration.'
  }
  Test-Case 'WPS registration preserves unrelated and development entries' {
    $s=New-Scenario; $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True $r.data.ok ('WPS prepare failed: '+$r.data.error)
    $xml=[xml][IO.File]::ReadAllText($s.publish)
    Assert-True ($xml.jsplugins.jspluginonline.Count -eq 5) 'Only two portable nodes should be added.'
    Assert-True ($xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperWriter"]').GetAttribute('url') -like '*:5173/*') 'Development registration must remain.'
    Assert-True ([IO.File]::ReadAllText($s.publish).Contains('keep-comment')) 'Existing XML comments must remain.'
    Assert-True ((Read-Trace $s) -eq '') 'WPS-only prepare must not touch certificate or Office registration.'
    $again=Invoke-ControllerTest $s -Hosts Wps
    Assert-True ($again.data.ok -and ([xml][IO.File]::ReadAllText($s.publish)).jsplugins.jspluginonline.Count -eq 5) 'Repeated setup must not duplicate nodes.'
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $s.state 'backups') -File).Count -ge 1) 'Existing WPS config needs a backup.'
  }
  Test-Case 'Portable package can move while user samples and registrations stay stable' {
    $s=New-Scenario; $r=Invoke-ControllerTest $s -Hosts Wps
    $sample=Join-Path $s.state 'samples\OfficeHelper-Sample.docx';Write-TestFile $sample 'user-edited'
    $moved=Join-Path $s.root 'moved package';Copy-Item -LiteralPath $s.package -Destination $moved -Recurse
    $r=Invoke-ControllerTest $s -Hosts Wps -PackageRoot $moved
    $runtime=[IO.File]::ReadAllText((Join-Path $s.state 'runtime.json'))|ConvertFrom-Json
    Assert-True ($r.data.ok -and $runtime.siteDirectory -eq (Join-Path $moved 'site')) 'Runtime must use new package location.'
    Assert-True ([IO.File]::ReadAllText($sample) -eq 'user-edited') 'Existing sample must not be overwritten.'
  }
  Test-Case 'Missing selected host fails before configuration changes' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'apps.json') '{}'
    foreach($hosts in @('Office','Wps')){$r=Invoke-ControllerTest $s -Hosts $hosts -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like '*NOT_FOUND*') 'Missing host needs an explicit error.'}
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Missing host cannot trigger certificate setup.'
  }
  Test-Case 'A busy portable port stops preparation without touching configuration' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'port-busy') ''
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'PORT_IN_USE:*') 'Port conflict should be explicit.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'Port conflict cannot trigger trust or registration changes.'
  }
  Test-Case 'Office consent is required and persisted for later maintenance' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office
    Assert-True (-not $r.data.ok -and $r.data.error -like 'TRUST_REQUIRED:*') ('Office must require consent; response: '+($r.data|ConvertTo-Json -Compress))
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True $r.data.ok 'Consented setup should succeed.'
    $settings=[IO.File]::ReadAllText((Join-Path $s.state 'settings.json'))|ConvertFrom-Json
    Assert-True $settings.allowCertificateMaintenance 'Consent must be persisted.'
    $r=Invoke-ControllerTest $s -Hosts Office
    Assert-True $r.data.ok 'Persisted consent should permit maintenance.'
    $registry=Read-Registry $s
    Assert-True ($registry.$portableId.kind -ceq 'String' -and $registry.$portableId.data -ceq (Join-Path $s.state 'office-manifest.xml') -and $registry.'existing-addon'.data -ceq 'C:\existing.xml') 'Only portable HKCU value should be set with its recorded String type.'
  }
  Test-Case 'Word and Excel launch visible samples without reusing a hidden Office window' {
    foreach($app in @(
      @{action='OpenWord';name='WINWORD.EXE';sample='OfficeHelper-Sample.docx'},
      @{action='OpenExcel';name='EXCEL.EXE';sample='OfficeHelper-Sample.xlsx'}
    )){
      $s=New-Scenario
      $prepared=Invoke-ControllerTest $s -Hosts Office -AllowTrust
      Assert-True $prepared.data.ok 'Office setup for the launch test failed.'
      $opened=Invoke-ControllerTest $s -Action $app.action -Hosts Office -AllowAppLaunch
      Assert-True $opened.data.ok ($app.action+' should launch successfully.')
      $launch=Get-Content -LiteralPath (Join-Path $s.root 'launch.json') -Raw|ConvertFrom-Json
      $samplePath=Join-Path $s.state ('samples\'+$app.sample)
      Assert-True ($launch.filePath -eq (Get-Content -LiteralPath (Join-Path $s.root 'apps.json') -Raw|ConvertFrom-Json).$($app.name)) ($app.action+' should use the discovered office application.')
      Assert-True ($launch.arguments.Count -eq 2 -and $launch.arguments[0] -eq '/x' -and $launch.arguments[1] -eq ('"'+$samplePath+'"')) ($app.action+' must pass only /x and the quoted portable sample path; multiple Office switches are unsupported.')
      Assert-True ($launch.windowStyleSpecified -and $launch.windowStyle -eq 'Normal') ($app.action+' must show an ordinary application window.')
    }
  }
  Test-Case 'Missing Office sample does not start an empty or hidden application' {
    foreach($action in @('OpenWord','OpenExcel')){
      $s=New-Scenario
      $opened=Invoke-ControllerTest $s -Action $action -Hosts Office -AllowAppLaunch
      Assert-True (-not $opened.data.ok -and $opened.data.error -eq 'START_HELPER_FIRST') ($action+' should require an existing prepared sample.')
      Assert-True (-not [IO.File]::Exists((Join-Path $s.root 'launch.json'))) ($action+' must not start an application without its sample.')
    }
  }
  Test-Case 'An upgrade opens the current samples and preserves edits across moves and removal' {
    $s=New-Scenario
    $cases=@(@{extension='docx';action='OpenWord'},@{extension='xlsx';action='OpenExcel'})
    foreach($app in $cases){
      $app.original=Join-Path $s.state ('samples\OfficeHelper-Sample.'+$app.extension)
      Write-TestFile $app.original 'old add-in reference and my edits'
      $before=Invoke-ControllerTest $s -Action $app.action -AllowAppLaunch
      Assert-True (-not $before.data.ok -and $before.data.error -eq 'START_HELPER_FIRST') 'Untracked copies must not count as prepared.'
    }
    $prepared=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True $prepared.data.ok 'Upgrading a legacy installation failed.'
    foreach($app in $cases){
      $opened=Invoke-ControllerTest $s -Action $app.action -AllowAppLaunch
      $app.current=([IO.File]::ReadAllText((Join-Path $s.root 'launch.json'))|ConvertFrom-Json).arguments[1].Trim('"')
      $source=Join-Path $s.package ('samples\OfficeHelper-Sample.'+$app.extension)
      Assert-True ($opened.data.ok -and $app.current -ne $app.original -and [IO.File]::ReadAllText($app.current) -ceq [IO.File]::ReadAllText($source)) 'Open must use a separate copy of this package sample.'
      Write-TestFile $app.current 'personal changes to this version'
    }
    $moved=Join-Path $s.root 'another package location'
    Copy-Item -LiteralPath $s.package -Destination $moved -Recurse
    $again=Invoke-ControllerTest $s -Hosts Office -PackageRoot $moved
    Assert-True $again.data.ok 'Moving the installation must not invalidate its samples.'
    foreach($app in $cases){
      $opened=Invoke-ControllerTest $s -Action $app.action -AllowAppLaunch -PackageRoot $moved
      $argsUsed=([IO.File]::ReadAllText((Join-Path $s.root 'launch.json'))|ConvertFrom-Json).arguments
      Assert-True ($opened.data.ok -and $argsUsed[1] -ceq ('"'+$app.current+'"')) 'A moved package must reuse its edited copy.'
    }
    $removed=Invoke-ControllerTest $s -Action Remove
    Assert-True $removed.data.ok 'Removal after migration should succeed.'
    foreach($app in $cases){
      Assert-True ([IO.File]::ReadAllText($app.current) -ceq 'personal changes to this version' -and [IO.File]::ReadAllText($app.original) -ceq 'old add-in reference and my edits') 'Removal must keep both generations of user files.'
    }
    Assert-NoTemporaryFiles $s
  }
  Test-Case 'Interrupted sample copies recover without duplicates or losing the edited original' {
    $s=New-Scenario
    $folder=Join-Path $s.state 'samples'
    [void][IO.Directory]::CreateDirectory($folder)
    $source=Join-Path $s.package 'samples\OfficeHelper-Sample.xlsx'
    $original=Join-Path $folder 'OfficeHelper-Sample.xlsx'
    [IO.File]::Copy($source,$original)
    $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True ($r.data.ok -and @(Get-ChildItem -LiteralPath $folder -Filter '*.xlsx').Count -eq 1) 'Recovering an exact first copy must keep its name.'
    $firstDigest=(Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant()
    $collision=Join-Path $folder ('OfficeHelper-Sample-'+$firstDigest.Substring(0,16)+'.xlsx')
    Write-TestFile $original 'edited first generation'
    Write-TestFile $collision 'unrelated spreadsheet'
    $r=Invoke-ControllerTest $s -Action OpenExcel -AllowAppLaunch
    $opened=([IO.File]::ReadAllText((Join-Path $s.root 'launch.json'))|ConvertFrom-Json).arguments[1]
    Assert-True ($r.data.ok -and $opened -ceq ('"'+$original+'"')) 'An unrelated unbound name must not hide a bound default file.'
    Write-TestFile $source 'second generation'
    $secondDigest=(Get-FileHash -LiteralPath $source).Hash.ToLowerInvariant()
    $alternate=Join-Path $folder ('OfficeHelper-Sample-'+$secondDigest.Substring(0,16)+'.xlsx')
    [IO.File]::Copy($source,$alternate)
    $r=Invoke-ControllerTest $s -Hosts Wps
    Assert-True $r.data.ok 'Recovering an exact upgraded copy should succeed.'
    $r=Invoke-ControllerTest $s -Action OpenExcel -AllowAppLaunch
    $opened=([IO.File]::ReadAllText((Join-Path $s.root 'launch.json'))|ConvertFrom-Json).arguments[1]
    Assert-True ($r.data.ok -and $opened -ceq ('"'+$alternate+'"')) 'The upgraded copy must be selected.'
    Assert-True ([IO.File]::ReadAllText($original) -ceq 'edited first generation' -and [IO.File]::ReadAllText($collision) -ceq 'unrelated spreadsheet') 'Existing user spreadsheets must be unchanged.'
    Assert-NoTemporaryFiles $s
  }
  Test-Case 'Unprepared package changes and damaged sample records cannot launch stale files' {
    $s=New-Scenario
    $prepared=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True $prepared.data.ok 'Office setup failed.'
    $source=Join-Path $s.package 'samples\OfficeHelper-Sample.xlsx'
    Write-TestFile $source 'new package'
    $opened=Invoke-ControllerTest $s -Action OpenExcel -AllowAppLaunch
    Assert-True (-not $opened.data.ok -and $opened.data.error -eq 'START_HELPER_FIRST') 'A changed package must prepare its own copy.'
    $marker=Join-Path $s.state 'samples\OfficeHelper-Sample.docx.source'
    Write-TestFile $marker 'broken'
    $opened=Invoke-ControllerTest $s -Action OpenWord -AllowAppLaunch
    Assert-True (-not $opened.data.ok -and $opened.data.error -eq 'SAMPLE_CONFLICT') 'An invalid sample binding must be reported.'
    Assert-True (-not [IO.File]::Exists((Join-Path $s.root 'launch.json'))) 'Neither stale file can be launched.'
  }
  Test-Case 'Development helper opens the requested Microsoft sample visibly with single-switch isolation' {
    foreach($app in @(
      @{name='Word';executable='WINWORD.EXE';extension='docx'},
      @{name='Excel';executable='EXCEL.EXE';extension='xlsx'}
    )){
      $s=New-Scenario
      Write-TestFile (Join-Path $s.root 'helper project\scripts\open-office-samples.ps1') $sampleHelperText
      Write-TestFile (Join-Path $s.root 'sample-helper-wrapper.ps1') $sampleHelperWrapper
      $officeExecutable=Join-Path $s.root ('programs\Microsoft Office\root\Office16\'+$app.executable)
      $samplePath=Join-Path $s.root ('helper project\output\samples\OfficeHelper-Sample.'+$app.extension)
      Write-TestFile $officeExecutable ''
      Write-TestFile $samplePath 'user-edited-sample'
      $child=Invoke-DesktopPowerShell @('-NoProfile','-File',(Join-Path $s.root 'sample-helper-wrapper.ps1'),'-TestRoot',$s.root,'-App',$app.name)
      Assert-True ($child.exitCode -eq 0) ($app.name+' helper should complete successfully: '+$child.errors)
      $launch=Get-Content -LiteralPath (Join-Path $s.root 'helper-launch.json') -Raw|ConvertFrom-Json
      Assert-True ($launch.filePath -eq $officeExecutable) ($app.name+' helper must use the Microsoft executable, not a file association or COM automation.')
      Assert-True ($launch.arguments.Count -eq 2 -and $launch.arguments[0] -eq '/x' -and $launch.arguments[1] -eq ('"'+$samplePath+'"')) ($app.name+' helper must preserve spaces in the sample path and use only the isolation switch.')
      Assert-True ($launch.windowStyleSpecified -and $launch.windowStyle -eq 'Normal') ($app.name+' helper must never request a hidden sample window.')
      Assert-True ([IO.File]::ReadAllText($samplePath) -eq 'user-edited-sample') ($app.name+' helper must not rewrite the existing sample.')
    }
  }
  Test-Case 'Remove clears portable ownership only and preserves user files' {
    $s=New-Scenario;$null=Invoke-ControllerTest $s -AllowTrust
    $sample=Join-Path $s.state 'samples\OfficeHelper-Sample.docx';Write-TestFile $sample 'user-edited'
    $r=Invoke-ControllerTest $s -Action Remove
    $registry=Read-Registry $s;$xml=[xml][IO.File]::ReadAllText($s.publish)
    Assert-True ($r.data.ok -and -not $registry.PSObject.Properties[$portableId] -and $registry.'existing-addon') 'Uninstall should remove only portable Office registration.'
    Assert-True ($xml.jsplugins.jspluginonline.Count -eq 3 -and $xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperWriter"]')) 'Uninstall must retain development WPS registration.'
    Assert-True ([IO.File]::ReadAllText($sample) -eq 'user-edited' -and (Read-Trace $s).Contains('remove-certificate')) 'Samples stay; dedicated certificate is removed.'
  }
  Test-Case 'Incomplete package is rejected before certificate or registration changes' {
    $s=New-Scenario;[IO.File]::Delete((Join-Path $s.package 'samples\OfficeHelper-Sample.xlsx'))
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok) 'Missing sample must fail preparation.'
    Assert-True ((Read-Trace $s) -eq '') 'Incomplete package must be detected before trust or registrations are changed.'
  }
  Test-Case 'Missing shared static policy fails before any configuration is created' {
    $s=New-Scenario;[IO.File]::Delete((Join-Path $s.package 'app\site-policy.mjs'))
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -eq 'PACKAGE_INCOMPLETE') 'The new runtime dependency must be required.'
    Assert-True (-not [IO.Directory]::Exists($s.state) -and (Read-Trace $s) -eq '') 'A broken runtime must not register hosts, write settings or touch trust.'
  }
  Test-Case 'Malformed WPS config is rejected before Office changes in Both mode' {
    $s=New-Scenario;Write-TestFile $s.publish '<unexpected/>'
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok) 'Unexpected WPS config should fail.'
    Assert-True ((Read-Trace $s) -eq '') 'WPS preflight must precede Office certificate/registry mutation.'
  }
  Test-Case 'WPS uninstall failure does not prevent Office and certificate cleanup' {
    $s=New-Scenario;$null=Invoke-ControllerTest $s -AllowTrust
    Write-TestFile $s.publish '<unexpected/>'
    $r=Invoke-ControllerTest $s -Action Remove
    $registry=Read-Registry $s
    Assert-True (-not $r.data.ok) 'Partial uninstall should report an error.'
    Assert-True (-not $registry.PSObject.Properties[$portableId] -and (Read-Trace $s).Contains('remove-certificate')) 'Independent Office and certificate cleanup must still run.'
  }
  Test-Case 'Damaged preferences do not block uninstalling owned configuration' {
    $s=New-Scenario;$prepared=Invoke-ControllerTest $s -AllowTrust
    Assert-True $prepared.data.ok 'Fixture setup must succeed.'
    Write-TestFile (Join-Path $s.state 'settings.json') '{broken-json'
    $r=Invoke-ControllerTest $s -Action Remove
    $registry=Read-Registry $s
    Assert-True ($r.data.ok -and -not $registry.PSObject.Properties[$portableId] -and (Read-Trace $s).Contains('remove-certificate')) 'Uninstall must clean owned registrations and certificates even when preferences are unreadable.'
  }
  Test-Case 'First-run and repeated Remove are read-only when no portable resources exist' {
    $s=New-Scenario;$before=Read-ConfigurationSnapshot $s
    foreach($attempt in 1..2){$r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'A clean first-run Remove should succeed.'}
    Assert-ConfigurationUnchanged $s $before
    Assert-True (-not [IO.Directory]::Exists($s.state)) 'First-run Remove must not create an installation record or settings.'
  }
  Test-Case 'Unrecorded Office values of any type survive Prepare and Remove' {
    foreach($value in @(@{kind='String';data='C:\foreign.xml'},@{kind='ExpandString';data='%LOCALAPPDATA%\foreign.xml'},@{kind='DWord';data=7},@{kind='Binary';data=@(1,2,3)})){
      $s=New-Scenario;Set-TestRegistration $s $value.kind $value.data;$before=Read-ConfigurationSnapshot $s
      $r=Invoke-ControllerTest $s -AllowTrust
      Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') ('Foreign '+$value.kind+' registration must prevent preparation.')
      $r=Invoke-ControllerTest $s -Action Remove
      Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_REQUIRED:*') 'Missing receipts must never authorize deleting a fixed add-in ID.'
      Assert-ConfigurationUnchanged $s $before
      Assert-True (-not [IO.Directory]::Exists($s.state)) 'A collision must be detected before installation state or trust is created.'
    }
  }
  Test-Case 'An identical registration path without a receipt is still unowned' {
    $s=New-Scenario;Set-TestRegistration $s 'String' (Join-Path $s.state 'office-manifest.xml');$before=Read-ConfigurationSnapshot $s
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'A matching path alone must not grant ownership.'
    Assert-ConfigurationUnchanged $s $before
  }
  Test-Case 'WPS-only setup and removal preserve foreign Office configuration' {
    $s=New-Scenario;Set-TestRegistration $s 'ExpandString' '%USERPROFILE%\foreign.xml'
    $registryBefore=[IO.File]::ReadAllText((Join-Path $s.root 'registry.json'))
    $r=Invoke-ControllerTest $s -Hosts Wps;Assert-True $r.data.ok 'WPS-only setup should not claim an Office value.'
    $owned=Read-TestOwnership $s
    Assert-True ($null -eq $owned.office -and -not $owned.certificates -and $owned.wps) 'The receipt must name only resources selected for setup.'
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True ($r.data.ok -and [IO.File]::ReadAllText((Join-Path $s.root 'registry.json')) -ceq $registryBefore -and (Read-Trace $s) -eq '') 'WPS-only removal must retain foreign Office values and trust.'
  }
  Test-Case 'Office-only setup and removal preserve foreign WPS names' {
    $s=New-Scenario;Add-TestWpsEntry $s '<jspluginonline name="OfficeHelperPortableWriter" url="https://foreign.test/"/>'
    $publishBefore=[IO.File]::ReadAllText($s.publish)
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Office-only setup should not claim WPS names.'
    Assert-True ($null -eq (Read-TestOwnership $s).wps) 'Office-only receipts must not grant WPS ownership.'
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True ($r.data.ok -and [IO.File]::ReadAllText($s.publish) -ceq $publishBefore) 'Office-only removal must preserve WPS configuration byte-for-byte.'
  }
  Test-Case 'An unrecorded Office manifest blocks setup before any trust operation' {
    $s=New-Scenario;$manifestPath=Join-Path $s.state 'office-manifest.xml';Write-TestFile $manifestPath 'foreign manifest';$before=Read-ConfigurationSnapshot $s
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*' -and [IO.File]::ReadAllText($manifestPath) -ceq 'foreign manifest') 'Existing manifests must not be overwritten or adopted.'
    Assert-ConfigurationUnchanged $s $before
    Assert-True (-not [IO.File]::Exists((Join-Path $s.state 'ownership.json'))) 'Conflicting manifests must not create a receipt.'
  }
  Test-Case 'Unrecorded WPS nodes are preserved even when their content matches the product' {
    foreach($node in @('<jspluginonline name="OfficeHelperPortableWriter" url="https://foreign.test/"/>','<jspluginonline name="OfficeHelperPortableWriter" type="wps" url="http://127.0.0.1:18765/wps/writer/" enable="enable_dev" install="null" debug="" />','<other name="OfficeHelperPortableSheet"/>')){
      $s=New-Scenario;Add-TestWpsEntry $s $node;$before=Read-ConfigurationSnapshot $s
      $r=Invoke-ControllerTest $s -AllowTrust
      Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'Any same-name unrecorded node must block Both setup before Office writes.'
      $r=Invoke-ControllerTest $s -Action Remove
      Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_REQUIRED:*') 'An unrecorded WPS name must survive Remove.'
      Assert-ConfigurationUnchanged $s $before
      Assert-True (-not [IO.Directory]::Exists($s.state)) 'WPS collisions must be rejected during preflight.'
    }
  }
  Test-Case 'Owned setup removal and repeated removal retain samples and unrelated values' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    $owned=Read-TestOwnership $s
    Assert-True ($owned.schemaVersion -eq 1 -and $owned.instanceId -cmatch '^[a-f0-9]{32}$' -and $owned.stateDirectory -ceq $s.state -and $owned.office -and $owned.wps -and $owned.certificates) 'A complete receipt must exist before host writes.'
    Write-TestFile (Join-Path $s.state 'samples\OfficeHelper-Sample.xlsx') 'user spreadsheet'
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Owned resources must be removable.'
    $after=Read-ConfigurationSnapshot $s
    $owned=Read-TestOwnership $s
    Assert-True ($null -eq $owned.office -and $null -eq $owned.wps -and -not $owned.certificates) 'Successful removal must durably release every claim.'
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Repeated removal must be idempotent.'
    Assert-ConfigurationUnchanged $s $after
    Assert-True ([IO.File]::ReadAllText((Join-Path $s.state 'samples\OfficeHelper-Sample.xlsx')) -ceq 'user spreadsheet') 'Repeated removal must retain user samples.'
    Assert-NoTemporaryFiles $s
  }
  Test-Case 'A moved Office package updates only owned manifests and retains receipt identity' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    $ownedBefore=Read-TestOwnership $s;$registryBefore=[IO.File]::ReadAllText((Join-Path $s.root 'registry.json'))
    $sample=Join-Path $s.state 'samples\OfficeHelper-Sample.docx';Write-TestFile $sample 'edited document'
    $moved=Join-Path $s.root 'moved Office package';Copy-Item -LiteralPath $s.package -Destination $moved -Recurse
    $newManifest='<OfficeApp><Id>'+ $portableId +'</Id><DisplayName>Updated package</DisplayName></OfficeApp>'
    Write-TestFile (Join-Path $moved 'manifests\office.xml') $newManifest
    $r=Invoke-ControllerTest $s -PackageRoot $moved;Assert-True $r.data.ok ('Moved-package setup must succeed: '+$r.data.error)
    $owned=Read-TestOwnership $s
    Assert-True ($owned.instanceId -ceq $ownedBefore.instanceId -and @($owned.office.manifestHashes).Count -eq 1 -and $owned.office.manifestHashes[0] -ceq (Get-FileHash -LiteralPath (Join-Path $moved 'manifests\office.xml') -Algorithm SHA256).Hash.ToLowerInvariant()) 'Successful manifest updates must keep identity and finalize the current digest.'
    Assert-True ([IO.File]::ReadAllText((Join-Path $s.root 'registry.json')) -ceq $registryBefore -and [IO.File]::ReadAllText($sample) -ceq 'edited document') 'Package moves must keep stable registrations and user samples.'
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Updated owned manifests must remain removable.'
  }
  Test-Case 'A missing Office registry key is created without recreating existing keys' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'office-key-missing') ''
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True ($r.data.ok -and (Read-Trace $s).Contains('office-key-create') -and (Read-Registry $s).'existing-addon'.data -ceq 'C:\existing.xml') 'Only the missing leaf key may be created; existing values must remain.'
  }
  Test-Case 'A competing registration created at the write boundary is never overwritten' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'race-register') ''
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and (Read-Registry $s).$portableId.data -ceq 'C:\external-race.xml') 'Registration creation must refuse a concurrent foreign value.'
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True (-not $r.data.ok -and (Read-Registry $s).$portableId.data -ceq 'C:\external-race.xml') 'Failure recovery must not delete the competing registration.'
  }
  Test-Case 'Externally changed Office values survive setup and partial removal' {
    foreach($value in @(@{kind='String';data='C:\external-change.xml'},@{kind='ExpandString';data='same-target'})){
      $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
      if($value.data -eq 'same-target'){$value.data=Join-Path $s.state 'office-manifest.xml'}
      Set-TestRegistration $s $value.kind $value.data;$before=Read-ConfigurationSnapshot $s
      $r=Invoke-ControllerTest $s -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'Changed Office type or data must stop setup.'
      Assert-ConfigurationUnchanged $s $before
      $r=Invoke-ControllerTest $s -Action Remove
      Assert-True (-not $r.data.ok -and $r.data.error -like 'REMOVE_PARTIAL:*' -and (Read-Registry $s).$portableId.kind -ceq $value.kind -and (Read-Registry $s).$portableId.data -ceq $value.data -and [IO.File]::Exists((Join-Path $s.state 'office-manifest.xml'))) 'Partial removal must preserve the changed registration and its manifest.'
      $owned=Read-TestOwnership $s
      Assert-True ($owned.office -and $null -eq $owned.wps -and -not $owned.certificates) 'Independent owned resources must still be removed and recorded.'
    }
  }
  Test-Case 'An externally edited owned manifest is preserved on setup and removal' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    $manifestPath=Join-Path $s.state 'office-manifest.xml';Write-TestFile $manifestPath 'user changed manifest';$before=Read-ConfigurationSnapshot $s
    $r=Invoke-ControllerTest $s -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'Changed content must fail the digest check.'
    Assert-ConfigurationUnchanged $s $before
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True (-not $r.data.ok -and [IO.File]::ReadAllText($manifestPath) -ceq 'user changed manifest' -and (Read-Registry $s).$portableId) 'Changed manifests and the associated registration must survive removal.'
  }
  Test-Case 'Changed WPS content is retained while independent resources are removed and retried' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    $ownedBefore=Read-TestOwnership $s;$original=$ownedBefore.wps.entries[0].xml
    $xml=[xml][IO.File]::ReadAllText($s.publish);$xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableWriter"]').SetAttribute('url','https://external-change.test/');$xml.Save($s.publish)
    $before=Read-ConfigurationSnapshot $s;$r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'Changed WPS content must prevent another setup.'
    Assert-ConfigurationUnchanged $s $before
    $r=Invoke-ControllerTest $s -Action Remove;$owned=Read-TestOwnership $s;$xml=[xml][IO.File]::ReadAllText($s.publish)
    Assert-True (-not $r.data.ok -and $xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableWriter"]').GetAttribute('url') -ceq 'https://external-change.test/' -and -not $xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableSheet"]')) 'Remove must preserve changed nodes and clean exact owned siblings.'
    Assert-True (@($owned.wps.entries).Count -eq 1 -and $null -eq $owned.office -and -not $owned.certificates) 'Only the unresolved WPS claim should remain.'
    [void]$xml.DocumentElement.RemoveChild($xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableWriter"]'));$xml.Save($s.publish);Add-TestWpsEntry $s $original
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True ($r.data.ok -and $null -eq (Read-TestOwnership $s).wps) 'Once the conflict is resolved, retry must finish removal.'
  }
  Test-Case 'Same-name foreign WPS siblings survive exact owned-node removal' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Wps;Assert-True $r.data.ok 'Fixture setup must succeed.'
    Add-TestWpsEntry $s '<jspluginonline name="OfficeHelperPortableWriter" url="https://foreign-sibling.test/"/>'
    $r=Invoke-ControllerTest $s -Action Remove;$xml=[xml][IO.File]::ReadAllText($s.publish)
    Assert-True ($r.data.ok -and @($xml.SelectNodes('//jspluginonline[@name="OfficeHelperPortableWriter"]')).Count -eq 1 -and $xml.SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableWriter"]').GetAttribute('url') -ceq 'https://foreign-sibling.test/') 'Only the exact owned node may be removed.'
  }
  Test-Case 'Ambiguous identical WPS duplicates are preserved for an explicit retry' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Wps;Assert-True $r.data.ok 'Fixture setup must succeed.'
    Add-TestWpsEntry $s (Read-TestOwnership $s).wps.entries[0].xml
    $r=Invoke-ControllerTest $s -Action Remove;$xml=[xml][IO.File]::ReadAllText($s.publish)
    Assert-True (-not $r.data.ok -and @($xml.SelectNodes('//jspluginonline[@name="OfficeHelperPortableWriter"]')).Count -eq 2 -and @((Read-TestOwnership $s).wps.entries).Count -eq 1) 'Ambiguous duplicates must remain recorded and untouched.'
  }
  Test-Case 'Deleting a receipt cannot grant ownership to a later setup or Remove' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    [IO.File]::Delete((Join-Path $s.state 'ownership.json'));$before=Read-ConfigurationSnapshot $s
    foreach($action in @('Prepare','Remove')){$r=Invoke-ControllerTest $s -Action $action -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_*') 'Resources with a missing receipt must require resolution.';Assert-ConfigurationUnchanged $s $before}
    Assert-True ([IO.File]::Exists((Join-Path $s.state 'office-manifest.xml'))) 'An orphaned manifest must remain unchanged.'
  }
  Test-Case 'Damaged and mistyped receipts fail closed without touching resources' {
    foreach($damage in @('json','schema','instance-array','state-array','office-target-array','wps-target','entry-xml','hash')){
      $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
      $owned=Read-TestOwnership $s
      switch($damage){
        'json'{Write-TestFile (Join-Path $s.state 'ownership.json') '{broken'}
        'schema'{$owned.schemaVersion=$true;Write-TestOwnership $s $owned}
        'instance-array'{$owned.instanceId=@($owned.instanceId);Write-TestOwnership $s $owned}
        'state-array'{$owned.stateDirectory=@($owned.stateDirectory);Write-TestOwnership $s $owned}
        'office-target-array'{$owned.office.registryData=@($owned.office.registryData);Write-TestOwnership $s $owned}
        'wps-target'{$owned.wps.publishPath='C:\other\publish.xml';Write-TestOwnership $s $owned}
        'entry-xml'{$owned.wps.entries[0].xml='<foreign/>';Write-TestOwnership $s $owned}
        'hash'{$owned.office.manifestHashes=@('bad');Write-TestOwnership $s $owned}
      }
      $before=Read-ConfigurationSnapshot $s
      foreach($action in @('Prepare','Remove')){$r=Invoke-ControllerTest $s -Action $action -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_INVALID:*') ($damage+' receipts must fail before mutation.');Assert-ConfigurationUnchanged $s $before}
    }
  }
  Test-Case 'A copied receipt is rejected in another state directory' {
    $source=New-Scenario;$r=Invoke-ControllerTest $source -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
    $target=New-Scenario;Write-TestFile (Join-Path $target.state 'ownership.json') ([IO.File]::ReadAllText((Join-Path $source.state 'ownership.json')))
    Set-TestRegistration $target 'String' 'C:\target-owned-by-someone-else.xml';$before=Read-ConfigurationSnapshot $target
    foreach($action in @('Prepare','Remove')){$r=Invoke-ControllerTest $target -Action $action -AllowTrust;Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_INVALID:*') 'Receipts must be bound to their original state and WPS paths.';Assert-ConfigurationUnchanged $target $before}
  }
  Test-Case 'A failed initial journal write leaves host configuration and trust untouched' {
    $s=New-Scenario;[void][IO.Directory]::CreateDirectory((Join-Path $s.state 'ownership.json'));$before=Read-ConfigurationSnapshot $s
    $r=Invoke-ControllerTest $s -AllowTrust
    Assert-True (-not $r.data.ok -and -not [IO.File]::Exists((Join-Path $s.state 'office-manifest.xml'))) 'No host write may precede a durable journal.'
    Assert-ConfigurationUnchanged $s $before;Assert-NoTemporaryFiles $s
    [IO.Directory]::Delete((Join-Path $s.state 'ownership.json'))
    $r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'An initial journal failure must be safely retryable.'
  }
  Test-Case 'Interrupted certificate and registry stages support setup retry and direct removal' {
    foreach($stage in @('fail-certificate-before','fail-certificate-after','fail-register-before','fail-register-after','lock-ownership-after-register')){
      foreach($recovery in @('Prepare','Remove')){
        $s=New-Scenario;Write-TestFile (Join-Path $s.root $stage) ''
        $r=Invoke-ControllerTest $s -AllowTrust
        Assert-True (-not $r.data.ok) ($stage+' must trigger the injected failure.')
        $owned=Read-TestOwnership $s
        Assert-True ($owned.office -and $owned.wps -and $owned.certificates) 'Recovery information must survive every failing mutation stage.'
        Assert-NoTemporaryFiles $s
        [IO.File]::Delete((Join-Path $s.root $stage))
        $r=Invoke-ControllerTest $s -Action $recovery -AllowTrust;Assert-True $r.data.ok ($stage+' must support '+$recovery+' recovery: '+$r.data.error)
        if($recovery -eq 'Prepare'){$r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'A recovered setup must remain removable.'}
        $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Recovery removal must be repeatable.'
      }
    }
  }
  Test-Case 'Manifest-update journal failures preserve both old and new digests for recovery' {
    foreach($recovery in @('Prepare','Remove')){
      $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
      $oldHash=(Read-TestOwnership $s).office.manifestHashes[0]
      Write-TestFile (Join-Path $s.package 'manifests\office.xml') ('<OfficeApp><Id>'+$portableId+'</Id><DisplayName>v2</DisplayName></OfficeApp>')
      Write-TestFile (Join-Path $s.root 'lock-ownership-after-manifest') ''
      $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
      Assert-True (-not $r.data.ok) 'The journal finalization lock must fail an update after manifest replacement.'
      $owned=Read-TestOwnership $s;$newHash=(Get-FileHash -LiteralPath (Join-Path $s.state 'office-manifest.xml') -Algorithm SHA256).Hash.ToLowerInvariant()
      Assert-True ($newHash -cne $oldHash -and @($owned.office.manifestHashes).Count -eq 2 -and $owned.office.manifestHashes -ccontains $oldHash -and $owned.office.manifestHashes -ccontains $newHash) 'The durable journal must recognize either side of an interrupted manifest update.'
      Assert-NoTemporaryFiles $s;[IO.File]::Delete((Join-Path $s.root 'lock-ownership-after-manifest'))
      $r=Invoke-ControllerTest $s -Action $recovery -Hosts Office -AllowTrust;Assert-True $r.data.ok ('Manifest-update recovery must support '+$recovery+'.')
      if($recovery -eq 'Prepare'){$r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Recovered manifests must remain removable.'}
    }
  }
  Test-Case 'WPS interruption before replacement and after writing remains recoverable' {
    foreach($stage in @('fail-wps-save','lock-wps-replace','fail-samples-directory')){
      $s=New-Scenario;$publishBefore=[IO.File]::ReadAllText($s.publish);Write-TestFile (Join-Path $s.root $stage) ''
      $r=Invoke-ControllerTest $s -Hosts Wps;Assert-True (-not $r.data.ok) ($stage+' must trigger the injected failure.')
      Assert-True ((Read-TestOwnership $s).wps -and (Read-Trace $s) -eq '') 'WPS ownership must be durable before its write without involving Office or trust.'
      if($stage -ne 'fail-samples-directory'){Assert-True ([IO.File]::ReadAllText($s.publish) -ceq $publishBefore) 'A failed WPS replacement must preserve the prior file.'}
      else{Assert-True (([xml][IO.File]::ReadAllText($s.publish)).SelectSingleNode('//jspluginonline[@name="OfficeHelperPortableWriter"]') -ne $null) 'The post-write failure must occur after real WPS fixture replacement.'}
      Assert-NoTemporaryFiles $s;[IO.File]::Delete((Join-Path $s.root $stage))
      $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'A WPS stage failure must support direct removal.'
      $r=Invoke-ControllerTest $s -Hosts Wps;Assert-True $r.data.ok 'Setup after recovered removal must work.'
    }
  }
  Test-Case 'A missing WPS publish file can be owned and removed without touching unrelated values' {
    $s=New-Scenario;[IO.File]::Delete($s.publish)
    $r=Invoke-ControllerTest $s -Hosts Wps;Assert-True ($r.data.ok -and [IO.File]::Exists($s.publish)) 'Setup should create a missing WPS publish file with a receipt.'
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True ($r.data.ok -and ([xml][IO.File]::ReadAllText($s.publish)).DocumentElement.ChildNodes.Count -eq 0 -and (Read-Registry $s).'existing-addon') 'Removal must leave an empty document and unrelated registry values.'
  }
  Test-Case 'Each partial-uninstall failure preserves its claim and permits a complete retry' {
    foreach($stage in @('fail-wps-save','fail-office-remove','fail-certificate-remove')){
      $s=New-Scenario;$r=Invoke-ControllerTest $s -AllowTrust;Assert-True $r.data.ok 'Fixture setup must succeed.'
      Write-TestFile (Join-Path $s.root $stage) '';$r=Invoke-ControllerTest $s -Action Remove
      Assert-True (-not $r.data.ok -and $r.data.error -like 'REMOVE_PARTIAL:*') ($stage+' must be reported as partial removal.')
      $owned=Read-TestOwnership $s
      Assert-True ([bool]$owned.wps -eq ($stage -eq 'fail-wps-save') -and [bool]$owned.office -eq ($stage -eq 'fail-office-remove') -and $owned.certificates -eq ($stage -eq 'fail-certificate-remove')) 'Only failed resource claims may remain after independent cleanup.'
      [IO.File]::Delete((Join-Path $s.root $stage));$r=Invoke-ControllerTest $s -Action Remove
      Assert-True $r.data.ok ('Retry must finish '+$stage+'.')
      $owned=Read-TestOwnership $s
      Assert-True ($null -eq $owned.office -and $null -eq $owned.wps -and -not $owned.certificates -and -not (Read-Registry $s).PSObject.Properties[$portableId]) 'Retry must durably clear all portable resources.'
      $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'A completed retry must remain idempotent.'
      Assert-NoTemporaryFiles $s
    }
  }
  Test-Case 'Real certificate helper Prepare Remove Prepare retains only an explicitly owned operation lock' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok ('Real-helper setup must succeed: '+$r.data.error)
    $owned=Read-TestOwnership $s
    Assert-True ($owned.certificateOwnership.stateDirectory -ceq (Join-Path $s.state 'certificates') -and @($owned.certificateOwnership.states).Count -eq 1 -and @($owned.certificateOwnership.states[0].files).Count -eq 4) 'Receipt must name manifest, exact PEM files and operation lock.'
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Real-helper removal must succeed.'
    $owned=Read-TestOwnership $s;$resources=@(Get-ChildItem -LiteralPath (Join-Path $s.state 'certificates') -Force)
    Assert-True (-not $owned.certificates -and $resources.Count -eq 1 -and $resources[0].Name -ceq 'operation.lock' -and $resources[0].Length -eq 0 -and @($owned.certificateOwnership.states[0].files).Count -eq 1 -and $owned.certificateOwnership.states[0].files[0].path -ceq 'operation.lock') 'Only an exact journalled zero-byte lock may remain.'
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok ('Real-helper reinstallation must succeed after removal: '+$r.data.error)
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'A second complete lifecycle must remain removable.'
    Write-TestFile (Join-Path $s.state 'certificates\unknown.empty') ''
    $trace=Read-TestStoreTrace $s;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*' -and (Read-TestStoreTrace $s) -ceq $trace) 'Unknown empty files must not be ignored alongside an owned lock.'
  }
  Test-Case 'An unrecorded operation lock is rejected rather than adopted' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.state 'certificates\operation.lock') '';$before=Read-ConfigurationSnapshot $s
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*' -and (Read-TestStoreTrace $s) -eq '') 'An identically named empty file needs an ownership record.'
    Assert-ConfigurationUnchanged $s $before
  }
  Test-Case 'Replacing an entire certificate subtree with another valid product tree cannot delete its trust or material' {
    $s=New-Scenario;$foreign=New-Scenario
    foreach($scenario in @($s,$foreign)){$r=Invoke-ControllerTest $scenario -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Both independent real-helper setups must succeed.'}
    $sourceDirectory=Join-Path $foreign.state 'certificates';$targetDirectory=Join-Path $s.state 'certificates'
    $foreignManifest=[IO.File]::ReadAllText((Join-Path $sourceDirectory 'manifest.json'))|ConvertFrom-Json;$foreignThumb=$foreignManifest.certificates[0].thumbprint
    Move-Item -LiteralPath $targetDirectory -Destination (Join-Path $s.root 'preserved-original-certificates')
    Copy-Item -LiteralPath $sourceDirectory -Destination $targetDirectory -Recurse
    Copy-Item -LiteralPath (Join-Path $foreign.root ('trust\'+$foreignThumb+'.cer')) -Destination (Join-Path $s.root 'trust')
    $tree=Read-TestCertificateTree $s;$trace=Read-TestStoreTrace $s
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*') 'A valid replacement product tree must still fail exact instance ownership.'
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True (-not $r.data.ok -and $r.data.error -like 'REMOVE_PARTIAL:*' -and (Read-TestCertificateTree $s) -ceq $tree -and (Read-TestStoreTrace $s) -ceq $trace -and [IO.File]::Exists((Join-Path $s.root ('trust\'+$foreignThumb+'.cer')))) 'The foreign certificate, key, manifest and simulated trust must be preserved.'
    Assert-True (Read-TestOwnership $s).certificates 'A refused certificate removal must retain its unresolved claim.'
  }
  Test-Case 'Every certificate tree modification is rejected before simulated trust changes and can be resolved safely' {
    foreach($target in @('manifest','certificate','key','pending','unknown-directory')){
      $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Real-helper fixture setup must succeed.'
      $directory=Join-Path $s.state 'certificates';$manifest=[IO.File]::ReadAllText((Join-Path $directory 'manifest.json'))|ConvertFrom-Json
      $path=switch($target){'manifest'{Join-Path $directory 'manifest.json'}'certificate'{Join-Path $directory ($manifest.activeId+'\localhost.crt')}'key'{Join-Path $directory ($manifest.activeId+'\localhost.key')}'pending'{Join-Path $directory 'pending.json'}'unknown-directory'{Join-Path $directory 'unknown-empty'}}
      $original=$null
      if($target -eq 'unknown-directory'){[void][IO.Directory]::CreateDirectory($path)}
      elseif($target -eq 'pending'){Write-TestFile $path ([pscustomobject]@{id=('b'*32);thumbprint=('B'*40)}|ConvertTo-Json)}
      else{$original=[IO.File]::ReadAllBytes($path);[IO.File]::AppendAllText($path,"`n")}
      $tree=Read-TestCertificateTree $s;$trace=Read-TestStoreTrace $s
      foreach($action in @('Prepare','Remove')){
        $r=Invoke-ControllerTest $s -Action $action -Hosts Office -AllowTrust
        Assert-True (-not $r.data.ok -and (Read-TestCertificateTree $s) -ceq $tree -and (Read-TestStoreTrace $s) -ceq $trace) ($target+' changes must be preserved before certificate store access.')
      }
      Assert-True (Read-TestOwnership $s).certificates 'Conflicts must retain certificate claims.'
      if($target -eq 'unknown-directory'){[IO.Directory]::Delete($path)}elseif($target -eq 'pending'){[IO.File]::Delete($path)}else{[IO.File]::WriteAllBytes($path,$original)}
      $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Restoring the exact owned state should allow removal retry.'
    }
  }
  Test-Case 'Real-helper certificate renewal journals new identities and preserves ownership through cleanup' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Real-helper fixture setup must succeed.'
    $r=Invoke-ControllerTest $s -Action Inspect;$old=$r.data.certificate.thumbprint;$oldPath=$r.data.certificate.certificatePath
    # Some JSON readers already return a UTC DateTime. Re-parsing its display
    # string as local time shifts the renewal boundary by the UTC offset.
    $expiry=$r.data.certificate.expiresAt
    if($expiry -is [string]){$expiry=[DateTime]::Parse($expiry,[Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::RoundtripKind)}
    Write-TestFile (Join-Path $s.root 'clock.txt') ($expiry.ToUniversalTime().AddDays(-7).ToString('o'))
    $due=Invoke-ControllerTest $s -Action Inspect
    Assert-True ($due.data.ok -and $due.data.certificate.needsRenewal -and $due.data.certificate.remainingDays -eq 7) 'The clock must exercise the exact seven-day renewal boundary.'
    $r=Invoke-ControllerTest $s -Hosts Office;Assert-True ($r.data.ok -and $r.data.certificate.thumbprint -cne $old -and -not [IO.File]::Exists($oldPath)) ('Persisted-consent renewal must replace only owned material: '+$r.data.error)
    $owned=Read-TestOwnership $s
    Assert-True (@($owned.certificateOwnership.states).Count -eq 1 -and @($owned.certificateOwnership.states[0].files).Count -eq 4 -and (Read-TestStoreTrace $s).Contains('remove:'+$old)) 'Renewal must finalize exact current assets after old identity cleanup.'
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'Renewed exact assets must remain removable.'
  }
  Test-Case 'A real-helper failed trust rollback retains exact pending claims and supports direct removal' {
    $s=New-Scenario;Write-TestFile (Join-Path $s.root 'fail-store-add') '';Write-TestFile (Join-Path $s.root 'fail-store-remove') ''
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and [IO.File]::Exists((Join-Path $s.state 'certificates\pending.json'))) 'A failed real rollback must retain its pending identity.'
    $owned=Read-TestOwnership $s
    Assert-True ($owned.certificates -and @($owned.certificateOwnership.states[0].files|Where-Object {$_.path -ceq 'pending.json'}).Count -eq 1) 'The outer receipt must cover pending files before trust changes.'
    [IO.File]::Delete((Join-Path $s.root 'fail-store-add'));[IO.File]::Delete((Join-Path $s.root 'fail-store-remove'))
    $r=Invoke-ControllerTest $s -Action Remove
    Assert-True ($r.data.ok -and -not (Read-TestOwnership $s).certificates -and @(Get-ChildItem -LiteralPath (Join-Path $s.root 'trust') -File).Count -eq 0 -and -not [IO.File]::Exists((Join-Path $s.state 'certificates\pending.json'))) 'Direct removal must clear exactly the failed invocation pending trust and files.'
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Pending recovery must permit another complete installation.'
  }
  Test-Case 'A concurrent external certificate change prevents trust-repair rollback from deleting trust' {
    $s=New-Scenario;$r=Invoke-ControllerTest $s -Hosts Office -AllowTrust;Assert-True $r.data.ok 'Real-helper fixture setup must succeed.'
    $thumbprint=$r.data.certificate.thumbprint;[IO.File]::Delete((Join-Path $s.root ('trust\'+$thumbprint+'.cer')))
    Write-TestFile (Join-Path $s.root 'tamper-after-store-add') '';$trace=Read-TestStoreTrace $s
    $r=Invoke-ControllerTest $s -Hosts Office -AllowTrust
    Assert-True (-not $r.data.ok -and $r.data.error -like 'OWNERSHIP_CONFLICT:*' -and (Read-TestStoreTrace $s) -ceq ($trace+'add:'+$thumbprint+"`n") -and [IO.File]::Exists((Join-Path $s.root ('trust\'+$thumbprint+'.cer')))) 'Rollback must recheck exact ownership after an external change and preserve trust.'
    [IO.File]::Delete((Join-Path $s.root 'tamper-after-store-add'));[IO.File]::Delete((Join-Path $s.state 'certificates\external.empty'))
    $r=Invoke-ControllerTest $s -Action Remove;Assert-True $r.data.ok 'After explicit conflict resolution the exact certificate remains removable.'
  }
  Write-Output ('RESULT: '+$script:passed+' passed; '+$script:failures.Count+' failed. No real registry, certificates, hosts, or ports were modified.')
  if($script:failures.Count){throw ($script:failures -join "`n")}
} finally {
  $resolved=[IO.Path]::GetFullPath($testRoot);$prefix=[IO.Path]::GetFullPath($env:TEMP).TrimEnd('\')+'\OfficeHelperControllerTests-'
  if($resolved.StartsWith($prefix,[StringComparison]::OrdinalIgnoreCase) -and [IO.Directory]::Exists($resolved)){Remove-Item -LiteralPath $resolved -Recurse -Force}
}
