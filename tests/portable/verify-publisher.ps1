#requires -Version 5.1
<#
Read-only Authenticode evidence for an explicitly identified portable ZIP and
its extracted Launcher.exe, controller, local WPS helper and bundled runtime.
No archive members are executed. Use an independently frozen archive SHA-256.
Exit 0 only when the three product signatures match the expected signing
certificate and Node has a valid Authenticode signature. Exit 2 records an
unverified publisher. An invalid ZIP or mismatched copy is an error.
The expected certificate is the Authenticode publisher certificate, not a
localhost TLS certificate. The WPS-only package uses loopback HTTP and requires
no TLS files, certificate trust changes, WPS registration or execution.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Archive,
    [Parameter(Mandatory)][ValidatePattern('^[a-fA-F0-9]{64}$')][string]$ArchiveSha256,
    [Parameter(Mandatory)][string]$ExtractedDirectory,
    [ValidatePattern('^[a-fA-F0-9]{64}$')][string]$PublisherCertificateSha256,
    [string]$Report
)

$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
# Use this Windows PowerShell installation's Authenticode provider. A parent
# PowerShell 7 process can otherwise prepend incompatible modules to this path.
$env:PSModulePath = Join-Path $PSHOME 'Modules'
Set-StrictMode -Version Latest
Add-Type -AssemblyName System.IO.Compression

function Get-PortableStreamDigest([IO.Stream]$Stream) {
    $algorithm = [Security.Cryptography.SHA256]::Create()
    try {
        return [BitConverter]::ToString($algorithm.ComputeHash($Stream)).Replace('-', '').ToLowerInvariant()
    } finally { $algorithm.Dispose() }
}

function Get-PortableRegularItem([string]$Path, [bool]$Directory) {
    $item = Get-Item -LiteralPath $Path -Force
    if ($item.PSProvider.Name -ne 'FileSystem' -or $item.PSIsContainer -ne $Directory -or
        ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) {
        throw "Expected an ordinary file or directory at $Path"
    }
    return $item
}

function Get-PortableFileSigner($Entry, [string]$RelativePath, [bool]$Product) {
    $item = Get-PortableRegularItem (Join-Path $folder.FullName $RelativePath) $false
    if ($item.Length -ne $Entry.Length) { throw "Extracted file length differs for $RelativePath" }
    $member = $Entry.Open()
    try { $digest = Get-PortableStreamDigest $member } finally { $member.Dispose() }
    # Use the exact file extension and path. The in-memory PowerShell provider
    # can return NotSigned for signed PE files. Hold the input during the check.
    $stream = [IO.File]::Open($item.FullName, 'Open', 'Read', 'Read')
    try {
        if ((Get-PortableStreamDigest $stream) -cne $digest) { throw "Extracted bytes differ for $RelativePath" }
        $signature = Get-AuthenticodeSignature -LiteralPath $item.FullName
        $stream.Position = 0
        if ((Get-PortableStreamDigest $stream) -cne $digest) { throw "File changed during check for $RelativePath" }
    } finally { $stream.Dispose() }
    $certificate = $signature.SignerCertificate
    $certificateSha = $null
    $subject = $null
    if ($certificate) {
        $certStream = [IO.MemoryStream]::new($certificate.RawData, $false)
        try { $certificateSha = Get-PortableStreamDigest $certStream } finally { $certStream.Dispose() }
        $subject = $certificate.Subject
    }
    $valid = $signature.Status -eq 'Valid' -and $signature.SignatureType -eq 'Authenticode' -and $null -ne $certificate
    $matches = $null
    if ($Product -and $PublisherCertificateSha256) { $matches = $certificateSha -eq $PublisherCertificateSha256 }
    return [ordered]@{
        file = $RelativePath
        bytes = $item.Length
        sha256 = $digest
        matchesZip = $true
        role = if ($Product) { 'product' } else { 'runtime' }
        status = [string]$signature.Status
        signatureType = [string]$signature.SignatureType
        certificateSha256 = $certificateSha
        subject = $subject
        expectedSignerMatches = $matches
        validSignature = $valid
    }
}

$package = Get-PortableRegularItem $Archive $false
$folder = Get-PortableRegularItem $ExtractedDirectory $true
if ($package.Name -cnotmatch '^OfficeHelper-((?:0|[1-9]\d*)\.(?:0|[1-9]\d*)\.(?:0|[1-9]\d*))-win-x64\.zip$') { throw 'Unexpected archive name.' }
$version = [Version]$Matches[1]
if ($version -lt [Version]'0.3.0') { throw 'Use a historical checkout to verify releases before WPS-only 0.3.0.' }
if ($folder.Name -cne $package.BaseName) { throw 'Extracted release directory name differs from the archive.' }
$reportPath = $null
if ($Report) {
    $reportPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
    if ([IO.File]::Exists($reportPath) -or [IO.Directory]::Exists($reportPath)) { throw 'Preserve the existing publisher report.' }
    if ($reportPath -ieq $package.FullName -or $reportPath.StartsWith($folder.FullName.TrimEnd('\') + '\', [StringComparison]::OrdinalIgnoreCase)) {
        throw 'Publisher report must not overlap verification inputs.'
    }
    $null = Get-PortableRegularItem ([IO.Path]::GetDirectoryName($reportPath)) $true
}
$prefix = $package.BaseName + '/'
$archiveStream = [IO.File]::Open($package.FullName, 'Open', 'Read', 'Read')
try {
    $digest = Get-PortableStreamDigest $archiveStream
    if ($digest -ne $ArchiveSha256) { throw 'ZIP SHA-256 differs from the supplied baseline.' }
    $archiveStream.Position = 0
    $zip = [IO.Compression.ZipArchive]::new($archiveStream, [IO.Compression.ZipArchiveMode]::Read, $true)
    try {
        $names = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($entry in $zip.Entries) {
            $path = $entry.FullName.TrimEnd('/')
            if (-not $entry.FullName.StartsWith($prefix, [StringComparison]::Ordinal) -or
                $entry.FullName -match '[:\\\x00]|//|/(?:\.|\.\.)(?:/|$)' -or
                -not $path -or $path.EndsWith('/') -or -not $names.Add($entry.FullName) -or
                (($entry.ExternalAttributes -shr 16) -band 0xF000) -eq 0xA000) {
                throw 'Unexpected ZIP path or duplicate member.'
            }
            $relative = $entry.FullName.Substring($prefix.Length)
            if ($relative -match '^(?:samples|manifests)/|^app/certificates\.ps1$|^办公小帮手\.exe$') {
                throw 'Legacy Office or TLS payload is forbidden in the WPS-only package.'
            }
        }
        foreach ($dir in 'app','runtime') { $null = Get-PortableRegularItem (Join-Path $folder.FullName $dir) $true }
        $productFiles = @('Launcher.exe','app/controller.ps1','app/local-office.ps1')
        $runtimeFile = 'runtime/node.exe'
        $files = @(foreach ($name in @($productFiles) + @($runtimeFile)) {
            $entry = $zip.GetEntry($prefix + $name)
            if ($null -eq $entry -or -not $entry.Name) { throw "Missing ZIP file member $name" }
            Get-PortableFileSigner $entry $name ($name -cne $runtimeFile)
        })
    } finally { $zip.Dispose() }
    $archiveStream.Position = 0
    if ((Get-PortableStreamDigest $archiveStream) -cne $digest) { throw 'ZIP changed during verification.' }
} finally { $archiveStream.Dispose() }

$productSignatures = @($files | Where-Object { $_.role -eq 'product' -and $_.validSignature }).Count
$expectedMatches = @($files | Where-Object { $_.expectedSignerMatches -eq $true }).Count
$runtimeSignatures = @($files | Where-Object { $_.role -eq 'runtime' -and $_.validSignature }).Count
$confirmed = $productSignatures -eq $productFiles.Count -and $expectedMatches -eq $productFiles.Count -and $runtimeSignatures -eq 1
$result = [ordered]@{
    schema = 1
    kind = 'portable-publisher-only'
    version = $version.ToString()
    productVariant = 'wps-only'
    checkedUtc = [DateTime]::UtcNow.ToString('o')
    archive = $package.FullName
    sha256 = $digest
    extracted = $folder.FullName
    expectedCertificateSha256 = $PublisherCertificateSha256
    files = $files
    validProductSignatures = $productSignatures
    requiredProductSignatures = $productFiles.Count
    validRuntimeSignatures = $runtimeSignatures
    publisherVerified = $confirmed
    tlsRequired = $false
    certificateTrustChanged = $false
    executionPolicyChanged = $false
    registrationPerformed = $false
    launcherExecuted = $false
    nativeHostTested = $false
    scope = 'Authenticode evidence only. No executable or script was run, no WPS registration or runtime behavior was tested.'
}
$json = $result | ConvertTo-Json -Depth 5
if ($reportPath) {
    $stream = [IO.File]::Open($reportPath, 'CreateNew', 'Write', 'None')
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes($json + "`n")
        $stream.Write($bytes, 0, $bytes.Length)
    } finally { $stream.Dispose() }
}
Write-Output $json
if (-not $confirmed) { exit 2 }
