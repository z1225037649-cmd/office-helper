#requires -Version 5.1
<#
Read-only Authenticode evidence for an explicitly identified portable ZIP and
its extracted launcher, controller, certificate script and bundled runtime.
No archive members are executed. Use an independently frozen archive SHA-256.
Exit 0 only when the three product signatures match the expected signing
certificate and Node has a valid Authenticode signature. Exit 2 records an
unverified publisher. An invalid ZIP or mismatched copy is an error.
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
if ($package.Name -cnotmatch '^OfficeHelper-\d+\.\d+\.\d+-win-x64\.zip$') { throw 'Unexpected archive name.' }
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
            if (-not $entry.FullName.StartsWith($prefix, [StringComparison]::Ordinal) -or
                $entry.FullName -match '[:\\]|//|/(?:\.|\.\.)(?:/|$)' -or -not $names.Add($entry.FullName)) {
                throw 'Unexpected ZIP path or duplicate member.'
            }
        }
        foreach ($dir in 'app','runtime') { $null = Get-PortableRegularItem (Join-Path $folder.FullName $dir) $true }
        $files = @(foreach ($name in '办公小帮手.exe','app/controller.ps1','app/certificates.ps1','runtime/node.exe') {
            $entry = $zip.GetEntry($prefix + $name)
            if ($null -eq $entry) { throw "Missing ZIP member $name" }
            Get-PortableFileSigner $entry $name ($name -cne 'runtime/node.exe')
        })
    } finally { $zip.Dispose() }
    $archiveStream.Position = 0
    if ((Get-PortableStreamDigest $archiveStream) -cne $digest) { throw 'ZIP changed during verification.' }
} finally { $archiveStream.Dispose() }

$productSignatures = @($files | Where-Object { $_.role -eq 'product' -and $_.validSignature }).Count
$expectedMatches = @($files | Where-Object { $_.expectedSignerMatches -eq $true }).Count
$confirmed = $productSignatures -eq 3 -and $expectedMatches -eq 3 -and $files[3].validSignature
$result = [ordered]@{
    schema = 1
    kind = 'portable-publisher-only'
    checkedUtc = [DateTime]::UtcNow.ToString('o')
    archive = $package.FullName
    sha256 = $digest
    extracted = $folder.FullName
    expectedCertificateSha256 = $PublisherCertificateSha256
    files = $files
    validProductSignatures = $productSignatures
    publisherVerified = $confirmed
    launcherExecuted = $false
    nativeHostTested = $false
}
$json = $result | ConvertTo-Json -Depth 5
if ($Report) {
    $path = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Report)
    $stream = [IO.File]::Open($path, 'CreateNew', 'Write', 'None')
    try {
        $bytes = [Text.Encoding]::UTF8.GetBytes($json + "`n")
        $stream.Write($bytes, 0, $bytes.Length)
    } finally { $stream.Dispose() }
}
Write-Output $json
if (-not $confirmed) { exit 2 }
