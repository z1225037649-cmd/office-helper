param(
    [Parameter(Mandatory)][ValidateSet('word-pdf','excel-pdf','pages','contents','reveal','recover','recover-owner')][string]$Action,
    [Parameter(Mandatory)][string]$Folder,
    [Parameter(Mandatory)][ValidatePattern('^[a-f0-9]{32}$')][string]$TaskId
)
$ErrorActionPreference = 'Stop'
$script:comReferences = New-Object 'System.Collections.Generic.List[object]'
$Folder = [IO.Path]::GetFullPath($Folder)
$statePath = Join-Path $Folder 'automation.json'
$receiptPath = Join-Path $Folder 'task.json'
foreach ($path in @($Folder, $receiptPath, $statePath)) {
    if ((Get-Item -LiteralPath $path -Force).Attributes -band [IO.FileAttributes]::ReparsePoint) { throw 'Invalid task path.' }
}
$receipt = [IO.File]::ReadAllText($receiptPath) | ConvertFrom-Json
if ($receipt.schema -ne 1 -or $receipt.product -cne 'office-helper-local-office' -or $receipt.id -cne $TaskId -or
    [IO.Path]::GetFileName($Folder) -cne ('task-' + $TaskId) -or
    ($Action -notin 'recover','recover-owner' -and $receipt.action -cne $Action)) { throw 'Invalid task receipt.' }
$script:applicationProcessId = 0
$script:applicationStartTicks = $null

function Write-TaskState([string]$Phase) {
    $state = @{schema=1;id=$TaskId;phase=$Phase;processId=$script:applicationProcessId;processStartTicks=$script:applicationStartTicks}
    if ($Phase -ceq 'pending' -and $script:failureStage) {
        $state.failureStage = $script:failureStage
        $state.failureHResult = $script:failureHResult
    }
    $temporary = Join-Path $Folder 'automation.tmp'
    if ([IO.File]::Exists($temporary) -and ((Get-Item -LiteralPath $temporary -Force).Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw 'Invalid task state path.' }
    [IO.File]::WriteAllText($temporary, ($state | ConvertTo-Json -Compress), (New-Object Text.UTF8Encoding($false)))
    [IO.File]::Replace($temporary, $statePath, [System.Management.Automation.Language.NullString]::Value)
}

function Get-RecordedProcessState([int]$ProcessId, [string]$StartTicks, [int]$WaitMilliseconds = 0) {
    if ($ProcessId -le 0 -or $StartTicks -cnotmatch '^[0-9]{10,20}$') { return 'unknown' }
    $process = $null
    try {
        try { $process = [Diagnostics.Process]::GetProcessById($ProcessId) } catch [ArgumentException] { return 'exited' }
        if ($process.StartTime.ToUniversalTime().Ticks.ToString() -cne $StartTicks) { return 'exited' }
        if ($process.HasExited -or ($WaitMilliseconds -gt 0 -and $process.WaitForExit($WaitMilliseconds))) { return 'exited' }
        return 'same'
    } catch { return 'unknown' } finally { if ($null -ne $process) { $process.Dispose() } }
}

if ($Action -eq 'recover-owner') {
    @{id=$TaskId;processState=(Get-RecordedProcessState $receipt.ownerProcessId $receipt.ownerStartTicks)} | ConvertTo-Json -Compress
    exit 0
}

if ($Action -eq 'recover') {
    $state = [IO.File]::ReadAllText($statePath) | ConvertFrom-Json
    if ($state.schema -ne 1 -or $state.id -cne $TaskId) { throw 'Invalid task state.' }
    @{id=$TaskId;processState=(Get-RecordedProcessState $state.processId $state.processStartTicks)} | ConvertTo-Json -Compress
    exit 0
}

function Hold-Com([object]$Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        $exists = $false
        foreach ($reference in $script:comReferences) {
            if ([object]::ReferenceEquals($reference, $Value)) { $exists = $true; break }
        }
        if (-not $exists) { [void]$script:comReferences.Add($Value) }
    }
    return ,$Value
}

function Release-Com([object]$Value) {
    if ($null -eq $Value -or -not [Runtime.InteropServices.Marshal]::IsComObject($Value)) { return }
    $foundAt = -1
    for ($index = $script:comReferences.Count - 1; $index -ge 0; $index--) {
        if ([object]::ReferenceEquals($script:comReferences[$index], $Value)) {
            $foundAt = $index
            break
        }
    }
    if ($foundAt -lt 0) { return }
    [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
    [void]$script:comReferences.RemoveAt($foundAt)
}

function Release-ComChildren([object[]]$Keep) {
    $firstError = $null
    for ($index = $script:comReferences.Count - 1; $index -ge 0; $index--) {
        $value = $script:comReferences[$index]
        $preserve = $false
        foreach ($item in $Keep) {
            if ([object]::ReferenceEquals($value, $item)) { $preserve = $true; break }
        }
        if ($preserve) { continue }
        try {
            [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($value)
            [void]$script:comReferences.RemoveAt($index)
        } catch { if ($null -eq $firstError) { $firstError = $_.Exception } }
    }
    if ($null -ne $firstError) { throw $firstError }
}

$settingsFile = Join-Path $Folder 'settings.json'
if ($Action -in 'pages','reveal') {
    $settings = Get-Content -LiteralPath $settingsFile -Encoding UTF8 -Raw | ConvertFrom-Json
}

if ($Action -eq 'reveal') {
    $shell = $null
    $downloads = $null
    $self = $null
    $revealCode = 24
    try {
        $shell = Hold-Com (New-Object -ComObject Shell.Application)
        $downloads = Hold-Com ($shell.NameSpace('shell:Downloads'))
        $self = Hold-Com ($downloads.Self)
        $dir = $self.Path
        $stem = [regex]::Escape([IO.Path]::GetFileNameWithoutExtension($settings.name))
        $ext = [regex]::Escape([IO.Path]::GetExtension($settings.name))
        $pattern = '^' + $stem + '(?: \([0-9]+\))?' + $ext + '$'
        $candidates = Get-ChildItem -LiteralPath $dir -File | Where-Object {
            $_.Name -match $pattern -and $_.Length -eq $settings.size -and
            -not ($_.Attributes -band [IO.FileAttributes]::ReparsePoint)
        } | Sort-Object LastWriteTimeUtc -Descending
        foreach ($file in $candidates) {
            if ((Get-FileHash -LiteralPath $file.FullName -Algorithm SHA256).Hash -eq $settings.digest) {
                $shell.ShellExecute((Join-Path $env:WINDIR 'explorer.exe'), ('/select,"' + $file.FullName + '"'), '', 'open', 1)
                $revealCode = 0
                break
            }
        }
    } finally {
        Release-ComChildren @()
    }
    exit $revealCode
}

function Test-LocalPackage([string]$Path, [string]$MainPart) {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        if (!$zip.GetEntry($MainPart) -or !$zip.GetEntry('[Content_Types].xml')) { return $false }
        $size = 0L
        foreach ($entry in $zip.Entries) {
            $size += $entry.Length
            if ($size -gt 600MB -or $entry.FullName -match '(^|/)(vbaProject\.bin|activeX/|embeddings/|externalLinks/|connections\.xml|queryTables/|macrosheets/)') { return $false }
            if ($entry.FullName -notmatch '\.rels$') { continue }
            if ($entry.Length -gt 8MB) { return $false }
            $reader = [Xml.XmlReader]::Create($entry.Open())
            try {
                while ($reader.Read()) {
                    if ($reader.NodeType -eq [Xml.XmlNodeType]::Element -and $reader.GetAttribute('TargetMode') -eq 'External' -and $reader.GetAttribute('Type') -notmatch '/hyperlink$') { return $false }
                }
            } finally { $reader.Dispose() }
        }
        return $true
    } finally { $zip.Dispose() }
}

function Get-PageStart($Document, [int]$Page) {
    $low = 0
    $content = Hold-Com ($Document.Content)
    $high = $content.End - 1
    Release-Com $content
    # Use physical page numbers. GoTo can change the active view of a hidden window.
    while ($low -lt $high) {
        $middle = [int][Math]::Floor(($low + $high) / 2)
        $probe = Hold-Com ($Document.Range($middle, $middle))
        $number = $probe.Information(3)
        Release-Com $probe
        if ($number -lt 1) { throw 'Pagination unavailable.' }
        if ($number -lt $Page) { $low = $middle + 1 } else { $high = $middle }
    }
    return (Hold-Com ($Document.Range($low, $low)))
}

function Set-DocumentPages($Document, $Options) {
    $Document.Repaginate()
    $page = [int]$Options.firstNumberedPage
    if ($page -gt $Document.ComputeStatistics(2)) { return 21 }
    $start = Get-PageStart $Document $page
    $startSections = Hold-Com ($start.Sections)
    $section = Hold-Com ($startSections.Item(1))
    $sectionRange = Hold-Com ($section.Range)
    if ($page -gt 1 -and $sectionRange.Start -ne $start.Start) {
        if ($start.Information(12)) { return 21 }
        $before = Hold-Com ($Document.Range($start.Start - 1, $start.Start))
        # Replace an explicit page break, or split exactly at the rendered page boundary.
        if ($before.Text -eq "`f") {
            # WPS InsertBreak inserts before a non-empty range instead of replacing
            # its page-break character. Remove that one character explicitly so
            # the new section does not leave an extra blank page behind.
            $breakPosition = $before.Start
            [void]$before.Delete()
            Release-Com $before
            Release-Com $start
            $start = $Document.Range($breakPosition, $breakPosition)
            $start = Hold-Com $start
        } else {
            Release-Com $before
        }
        $start.InsertBreak(2)
        $Document.Repaginate()
    }
    Release-Com $sectionRange
    Release-Com $section
    Release-Com $startSections
    Release-Com $start
    $firstStart = Get-PageStart $Document $page
    $firstSections = Hold-Com ($firstStart.Sections)
    $firstSection = Hold-Com ($firstSections.Item(1))
    $first = $firstSection.Index
    Release-Com $firstSection
    Release-Com $firstSections
    Release-Com $firstStart
    if ($page -gt 1 -and $first -eq 1) { return 21 }
    $sections = Hold-Com ($Document.Sections)
    for ($i = 1; $i -le $sections.Count; $i++) {
        $part = Hold-Com ($sections.Item($i))
        $pageSetup = Hold-Com ($part.PageSetup)
        $kinds = @(1)
        if ($pageSetup.DifferentFirstPageHeaderFooter) { $kinds += 2 }
        if ($pageSetup.OddAndEvenPagesHeaderFooter) { $kinds += 3 }
        Release-Com $pageSetup
        foreach ($kind in $kinds) {
            $footers = Hold-Com ($part.Footers)
            $footer = Hold-Com ($footers.Item($kind))
            $footerRange = Hold-Com ($footer.Range)
            if ($i -gt 1) { $footer.LinkToPrevious = $false }
            if ($i -lt $first) {
                $fields = Hold-Com ($footerRange.Fields)
                for ($j = $fields.Count; $j -ge 1; $j--) {
                    $field = Hold-Com ($fields.Item($j))
                    if ($field.Type -eq 33) { $field.Delete() }
                    Release-Com $field
                }
                Release-Com $fields
                Release-Com $footerRange
                Release-Com $footer
                Release-Com $footers
                continue
            }
            if ($Options.header) {
                $headers = Hold-Com ($part.Headers)
                $header = Hold-Com ($headers.Item($kind))
                if ($i -gt 1) { $header.LinkToPrevious = $false }
                $headerRange = Hold-Com ($header.Range)
                $headerRange.Text = $Options.header
                $headerParagraphs = Hold-Com ($headerRange.ParagraphFormat)
                $headerParagraphs.Alignment = 1
                Release-Com $headerParagraphs
                Release-Com $headerRange
                Release-Com $header
                Release-Com $headers
            }
            $prefix = if ($Options.footer) { $Options.footer + '  ' } else { '' }
            $footerRange.Text = $prefix
            $range = Hold-Com ($footer.Range)
            $range.End = $range.End - 1
            $range.Collapse(0)
            $fields = Hold-Com ($footerRange.Fields)
            $newField = Hold-Com ($fields.Add($range, 33))
            $footerParagraphs = Hold-Com ($footerRange.ParagraphFormat)
            $footerParagraphs.Alignment = 1
            $pageNumbers = Hold-Com ($footer.PageNumbers)
            $pageNumbers.NumberStyle = 0
            $pageNumbers.RestartNumberingAtSection = ($i -eq $first)
            if ($i -eq $first) { $pageNumbers.StartingNumber = [int]$Options.firstNumber }
            Release-Com $pageNumbers
            Release-Com $footerParagraphs
            Release-Com $newField
            Release-Com $fields
            Release-Com $range
            Release-Com $footerRange
            Release-Com $footer
            Release-Com $footers
        }
        Release-Com $part
    }
    Release-Com $sections
    $Document.Repaginate()
    return 0
}
function Write-AutomationFailure([Exception]$Exception) {
    # Avoid sending document names, paths, formulas, or user data to stderr.
    $rootException = $Exception.GetBaseException()
    [Console]::Error.WriteLine(('LOCAL_OFFICE_AUTOMATION_FAILED type={0} hresult=0x{1:X8}' -f $rootException.GetType().FullName, $rootException.HResult))
}

if (-not ('OfficeHelperWindowProcess' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
using ComTypes = System.Runtime.InteropServices.ComTypes;
public static class OfficeHelperWindowProcess {
    [DllImport("oleaut32.dll", CharSet=CharSet.Unicode, PreserveSig=false)]
    private static extern void LoadTypeLibEx(string path, int kind, out ComTypes.ITypeLib library);

    // Metadata only: REGKIND_NONE neither registers the library nor creates an application.
    // A declared getter is necessary for this adapter, never evidence of ownership.
    public static bool DeclaresWindowHandle(string path, Guid libraryId, Guid applicationId) {
        return DeclaresGetter(path, libraryId, applicationId, "Hwnd");
    }

    public static bool DeclaresGetter(string path, Guid libraryId, Guid interfaceId, string name) {
        ComTypes.ITypeLib library;
        LoadTypeLibEx(path, 2, out library);
        try {
            IntPtr libraryAttr;
            library.GetLibAttr(out libraryAttr);
            try {
                var metadata = (ComTypes.TYPELIBATTR)Marshal.PtrToStructure(libraryAttr, typeof(ComTypes.TYPELIBATTR));
                if (metadata.guid != libraryId) return false;
            } finally { library.ReleaseTLibAttr(libraryAttr); }
            ComTypes.ITypeInfo info;
            library.GetTypeInfoOfGuid(ref interfaceId, out info);
            try {
                int[] ids = new int[1];
                try { info.GetIDsOfNames(new string[] { name }, 1, ids); }
                catch (COMException error) {
                    if (error.ErrorCode == unchecked((int)0x80020006)) return false;
                    throw;
                }
                IntPtr attr;
                info.GetTypeAttr(out attr);
                try {
                    var type = (ComTypes.TYPEATTR)Marshal.PtrToStructure(attr, typeof(ComTypes.TYPEATTR));
                    for (int i = 0; i < type.cFuncs; i++) {
                        IntPtr ptr;
                        info.GetFuncDesc(i, out ptr);
                        try {
                            var member = (ComTypes.FUNCDESC)Marshal.PtrToStructure(ptr, typeof(ComTypes.FUNCDESC));
                            if (member.memid == ids[0] && member.cParams == 0 &&
                                member.invkind == ComTypes.INVOKEKIND.INVOKE_PROPERTYGET) return true;
                        } finally { info.ReleaseFuncDesc(ptr); }
                    }
                } finally { info.ReleaseTypeAttr(attr); }
            } finally { Marshal.ReleaseComObject(info); }
        } finally { Marshal.ReleaseComObject(library); }
        return false;
    }

    [DllImport("user32.dll")]
    private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);
    public static uint ForWindow(IntPtr window) {
        uint processId;
        GetWindowThreadProcessId(window, out processId);
        return processId;
    }
}
'@
}

function Read-RegistrationValue($Root, [string]$Path) {
    $key = $Root.OpenSubKey($Path)
    if ($null -eq $key) { return $null }
    try { return $key.GetValue('') } finally { $key.Dispose() }
}

function Get-ApplicationRegistration([bool]$Excel) {
    $progId = if ($Excel) { 'KET.Application' } else { 'KWPS.Application' }
    $dll = if ($Excel) { 'etapi.dll' } else { 'wpsapi.dll' }
    $registeredId = $null
    # Native x64 PowerShell can activate a registered 32-bit local server.
    foreach ($view in 'Registry64','Registry32') {
        $root = [Microsoft.Win32.RegistryKey]::OpenBaseKey('ClassesRoot', $view)
        try {
            $id = Read-RegistrationValue $root "$progId\CLSID"
            if (!$id) { continue }
            if ($registeredId -and $registeredId -ne [guid]$id) { return $null }
            $registeredId = [guid]$id
            $class = 'CLSID\' + $registeredId.ToString('B')
            if ((Read-RegistrationValue $root "$class\InprocServer32") -or (Read-RegistrationValue $root "$class\TreatAs")) { return $null }
            $server = Read-RegistrationValue $root "$class\LocalServer32"
            if (!$server) { continue }
            if ($server -notmatch '^\s*(?:"([a-z]:\\[^"]+\.exe)"|([a-z]:\\[^"\s]+\.exe))(?:\s|$)') { return $null }
            $exe = if ($Matches[1]) { $Matches[1] } else { $Matches[2] }
            $name = [IO.Path]::GetFileName($exe)
            if ($name -ine 'wps.exe' -and !($Excel -and $name -ieq 'et.exe')) { return $null }
            if ($exe -ine [IO.Path]::GetFullPath($exe) -or [IO.DriveInfo]::new([IO.Path]::GetPathRoot($exe)).DriveType -ne 'Fixed') { return $null }
            $library = [guid](Read-RegistrationValue $root "$class\TypeLib")
            $libKey = 'TypeLib\' + $library.ToString('B')
            $versions = $root.OpenSubKey($libKey)
            if (!$versions) { return $null }
            try { $version = $versions.GetSubKeyNames() | Where-Object { $_ -match '^\d+\.\d+$' } | Sort-Object { [version]$_ } -Descending | Select-Object -First 1 }
            finally { $versions.Dispose() }
            if (!$version) { return $null }
            $platform = if ($view -eq 'Registry64') { 'win64' } else { 'win32' }
            $file = Read-RegistrationValue $root "$libKey\$version\0\$platform"
            if (!$file -or $file -ine [IO.Path]::Combine([IO.Path]::GetDirectoryName($exe), $dll)) { return $null }
            foreach ($path in $exe,$file) {
                if (![IO.File]::Exists($path) -or ([IO.File]::GetAttributes($path) -band [IO.FileAttributes]::ReparsePoint)) { return $null }
            }
            return @{file=$file;library=$library;server=$exe}
        } finally { $root.Dispose() }
    }
}

function Get-VerifiedApplicationServer([bool]$Excel) {
    $script:useWriterWindow = $false
    try {
        $registration = Get-ApplicationRegistration $Excel
        if ($null -eq $registration) { return $null }
        $iid = if ($Excel) { '000208d5-0000-0000-c000-000000000046' } else { '00020970-0000-0000-c000-000000000046' }
        if ([OfficeHelperWindowProcess]::DeclaresWindowHandle($registration.file, $registration.library, $iid)) { return $registration.server }
        if ($Excel -or $registration.library -ne [guid]'00020905-0000-4b30-a977-d214852036ff') { return $null }
        foreach ($name in 'Documents','Windows','Visible','UserControl') {
            if (![OfficeHelperWindowProcess]::DeclaresGetter($registration.file, $registration.library, $iid, $name)) { return $null }
        }
        if ([OfficeHelperWindowProcess]::DeclaresWindowHandle($registration.file, $registration.library, '00020962-0000-0000-c000-000000000046')) {
            $script:useWriterWindow = $true
            return $registration.server
        }
    } catch { return $null }
}

function Test-HiddenWriter([object]$Application, [int]$Count) {
    $documents = Hold-Com ($Application.Documents)
    $windows = Hold-Com ($Application.Windows)
    try {
        $documentCount = $documents.Count
        $windowCount = $windows.Count
        $controlled = $Application.UserControl
        $visible = $Application.Visible
        return ($null -ne $documents -and $null -ne $windows -and
            $documentCount -is [int] -and $documentCount -eq $Count -and
            $windowCount -is [int] -and $windowCount -eq $Count -and
            $controlled -is [bool] -and !$controlled -and $visible -is [bool] -and !$visible)
    } finally {
        Release-Com $windows
        Release-Com $documents
    }
}

function Get-WriterWindowProcessId([object]$Document) {
    $window = $null
    $windows = Hold-Com ($Document.Windows)
    try {
        $count = $windows.Count
        if ($count -isnot [int] -or $count -ne 1) { throw 'Expected one Writer window.' }
        $window = Hold-Com ($windows.Item(1))
        if ([object]::ReferenceEquals($Document, $script:writerProbe)) {
            $visible = $window.Visible
            if ($visible -isnot [bool] -or $visible) { throw 'Writer probe is not hidden.' }
        }
        $handle = $window.Hwnd
        if ($handle -isnot [int] -or !$handle) { throw 'Invalid Writer window handle.' }
        $script:probeStage = 'window-process'
        $owner = [OfficeHelperWindowProcess]::ForWindow([IntPtr]$handle)
        if (!$owner) { throw 'Unknown Writer window owner.' }
        return [int]$owner
    } finally {
        Release-Com $window
        Release-Com $windows
    }
}

function Get-ComApplicationProcessId([object]$Application) {
    $script:probeStage = 'application-window'
    if ($script:useWriterWindow) {
        if (![object]::ReferenceEquals($Application, $script:writerApplication)) { throw 'Writer instance changed.' }
        return Get-WriterWindowProcessId $script:writerProbe
    }
    $window = [IntPtr]([Int64]$Application.Hwnd)
    if ($window -eq [IntPtr]::Zero) { throw 'Office application has no window handle.' }
    $script:probeStage = 'window-process'
    $processId = [OfficeHelperWindowProcess]::ForWindow($window)
    if ($processId -eq 0) { throw 'Office application process is unknown.' }
    return [int]$processId
}

function Initialize-WriterWindow([object]$Application) {
    $script:probeStage = 'session-check'
    if (!(Test-HiddenWriter $Application 0)) { throw 'Writer is not hidden and empty.' }
    $script:writerApplication = $Application
    $documents = Hold-Com ($Application.Documents)
    try {
        # A new unsaved, hidden blank supplies the HWND before any input is opened.
        $script:writerProbe = Hold-Com ($documents.Add([Type]::Missing, $false, 0, $false))
        if ($null -eq $script:writerProbe) { throw 'Missing Writer probe.' }
    } finally { Release-Com $documents }
}

function Close-WriterProbe([object]$Application) {
    $probe = $script:writerProbe
    $item = $null
    $documents = Hold-Com ($Application.Documents)
    try {
        $item = Hold-Com ($documents.Item(1))
        $saved = $probe.Saved
        $path = $probe.Path
        if (![object]::ReferenceEquals($probe, $item) -or $saved -isnot [bool] -or !$saved -or
            $path -isnot [string] -or $path.Length -ne 0) { throw 'Writer probe changed.' }
    } finally {
        if (![object]::ReferenceEquals($probe, $item)) { Release-Com $item }
        Release-Com $documents
    }
    if ((Get-RecordedProcessState $script:applicationProcessId $script:applicationStartTicks) -cne 'same' -or
        (Get-ComApplicationProcessId $Application) -ne $script:applicationProcessId -or
        !(Test-HiddenWriter $Application 1)) { throw 'Writer probe ownership changed.' }
    $probe.Close([ref]0)
    $script:writerProbe = $null
    Release-Com $probe
}

function Test-ApplicationServer([string]$Actual, [string]$Registered, [bool]$Excel) {
    if (!$Actual -or !$Registered) { return $false }
    if ($Actual -ieq $Registered) { return $true }
    # KET can register the unified WPS launcher but own its HWND in the
    # spreadsheet executable shipped alongside the registered etapi.dll.
    if (!$Excel -or [IO.Path]::GetFileName($Registered) -ine 'wps.exe') { return $false }
    $sheetServer = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Registered), 'et.exe')
    if ($Actual -ine $sheetServer -or ([IO.File]::GetAttributes($Actual) -band [IO.FileAttributes]::ReparsePoint)) {
        return $false
    }
    $launcher = [Diagnostics.FileVersionInfo]::GetVersionInfo($Registered)
    $sheet = [Diagnostics.FileVersionInfo]::GetVersionInfo($Actual)
    return ($sheet.OriginalFilename -ieq 'et.exe' -and $sheet.CompanyName -and
        $sheet.CompanyName -eq $launcher.CompanyName -and $sheet.ProductVersion -and
        $sheet.ProductVersion -eq $launcher.ProductVersion)
}

function Remember-ApplicationProcess([object]$Application) {
    $processId = Get-ComApplicationProcessId $Application
    $script:probeStage = 'process-identity'
    $process = [Diagnostics.Process]::GetProcessById($processId)
    try {
        if (!(Test-ApplicationServer $process.MainModule.FileName $script:expectedServer $excel)) { throw 'Unexpected office process.' }
        $script:applicationStartTicks = $process.StartTime.ToUniversalTime().Ticks.ToString()
        $script:applicationProcessId = $processId
    } finally { $process.Dispose() }
    $script:probeStage = 'identity-record'
    Write-TaskState 'identified'
    $script:probeStage = 'session-check'
    return $processId
}

function Test-PrivateApplicationSession([object]$Application, [bool]$Excel, [string]$Source, [bool]$RequireEmpty, [object]$KeepDocument = $null) {
    if ((Get-RecordedProcessState $script:applicationProcessId $script:applicationStartTicks) -cne 'same') { return $false }
    if ($script:useWriterWindow) {
        # Empty Writer has no HWND. Keep the very same COM application across
        # Close and verify every open document window against the recorded PID.
        if (![object]::ReferenceEquals($Application, $script:writerApplication)) { return $false }
        if ($null -ne $KeepDocument -and (Get-WriterWindowProcessId $KeepDocument) -ne $script:applicationProcessId) { return $false }
        $expectedCount = if ($null -eq $KeepDocument) { 0 } else { 1 }
        if (!(Test-HiddenWriter $Application $expectedCount)) { return $false }
    } elseif ((Get-ComApplicationProcessId $Application) -ne $script:applicationProcessId) { return $false }
    $script:probeStage = 'session-check'
    # Windows PowerShell can turn a failing getter into $null even with
    # ErrorActionPreference=Stop. Only explicit, typed values prove ownership.
    $visible = $Application.Visible
    if ($visible -isnot [bool] -or $visible) { return $false }
    $documents = $null
    $accepted = $false
    try {
        $documents = if ($Excel) { Hold-Com ($Application.Workbooks) } else { Hold-Com ($Application.Documents) }
        if ($null -eq $documents) { return $false }
        $count = $documents.Count
        if ($count -isnot [int]) { return $false }
        if ($count -eq 0) {
            $accepted = $null -eq $KeepDocument
        } elseif (-not $RequireEmpty -and $count -eq 1 -and (!$script:useWriterWindow -or $null -ne $KeepDocument)) {
            $item = Hold-Com ($documents.Item(1))
            try {
                # Verify both the collection entry and the exact wrapper that
                # will receive Close. WPS may return different wrappers for
                # Documents.Item(1) and the Open result.
                $itemPathMatches = [string]::Equals(
                    [IO.Path]::GetFullPath($item.FullName),
                    $Source,
                    [StringComparison]::OrdinalIgnoreCase
                )
                $keepPathMatches = $true
                if ($null -ne $KeepDocument) {
                    $keepPathMatches = [string]::Equals(
                        [IO.Path]::GetFullPath($KeepDocument.FullName),
                        $Source,
                        [StringComparison]::OrdinalIgnoreCase
                    )
                }
                $accepted = $itemPathMatches -and $keepPathMatches
            } finally {
                # Item(1) can return the same COM wrapper as Open. Hold-Com tracks it once;
                # only the caller may release that wrapper after its own path check and Close.
                if (-not [object]::ReferenceEquals($item, $KeepDocument)) { Release-Com $item }
            }
        }
    } finally { if ($null -ne $documents) { Release-Com $documents } }
    if (-not $accepted) { return $false }
    # The document path has been checked while the collection is still held.
    # Re-read visibility only after that path check so a window that becomes
    # visible during cleanup cannot be followed by a late ownership read and
    # then accidentally closed.
    if ($script:useWriterWindow) {
        $controlled = $Application.UserControl
        if ($controlled -isnot [bool] -or $controlled) { return $false }
    }
    $finalVisible = $Application.Visible
    if ($finalVisible -isnot [bool] -or $finalVisible) { return $false }
    return $true
}

function Get-ProcessIdSnapshot {
    $ids = New-Object 'System.Collections.Generic.HashSet[int]'
    foreach ($process in [Diagnostics.Process]::GetProcesses()) {
        try { [void]$ids.Add($process.Id) } finally { $process.Dispose() }
    }
    return ,$ids
}

$excel = $Action -eq 'excel-pdf'
$source = if ($excel) { Join-Path $Folder 'input.xlsx' } else { Join-Path $Folder 'input.docx' }
$mainPart = if ($excel) { 'xl/workbook.xml' } else { 'word/document.xml' }
if (!(Test-LocalPackage $source $mainPart)) { exit 23 }
# Require a registered identity provider before activation.
# A declined request stays prepared; the caller can reclaim its unopened copy.
$script:expectedServer = Get-VerifiedApplicationServer $excel
if (!$script:expectedServer) { exit 29 }
$pdf = [IO.Path]::Combine($Folder, 'result.pdf')
$application = $null
$document = $null
$owned = $false
$activationAttempted = $false
$activationUnavailable = $false
$existingInstance = $false
$code = 0
$script:probeStage = 'activation'
$script:failureStage = $null
$processIdsBeforeActivation = Get-ProcessIdSnapshot
try {
    if ($excel) {
        Write-TaskState 'activating'
        if ((Get-RecordedProcessState $receipt.ownerProcessId $receipt.ownerStartTicks) -cne 'same') { throw 'Task writer is no longer alive.' }
        $activationAttempted = $true
        try { $application = Hold-Com (New-Object -ComObject KET.Application) } catch {
            $activationUnavailable = $_.Exception.GetBaseException().HResult -eq -2147221164
            $code = 25; throw
        }
        try {
            $applicationProcessId = Remember-ApplicationProcess $application
            if ($processIdsBeforeActivation.Contains($applicationProcessId)) { $existingInstance = $true; $code = 26; throw 'WPS process ownership is unknown.' }
            $privateEmpty = Test-PrivateApplicationSession $application $excel $source $true
        } catch { $code = 26; throw }
        if (-not $privateEmpty) { $code = 26; throw 'WPS did not provide a private empty instance.' } else {
            $owned = $true
            Write-TaskState 'owned'
            $application.AutomationSecurity = 3
            $application.EnableEvents = $false
            $application.DisplayAlerts = $false
            $workbooks = Hold-Com ($application.Workbooks)
            $document = Hold-Com ($workbooks.Open($source, 0, $true, [Type]::Missing, '', '', $true))
            Release-Com $workbooks
            $worksheets = Hold-Com ($document.Worksheets)
            for ($sheetIndex = 1; $sheetIndex -le $worksheets.Count; $sheetIndex++) {
                $sheet = Hold-Com ($worksheets.Item($sheetIndex))
                # Materialize WPS print and range geometry before exporting the copy.
                # All accesses are read-only; preserve the workbook's layout settings.
                $usedRange = Hold-Com ($sheet.UsedRange)
                $sheetName = $sheet.Name
                $sheetVisible = $sheet.Visible
                $pageSetup = Hold-Com ($sheet.PageSetup)
                # These driver-backed print probes are optional and may fail on a
                # clean Windows install without a printer or print service.
                try { $horizontalDpi = $pageSetup.PrintQuality(1) } catch { $horizontalDpi = $null }
                try { $verticalDpi = $pageSetup.PrintQuality(2) } catch { $verticalDpi = $null }
                $printArea = $pageSetup.PrintArea
                $zoom = $pageSetup.Zoom
                $fitWide = $pageSetup.FitToPagesWide
                $fitTall = $pageSetup.FitToPagesTall
                $paperSize = $pageSetup.PaperSize
                $orientation = $pageSetup.Orientation
                $leftMargin = $pageSetup.LeftMargin
                $rightMargin = $pageSetup.RightMargin
                $topMargin = $pageSetup.TopMargin
                $bottomMargin = $pageSetup.BottomMargin
                $usedAddress = $usedRange.Address()
                $usedWidth = $usedRange.Width
                $usedHeight = $usedRange.Height
                $columnWidth = $usedRange.ColumnWidth
                $rowHeight = $usedRange.RowHeight
                Release-Com $pageSetup
                Release-Com $usedRange
                Release-Com $sheet
            }
            Release-Com $worksheets
            $document.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
        }
    } else {
        Write-TaskState 'activating'
        if ((Get-RecordedProcessState $receipt.ownerProcessId $receipt.ownerStartTicks) -cne 'same') { throw 'Task writer is no longer alive.' }
        $activationAttempted = $true
        try { $application = Hold-Com (New-Object -ComObject KWPS.Application) } catch {
            $activationUnavailable = $_.Exception.GetBaseException().HResult -eq -2147221164
            $code = 25; throw
        }
        try {
            if ($script:useWriterWindow) { Initialize-WriterWindow $application }
            $applicationProcessId = Remember-ApplicationProcess $application
            if ($processIdsBeforeActivation.Contains($applicationProcessId)) { $existingInstance = $true; $code = 26; throw 'WPS process ownership is unknown.' }
            if ($script:useWriterWindow) { Close-WriterProbe $application }
            $privateEmpty = Test-PrivateApplicationSession $application $excel $source $true
        } catch { $code = 26; throw }
        if (-not $privateEmpty) { $code = 26; throw 'WPS did not provide a private empty instance.' } else {
            $owned = $true
            Write-TaskState 'owned'
            $application.AutomationSecurity = 3
            $application.DisplayAlerts = 0
            $documents = Hold-Com ($application.Documents)
            $document = Hold-Com ($documents.Open($source, $false, ($Action -eq 'word-pdf'), $false, '', '', $false, '', '', 0, [Type]::Missing, $false))
            Release-Com $documents
            if ($script:useWriterWindow -and ($null -eq $document -or
                !(Test-PrivateApplicationSession $application $false $source $false $document))) {
                $code = 26
                throw 'Writer document ownership changed.'
            }
            if ($Action -eq 'word-pdf') {
                # Use IDispatch explicitly. The PowerShell 5.1 binder can hang on Word's optional COM arguments.
                $arguments = [object[]]@($pdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 0, $true, $true, $false)
                [void]$document.GetType().InvokeMember('ExportAsFixedFormat', [Reflection.BindingFlags]::InvokeMethod, $null, $document, $arguments)
            } else {
                if ($Action -eq 'pages') { $code = Set-DocumentPages $document $settings }
                $contents = Hold-Com ($document.TablesOfContents)
                if ($Action -eq 'contents' -and !$contents.Count) { $code = 22 }
                if ($code -eq 0) {
                    for ($i = 1; $i -le $contents.Count; $i++) {
                        $toc = Hold-Com ($contents.Item($i))
                        $toc.Update()
                        Release-Com $toc
                    }
                    $document.Repaginate()
                    for ($i = 1; $i -le $contents.Count; $i++) {
                        $toc = Hold-Com ($contents.Item($i))
                        $toc.UpdatePageNumbers()
                        Release-Com $toc
                    }
                    $document.Save()
                }
                Release-Com $contents
            }
        }
    }
} catch {
    if ($code -eq 0) { $code = 27 }
    if ($code -in 25,26) {
        $script:failureStage = $script:probeStage
        $script:failureHResult = '0x{0:X8}' -f $_.Exception.GetBaseException().HResult
    }
    if ($code -ne 26) { Write-AutomationFailure $_.Exception }
} finally {
    $cleanupException = $null
    $canQuit = $false
    try {
        # A formerly private instance can become a user session while a long operation runs.
        # Recheck its exact identity, visibility and document paths before Close or Quit.
        if ($owned -and (Test-PrivateApplicationSession $application $excel $source $false $document)) {
            if ($document) {
                if ($excel) { $document.Close($false) } else { $document.Close([ref]0) }
            }
            # A failed Close can leave an empty collection. Never follow it with Quit.
            $canQuit = $true
        }
    } catch [Runtime.InteropServices.COMException] {
        if ($_.Exception.HResult -ne -2147023174) { $cleanupException = $_.Exception }
    } catch { $cleanupException = $_.Exception }
    try { Release-ComChildren @($application, $document) } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    if ($document) {
        try { Release-Com $document } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($canQuit) {
        try {
            if (Test-PrivateApplicationSession $application $excel $source $true) { $application.Quit() }
        } catch { if ($_.Exception.GetBaseException().HResult -ne -2147023174 -and $null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($application) { try { Release-Com $application } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } } }
    # A transient COM release failure remains tracked so a later retry can succeed. Retry
    # after Close/Quit and after the owned roots have otherwise been released.
    try { Release-ComChildren @() } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    if ($code -eq 0 -and $null -ne $cleanupException) { $code = 27; Write-AutomationFailure $cleanupException }
    # A client process exiting is not evidence that an out-of-process WPS server exited.
    # Unknown activation and every still-live recorded instance remain recoverable pending work.
    $safe = -not $activationAttempted -or $activationUnavailable -or $existingInstance
    if ($script:applicationProcessId -gt 0 -and
        (Get-RecordedProcessState $script:applicationProcessId $script:applicationStartTicks 5000) -ceq 'exited') { $safe = $true }
    try { Write-TaskState $(if ($safe) { 'safe' } else { 'pending' }) } catch {
        $safe = $false
        if ($code -eq 0) { $code = 27; Write-AutomationFailure $_.Exception }
    }
    if (-not $safe -and $code -eq 0) { $code = 28 }
}
exit $code
