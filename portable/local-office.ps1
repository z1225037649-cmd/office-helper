param(
    [Parameter(Mandatory)][ValidateSet('word-pdf','excel-pdf','pages','contents','reveal')][string]$Action,
    [Parameter(Mandatory)][string]$Folder
)
$ErrorActionPreference = 'Stop'
$script:comReferences = New-Object 'System.Collections.Generic.List[object]'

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
public static class OfficeHelperWindowProcess {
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

function Get-ComApplicationProcessId([object]$Application) {
    $window = [IntPtr]([Int64]$Application.Hwnd)
    if ($window -eq [IntPtr]::Zero) { throw 'Office application has no window handle.' }
    $processId = [OfficeHelperWindowProcess]::ForWindow($window)
    if ($processId -eq 0) { throw 'Office application process is unknown.' }
    return [int]$processId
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
$pdf = [IO.Path]::Combine($Folder, 'result.pdf')
$application = $null
$document = $null
$owned = $false
$code = 0
$processIdsBeforeActivation = Get-ProcessIdSnapshot
try {
    if ($excel) {
        try { $application = Hold-Com (New-Object -ComObject KET.Application) } catch { $code = 25; throw }
        try {
            $applicationProcessId = Get-ComApplicationProcessId $application
            if ($processIdsBeforeActivation.Contains($applicationProcessId)) { $code = 26; throw 'WPS process ownership is unknown.' }
            $visible = $application.Visible
            $workbooks = Hold-Com ($application.Workbooks)
            $workbookCount = $workbooks.Count
            Release-Com $workbooks
        } catch { $code = 26; throw }
        if ($visible -or $workbookCount -ne 0) { $code = 26; throw 'WPS did not provide a private empty instance.' } else {
            $owned = $true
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
        try { $application = Hold-Com (New-Object -ComObject KWPS.Application) } catch { $code = 25; throw }
        try {
            $applicationProcessId = Get-ComApplicationProcessId $application
            if ($processIdsBeforeActivation.Contains($applicationProcessId)) { $code = 26; throw 'WPS process ownership is unknown.' }
            $visible = $application.Visible
            $documents = Hold-Com ($application.Documents)
            $documentCount = $documents.Count
            Release-Com $documents
        } catch { $code = 26; throw }
        if ($visible -or $documentCount -ne 0) { $code = 26; throw 'WPS did not provide a private empty instance.' } else {
            $owned = $true
            $application.AutomationSecurity = 3
            $application.DisplayAlerts = 0
            $documents = Hold-Com ($application.Documents)
            $document = Hold-Com ($documents.Open($source, $false, ($Action -eq 'word-pdf'), $false, '', '', $false, '', '', 0))
            Release-Com $documents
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
    if ($code -ne 26) { Write-AutomationFailure $_.Exception }
} finally {
    $cleanupException = $null
    try {
        if ($document) {
            if ($excel) { $document.Close($false) } else { $document.Close([ref]0) }
        }
    } catch [Runtime.InteropServices.COMException] {
        if ($_.Exception.HResult -ne -2147023174) { $cleanupException = $_.Exception }
    } catch { $cleanupException = $_.Exception }
    try { Release-ComChildren @($application, $document) } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    if ($document) {
        try { Release-Com $document } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($owned) {
        try { $application.Quit() } catch { if ($_.Exception.GetBaseException().HResult -ne -2147023174 -and $null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($application) { try { Release-Com $application } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } } }
    # A transient COM release failure remains tracked so a later retry can succeed. Retry
    # after Close/Quit and after the owned roots have otherwise been released.
    try { Release-ComChildren @() } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    if ($code -eq 0 -and $null -ne $cleanupException) { $code = 27; Write-AutomationFailure $cleanupException }
}
exit $code
