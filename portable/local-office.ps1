param(
    [Parameter(Mandatory)][ValidateSet('word-pdf','excel-pdf','pages','contents','reveal')][string]$Action,
    [Parameter(Mandatory)][string]$Folder
)
$ErrorActionPreference = 'Stop'
$settingsFile = Join-Path $Folder 'settings.json'
if ($Action -in 'pages','reveal') {
    $settings = Get-Content -LiteralPath $settingsFile -Encoding UTF8 -Raw | ConvertFrom-Json
}

if ($Action -eq 'reveal') {
    $shell = New-Object -ComObject Shell.Application
    $downloads = $shell.NameSpace('shell:Downloads')
    $dir = $downloads.Self.Path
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
            exit 0
        }
    }
    exit 24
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
    $high = $Document.Content.End - 1
    # Use physical page numbers. GoTo can change the active view of a hidden window.
    while ($low -lt $high) {
        $middle = [int][Math]::Floor(($low + $high) / 2)
        $number = $Document.Range($middle, $middle).Information(3)
        if ($number -lt 1) { throw 'Pagination unavailable.' }
        if ($number -lt $Page) { $low = $middle + 1 } else { $high = $middle }
    }
    return $Document.Range($low, $low)
}

function Set-DocumentPages($Document, $Options) {
    $Document.Repaginate()
    $page = [int]$Options.firstNumberedPage
    if ($page -gt $Document.ComputeStatistics(2)) { return 21 }
    $start = Get-PageStart $Document $page
    $section = $start.Sections.Item(1)
    if ($page -gt 1 -and $section.Range.Start -ne $start.Start) {
        if ($start.Information(12)) { return 21 }
        $before = $Document.Range($start.Start - 1, $start.Start)
        # Replace an explicit page break, or split exactly at the rendered page boundary.
        if ($before.Text -eq "`f") {
            # WPS InsertBreak inserts before a non-empty range instead of replacing
            # its page-break character. Remove that one character explicitly so
            # the new section does not leave an extra blank page behind.
            $breakPosition = $before.Start
            [void]$before.Delete()
            $start = $Document.Range($breakPosition, $breakPosition)
        }
        $start.InsertBreak(2)
        $Document.Repaginate()
    }
    $first = (Get-PageStart $Document $page).Sections.Item(1).Index
    if ($page -gt 1 -and $first -eq 1) { return 21 }
    for ($i = 1; $i -le $Document.Sections.Count; $i++) {
        $part = $Document.Sections.Item($i)
        $kinds = @(1)
        if ($part.PageSetup.DifferentFirstPageHeaderFooter) { $kinds += 2 }
        if ($part.PageSetup.OddAndEvenPagesHeaderFooter) { $kinds += 3 }
        foreach ($kind in $kinds) {
            $footer = $part.Footers.Item($kind)
            if ($i -gt 1) { $footer.LinkToPrevious = $false }
            if ($i -lt $first) {
                for ($j = $footer.Range.Fields.Count; $j -ge 1; $j--) {
                    $field = $footer.Range.Fields.Item($j)
                    if ($field.Type -eq 33) { $field.Delete() }
                }
                continue
            }
            if ($Options.header) {
                $header = $part.Headers.Item($kind)
                if ($i -gt 1) { $header.LinkToPrevious = $false }
                $header.Range.Text = $Options.header
                $header.Range.ParagraphFormat.Alignment = 1
            }
            $prefix = if ($Options.footer) { $Options.footer + '  ' } else { '' }
            $footer.Range.Text = $prefix
            $range = $footer.Range
            $range.End = $range.End - 1
            $range.Collapse(0)
            $null = $footer.Range.Fields.Add($range, 33)
            $footer.Range.ParagraphFormat.Alignment = 1
            $footer.PageNumbers.NumberStyle = 0
            $footer.PageNumbers.RestartNumberingAtSection = ($i -eq $first)
            if ($i -eq $first) { $footer.PageNumbers.StartingNumber = [int]$Options.firstNumber }
        }
    }
    $Document.Repaginate()
    return 0
}
function Write-AutomationFailure([Exception]$Exception) {
    # Avoid sending document names, paths, formulas, or user data to stderr.
    $rootException = $Exception.GetBaseException()
    [Console]::Error.WriteLine(('LOCAL_OFFICE_AUTOMATION_FAILED type={0} hresult=0x{1:X8}' -f $rootException.GetType().FullName, $rootException.HResult))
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
try {
    if ($excel) {
        try { $application = New-Object -ComObject KET.Application } catch { $code = 25; throw }
        if ($application.Visible -or $application.Workbooks.Count -ne 0) { $code = 26 } else {
            $owned = $true
            $application.AutomationSecurity = 3
            $application.EnableEvents = $false
            $application.DisplayAlerts = $false
            $document = $application.Workbooks.Open($source, 0, $true, [Type]::Missing, '', '', $true)
            for ($sheetIndex = 1; $sheetIndex -le $document.Worksheets.Count; $sheetIndex++) {
                $sheet = $document.Worksheets.Item($sheetIndex)
                # Materialize WPS print and range geometry before exporting the copy.
                # All accesses are read-only; preserve the workbook's layout settings.
                $usedRange = $sheet.UsedRange
                $sheetName = $sheet.Name
                $sheetVisible = $sheet.Visible
                $pageSetup = $sheet.PageSetup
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
            }
            $document.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
        }
    } else {
        try { $application = New-Object -ComObject KWPS.Application } catch { $code = 25; throw }
        if ($application.Visible -or $application.Documents.Count -ne 0) { $code = 26 } else {
            $owned = $true
            $application.AutomationSecurity = 3
            $application.DisplayAlerts = 0
            $document = $application.Documents.Open($source, $false, ($Action -eq 'word-pdf'), $false, '', '', $false, '', '', 0)
            if ($Action -eq 'word-pdf') {
                # Use IDispatch explicitly. The PowerShell 5.1 binder can hang on Word's optional COM arguments.
                $arguments = [object[]]@($pdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 0, $true, $true, $false)
                [void]$document.GetType().InvokeMember('ExportAsFixedFormat', [Reflection.BindingFlags]::InvokeMethod, $null, $document, $arguments)
            } else {
                if ($Action -eq 'pages') { $code = Set-DocumentPages $document $settings }
                if ($Action -eq 'contents' -and !$document.TablesOfContents.Count) { $code = 22 }
                if ($code -eq 0) {
                    foreach ($toc in $document.TablesOfContents) { $toc.Update() }
                    $document.Repaginate()
                    foreach ($toc in $document.TablesOfContents) { $toc.UpdatePageNumbers() }
                    $document.Save()
                }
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
    if ($document) {
        try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($owned) {
        try { $application.Quit() } catch { if ($_.Exception.GetBaseException().HResult -ne -2147023174 -and $null -eq $cleanupException) { $cleanupException = $_.Exception } }
    }
    if ($application) { try { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($application) } catch { if ($null -eq $cleanupException) { $cleanupException = $_.Exception } } }
    if ($code -eq 0 -and $null -ne $cleanupException) { $code = 27; Write-AutomationFailure $cleanupException }
}
exit $code
