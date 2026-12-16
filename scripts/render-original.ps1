# Windows PowerShell 5.1. Use only trusted documents on an idle interactive desktop.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Destination,
    [string]$Bundle
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$providers = @{
    docx = 'Word.Application'; xlsx = 'Excel.Application'; pptx = 'PowerPoint.Application'
    hwp = 'HWPFrame.HwpObject'; hwpx = 'HWPFrame.HwpObject'
}
$processes = @{
    'Word.Application' = 'WINWORD'; 'Excel.Application' = 'EXCEL'
    'PowerPoint.Application' = 'POWERPNT'; 'HWPFrame.HwpObject' = 'Hwp'
}

function Get-LocalPath([string]$Path) {
    if ($Path -notmatch '^[a-zA-Z]:[\\/][^:]*$') { throw 'Use an absolute local drive path' }
    $full = [IO.Path]::GetFullPath($Path)
    $drive = [IO.DriveInfo]::new([IO.Path]::GetPathRoot($full))
    if ($drive.DriveType -notin 'Fixed', 'Removable', 'Ram') { throw 'Use a local drive' }
    $parent = [IO.Path]::GetPathRoot($full)
    foreach ($part in $full.Substring($parent.Length).Split('\')) {
        $parent = [IO.Path]::Combine($parent, $part)
        if (-not (Test-Path -LiteralPath $parent)) { break }
        if ([IO.File]::GetAttributes($parent) -band [IO.FileAttributes]::ReparsePoint) {
            throw 'Use local files outside linked or cloud-only directories'
        }
    }
    return $full
}

function Get-NewOutput([string]$Path, [string]$Extension) {
    $full = Get-LocalPath $Path
    if ([IO.Path]::GetExtension($full) -ne $Extension -or
        -not [IO.Directory]::Exists([IO.Path]::GetDirectoryName($full)) -or
        (Test-Path -LiteralPath $full)) {
        throw "Use a new $Extension file in an existing local directory"
    }
    return $full
}

function Get-Sha256([string]$Path) {
    return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant()
}

function Assert-LocalResources($Entry) {
    $settings = [Xml.XmlReaderSettings]::new()
    $settings.XmlResolver = $null
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.MaxCharactersInDocument = 16777216
    $settings.CloseInput = $true
    $reader = [Xml.XmlReader]::Create($Entry.Open(), $settings)
    try {
        while ($reader.Read()) {
            if ($reader.NodeType -ne 'Element') { continue }
            # A plain clickable link does not have to be loaded to display the page.
            if (($reader.GetAttribute('TargetMode') -eq 'External' -and
                $reader.GetAttribute('Type') -notmatch '/hyperlink$') -or
                $reader.GetAttribute('href') -match '^[a-z]+:|^[\\/]{2}' -or
                $reader.GetAttribute('ContentType') -match 'macroEnabled') {
                throw 'External resources and macro-enabled documents are not supported'
            }
        }
    } finally { $reader.Dispose() }
}

function Assert-RenderInput([string]$Path, [string]$Format) {
    if ($Format -eq 'hwp') {
        # HWP v5 is an OLE compound file with an uncompressed FileHeader stream.
        $stream = [IO.File]::OpenRead($Path)
        try {
            $bytes = [byte[]]::new(65536)
            if ($stream.Read($bytes, 0, 8) -ne 8 -or
                [BitConverter]::ToString($bytes, 0, 8) -ne 'D0-CF-11-E0-A1-B1-1A-E1') {
                throw 'Invalid HWP compound file'
            }
            $tail = ''
            while (($count = $stream.Read($bytes, 0, $bytes.Length)) -gt 0) {
                $text = $tail + [Text.Encoding]::ASCII.GetString($bytes, 0, $count)
                if ($text.Contains('HWP Document File')) { return }
                $tail = $text.Substring([Math]::Max(0, $text.Length - 16))
            }
            throw 'Missing HWP file header'
        } finally { $stream.Dispose() }
    }
    $parts = @{
        docx = 'word/document.xml'; xlsx = 'xl/workbook.xml'; pptx = 'ppt/presentation.xml'
        hwpx = 'Contents/section0.xml'
    }
    if (-not $parts[$Format]) { throw 'Unsupported source format' }
    $archive = [IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $header = if ($Format -eq 'hwpx') { 'Contents/header.xml' } else { '[Content_Types].xml' }
        if (-not $archive.GetEntry($header) -or -not $archive.GetEntry($parts[$Format])) {
            throw "Input is not a $Format document"
        }
        foreach ($entry in $archive.Entries) {
            if ($entry.FullName -match '(^|/)vbaProject\.bin$|^xl/(connections\.xml$|externalLinks/|queryTables/)') {
                throw 'Macros and external workbook data are not supported'
            }
            if ($entry.FullName -eq $header -or $entry.FullName -match '\.rels$|^Contents/content\.hpf$') {
                Assert-LocalResources $entry
            }
        }
    } finally { $archive.Dispose() }
}

function Assert-RenderPdf([string]$Path) {
    $stream = [IO.File]::OpenRead($Path)
    try {
        $header = [byte[]]::new(5)
        if ($stream.Read($header, 0, 5) -ne 5 -or [Text.Encoding]::ASCII.GetString($header) -ne '%PDF-') {
            throw 'The editor did not export a PDF'
        }
        $tail = [byte[]]::new([Math]::Min([long]1024, $stream.Length))
        [void]$stream.Seek(-$tail.Length, [IO.SeekOrigin]::End)
        if ($stream.Read($tail, 0, $tail.Length) -ne $tail.Length -or
            -not [Text.Encoding]::ASCII.GetString($tail).Contains('%%EOF')) {
            throw 'Incomplete PDF export'
        }
    } finally { $stream.Dispose() }
}

function New-RenderBundle($Path, $Pdf, $Format, $Provider, $SourceHash) {
    $metadata = [ordered]@{
        version = 1; format = $Format; provider = $Provider
        sourceSha256 = $SourceHash; pdfSha256 = Get-Sha256 $Pdf
    } | ConvertTo-Json -Compress
    $archive = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $store = [IO.Compression.CompressionLevel]::NoCompression
        $manifest = $archive.CreateEntry('render.json', $store).Open()
        try {
            $bytes = [Text.Encoding]::UTF8.GetBytes($metadata)
            $manifest.Write($bytes, 0, $bytes.Length)
        } finally { $manifest.Dispose() }
        [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $Pdf, 'output.pdf', $store)
    } finally { $archive.Dispose() }
}

function Test-IdleEditor($Application, $Provider) {
    if ($Provider -ne 'HWPFrame.HwpObject' -and $Application.Visible) { return $false }
    switch ($Provider) {
        'Word.Application' { return ($Application.Documents.Count -eq 0 -and $Application.ProtectedViewWindows.Count -eq 0) }
        'Excel.Application' { return ($Application.Workbooks.Count -eq 0 -and $Application.ProtectedViewWindows.Count -eq 0) }
        'PowerPoint.Application' { return ($Application.Presentations.Count -eq 0 -and $Application.ProtectedViewWindows.Count -eq 0) }
        'HWPFrame.HwpObject' {
            return ($Application.XHwpDocuments.Count -eq 1 -and -not $Application.Path -and
                -not $Application.XHwpWindows.Item(0).Visible)
        }
    }
    return $false
}

function Export-RenderPdf($Provider, $Format, $InputFile, $Pdf) {
    if (Get-Process -Name $processes[$Provider] -ErrorAction SilentlyContinue) {
        throw "Close other sessions of $Provider before rendering"
    }
    $app = New-Object -ComObject $Provider
    $owned = $false
    $document = $null
    $priorSecurity = $null
    try {
        if (-not (Test-IdleEditor $app $Provider)) { throw 'The editor is already in use' }
        $owned = $true
        if ($Provider -ne 'HWPFrame.HwpObject') {
            $priorSecurity = $app.AutomationSecurity
            $app.AutomationSecurity = 3 # msoAutomationSecurityForceDisable
        }
        switch ($Provider) {
            'Word.Application' {
                $document = $app.Documents.Open($InputFile, $false, $true, $false)
                $document.ExportAsFixedFormat($Pdf, 17)
            }
            'Excel.Application' {
                $document = $app.Workbooks.Open($InputFile, 0, $true)
                $document.ExportAsFixedFormat(0, $Pdf)
            }
            'PowerPoint.Application' {
                $document = $app.Presentations.Open($InputFile, -1, 0, 0)
                $document.SaveAs($Pdf, 32)
            }
            'HWPFrame.HwpObject' {
                if (-not $app.Open($InputFile, $Format.ToUpperInvariant(), '')) { throw 'Hancom Open failed' }
                $document = $app.XHwpDocuments.Active_XHwpDocument
                if (-not $app.SaveAs($Pdf, 'PDF', '')) { throw 'Hancom SaveAs PDF failed' }
            }
        }
    } finally {
        try {
            if ($null -ne $document) {
                try {
                    if ($Provider -eq 'PowerPoint.Application') { $document.Close() }
                    elseif ($Provider -eq 'Word.Application') { $document.Close(0) }
                    else { $document.Close($false) }
                } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($document) }
            }
        } finally {
            try {
                if ($null -ne $priorSecurity) { $app.AutomationSecurity = $priorSecurity }
                if ($owned -and (Test-IdleEditor $app $Provider)) { $app.Quit() }
            } finally { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
        }
    }
}

function Invoke-OriginalRender($Source, $Destination, $Bundle) {
    $sourceFile = Get-LocalPath $Source
    if (-not [IO.File]::Exists($sourceFile)) { throw 'Missing source file' }
    $format = [IO.Path]::GetExtension($sourceFile).TrimStart('.').ToLowerInvariant()
    $provider = $providers[$format]
    if (-not $provider) { throw 'Use HWP, HWPX, DOCX, XLSX or PPTX' }
    $pdfPath = Get-NewOutput $Destination '.pdf'
    if ($Bundle) { $bundlePath = Get-NewOutput $Bundle '.zip' }

    $dir = Join-Path ([IO.Path]::GetDirectoryName($pdfPath)) ([Guid]::NewGuid().ToString('N'))
    [void](New-Item -ItemType Directory -Path $dir)
    try {
        $copy = Join-Path $dir "input.$format"
        $pdf = Join-Path $dir 'output.pdf'
        $hash = Get-Sha256 $sourceFile
        [IO.File]::Copy($sourceFile, $copy, $false)
        [IO.File]::SetAttributes($copy, ([IO.File]::GetAttributes($copy) -bor [IO.FileAttributes]::ReadOnly))
        Assert-RenderInput $copy $format
        if ((Get-Sha256 $copy) -ne $hash) { throw 'The source changed during copying' }
        Export-RenderPdf $provider $format $copy $pdf
        Assert-RenderPdf $pdf
        if ((Get-Sha256 $sourceFile) -ne $hash -or (Get-Sha256 $copy) -ne $hash) {
            throw 'The document changed during rendering'
        }
        if ($Bundle) {
            $zip = Join-Path $dir 'output.zip'
            New-RenderBundle $zip $pdf $format $provider $hash
        }
        [IO.File]::Move($pdf, $pdfPath)
        if ($Bundle) { [IO.File]::Copy($zip, $bundlePath, $false) }
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force }
}

if ($MyInvocation.InvocationName -ne '.') {
    try {
        if ([Environment]::OSVersion.Platform -ne 'Win32NT' -or -not [Environment]::UserInteractive) {
            throw 'Rendering requires an interactive Windows desktop'
        }
        Invoke-OriginalRender $Source $Destination $Bundle
    } catch {
        [Console]::Error.WriteLine($_.Exception.Message)
        exit 2
    }
    exit 0
}
