# Run with powershell.exe or pwsh -NoProfile -NonInteractive -File scripts/render-original.test.ps1.
# Only the editor call and drive check are replaced. No Office or Hancom session is opened.
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'render-original.ps1') -Source unused -Destination unused

function Expect-Failure([scriptblock]$Action, $Message) {
    try { & $Action } catch {
        if ($_.Exception.Message -notlike "*$Message*") { throw }
        return
    }
    throw "Expected failure containing $Message"
}

function New-Package($Path, $Parts) {
    $archive = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($key in $Parts.Keys) {
            $stream = $archive.CreateEntry($key).Open()
            try {
                $bytes = [Text.Encoding]::UTF8.GetBytes($Parts[$key])
                $stream.Write($bytes, 0, $bytes.Length)
            } finally { $stream.Dispose() }
        }
    } finally { $archive.Dispose() }
}

Expect-Failure { Get-LocalPath '..\input.docx' } 'absolute local'
Expect-Failure { Get-LocalPath '\\server\share\input.docx' } 'absolute local'
Expect-Failure { Get-LocalPath 'C:\input.docx:stream' } 'absolute local'
$session = @{ Visible = $false; Documents = @('open'); ProtectedViewWindows = @() }
if (Test-IdleEditor $session 'Word.Application') { throw 'Other document ignored' }
$session.Documents = @()
if (-not (Test-IdleEditor $session 'Word.Application')) { throw 'Idle editor rejected' }
$session.Visible = $true
if (Test-IdleEditor $session 'Word.Application') { throw 'Visible editor ignored' }

if ([Environment]::OSVersion.Platform -ne 'Win32NT') {
    function Get-LocalPath([string]$Path) { return $Path }
}
function Export-RenderPdf($Provider, $Format, $InputFile, $Pdf) {
    if ($InputFile -eq $original -or -not (Get-Item -LiteralPath $InputFile).IsReadOnly -or
        (Get-Sha256 $InputFile) -ne (Get-Sha256 $original)) { throw 'Expected an isolated read-only copy' }
    if ($changeOriginal) { [IO.File]::AppendAllText($original, 'changed') }
    [IO.File]::WriteAllText($Pdf, "%PDF-1.7" + [Environment]::NewLine + "%%EOF")
}

$root = if ($env:OPENDOCS_QA_DIR) { $env:OPENDOCS_QA_DIR } else { [IO.Path]::GetTempPath() }
$dirName = 'render [test] ' + [char]0xd55c + '-' + [Guid]::NewGuid().ToString('N')
$root = Join-Path $root $dirName
[void](New-Item -ItemType Directory -Path $root)
try {
    $parts = @{ docx = 'word/document.xml'; xlsx = 'xl/workbook.xml'; pptx = 'ppt/presentation.xml'; hwpx = 'Contents/section0.xml' }
    $expected = @{
        hwp = 'HWPFrame.HwpObject'; hwpx = 'HWPFrame.HwpObject'; docx = 'Word.Application'
        xlsx = 'Excel.Application'; pptx = 'PowerPoint.Application'
    }
    foreach ($format in 'hwp', 'hwpx', 'docx', 'xlsx', 'pptx') {
        $original = Join-Path $root "source.$format"
        $pdf = Join-Path $root "$format.pdf"
        $bundle = Join-Path $root "$format.zip"
        if ($format -eq 'hwp') {
            $ole = [byte[]](208, 207, 17, 224, 161, 177, 26, 225)
            [IO.File]::WriteAllBytes($original, $ole + [Text.Encoding]::ASCII.GetBytes('HWP Document File'))
        } else {
            $header = if ($format -eq 'hwpx') { 'Contents/header.xml' } else { '[Content_Types].xml' }
            $xml = @{ $header = '<header/>'; '_rels/.rels' = '<Relationship TargetMode="External" Type="r/hyperlink"/>' }
            $xml[$parts[$format]] = '<doc/>'
            New-Package $original $xml
        }
        $hash = Get-Sha256 $original
        Invoke-OriginalRender $original $pdf $bundle
        $archive = [IO.Compression.ZipFile]::OpenRead($bundle)
        try {
            if (($archive.Entries.FullName -join ',') -cne 'render.json,output.pdf') { throw 'Unexpected bundle entries' }
            $reader = [IO.StreamReader]::new($archive.GetEntry('render.json').Open(), [Text.UTF8Encoding]::new($false), $false)
            try { $json = $reader.ReadToEnd() } finally { $reader.Dispose() }
            if (-not $json.StartsWith('{')) { throw 'Unexpected manifest BOM' }
            $data = $json | ConvertFrom-Json
            $stream = $archive.GetEntry('output.pdf').Open()
            try { $pdfHash = (Get-FileHash -Algorithm SHA256 -InputStream $stream).Hash.ToLowerInvariant() }
            finally { $stream.Dispose() }
            if ($data.version -ne 1 -or $data.format -cne $format -or $data.provider -cne $expected[$format] -or
                $data.sourceSha256 -cne $hash -or $hash -cne (Get-Sha256 $original) -or
                $data.pdfSha256 -cne $pdfHash -or $pdfHash -cne (Get-Sha256 $pdf)) { throw 'Invalid render manifest' }
        } finally { $archive.Dispose() }
    }
    $fresh = Join-Path $root 'fresh.pdf'
    Expect-Failure { Invoke-OriginalRender $original $pdf } 'new .pdf'
    Expect-Failure { Invoke-OriginalRender $original $fresh $bundle } 'new .zip'
    Expect-Failure { Invoke-OriginalRender $original $fresh (Join-Path $root 'bad.bin') } 'new .zip'
    Expect-Failure { Assert-RenderInput $original 'docx' } 'not a docx'
    Expect-Failure { Assert-RenderInput $original 'hwp' } 'Invalid HWP'
    Expect-Failure { Assert-RenderPdf $original } 'did not export'
    $partial = Join-Path $root 'incomplete.pdf'
    [IO.File]::WriteAllText($partial, '%PDF-1.7')
    Expect-Failure { Assert-RenderPdf $partial } 'Incomplete PDF'
    $linked = Join-Path $root 'linked.pptx'
    $xml['_rels/.rels'] = '<Relationship TargetMode="External" Type="r/image"/>'
    New-Package $linked $xml
    Expect-Failure { Invoke-OriginalRender $linked $fresh } 'External resources'
    $macro = Join-Path $root 'macro.pptx'
    $xml['_rels/.rels'] = '<Relationships/>'
    $xml['ppt/vbaProject.bin'] = 'placeholder'
    New-Package $macro $xml
    Expect-Failure { Invoke-OriginalRender $macro $fresh } 'Macros'
    $changeOriginal = $true
    Expect-Failure { Invoke-OriginalRender $original $fresh } 'changed during rendering'
    if ((Test-Path -LiteralPath $fresh) -or (Get-ChildItem -LiteralPath $root -Directory -Force)) {
        throw 'Failed renders left output or working copies'
    }
    $changeOriginal = $false
    Invoke-OriginalRender $original $fresh
    Assert-RenderPdf $fresh
    Write-Output 'Passed renderer staging, format checks, refusal and bundle tests (mock editor).'
} finally { Remove-Item -LiteralPath $root -Recurse -Force }
