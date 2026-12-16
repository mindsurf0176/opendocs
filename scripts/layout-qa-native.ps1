# Windows desktop only. Run with trusted fixtures and an idle Office/Hancom session.
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Before,
    [Parameter(Mandatory)][string]$After,
    [Parameter(Mandatory)][string]$OutDir,
    [string]$Regions,
    [string]$Checks
)

$ErrorActionPreference = 'Stop'

function Export-LayoutPdf($Application, $Provider, $Source, $Destination) {
    $document = $null
    try {
        switch ($Provider) {
            'Word.Application' {
                $document = $Application.Documents.Open($Source, $false, $true, $false)
                $document.ExportAsFixedFormat($Destination, 17)
            }
            'Excel.Application' {
                $document = $Application.Workbooks.Open($Source, 0, $true)
                $document.ExportAsFixedFormat(0, $Destination)
            }
            'PowerPoint.Application' {
                $document = $Application.Presentations.Open($Source, -1, 0, 0)
                $document.SaveAs($Destination, 32)
            }
            'HWPFrame.HwpObject' {
                $format = [System.IO.Path]::GetExtension($Source).Substring(1).ToUpperInvariant()
                if (-not $Application.Open($Source, $format, '')) { throw 'Hancom Open failed' }
                if (-not $Application.SaveAs($Destination, 'PDF', '')) { throw 'Hancom SaveAs PDF failed' }
            }
        }
        if ((Get-Item -LiteralPath $Destination).Length -eq 0) { throw 'Empty PDF export' }
    } finally {
        if ($null -ne $document) {
            if ($Provider -eq 'PowerPoint.Application') { $document.Close() }
            else { $document.Close(0) }
            [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($document)
        }
    }
}

try {
    if ($env:OS -ne 'Windows_NT') { throw 'Native export requires Windows' }
    $node = (Get-Command node -CommandType Application).Source
    $providers = @{
        '.docx' = 'Word.Application'; '.xlsx' = 'Excel.Application'; '.pptx' = 'PowerPoint.Application'
        '.hwp' = 'HWPFrame.HwpObject'; '.hwpx' = 'HWPFrame.HwpObject'
    }
    $processes = @{
        'Word.Application' = 'WINWORD'; 'Excel.Application' = 'EXCEL'
        'PowerPoint.Application' = 'POWERPNT'; 'HWPFrame.HwpObject' = 'Hwp'
    }
    $original = Get-Item -LiteralPath $Before
    $edited = Get-Item -LiteralPath $After
    $provider = $providers[$original.Extension]
    if (-not $provider -or $provider -ne $providers[$edited.Extension]) {
        throw 'Use two documents supported by the same desktop application'
    }
    if (Get-Process -Name $processes[$provider] -ErrorAction SilentlyContinue) {
        throw "Close other sessions of $provider before native export"
    }
    if (Test-Path -LiteralPath $OutDir) { throw 'Use a new output directory' }
    $out = (New-Item -ItemType Directory -Path $OutDir).FullName
    $beforePdf = Join-Path $out 'before.pdf'
    $afterPdf = Join-Path $out 'after.pdf'
    $app = New-Object -ComObject $provider
    try {
        if ($provider -ne 'HWPFrame.HwpObject') { $app.AutomationSecurity = 3 }
        Export-LayoutPdf $app $provider $original.FullName $beforePdf
        Export-LayoutPdf $app $provider $edited.FullName $afterPdf
    } finally {
        $app.Quit()
        [void][System.Runtime.InteropServices.Marshal]::FinalReleaseComObject($app)
    }
    @{
        provider = $provider
        before = (Get-FileHash -Algorithm SHA256 -LiteralPath $original.FullName).Hash
        after = (Get-FileHash -Algorithm SHA256 -LiteralPath $edited.FullName).Hash
    } | ConvertTo-Json | Set-Content -Encoding UTF8 -LiteralPath (Join-Path $out 'source.json')
    $options = @('--out', (Join-Path $out 'comparison'))
    if ($Regions) { $options += @('--regions', $Regions) }
    if ($Checks) { $options += @('--checks', $Checks) }
    & $node (Join-Path $PSScriptRoot 'layout-qa.mjs') $beforePdf $afterPdf @options
    exit $LASTEXITCODE
} catch {
    [Console]::Error.WriteLine($_.Exception.Message)
    exit 2
}
