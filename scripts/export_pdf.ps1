<#
.SYNOPSIS
    Update Word fields (TOC, page numbers) and export a DOCX to PDF on Windows.

.EXAMPLE
    powershell -NoProfile -File export_pdf.ps1 -Docx "D:\work\guide.docx" -Pdf "D:\work\guide.pdf"
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Docx,
    [Parameter(Mandatory = $true)][string]$Pdf,
    [switch]$Force
)

$ErrorActionPreference = 'Stop'

$docxPath = (Resolve-Path -LiteralPath $Docx).Path
$pdfFull = [System.IO.Path]::GetFullPath($Pdf)
$pdfDir = Split-Path -Parent $pdfFull
if ($pdfDir -and -not (Test-Path -LiteralPath $pdfDir)) {
    New-Item -ItemType Directory -Path $pdfDir -Force | Out-Null
}
if ((Test-Path -LiteralPath $pdfFull) -and -not $Force) {
    throw "PDF already exists: $pdfFull (use -Force to overwrite)"
}

$word = $null
$doc = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0

    # Open(path, ConfirmConversions, ReadOnly, AddToRecentFiles)
    $doc = $word.Documents.Open($docxPath, $false, $false, $false)
    $doc.Fields.Update() | Out-Null
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    $doc.Fields.Update() | Out-Null
    foreach ($section in $doc.Sections) {
        foreach ($header in $section.Headers) {
            try { $header.Range.Fields.Update() | Out-Null } catch { }
        }
        foreach ($footer in $section.Footers) {
            try { $footer.Range.Fields.Update() | Out-Null } catch { }
        }
    }
    $doc.Save()

    # 17 = wdExportFormatPDF. Word overwrites the target in place (no pre-delete).
    $doc.ExportAsFixedFormat($pdfFull, 17, $false)
    $doc.Close(0) | Out-Null
    $doc = $null
    Write-Output "PDF: $pdfFull"
}
catch {
    if ($doc -ne $null) {
        try { $doc.Close(0) | Out-Null } catch { }
    }
    throw
}
finally {
    if ($word -ne $null) {
        try { $word.Quit() | Out-Null } catch { }
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch { }
    }
}
