# Opens Term_Paper_Topic7.docx in Microsoft Word, refreshes the table of contents and
# fields, saves the .docx, and exports Term_Paper_Topic7.pdf next to it.
# Usage (PowerShell):  powershell -ExecutionPolicy Bypass -File export_pdf.ps1
$ErrorActionPreference = "Stop"
$dir  = Split-Path -Parent $MyInvocation.MyCommand.Path
$docx = Join-Path $dir "Term_Paper_Topic7.docx"
$pdf  = Join-Path $dir "Term_Paper_Topic7.pdf"

$log = Join-Path $env:TEMP "export_pdf_log.txt"
function Log($m) { Add-Content -Path $log -Value ("{0:HH:mm:ss} {1}" -f (Get-Date), $m) }
Set-Content -Path $log -Value "start"
$word = New-Object -ComObject Word.Application
Log "word started"
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $word.Options.UpdateLinksAtOpen = $false
    $doc = $word.Documents.Open($docx, $false, $false, $false)
    Log "opened"
    $doc.Fields.Update() | Out-Null
    Log "fields updated"
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() | Out-Null }
    $doc.Repaginate()
    foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() | Out-Null }
    Log "toc updated"
    $doc.Save()
    Log "saved"
    # 17 = wdFormatPDF
    $doc.SaveAs2([string]$pdf, 17)
    Log "pdf exported"
    $pages = $doc.ComputeStatistics(2)
    $doc.Close($false)
    Write-Output "Exported $pdf ($pages pages)"
}
finally {
    $word.Quit()
    [System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
}
