# Export the Workingnote DOCX report to a PDF (Word COM, required on Windows).
# Usage:
#   powershell -ExecutionPolicy Bypass -File tools/export_report_pdf.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$docx = Join-Path $root "report\ADL2025_Final_Report_Workingnote.docx"
$pdf = Join-Path $root "report\ADL2025_Final_Report_Workingnote.pdf"

if (-not (Test-Path $docx)) { throw "Missing $docx" }

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Open($docx, $false, $true)  # ReadOnly
# 17 = wdExportFormatPDF
$doc.ExportAsFixedFormat($pdf, 17)
$doc.Close($false)
$word.Quit()
Write-Host "Exported: $pdf"
