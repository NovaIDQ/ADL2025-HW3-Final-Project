# Export the PPTX deck to a PDF file (required submission item: "PPT PDF 文件").
# Requires Microsoft PowerPoint on Windows.
# Usage:
#   powershell -ExecutionPolicy Bypass -File tools/export_slides_pdf.ps1
$ErrorActionPreference = "Stop"
$root = Split-Path $PSScriptRoot -Parent
$pptx = Join-Path $root "report\ADL2025_Final_Report.pptx"
$pdf = Join-Path $root "report\ADL2025_Final_Report_Slides.pdf"

if (-not (Test-Path $pptx)) { throw "Missing $pptx" }

$ppt = New-Object -ComObject PowerPoint.Application
$pres = $ppt.Presentations.Open($pptx, $true, $false, $false)
$pres.SaveAs($pdf, 32)  # 32 = ppSaveAsPDF
$pres.Close()
$ppt.Quit()
Write-Host "Exported: $pdf"
