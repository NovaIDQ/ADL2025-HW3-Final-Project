# Package the submission zip with the group name as the top-level folder.
# Usage:
#   powershell -ExecutionPolicy Bypass -File package.ps1 -GroupName "ADL2025_GroupXX"
param(
    [string]$GroupName = "ADL2025_GroupXX"
)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

$required = @(
    "README.md",
    "run.sh",
    "algorithms.py",
    "run_inference.py",
    "run_eval.py",
    "config.json"
)

foreach ($file in $required) {
    if (-not (Test-Path $file)) {
        throw "Missing required file: $file"
    }
}

$rewritten = Get-ChildItem -Path "results" -Recurse -Filter "rewritten.jsonl" -ErrorAction SilentlyContinue
if (-not $rewritten) {
    throw "No results/*/rewritten.jsonl found. Run run_inference.py first."
}

$dist = Join-Path $PSScriptRoot "dist"
$stage = Join-Path $dist $GroupName
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Path $stage -Force | Out-Null

$items = @(
    "README.md", "run.sh", "run.ps1", "requirements.txt", "config.json",
    "algorithms.py", "run_inference.py", "run_eval.py", "scorers.py", "hf_utils.py", "utils.py",
    "data", "results", "report", "tools"
)

foreach ($item in $items) {
    if (Test-Path $item) {
        Copy-Item $item -Destination $stage -Recurse -Force
    }
}

# Drop caches before zipping.
Get-ChildItem $stage -Recurse -Directory -Filter "__pycache__" -ErrorAction SilentlyContinue |
    Remove-Item -Recurse -Force

$zip = Join-Path $dist "$GroupName.zip"
if (Test-Path $zip) { Remove-Item $zip -Force }
Compress-Archive -Path $stage -DestinationPath $zip -CompressionLevel Optimal

Write-Host "Created: $zip"
Write-Host "Top-level folder: $GroupName"
Write-Host "Contents:"
Get-ChildItem $stage | Select-Object Name | Format-Table -AutoSize
