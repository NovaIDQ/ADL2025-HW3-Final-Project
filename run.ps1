# PowerShell equivalent of run.sh (Windows convenience; the submission still includes run.sh).
param(
    [string]$Algo = "paraphrase",
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot
$budget = 14400
$start = Get-Date

Write-Host "[1/2] run_inference.py --algo $Algo"
& $Python run_inference.py --algo $Algo --resume

Write-Host "[2/2] run_eval.py --algo $Algo"
& $Python run_eval.py --algo $Algo

$elapsed = [int]((Get-Date) - $start).TotalSeconds
Write-Host "Total runtime: $elapsed s (limit $budget s)"
if ($elapsed -gt $budget) {
    Write-Error "Runtime exceeds the 4-hour limit."
    exit 2
}
