$ErrorActionPreference = "Stop"

$projectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$scriptPath = Join-Path $projectDir "update_ppt.mjs"
$bundledNode = Join-Path $env:USERPROFILE ".cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"

if (Test-Path -LiteralPath $bundledNode) {
    $nodePath = $bundledNode
} else {
    $nodeCommand = Get-Command node -ErrorAction Stop
    $nodePath = $nodeCommand.Source
}

Write-Host "Node: $nodePath"
Write-Host "Script: $scriptPath"

& $nodePath $scriptPath
if ($LASTEXITCODE -ne 0) {
    throw "PowerPoint update failed with exit code $LASTEXITCODE"
}

$outputPath = Join-Path $projectDir "output\equity_weekly_updated.pptx"
Write-Host "Completed: $outputPath"
