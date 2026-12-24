$ErrorActionPreference = "Stop"
Set-Location -LiteralPath $PSScriptRoot

$node = Get-Command node -ErrorAction SilentlyContinue
if ($node) {
    & $node.Source server.mjs
    exit $LASTEXITCODE
}

$bundledNode = Join-Path $HOME ".cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe"
if (Test-Path -LiteralPath $bundledNode) {
    & $bundledNode server.mjs
    exit $LASTEXITCODE
}

Write-Host "未找到 Node.js。请安装 Node.js 20 或更高版本，然后重新运行这个文件。" -ForegroundColor Yellow
exit 1
