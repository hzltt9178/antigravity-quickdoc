$ErrorActionPreference = 'Stop'

$sourceDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$pluginsDir = Join-Path $env:USERPROFILE '.gemini\config\plugins'
$targetDir = Join-Path $pluginsDir 'antigravity-quickdoc'

# Check Node.js >= 20
$nodeVer = (& node -v 2>$null)
if (-not $nodeVer) {
  Write-Error '未检测到 Node.js，请先安装 Node.js >= 20.0.0。'
  exit 1
}
$major = [int](($nodeVer -replace '^v', '').Split('.')[0])
if ($major -lt 20) {
  Write-Error "当前 Node.js 版本为 $nodeVer，请升级至 >= 20.0.0。"
  exit 1
}

New-Item -ItemType Directory -Force -Path $pluginsDir | Out-Null

if ((Resolve-Path $sourceDir).Path.TrimEnd('\') -ne ($targetDir.TrimEnd('\'))) {
  if (Test-Path $targetDir) {
    Remove-Item -Recurse -Force $targetDir
  }
  Copy-Item -Recurse -Force $sourceDir $targetDir
}

$viewerDir = Join-Path $targetDir 'sidecars\viewer'
if (-not (Test-Path (Join-Path $viewerDir 'node_modules'))) {
  Write-Host '正在安装离线渲染依赖...'
  & npm.cmd --prefix $viewerDir install --no-audit --no-fund
  if ($LASTEXITCODE -ne 0) {
    Write-Error '依赖安装失败，请检查网络或改用离线整合包。'
    exit $LASTEXITCODE
  }
}

Write-Host ''
Write-Host "QuickDoc 已成功安装至: $targetDir" -ForegroundColor Green
Write-Host '请重启一次 Google Antigravity，并在左侧「插件」页确认 QuickDoc 已启用。'
