$ErrorActionPreference = 'Stop'

$pluginDir = Join-Path $env:USERPROFILE '.gemini\config\plugins\antigravity-quickdoc'
$dataDir = Join-Path $env:USERPROFILE '.gemini\antigravity\plugin_data\antigravity-quickdoc'

if (Test-Path $pluginDir) {
  Remove-Item -Recurse -Force $pluginDir
  Write-Host "已删除插件目录: $pluginDir"
} else {
  Write-Host "插件目录不存在: $pluginDir"
}

if (Test-Path $dataDir) {
  Remove-Item -Recurse -Force $dataDir
  Write-Host "已清理缓存与备份目录: $dataDir"
}

Write-Host '卸载完成。若 Antigravity 正在运行，请重启以生效。' -ForegroundColor Green
