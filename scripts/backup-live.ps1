# Creates a backup of the EXISTING live Apps Script without changing it.
# Run from PowerShell: powershell -ExecutionPolicy Bypass -File .\scripts\backup-live.ps1
# Requires Node.js, npm/npx, and an existing clasp login with edit/read access.
param(
  [string]$ScriptId = "1GRz6BYEum8kef5m-SX4wM0cFNwPGUWJE9w1KnFzAp7RCXGuJjtvEiekc"
)
$ErrorActionPreference = "Stop"
$projectDir = Split-Path -Parent $PSScriptRoot
$parentDir = Split-Path -Parent $projectDir
$stamp = Get-Date -Format "yyyy-MM-dd_HH-mm-ss"
$backup = Join-Path $parentDir ("Mospoly_MTS_LIVE_BACKUP_" + $stamp)
if (-not (Get-Command npx.cmd -ErrorAction SilentlyContinue)) {
  throw "Не найден npx.cmd: установите Node.js или проверьте PATH."
}
New-Item -Path $backup -ItemType Directory -ErrorAction Stop | Out-Null
$original = Get-Location
try {
  Set-Location $backup
  Write-Host "Читаю исходники рабочего Google Apps Script. Публикации не будет."
  & npx.cmd --yes @google/clasp clone-script $ScriptId --rootDir src
  if ($LASTEXITCODE -ne 0) {
    throw "clasp clone-script завершился с ошибкой. Не выполняйте push."
  }
  $src = Join-Path $backup "src"
  $manifest = Join-Path $src "appsscript.json"
  if (!(Test-Path $manifest)) {
    throw "В скачанном проекте нет appsscript.json. Не выполняйте push."
  }
  $code = @(Get-ChildItem $src -File | Where-Object { $_.Extension -in ".gs", ".js" })
  if ($code.Count -eq 0) {
    throw "В скачанном проекте нет исходников. Не выполняйте push."
  }
  Get-ChildItem $src -File | ForEach-Object {
    $hash = (Get-FileHash $_.FullName -Algorithm SHA256).Hash
    "{0}  {1}" -f $hash, $_.Name
  } | Set-Content (Join-Path $backup "SHA256.txt") -Encoding UTF8
  $archive = $backup + ".zip"
  Compress-Archive -Path (Join-Path $backup "src") -DestinationPath $archive -ErrorAction Stop
  Write-Host "ГОТОВО: резервная копия исходников сохранена:"
  Write-Host $archive
  Write-Host "Количество файлов кода:" $code.Count
  Write-Host "Код в Google не изменялся."
}
finally { Set-Location $original }
