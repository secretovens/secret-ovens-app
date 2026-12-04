# Secret Ovens POS - install this version over the existing one. Bills, menu, settings and codes (data folder) are kept.
$ErrorActionPreference = 'Stop'
$src  = Split-Path -Parent $MyInvocation.MyCommand.Path
$dest = Join-Path $env:LOCALAPPDATA 'SecretOvens'
Write-Host ''
Write-Host '  Secret Ovens POS - installing the new version ...' -ForegroundColor Yellow
if (-not (Get-Command node -ErrorAction SilentlyContinue)) { Write-Host '  Node.js is not installed. Install it from nodejs.org (LTS) and run this again.' -ForegroundColor Red; Read-Host '  Press Enter to close'; exit 1 }
New-Item -ItemType Directory -Force -Path $dest | Out-Null
# stop the running app
$pidFile = Join-Path $dest 'data\server.pid'
if (Test-Path $pidFile) { $old = Get-Content $pidFile -ErrorAction SilentlyContinue | Select-Object -First 1
  if ($old) { $p = Get-Process -Id ([int]$old) -ErrorAction SilentlyContinue; if ($p -and $p.ProcessName -eq 'node') { Stop-Process -Id $p.Id -Force; Start-Sleep -Seconds 2 } } }
# copy app files only (never the data folder)
Get-ChildItem -Path $src -Force | Where-Object { $_.Name -notin @('data','INSTALL-UPDATE.bat','install-update.ps1','version.json') } | ForEach-Object { Copy-Item -Path $_.FullName -Destination $dest -Recurse -Force }
# start it again (same as the Desktop icon)
Start-Process -FilePath 'wscript.exe' -ArgumentList ('"' + (Join-Path $dest 'SecretOvens.vbs') + '"')
Write-Host ''
Write-Host '  Done! Secret Ovens is installed and opening.' -ForegroundColor Green
Write-Host '  From now on new versions install by themselves (Owner > Settings > App updates).'
Write-Host ''
Start-Sleep -Seconds 4
