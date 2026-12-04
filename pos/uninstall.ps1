# Secret Ovens POS - remove icons and stop the app. Your data is kept.
$dest = Join-Path $env:LOCALAPPDATA 'SecretOvens'
$pidFile = Join-Path $dest 'data\server.pid'
if (Test-Path $pidFile) {
  $old = (Get-Content $pidFile -ErrorAction SilentlyContinue | Select-Object -First 1)
  if ($old) { $proc = Get-Process -Id ([int]$old) -ErrorAction SilentlyContinue; if ($proc -and $proc.ProcessName -eq 'node') { Stop-Process -Id $proc.Id -Force } }
}
Remove-Item (Join-Path ([Environment]::GetFolderPath('Desktop'))  'Secret Ovens.lnk') -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath('Programs')) 'Secret Ovens.lnk') -ErrorAction SilentlyContinue
Remove-Item (Join-Path ([Environment]::GetFolderPath('Startup'))  'Secret Ovens (background).lnk') -ErrorAction SilentlyContinue
Write-Host ''
Write-Host '  Secret Ovens icons removed and the app stopped.' -ForegroundColor Green
Write-Host ('  Your data is still safe in: ' + (Join-Path $dest 'data'))
Write-Host ''
Read-Host '  Press Enter to close'
