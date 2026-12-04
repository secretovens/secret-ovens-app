@echo off
title Secret Ovens - internet link (keep open)
where cloudflared >nul 2>nul
if errorlevel 1 (
  echo.
  echo  Cloudflare tunnel is not installed yet. Installing it now...
  winget install --id Cloudflare.cloudflared -e --accept-source-agreements --accept-package-agreements
  echo.
  echo  Installed. Close this window and double-click INTERNET-LINK-Windows again.
  pause
  exit /b
)
echo.
echo  Starting the internet link. In the lines below, look for a web address ending in  .trycloudflare.com
echo  Send that address to your partner. It changes every time this window is restarted.
echo  Keep this window AND the Secret Ovens window open.
echo.
cloudflared tunnel --url http://localhost:8080
pause
