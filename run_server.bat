@echo off
setlocal EnableExtensions
rem ---------------------------------------------------------------- CodeSheet
rem  run_server.bat          start server di jendela ini (log ke console)
rem  run_server.bat /bg      start lewat run_server_hidden.vbs (tanpa jendela)
rem  run_server.bat /stop    matikan server yang pegang port 3000
rem  run_server.bat /status  cek port 3000 + pid
rem ------------------------------------------------------------------------

set "ROOT=%~dp0"
set "ADDIN=%ROOT%addin"
set "LOG=%ADDIN%\server.log"
set "PORT=3000"
set "HEALTH=https://localhost:%PORT%/api/provider"

if not exist "%ADDIN%\server.mjs" (
  echo [CodeSheet] server.mjs tidak ada di "%ADDIN%".
  exit /b 1
)

cd /d "%ADDIN%" 2>nul
if errorlevel 1 (
  echo [CodeSheet] tidak bisa masuk ke "%ADDIN%".
  exit /b 1
)

set "NODE=node"
where node >nul 2>nul
if errorlevel 1 (
  if exist "%ProgramFiles%\nodejs\node.exe" (
    set "NODE=%ProgramFiles%\nodejs\node.exe"
  ) else (
    echo [CodeSheet] node tidak ditemukan. pasang Node.js dulu.
    exit /b 1
  )
)

set "PORT_BUSY="
powershell -NoProfile -ExecutionPolicy Bypass -Command "if (Get-NetTCPConnection -State Listen -LocalPort %PORT% -ErrorAction SilentlyContinue) { exit 0 } else { exit 1 }"
if not errorlevel 1 set "PORT_BUSY=1"

if /i "%~1"=="/status" (
  if defined PORT_BUSY (
    echo [CodeSheet] port %PORT% listen
    powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-NetTCPConnection -State Listen -LocalPort %PORT% -ErrorAction SilentlyContinue | ForEach-Object { '  pid ' + $_.OwningProcess }"
  ) else (
    echo [CodeSheet] port %PORT% kosong
  )
  exit /b 0
)

if /i "%~1"=="/stop" (
  if not defined PORT_BUSY (
    echo [CodeSheet] port %PORT% sudah kosong.
    exit /b 0
  )
  powershell -NoProfile -ExecutionPolicy Bypass -Command "Get-NetTCPConnection -State Listen -LocalPort %PORT% -ErrorAction SilentlyContinue | Select-Object -Expand OwningProcess -Unique | ForEach-Object { Stop-Process -Id $_ -Force }"
  echo [CodeSheet] server port %PORT% dimatikan.
  exit /b 0
)

if defined PORT_BUSY (
  echo [CodeSheet] server sudah jalan di port %PORT%.
  echo [CodeSheet] pane: https://localhost:%PORT%/taskpane.html
  exit /b 0
)

if /i "%~1"=="/bg" (
  start "" /min wscript.exe "%ROOT%run_server_hidden.vbs"
  exit /b 0
)

echo [CodeSheet] server start di "%CD%"
echo [CodeSheet] pane: https://localhost:%PORT%/taskpane.html
echo [CodeSheet] tutup jendela ini atau Ctrl+C untuk berhenti.
echo.
"%NODE%" server.mjs
echo.
echo [CodeSheet] server berhenti. tekan tombol apa saja.
pause >nul
exit /b 0
