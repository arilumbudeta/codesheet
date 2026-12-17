@echo off
setlocal
rem Daftarkan ulang manifest CodeSheet ke Excel (HKCU\...\WEF\Developer).
rem Dipakai kalau grup CodeSheet hilang dari ribbon setelah Excel restart/update.
rem   repair_addin.bat        daftarkan + tampilkan status
rem   repair_addin.bat /q     daftarkan tanpa output (dipakai startup)

set "ROOT=%~dp0"
set "PS1=%ROOT%_lib\register-addin.ps1"

if not exist "%PS1%" (
  echo [CodeSheet] "%PS1%" tidak ada.
  exit /b 1
)

if /i "%~1"=="/q" (
  powershell -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%PS1%" -Quiet
  exit /b %errorlevel%
)

powershell -NoProfile -ExecutionPolicy Bypass -File "%PS1%"
exit /b %errorlevel%
