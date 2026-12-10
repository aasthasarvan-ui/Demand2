@echo off
setlocal enableextensions
cd /d "%~dp0"

echo ============================================================
echo   GaadiDispatch - Asli Portable Windows (.exe) Builder
echo ============================================================
echo.

where node >nul 2>&1
if errorlevel 1 (
  echo [ERROR] Node.js is PC par install nahi hai.
  echo Kripya https://nodejs.org se LTS Node.js install karein aur dubara chalayein.
  echo (Ya bina Node.js ke chalane ke liye Option 3: Windows Portable Launcher Kit use karein.)
  pause
  exit /b 1
)

if not exist "%~dp0app.html" (
  if exist "%~dp0..\public\gaadidispatch-offline.html" (
    echo [1/3] Copying offline app bundle from ..\public\gaadidispatch-offline.html...
    copy /Y "%~dp0..\public\gaadidispatch-offline.html" "%~dp0app.html" >nul
  ) else if exist "%~dp0..\package.json" (
    echo [1/3] Building single-file offline HTML bundle from root repo...
    pushd "%~dp0.."
    call npm run build:offline
    popd
    if exist "%~dp0..\public\gaadidispatch-offline.html" (
      copy /Y "%~dp0..\public\gaadidispatch-offline.html" "%~dp0app.html" >nul
    )
  )
)

if not exist "%~dp0app.html" (
  echo [ERROR] app.html nahi mili. Kripya App se Portable EXE Builder Kit dubara download karein.
  pause
  exit /b 1
)

if not exist "%~dp0icon.png" (
  if exist "%~dp0..\public\pwa-512x512.png" (
    copy /Y "%~dp0..\public\pwa-512x512.png" "%~dp0icon.png" >nul
  )
)

echo [2/3] Installing Electron & Builder packages (first run needs internet once)...
call npm install
if errorlevel 1 (
  echo [ERROR] npm install failed.
  pause
  exit /b 1
)

echo [3/3] Packaging zero-install GaadiDispatch_Portable.exe ...
call npm run dist:exe
if errorlevel 1 (
  echo [ERROR] electron-builder failed.
  pause
  exit /b 1
)

echo.
echo [DONE] Asli Portable EXE tayyar hai: "%~dp0dist-exe\GaadiDispatch_Portable_1.0.0.exe"
echo Is .exe ko kisi bhi Windows PC ya Pendrive par bina install ke double-click karke chalayein!
echo Saara data .exe ke paas "GaadiDispatch_EXE_Data" folder me local save hoga.
if exist "%~dp0dist-exe" start "" "%~dp0dist-exe"
pause
