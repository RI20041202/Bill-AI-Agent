@echo off
setlocal EnableExtensions
cd /d "%~dp0"

echo ============================================================
echo  Build PurchaseBillAIAgent for Windows (one-folder)
echo ============================================================
echo.
echo  IMPORTANT:
echo  - Run this script on a Windows PC.
echo  - macOS / Linux cannot produce a Windows .exe with PyInstaller.
echo.

where python >nul 2>&1
if errorlevel 1 (
  echo ERROR: Python was not found on PATH.
  echo Install Python 3.11 or 3.12 from https://www.python.org/downloads/
  echo During install, check "Add python.exe to PATH".
  pause
  exit /b 1
)

if not exist "PurchaseBillAIAgent.ico" (
  echo ERROR: PurchaseBillAIAgent.ico not found in this folder.
  pause
  exit /b 1
)

echo [1/4] Creating virtual environment (.venv-build)...
if not exist ".venv-build\Scripts\python.exe" (
  python -m venv .venv-build
  if errorlevel 1 (
    echo ERROR: Failed to create virtual environment.
    pause
    exit /b 1
  )
)

call ".venv-build\Scripts\activate.bat"

echo [2/4] Installing dependencies...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt -r requirements-build.txt
if errorlevel 1 (
  echo ERROR: Dependency install failed.
  pause
  exit /b 1
)

echo [3/4] Cleaning previous build output...
if exist "build" rmdir /s /q "build"
if exist "dist" rmdir /s /q "dist"

echo [4/4] Running PyInstaller...
pyinstaller --noconfirm PurchaseBillAIAgent.spec
if errorlevel 1 (
  echo ERROR: PyInstaller build failed.
  pause
  exit /b 1
)

echo.
echo ============================================================
echo  BUILD SUCCESS
echo ============================================================
echo  Output folder:
echo    %cd%\dist\PurchaseBillAIAgent\
echo.
echo  Share that whole folder (zip it). Recipients should run:
echo    PurchaseBillAIAgent.exe
echo.
echo  First launch shows the setup screen once, then opens the browser.
echo ============================================================
explorer "dist\PurchaseBillAIAgent"
pause
