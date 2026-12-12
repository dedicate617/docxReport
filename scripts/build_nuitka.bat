@echo off
setlocal enabledelayedexpansion

echo ===================================================
echo [MindReport] Starting Nuitka Single-File Build (Windows x64)
echo ===================================================

:: 1. Temp on Z: (C: space is tight); object cache (ccache/clcache) on local fast
::    disk so re-runs reuse compiled objects instead of rebuilding from scratch.
set "REPO_ROOT=%~dp0.."
cd /d "%REPO_ROOT%"
set "TEMP=%REPO_ROOT%\.tmp"
set "TMP=%REPO_ROOT%\.tmp"
set "NUITKA_CACHE_DIR=%SystemDrive%\nuitka_cache"

if not exist "%TEMP%" mkdir "%TEMP%"
if not exist "%NUITKA_CACHE_DIR%" mkdir "%NUITKA_CACHE_DIR%"
if not exist "dist" mkdir "dist"

:: 2. Initialize MSVC x64 + Windows SDK. Prefer VS2022 (cl supports C11) and pass
::    the shared Windows SDK version so Nuitka builds the onefile bootstrap with cl
::    rather than falling back to gcc (which yields a broken side-by-side manifest).
set "WINSDK=10.0.22621.0"
set "VCVARS=C:\Program Files\Microsoft Visual Studio\2022\Community\VC\Auxiliary\Build\vcvars64.bat"
if not exist "%VCVARS%" set "VCVARS=C:\Program Files (x86)\Microsoft Visual Studio\2017\Community\VC\Auxiliary\Build\vcvars64.bat"
if exist "%VCVARS%" (
    echo [MindReport] Initializing MSVC x64 build tools: %VCVARS% %WINSDK%
    call "%VCVARS%" %WINSDK%
) else (
    echo [MindReport Warning] vcvars64.bat not found at default location, relying on existing PATH.
)

:: 3. Run Nuitka compilation (ccache left enabled for incremental re-runs)
echo [MindReport] Compiling MindReport with Nuitka into standalone onefile exe...
python -m nuitka ^
  --standalone ^
  --onefile ^
  --assume-yes-for-downloads ^
  --output-dir=dist ^
  --output-filename=MindReport.exe ^
  --windows-console-mode=force ^
  --jobs=%NUMBER_OF_PROCESSORS% ^
  --nofollow-import-to=numpy ^
  --include-package=src.MindReport ^
  --include-package=docx ^
  --include-package=docxtpl ^
  --include-package=jinja2 ^
  --include-package=openpyxl ^
  --include-package=mammoth ^
  --include-package-data=docx ^
  --include-package-data=docxtpl ^
  --include-package-data=mammoth ^
  --include-data-file=bin/win-x64/CrossReportRunner.exe=bin/win-x64/CrossReportRunner.exe ^
  MindReportCli.py

if %ERRORLEVEL% NEQ 0 (
    echo [MindReport Error] Nuitka compilation failed with code %ERRORLEVEL%!
    exit /b %ERRORLEVEL%
)

:: 4. Also copy CrossReportRunner.exe alongside dist\MindReport.exe for external flexibility
if exist "bin\win-x64\CrossReportRunner.exe" (
    echo [MindReport] Copying CrossReportRunner.exe alongside dist\MindReport.exe...
    copy /y "bin\win-x64\CrossReportRunner.exe" "dist\" >nul
)

echo ===================================================
echo [MindReport] Build complete!
echo Output executable: %REPO_ROOT%\dist\MindReport.exe
echo ===================================================