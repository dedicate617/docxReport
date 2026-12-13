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

:: 2. Auto-detect the MSVC x64 toolchain and Windows SDK (no hardcoded paths).
::    Prefer the newest Visual Studio that has the VC tools (via vswhere); fall
::    back to scanning common editions. Then pick the newest installed Windows
::    SDK and pass it to vcvars64 so Nuitka builds the onefile bootstrap with cl
::    even when the SDK is not integrated into that VS instance.
set "VSWHERE=%ProgramFiles(x86)%\Microsoft Visual Studio\Installer\vswhere.exe"
set "VSINSTALL="
set "VCVARS="
if exist "%VSWHERE%" (
    for /f "usebackq tokens=*" %%i in (`"%VSWHERE%" -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath`) do set "VSINSTALL=%%i"
)
if defined VSINSTALL (
    if exist "!VSINSTALL!\VC\Auxiliary\Build\vcvars64.bat" set "VCVARS=!VSINSTALL!\VC\Auxiliary\Build\vcvars64.bat"
)
if not defined VCVARS (
    for %%E in (2022 2019 2017) do (
        for %%P in ("Program Files" "Program Files (x86)") do (
            for %%V in (Community Professional Enterprise BuildTools) do (
                if not defined VCVARS (
                    if exist "C:\%%~P\Microsoft Visual Studio\%%E\%%V\VC\Auxiliary\Build\vcvars64.bat" set "VCVARS=C:\%%~P\Microsoft Visual Studio\%%E\%%V\VC\Auxiliary\Build\vcvars64.bat"
                )
            )
        )
    )
)

set "WINSDK="
set "KITSBIN=%ProgramFiles(x86)%\Windows Kits\10\bin"
if exist "%KITSBIN%" (
    for /f "tokens=*" %%d in ('dir /b /ad "%KITSBIN%\10.0.*" 2^>nul') do (
        if exist "%KITSBIN%\%%d\x64\rc.exe" set "WINSDK=%%d"
    )
)

if defined VCVARS (
    if defined WINSDK (
        echo [MindReport] Initializing MSVC x64: !VCVARS! SDK=!WINSDK!
        call "!VCVARS!" !WINSDK!
    ) else (
        echo [MindReport] Initializing MSVC x64: !VCVARS! default SDK
        call "!VCVARS!"
    )
) else (
    echo [MindReport Warning] No Visual Studio C++ toolchain found, relying on existing PATH.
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