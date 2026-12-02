@echo off
setlocal
cd /d "%~dp0"
title Stepwise - Build

echo.
echo  === Stepwise: building the EXE ===
echo.

rem --- Find Python (prefer the Python launcher) ---
where py >nul 2>nul
if %errorlevel%==0 (
    set "PY=py -3"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        echo  [ERROR] Python was not found.
        echo  Please install Python 3.10 - 3.13 from https://www.python.org
        echo  and tick "Add python.exe to PATH" during setup.
        pause
        exit /b 1
    )
    set "PY=python"
)

rem --- Own virtual environment so the system Python stays untouched ---
if not exist ".venv\Scripts\python.exe" (
    echo  Creating virtual environment ...
    %PY% -m venv .venv || goto :error
)
set "VPY=.venv\Scripts\python.exe"

echo  Installing packages ...
"%VPY%" -m pip install --upgrade pip >nul
"%VPY%" -m pip install -r requirements.txt pyinstaller || goto :error
"%VPY%" -m pip install -r requirements-ocr.txt >nul 2>nul || echo  [Note] Optional text recognition packages could not be installed - "Pixelate sensitive data" will be unavailable.
set "OCRFLAGS="
"%VPY%" -c "import winrt.windows.media.ocr" >nul 2>nul && set "OCRFLAGS=--collect-all winrt"

echo  Creating icon ...
"%VPY%" stepwise.py --make-icon icon.ico || goto :error

echo  Building EXE (takes a minute or two) ...
"%VPY%" -m PyInstaller --noconfirm --clean --onefile --windowed ^
    --name Stepwise ^
    --icon icon.ico ^
    --collect-data customtkinter ^
    --collect-data docx ^
    --collect-data pptx ^
    --hidden-import PIL._tkinter_finder ^
    --collect-all uiautomation ^
    --hidden-import pynput.keyboard._win32 ^
    --hidden-import pynput.mouse._win32 ^
    --hidden-import comtypes.stream ^
    %OCRFLAGS% ^
    stepwise.py || goto :error

echo.
echo  ============================================
echo   Done:  dist\Stepwise.exe
echo  ============================================
echo.

for /f "usebackq delims=" %%v in (`"%VPY%" stepwise.py --version`) do set "SVER=%%v"

rem --- Optional: code signing --------------------------------------------------
rem  Certificate from the Windows certificate store:  set STEPWISE_SIGN_THUMB=<SHA1 thumbprint>
rem  or as a file:                                    set STEPWISE_SIGN_PFX=C:\path\cert.pfx
rem                                                   set STEPWISE_SIGN_PASS=<password>   (if needed)
set "SIGNARGS="
if defined STEPWISE_SIGN_THUMB set "SIGNARGS=/sha1 %STEPWISE_SIGN_THUMB%"
if not defined SIGNARGS if defined STEPWISE_SIGN_PFX set "SIGNARGS=/f "%STEPWISE_SIGN_PFX%""
if defined SIGNARGS if defined STEPWISE_SIGN_PASS set "SIGNARGS=%SIGNARGS% /p "%STEPWISE_SIGN_PASS%""
set "TSURL=http://timestamp.digicert.com"
if defined STEPWISE_SIGN_TS set "TSURL=%STEPWISE_SIGN_TS%"
if not defined SIGNARGS goto :nosign
call :findsigntool
if not defined SIGNTOOL (
    echo  [Note] signtool.exe not found ^(Windows SDK^) - the EXE stays unsigned.
    set "SIGNARGS="
    goto :nosign
)
echo  Signing dist\Stepwise.exe ...
"%SIGNTOOL%" sign %SIGNARGS% /fd SHA256 /tr %TSURL% /td SHA256 /d "Stepwise" dist\Stepwise.exe
if errorlevel 1 (
    echo  [Note] Signing failed - the EXE stays unsigned.
    set "SIGNARGS="
)
:nosign

rem --- Optional: installer with Inno Setup ---------------------------------------
set "ISCC="
for /f "delims=" %%i in ('where iscc 2^>nul') do if not defined ISCC set "ISCC=%%i"
if not defined ISCC if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%LocalAppData%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LocalAppData%\Programs\Inno Setup 6\ISCC.exe"
if not defined ISCC (
    echo  [Note] Inno Setup 6 not found - no installer built.
    echo         For an installer install https://jrsoftware.org/isdl.php and run build.bat again.
    goto :noinst
)
echo  Building installer ...
"%ISCC%" /Q /DAppVersion=%SVER% installer.iss
if errorlevel 1 (
    echo  [Note] Installer build failed - see messages above.
    goto :noinst
)
if defined SIGNARGS "%SIGNTOOL%" sign %SIGNARGS% /fd SHA256 /tr %TSURL% /td SHA256 /d "Stepwise Setup" "dist\Stepwise-Setup-%SVER%.exe"
echo   Installer:  dist\Stepwise-Setup-%SVER%.exe
:noinst
echo.

rem --- Linux version via WSL (Windows Subsystem for Linux), if available ---
wsl -e true >nul 2>nul
if errorlevel 1 goto :nowsl
echo  Also building the Linux version via WSL ...
wsl --cd "%CD%" bash ./build.sh
if errorlevel 1 goto :wslfail
echo   Linux version:  dist\linux\Stepwise
goto :done

:wslfail
echo  [Note] Linux build via WSL failed - see messages above.
echo         The Windows version is finished anyway.
goto :done

:nowsl
echo  [Note] No Linux environment (WSL) found, so only the Windows version was built.
echo         For the Linux version run "wsl --install" in PowerShell and start build.bat again,
echo         or run build.sh directly on a Linux machine.

:done
echo.
explorer dist
pause
exit /b 0

:error
echo.
echo  [ERROR] The build failed - see messages above.
pause
exit /b 1

:findsigntool
set "SIGNTOOL="
for /f "delims=" %%i in ('where signtool 2^>nul') do if not defined SIGNTOOL set "SIGNTOOL=%%i"
if defined SIGNTOOL goto :eof
set "KITS=%ProgramFiles(x86)%\Windows Kits\10\bin"
if not exist "%KITS%" goto :eof
for /f "delims=" %%i in ('dir /b /s /o:n "%KITS%\signtool.exe" 2^>nul ^| findstr /i "\\x64\\"') do set "SIGNTOOL=%%i"
goto :eof
