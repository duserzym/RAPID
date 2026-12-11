@echo off
setlocal
set "REPO_ROOT=%~dp0..\.."
set "VENV_PY=%REPO_ROOT%\.venv\Scripts\python.exe"
if defined RAPIDPY_BUILD_PYTHON (
    set "PYTHON_EXE=%RAPIDPY_BUILD_PYTHON%"
) else if exist "%VENV_PY%" (
    set "PYTHON_EXE=%VENV_PY%"
) else (
    set "PYTHON_EXE=python"
)
set "RAPIDPY_STANDALONE_APP=susceptibility_meter"
set "PYINSTALLER_CONFIG_DIR=%REPO_ROOT%\build\pyinstaller-cache"
pushd "%REPO_ROOT%"
"%PYTHON_EXE%" -c "import ctypes, runpy; ctypes.windll.kernel32.SetErrorMode(0x8003); runpy.run_module('PyInstaller', run_name='__main__')" --noconfirm --workpath "build\susceptibility_meter" installer\rapid_standalone.spec
if errorlevel 1 exit /b %errorlevel%
popd
echo Build complete: %REPO_ROOT%\dist\RapidPySusceptibilityMeter.exe
if "%RAPIDPY_SKIP_INSTALL%"=="1" exit /b 0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%REPO_ROOT%\tools\install_windows_apps.ps1" -App susceptibility_meter
exit /b %errorlevel%
