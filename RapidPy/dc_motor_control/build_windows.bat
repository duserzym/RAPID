@echo off
setlocal
set "APP_DIR=%~dp0"
set "REPO_ROOT=%~dp0..\.."
set "VENV_PY=%REPO_ROOT%\.venv\Scripts\python.exe"
if defined RAPIDPY_BUILD_PYTHON (
    set "PYTHON_EXE=%RAPIDPY_BUILD_PYTHON%"
) else if exist "%VENV_PY%" (
	set "PYTHON_EXE=%VENV_PY%"
) else (
	set "PYTHON_EXE=python"
)
set "RAPIDPY_STANDALONE_APP=dc_motor_control"
pushd "%REPO_ROOT%"
"%PYTHON_EXE%" -m PyInstaller --noconfirm --clean --workpath "build\dc_motor_control" installer\rapid_standalone.spec
if %errorlevel% neq 0 exit /b %errorlevel%
popd
echo Build complete: %REPO_ROOT%\dist\RapidPyDCMotors.exe
if "%RAPIDPY_SKIP_INSTALL%"=="1" exit /b 0
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%REPO_ROOT%\tools\install_windows_apps.ps1" -App dc_motor_control
exit /b %errorlevel%
