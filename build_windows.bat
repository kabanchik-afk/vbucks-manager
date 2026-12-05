@echo off
setlocal EnableExtensions
title VbucksManager AI build

pushd "%~dp0" >nul 2>&1
if errorlevel 1 goto no_folder

set "BUILD_LOG=%CD%\build_log.txt"
set "PY_CMD="
set "PY_FOUND=0"

if not exist "vbucks_manager.py" goto missing_files
if not exist "local_ai.py" goto missing_files
if not exist "requirements.txt" goto missing_files
if not exist "assets\uchet_vbucks_template.xlsx" goto missing_files

echo VbucksManager AI build log > "%BUILD_LOG%"
echo Project: %CD% >> "%BUILD_LOG%"
echo. >> "%BUILD_LOG%"

echo [1/4] Searching for an installed Python interpreter...
echo Searching standard Python install folders... >> "%BUILD_LOG%"

rem Check the normal per-user installation folders first. This avoids the
rem Python install-manager launcher error when a runtime is already installed.
if exist "%LOCALAPPDATA%\Programs\Python\Python313\python.exe" call :check_python "%LOCALAPPDATA%\Programs\Python\Python313\python.exe"
if defined PY_CMD goto python_ready
if exist "%LOCALAPPDATA%\Programs\Python\Python312\python.exe" call :check_python "%LOCALAPPDATA%\Programs\Python\Python312\python.exe"
if defined PY_CMD goto python_ready
if exist "%LOCALAPPDATA%\Programs\Python\Python311\python.exe" call :check_python "%LOCALAPPDATA%\Programs\Python\Python311\python.exe"
if defined PY_CMD goto python_ready

rem Then inspect every python.exe resolved from PATH, skipping Windows Store aliases.
for /f "delims=" %%P in ('where python 2^>nul') do if not defined PY_CMD call :check_python "%%P"
if defined PY_CMD goto python_ready

rem Last fallback: common machine-wide installation folders.
if exist "%ProgramFiles%\Python313\python.exe" call :check_python "%ProgramFiles%\Python313\python.exe"
if defined PY_CMD goto python_ready
if exist "%ProgramFiles%\Python312\python.exe" call :check_python "%ProgramFiles%\Python312\python.exe"
if defined PY_CMD goto python_ready
if exist "%ProgramFiles%\Python311\python.exe" call :check_python "%ProgramFiles%\Python311\python.exe"
if defined PY_CMD goto python_ready

goto python_failed

:python_ready
echo Found Python:
"%PY_CMD%" --version
echo Selected interpreter: %PY_CMD% >> "%BUILD_LOG%"
"%PY_CMD%" -c "import sys; print(sys.executable); print(sys.version)" >> "%BUILD_LOG%" 2>&1

echo.
echo [2/4] Installing required packages into the selected Python...
"%PY_CMD%" -m pip --version >> "%BUILD_LOG%" 2>&1
if errorlevel 1 goto pip_missing
"%PY_CMD%" -m pip install --user --upgrade pip >> "%BUILD_LOG%" 2>&1
if errorlevel 1 goto install_failed
"%PY_CMD%" -m pip install --user -r requirements.txt >> "%BUILD_LOG%" 2>&1
if errorlevel 1 goto install_failed

echo.
echo [3/4] Checking required imports...
"%PY_CMD%" -c "import PlayerokAPI, mss, PIL, PyInstaller; print('All required imports are available')" >> "%BUILD_LOG%" 2>&1
if errorlevel 1 goto imports_failed

echo.
echo [4/4] Building the Windows application...
"%PY_CMD%" -m PyInstaller --noconfirm --clean --windowed --onefile --name VbucksManager --add-data "assets\uchet_vbucks_template.xlsx;assets" --collect-all PlayerokAPI --collect-all mss --collect-all PIL "vbucks_manager.py" >> "%BUILD_LOG%" 2>&1
if errorlevel 1 goto build_failed
if not exist "dist\VbucksManager.exe" goto exe_missing

copy /y "dist\VbucksManager.exe" "VbucksManager.exe" >nul
if errorlevel 1 goto copy_failed

echo.
echo BUILD SUCCESS.
echo Created: VbucksManager.exe
echo Build log: build_log.txt
echo You can now start the application.
pause
popd
exit /b 0

:check_python
set "CANDIDATE=%~1"
if not exist "%CANDIDATE%" exit /b 1
echo Checking: %CANDIDATE% >> "%BUILD_LOG%"
"%CANDIDATE%" -c "import sys; assert sys.version_info >= (3,11), 'Python 3.11 or newer is required'; print(sys.executable); print(sys.version)" >> "%BUILD_LOG%" 2>&1
if errorlevel 1 exit /b 1
"%CANDIDATE%" -m pip --version >> "%BUILD_LOG%" 2>&1
if errorlevel 1 exit /b 1
set "PY_CMD=%CANDIDATE%"
exit /b 0

:no_folder
echo ERROR: Could not open the project folder.
pause
exit /b 1

:missing_files
echo ERROR: One or more project files are missing. Extract the complete ZIP archive.
goto common_fail

:python_failed
echo ERROR: No working Python 3.11+ interpreter was found.
echo Install Python 3.12 from python.org or send build_log.txt for diagnosis.
goto common_fail

:pip_missing
echo ERROR: pip is not available in the selected Python installation.
echo Try: python -m ensurepip --upgrade
goto common_fail

:install_failed
echo ERROR: Dependency installation failed. See build_log.txt.
goto common_fail

:imports_failed
echo ERROR: Required Python modules cannot be imported. See build_log.txt.
goto common_fail

:build_failed
echo ERROR: PyInstaller could not build the application. See build_log.txt.
goto common_fail

:exe_missing
echo ERROR: PyInstaller finished but dist\VbucksManager.exe was not created.
goto common_fail

:copy_failed
echo ERROR: Could not copy the EXE to the project folder.
goto common_fail

:common_fail
echo.
echo BUILD FAILED. No workbook or application settings were deleted.
echo Diagnostic log: build_log.txt
if exist "%BUILD_LOG%" type "%BUILD_LOG%"
pause
popd
exit /b 1