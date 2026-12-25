@echo off
setlocal DisableDelayedExpansion

set "SCRIPT_DIR=%~dp0"
if "%SCRIPT_DIR:~-1%"=="\" set "SCRIPT_DIR=%SCRIPT_DIR:~0,-1%"
for %%I in ("%SCRIPT_DIR%\..") do set "SKILL_DIR=%%~fI"

if not defined PYTHONDONTWRITEBYTECODE set "PYTHONDONTWRITEBYTECODE=1"
if not defined PYTHONUTF8 set "PYTHONUTF8=1"
if not defined MPLCONFIGDIR (
  if defined TEMP (
    set "MPLCONFIGDIR=%TEMP%\mpl_cache"
  ) else if defined TMP (
    set "MPLCONFIGDIR=%TMP%\mpl_cache"
  ) else (
    set "MPLCONFIGDIR=%SKILL_DIR%\.mpl_cache"
  )
)

if /i "%~1"=="setup" goto :setup

call :resolve_python
if errorlevel 1 exit /b 1

"%PY_EXE%" %PY_EXTRA_ARGS% -B "%SCRIPT_DIR%\nwp_cli.py" %*
exit /b %ERRORLEVEL%

:setup
shift
set "OFFLINE=0"
set "PYTHON_BIN="

:setup_parse
if "%~1"=="" goto :setup_run
if /i "%~1"=="--offline" (
  set "OFFLINE=1"
  shift
  goto :setup_parse
)
if /i "%~1"=="--python" (
  if "%~2"=="" (
    echo Missing path after --python >&2
    exit /b 2
  )
  set "PYTHON_BIN=%~2"
  shift
  shift
  goto :setup_parse
)
if /i "%~1"=="-h" goto :setup_help
if /i "%~1"=="--help" goto :setup_help
echo Unknown setup option: %~1 >&2
exit /b 2

:setup_help
echo Usage: nwp.cmd setup [--offline] [--python ^<path^>]
echo Create the skill's isolated .venv and install dependencies from pyproject.toml.
exit /b 0

:setup_run
set "UV_EXE="
if defined UV_BIN if exist "%UV_BIN%" set "UV_EXE=%UV_BIN%"
if not defined UV_EXE (
  for /f "delims=" %%U in ('where uv 2^>nul') do if not defined UV_EXE set "UV_EXE=%%U"
)
if not defined UV_EXE if exist "%USERPROFILE%\.local\bin\uv.exe" set "UV_EXE=%USERPROFILE%\.local\bin\uv.exe"
if not defined UV_EXE if exist "%USERPROFILE%\.cargo\bin\uv.exe" set "UV_EXE=%USERPROFILE%\.cargo\bin\uv.exe"

set "VENV_DIR=%SKILL_DIR%\.venv"
set "VENV_PY=%VENV_DIR%\Scripts\python.exe"

if defined UV_EXE goto :setup_uv
goto :setup_venv

:setup_uv
set "VENV_ARGS="
set "PIP_ARGS="
if "%OFFLINE%"=="1" (
  set "VENV_ARGS=--no-python-downloads"
  set "PIP_ARGS=--offline"
)
if defined PYTHON_BIN (
  "%UV_EXE%" venv %VENV_ARGS% --python "%PYTHON_BIN%" "%VENV_DIR%"
) else (
  "%UV_EXE%" venv %VENV_ARGS% "%VENV_DIR%"
)
if errorlevel 1 exit /b %ERRORLEVEL%
if not exist "%VENV_PY%" (
  echo [ERROR] Failed to locate Python executable inside "%VENV_DIR%" >&2
  exit /b 1
)
"%UV_EXE%" pip install %PIP_ARGS% --python "%VENV_PY%" -r "%SKILL_DIR%\pyproject.toml"
if errorlevel 1 exit /b %ERRORLEVEL%
echo [OK] Environment ready: %VENV_DIR%
exit /b 0

:setup_venv
set "BASE_PY="
set "BASE_PY_ARGS="
if defined PYTHON_BIN (
  set "BASE_PY=%PYTHON_BIN%"
) else (
  where py >nul 2>&1
  if not errorlevel 1 (
    py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 12) else 1)" >nul 2>&1
    if not errorlevel 1 (
      set "BASE_PY=py"
      set "BASE_PY_ARGS=-3"
    )
  )
)
if not defined BASE_PY (
  where python >nul 2>&1
  if not errorlevel 1 (
    python -c "import sys; sys.exit(0)" >nul 2>&1
    if not errorlevel 1 set "BASE_PY=python"
  )
)
if not defined BASE_PY (
  where python3 >nul 2>&1
  if not errorlevel 1 (
    python3 -c "import sys; sys.exit(0)" >nul 2>&1
    if not errorlevel 1 set "BASE_PY=python3"
  )
)
if not defined BASE_PY (
  echo [ERROR] Python 3.12+ not found. Install Python 3.12+ or pass --python ^<path^>. >&2
  exit /b 1
)
"%BASE_PY%" %BASE_PY_ARGS% -c "import sys; req=(3, 12); cur=sys.version_info[:2]; sys.exit(0 if cur >= req else f'native-word-publisher requires Python >= 3.12, found {cur[0]}.{cur[1]}')"
if errorlevel 1 exit /b %ERRORLEVEL%
"%BASE_PY%" %BASE_PY_ARGS% -m venv "%VENV_DIR%"
if errorlevel 1 exit /b %ERRORLEVEL%
if not exist "%VENV_PY%" (
  echo [ERROR] Failed to locate Python executable inside "%VENV_DIR%" >&2
  exit /b 1
)
set "PIP_EXTRA="
if "%OFFLINE%"=="1" set "PIP_EXTRA=--no-index"
"%VENV_PY%" -c "import pathlib, subprocess, sys, tomllib; deps = tomllib.loads(pathlib.Path(sys.argv[1]).read_text(encoding='utf-8'))['project']['dependencies']; subprocess.run([sys.executable, '-m', 'pip', 'install', *sys.argv[2:], *deps], check=True)" "%SKILL_DIR%\pyproject.toml" %PIP_EXTRA%
if errorlevel 1 exit /b %ERRORLEVEL%
echo [OK] Environment ready: %VENV_DIR%
exit /b 0

:resolve_python
set "PY_EXE="
set "PY_EXTRA_ARGS="
if defined NWP_PYTHON if exist "%NWP_PYTHON%" (
  set "PY_EXE=%NWP_PYTHON%"
  exit /b 0
)
if exist "%SKILL_DIR%\.venv\Scripts\python.exe" (
  set "PY_EXE=%SKILL_DIR%\.venv\Scripts\python.exe"
  exit /b 0
)
where py >nul 2>&1
if not errorlevel 1 (
  py -3 -c "import sys; sys.exit(0 if sys.version_info >= (3, 12) else 1)" >nul 2>&1
  if not errorlevel 1 (
    set "PY_EXE=py"
    set "PY_EXTRA_ARGS=-3"
    exit /b 0
  )
)
where python >nul 2>&1
if not errorlevel 1 (
  python -c "import sys; sys.exit(0)" >nul 2>&1
  if not errorlevel 1 (
    set "PY_EXE=python"
    exit /b 0
  )
)
where python3 >nul 2>&1
if not errorlevel 1 (
  python3 -c "import sys; sys.exit(0)" >nul 2>&1
  if not errorlevel 1 (
    set "PY_EXE=python3"
    exit /b 0
  )
)
echo [ERROR] Python 3.12+ not found. Run "%~nx0" setup or set NWP_PYTHON. >&2
exit /b 1
