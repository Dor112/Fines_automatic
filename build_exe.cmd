@echo off
setlocal
cd /d "%~dp0"
set "PY=.venv\Scripts\python.exe"
if not exist "%PY%" py -3 -m venv .venv
if errorlevel 1 goto fail
"%PY%" -m pip install --disable-pip-version-check -r requirements-build.txt
if errorlevel 1 goto fail
"%PY%" -B -m unittest discover -s tests
if errorlevel 1 goto fail
"%PY%" -B build_exe.py
if errorlevel 1 goto fail
echo Ready: "%CD%\dist\Fines.exe"
exit /b 0
:fail
echo Build failed. See the error above.
pause
exit /b 1
