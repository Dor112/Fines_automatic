@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
title Fines - build
pushd "%~dp0"
if errorlevel 1 goto folder_error
echo Сборка Fines для Windows. Для запуска готовой программы откройте dist\Fines.exe.
set "STEP=проверка файлов проекта"
for %%F in (build_exe.py desktop.py requirements-build.txt requirements.txt templates.json fines\gui.py) do if not exist "%%F" goto incomplete

echo [1/4] Проверка Python 3.11+ и Tk...
set "STEP=подготовка среды Python"
set "PROBE=import sys; assert sys.version_info >= (3,11); import tkinter, pip"
set "ENV_DIR=.venv"
call :check_env
if not errorlevel 1 goto install
if exist ".venv" set "ENV_DIR=.venv-build"
call :check_env
if not errorlevel 1 goto install
if exist "%ENV_DIR%" goto broken_env
py -3 -c "%PROBE%" >nul 2>&1
if not errorlevel 1 goto create_py
python -c "%PROBE%" >nul 2>&1
if errorlevel 1 goto no_python
python -m venv "%ENV_DIR%"
goto created
:create_py
py -3 -m venv "%ENV_DIR%"
:created
if errorlevel 1 goto fail
call :check_env
if errorlevel 1 goto broken_env

:install
"%PY%" --version
echo [2/4] Проверка зависимостей...
set "STEP=установка зависимостей из requirements-build.txt"
"%PY%" -m pip install --disable-pip-version-check --no-input --timeout 15 --retries 1 -r requirements-build.txt
if errorlevel 1 goto packages
echo [3/4] Проверка программы...
set "STEP=тесты"
"%PY%" -B -m unittest discover -s tests
if errorlevel 1 goto fail
echo [4/4] Сборка и самопроверка Fines.exe...
set "STEP=сборка и самопроверка EXE"
"%PY%" -B build_exe.py
if errorlevel 1 goto fail
echo Готово. Откройте "%CD%\dist\Fines.exe"
echo Для переноса используйте "%CD%\dist\Fines-Windows.zip"
popd
if /i not "%~1"=="--no-pause" pause
exit /b 0

:check_env
set "PY=%ENV_DIR%\Scripts\python.exe"
if not exist "%PY%" exit /b 1
"%PY%" -B -c "%PROBE%" >nul 2>&1
if errorlevel 1 exit /b 1
exit /b 0

:incomplete
echo Для сборки нужен весь проект. Проверьте, что архив полностью распакован.
goto fail
:broken_env
echo Окружение %ENV_DIR% не запускается. Используйте чистую папку с исходниками без .venv и .venv-build.
goto fail
:no_python
echo Не найден Python 3.11+ с Tk и pip. Для сборки нужен Python на этом компьютере.
echo Для обычной работы перенесите готовый Fines.exe с компьютера сборки.
goto fail
:packages
echo Проверьте доступ к разрешённому в компании источнику пакетов Python.
:fail
echo Сборка прервана. Этап — %STEP%.
popd
goto error
:folder_error
echo Не удалось открыть папку проекта. Распакуйте архив на диск.
:error
if /i not "%~1"=="--no-pause" pause
exit /b 1
