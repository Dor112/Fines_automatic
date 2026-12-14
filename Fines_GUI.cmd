@echo off
setlocal EnableExtensions DisableDelayedExpansion
chcp 65001 >nul
title Fines
set "CHECK="
if /i "%~1"=="--self-test" set "CHECK=--self-test"
pushd "%~dp0"
if errorlevel 1 goto folder_error

set "APP=dist\Fines.exe"
if exist "%APP%" goto exe
set "APP=Fines.exe"
if exist "%APP%" goto exe
if not exist "desktop.py" goto incomplete
if not exist "fines\gui.py" goto incomplete
echo Готового Fines.exe нет. Проверяю запуск из исходников...
set "RUNTIME="
set "PROBE=import sys; assert sys.version_info >= (3,11); import tkinter, olefile, PIL.ImageTk"
if exist ".venv\Scripts\python.exe" call :probe .venv\Scripts\python.exe
if not defined RUNTIME if exist ".venv-build\Scripts\python.exe" call :probe .venv-build\Scripts\python.exe
if not defined RUNTIME call :probe py -3
if not defined RUNTIME call :probe python
if not defined RUNTIME goto no_python
echo Запуск из исходников. Не закрывайте окно до завершения программы.
%RUNTIME% -B desktop.py %CHECK%
goto result

:probe
%* -B -c "%PROBE%" >nul 2>&1
if "%errorlevel%"=="0" set "RUNTIME=%*"
exit /b 0

:exe
echo Запуск %APP% ...
echo Это окно закроется после выхода из приложения.
start "" /wait "%APP%" %CHECK%
:result
set "RC=%errorlevel%"
if not "%RC%"=="0" goto launch_error
if defined CHECK echo Самопроверка прошла успешно.
popd
exit /b 0

:launch_error
echo Ошибка запуска. Код %RC%.
echo Если Windows запрещает запуск, передайте текст ошибки в ИТ.
goto fail
:incomplete
echo Нет Fines.exe и исходных файлов программы.
echo Распакуйте архив Fines-Windows.zip и откройте Fines.exe.
goto fail
:no_python
echo Нет рабочего окружения Python 3.11+ с Tk, Pillow и olefile.
echo Скопируйте готовый dist\Fines.exe с компьютера сборки и запустите его.
echo Если нужны исходники, проверьте установку Python и зависимостей из requirements.txt.
goto fail
:folder_error
echo Не удалось открыть папку программы. Распакуйте архив на диск.
goto error
:fail
popd
:error
if not defined CHECK pause
exit /b 1
