@echo off
chcp 65001 >nul
setlocal
title Номерок
set "FILE=%APPDATA%\Microsoft\Word\STARTUP\Nomerok.dotm"
set "SYS=%SystemRoot%\System32"
echo.
if not exist "%FILE%" echo   «Номерок» не установлен.& goto end
"%SYS%\attrib.exe" -r "%FILE%" >nul 2>nul
del "%FILE%" 2>nul
if exist "%FILE%" (echo   Закройте Word и запустите удаление ещё раз.) else (echo   «Номерок» удалён. Документы не изменились.)
:end
echo.
if not defined NOMEROK_TEST pause
exit /b 0
