@echo off
chcp 65001 >nul
setlocal
title Номерок
set "DIR=%LOCALAPPDATA%\Nomerok"
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "7c39df68-488b-42bb-999b-27db6df517c5" /f >nul 2>nul
del "%DIR%\manifest.xml" "%DIR%\Nomerok.docx" 2>nul
rmdir "%DIR%" 2>nul
echo.
echo   «Номерок» удалён. Перезапустите Word.
echo.
pause
exit /b 0
