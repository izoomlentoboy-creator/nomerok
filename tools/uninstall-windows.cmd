@echo off
chcp 65001 >nul
setlocal
title Номерок
set "DIR=%LOCALAPPDATA%\Nomerok"
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "{{ID}}" /f >nul 2>nul
del "%DIR%\manifest.xml" "%DIR%\Nomerok.docx" 2>nul
rmdir "%DIR%" 2>nul
echo.
echo   «Номерок» удалён. Перезапустите Word.
echo.
pause
exit /b 0
