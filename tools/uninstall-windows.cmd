@echo off
chcp 65001 >nul
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "{{ID}}" /f >nul 2>nul
if exist "%LOCALAPPDATA%\Nomerok\manifest.xml" del "%LOCALAPPDATA%\Nomerok\manifest.xml"
if exist "%LOCALAPPDATA%\Nomerok" rmdir "%LOCALAPPDATA%\Nomerok"
echo «Номерок» удалён. Перезапустите Word.
pause
