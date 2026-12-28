@echo off
chcp 65001 >nul
reg delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "7c39df68-488b-42bb-999b-27db6df517c5" /f >nul 2>nul
if exist "%LOCALAPPDATA%\Nomerok\manifest.xml" del "%LOCALAPPDATA%\Nomerok\manifest.xml"
if exist "%LOCALAPPDATA%\Nomerok" rmdir "%LOCALAPPDATA%\Nomerok"
echo «Номерок» удалён. Перезапустите Word.
pause
