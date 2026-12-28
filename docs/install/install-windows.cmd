@echo off
chcp 65001 >nul
setlocal
title Номерок
set "DIR=%LOCALAPPDATA%\Nomerok"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "SITE=https://izoomlentoboy-creator.github.io/nomerok"
set "SYS=%SystemRoot%\System32"

echo.
echo   Устанавливаю «Номерок» для Word...
echo.
if not exist "%DIR%" mkdir "%DIR%"
rem Дальше имена файлов короткие: в пути может быть русское имя пользователя
cd /d "%DIR%"
del manifest.xml 2>nul
"%SYS%\curl.exe" -fsSL "%SITE%/manifest.xml" -o manifest.xml 2>nul
if not exist manifest.xml powershell -NoProfile -Command "Invoke-WebRequest -UseBasicParsing '%SITE%/manifest.xml' -OutFile manifest.xml" 2>nul
"%SYS%\curl.exe" -fsSL "%SITE%/install/start.docx" -o Nomerok.docx 2>nul

"%SYS%\find.exe" "7c39df68-488b-42bb-999b-27db6df517c5" manifest.xml >nul 2>nul
if errorlevel 1 echo   НЕ УСТАНОВЛЕНО: файл не скачался. Проверьте интернет и запустите ещё раз.& echo.& pause & exit /b 1

reg add "%KEY%" /v "7c39df68-488b-42bb-999b-27db6df517c5" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul 2>nul
reg query "%KEY%" /v "7c39df68-488b-42bb-999b-27db6df517c5" >nul 2>nul
if errorlevel 1 echo   НЕ УСТАНОВЛЕНО: Windows не дала записать настройку. На рабочем компьютере это мог запретить администратор.& echo.& pause & exit /b 1

echo   УСТАНОВЛЕНО.
echo.
"%SYS%\tasklist.exe" /fi "imagename eq WINWORD.EXE" 2>nul | "%SYS%\find.exe" /i "WINWORD.EXE" >nul
if not errorlevel 1 echo   Сохраните документы и закройте Word. Дальше всё сделаю сам: Word откроется снова.
powershell -NoProfile -Command "while (Get-Process WINWORD -ErrorAction SilentlyContinue) { Start-Sleep 1 }"

echo   Открываю Word с пробным документом. «Номерок» будет справа.
echo   В своих документах нажимайте кнопку «Номерок» на вкладке «Главная».
if not defined NOMEROK_TEST if exist Nomerok.docx start "" "%DIR%\Nomerok.docx"
if not defined NOMEROK_TEST ping -n 9 127.0.0.1 >nul
exit /b 0
