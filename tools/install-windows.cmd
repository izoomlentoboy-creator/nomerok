@echo off
chcp 65001 >nul
setlocal
title Номерок
set "DIR=%LOCALAPPDATA%\Nomerok"
set "KEY=HKCU\Software\Microsoft\Office\16.0\WEF\Developer"
set "SITE=https://{{HOST}}"
set "SYS=%SystemRoot%\System32"

echo.
echo   Устанавливаю «Номерок» для Word...
echo.
if not exist "%DIR%" mkdir "%DIR%"
rem Дальше имена файлов короткие: в пути может быть русское имя пользователя
cd /d "%DIR%"
del manifest.xml 2>nul
rem Описание надстройки лежит в конце этого же файла: все его строки начинаются с угловой скобки
type "%~f0" | "%SYS%\findstr.exe" /b "<" > manifest.xml
del Nomerok.docx 2>nul
"%SYS%\curl.exe" -fsSL "%SITE%/install/start.docx" -o Nomerok.docx 2>nul

"%SYS%\find.exe" "{{ID}}" manifest.xml >nul 2>nul
if errorlevel 1 echo   НЕ УСТАНОВЛЕНО: файл установки повреждён. Скопируйте его ещё раз.& echo.& pause & exit /b 1

reg add "%KEY%" /v "{{ID}}" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul 2>nul
reg query "%KEY%" /v "{{ID}}" >nul 2>nul
if errorlevel 1 echo   НЕ УСТАНОВЛЕНО: Windows не дала записать настройку. На рабочем компьютере это мог запретить администратор.& echo.& pause & exit /b 1

rem Скобки нужны, чтобы Windows прочитала остаток сразу: флешку после этого можно вынуть
(
  echo   УСТАНОВЛЕНО. Флешку можно вынуть.
  echo.
  "%SYS%\tasklist.exe" /fi "imagename eq WINWORD.EXE" 2>nul | "%SYS%\find.exe" /i "WINWORD.EXE" >nul
  if not errorlevel 1 echo   Сохраните документы и закройте Word. Дальше всё сделаю сам: Word откроется снова.
  powershell -NoProfile -Command "while (Get-Process WINWORD -ErrorAction SilentlyContinue) { Start-Sleep 1 }"
  if exist Nomerok.docx (
    echo   Открываю Word с пробным документом. «Номерок» будет справа.
    if not defined NOMEROK_TEST start "" "%DIR%\Nomerok.docx"
  ) else (
    echo   Интернета сейчас нет. Для работы «Номерку» нужен интернет: подключитесь и откройте Word.
  )
  echo   В своих документах нажимайте кнопку «Номерок» на вкладке «Главная».
  echo.
  if not defined NOMEROK_TEST pause
  exit /b 0
)

{{MANIFEST_LINES}}
