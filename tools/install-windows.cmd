@echo off
chcp 65001 >nul
setlocal
title Номерок
set "SYS=%SystemRoot%\System32"
set "SRC=%~dp0Nomerok.dotm"
set "DIR=%APPDATA%\Microsoft\Word\STARTUP"
set "SAID="
set "BAD="

echo.
if not exist "%SRC%" (
  echo   НЕ УСТАНОВЛЕНО: рядом нет файла Nomerok.dotm.
  echo   Скопируйте папку «Номерок для Windows» целиком и запустите ещё раз.
  goto fail
)

rem Папка автозагрузки Word. Если в настройках Word указана другая, кладём и туда
call :put "%DIR%"
for %%v in (14.0 15.0 16.0) do (
  for /f "tokens=2,*" %%a in ('%SYS%\reg.exe query "HKCU\Software\Microsoft\Office\%%v\Word\Options" /v STARTUP-PATH 2^>nul ^| %SYS%\find.exe "REG_"') do call :put "%%b"
)
if defined BAD goto denied

rem Прежний «Номерок», которому был нужен интернет, больше не нужен
"%SYS%\reg.exe" delete "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "7c39df68-488b-42bb-999b-27db6df517c5" /f >nul 2>nul
del "%LOCALAPPDATA%\Nomerok\manifest.xml" "%LOCALAPPDATA%\Nomerok\Nomerok.docx" 2>nul
rmdir "%LOCALAPPDATA%\Nomerok" 2>nul

rem Скобки нужны, чтобы Windows прочитала остаток сразу: флешку после этого можно вынуть
(
  echo   УСТАНОВЛЕНО. Флешку можно вынуть.
  echo.
  "%SYS%\tasklist.exe" /fi "imagename eq WINWORD.EXE" 2>nul | "%SYS%\find.exe" /i "WINWORD.EXE" >nul
  if errorlevel 1 (
    echo   Откройте Word: кнопки «Номерка» – на вкладке «Главная», справа.
  ) else (
    echo   Закройте Word и откройте снова: кнопки «Номерка» – на вкладке «Главная», справа.
  )
  echo.
  if not defined NOMEROK_TEST pause
  exit 0
)

:denied
echo   НЕ УСТАНОВЛЕНО: Windows не дала записать файл в папку
echo   "%BAD%"
:fail
echo.
if not defined NOMEROK_TEST pause
exit 1

rem Кладёт шаблон в папку и сверяет копию. Прежний файл занят, пока открыт Word: ждём
:put
set "TO=%~1"
if "%TO:~-1%"=="\" set "TO=%TO:~0,-1%"
call set "TO=%TO%"
if not exist "%TO%\" mkdir "%TO%" 2>nul
if not exist "%TO%\" set "BAD=%TO%" & exit /b
"%SYS%\attrib.exe" -r "%TO%\Nomerok.dotm" >nul 2>nul
set /a TRY=0
:again
(type "%SRC%" > "%TO%\Nomerok.dotm") 2>nul
"%SYS%\fc.exe" /b "%SRC%" "%TO%\Nomerok.dotm" >nul 2>nul
if not errorlevel 1 (
  "%SYS%\attrib.exe" +r "%TO%\Nomerok.dotm" >nul 2>nul
  exit /b
)
"%SYS%\tasklist.exe" /fi "imagename eq WINWORD.EXE" 2>nul | "%SYS%\find.exe" /i "WINWORD.EXE" >nul
if errorlevel 1 (
  set /a TRY+=1
) else (
  set /a TRY=0
  if not defined SAID echo   Сохраните документы и закройте Word. Установка продолжится сама.
  set "SAID=1"
)
if %TRY% geq 5 set "BAD=%TO%" & exit /b
"%SYS%\ping.exe" -n 2 127.0.0.1 >nul
goto again
