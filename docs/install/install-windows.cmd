@echo off
chcp 65001 >nul
setlocal
set "DIR=%LOCALAPPDATA%\Nomerok"
echo.
echo Устанавливаю «Номерок» для Word.
echo.
if not exist "%DIR%" mkdir "%DIR%"
curl.exe -fsSL "https://izoomlentoboy-creator.github.io/nomerok/manifest.xml" -o "%DIR%\manifest.xml"
if errorlevel 1 (
  echo Не удалось скачать файл. Проверьте интернет и запустите установку ещё раз.
  pause
  exit /b 1
)
reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "7c39df68-488b-42bb-999b-27db6df517c5" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul
if errorlevel 1 (
  echo Windows не дала записать настройку. Возможно, это запрещено на рабочем компьютере.
  pause
  exit /b 1
)
echo Готово. Закройте все окна Word и запустите его снова.
echo Кнопка «Номерок» находится на вкладке «Главная».
echo Если её нет, откройте «Главная», «Надстройки» и выберите «Номерок» там.
echo.
pause
