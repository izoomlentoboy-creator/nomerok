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
rem Описание надстройки лежит в конце этого же файла: все его строки начинаются с угловой скобки
type "%~f0" | "%SYS%\findstr.exe" /b "<" > manifest.xml
del Nomerok.docx 2>nul
"%SYS%\curl.exe" -fsSL "%SITE%/install/start.docx" -o Nomerok.docx 2>nul

"%SYS%\find.exe" "7c39df68-488b-42bb-999b-27db6df517c5" manifest.xml >nul 2>nul
if errorlevel 1 echo   НЕ УСТАНОВЛЕНО: файл установки повреждён. Скопируйте его ещё раз.& echo.& pause & exit /b 1

reg add "%KEY%" /v "7c39df68-488b-42bb-999b-27db6df517c5" /t REG_SZ /d "%DIR%\manifest.xml" /f >nul 2>nul
reg query "%KEY%" /v "7c39df68-488b-42bb-999b-27db6df517c5" >nul 2>nul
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

<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0" xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="TaskPaneApp">
<Id>7c39df68-488b-42bb-999b-27db6df517c5</Id>
<Version>1.0.0.0</Version>
<ProviderName>Номерок</ProviderName>
<DefaultLocale>ru-RU</DefaultLocale>
<DisplayName DefaultValue="Номерок"/>
<Description DefaultValue="Следит за списком литературы и исправляет номера ссылок в тексте."/>
<IconUrl DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/icons/icon-32.png"/>
<HighResolutionIconUrl DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/icons/icon-64.png"/>
<SupportUrl DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/demo/"/>
<AppDomains>
<AppDomain>https://izoomlentoboy-creator.github.io</AppDomain>
</AppDomains>
<Hosts>
<Host Name="Document"/>
</Hosts>
<Requirements>
<Sets DefaultMinVersion="1.3">
<Set Name="WordApi"/>
</Sets>
</Requirements>
<DefaultSettings>
<SourceLocation DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/index.html"/>
</DefaultSettings>
<Permissions>ReadWriteDocument</Permissions>
<VersionOverrides xmlns="http://schemas.microsoft.com/office/taskpaneappversionoverrides" xsi:type="VersionOverridesV1_0">
<Hosts>
<Host xsi:type="Document">
<DesktopFormFactor>
<GetStarted>
<Title resid="Start.Title"/>
<Description resid="Start.Text"/>
<LearnMoreUrl resid="Url.Demo"/>
</GetStarted>
<ExtensionPoint xsi:type="PrimaryCommandSurface">
<OfficeTab id="TabHome">
<Group id="Nomerok.Group">
<Label resid="App.Name"/>
<Icon>
<bt:Image size="16" resid="Icon.16"/>
<bt:Image size="32" resid="Icon.32"/>
<bt:Image size="80" resid="Icon.80"/>
</Icon>
<Control xsi:type="Button" id="Nomerok.Open">
<Label resid="App.Name"/>
<Supertip>
<Title resid="App.Name"/>
<Description resid="App.Tip"/>
</Supertip>
<Icon>
<bt:Image size="16" resid="Icon.16"/>
<bt:Image size="32" resid="Icon.32"/>
<bt:Image size="80" resid="Icon.80"/>
</Icon>
<Action xsi:type="ShowTaskpane">
<TaskpaneId>Office.AutoShowTaskpaneWithDocument</TaskpaneId>
<SourceLocation resid="Url.Panel"/>
</Action>
</Control>
</Group>
</OfficeTab>
</ExtensionPoint>
</DesktopFormFactor>
</Host>
</Hosts>
<Resources>
<bt:Images>
<bt:Image id="Icon.16" DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/icons/icon-16.png"/>
<bt:Image id="Icon.32" DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/icons/icon-32.png"/>
<bt:Image id="Icon.80" DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/icons/icon-80.png"/>
</bt:Images>
<bt:Urls>
<bt:Url id="Url.Panel" DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/index.html"/>
<bt:Url id="Url.Demo" DefaultValue="https://izoomlentoboy-creator.github.io/nomerok/demo/"/>
</bt:Urls>
<bt:ShortStrings>
<bt:String id="App.Name" DefaultValue="Номерок"/>
<bt:String id="Start.Title" DefaultValue="«Номерок» установлен"/>
</bt:ShortStrings>
<bt:LongStrings>
<bt:String id="App.Tip" DefaultValue="Открыть панель, которая следит за номерами источников."/>
<bt:String id="Start.Text" DefaultValue="Нажмите «Номерок» на вкладке «Главная»."/>
</bt:LongStrings>
</Resources>
</VersionOverrides>
</OfficeApp>
