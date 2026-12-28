#!/bin/bash
# Установка «Номерка» для Word на Mac: кладёт один файл в папку надстроек Word.
# Запускать можно сколько угодно раз.
DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
FILE="$DIR/nomerok.xml"

finish() { # окно остаётся открытым, пока итог не прочитали
  echo
  if [ -t 0 ]; then read -r -p "Нажмите Enter, чтобы закончить. "; fi
  exit "$1"
}

echo
echo "Устанавливаю «Номерок» для Word."
echo "Если macOS спросит разрешение на доступ к данным других приложений, нажмите «Разрешить»."
echo

if [ ! -d "$HOME/Library/Containers/com.microsoft.Word" ]; then
  echo "НЕ УСТАНОВЛЕНО: на этом компьютере не нашёлся Word."
  echo "Установите его, один раз запустите и повторите."
  finish 1
fi

# Сначала готовим папку у себя, потом кладём её в Word
READY="$(mktemp -d)/Номерок"
mkdir -p "$READY/wef"
cat > "$READY/wef/nomerok.xml" <<'XML'
<?xml version="1.0" encoding="UTF-8"?>
<OfficeApp xmlns="http://schemas.microsoft.com/office/appforoffice/1.1"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"
           xmlns:bt="http://schemas.microsoft.com/office/officeappbasictypes/1.0"
           xmlns:ov="http://schemas.microsoft.com/office/taskpaneappversionoverrides"
           xsi:type="TaskPaneApp">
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
XML
curl -fsSL "https://izoomlentoboy-creator.github.io/nomerok/install/start.docx" -o "$READY/../Nomerok.docx" 2>/dev/null

mkdir -p "$DIR" 2>/dev/null
cp "$READY/wef/nomerok.xml" "$FILE" 2>/dev/null

if [ ! -f "$FILE" ]; then
  ln -s "$(dirname "$DIR")" "$READY/Папка Word"
  echo "НУЖЕН ОДИН ШАГ ОТ ВАС: macOS не пускает Терминал в папку Word, но Finder туда пускает."
  echo
  echo "Открылось окно с двумя папками. Перетащите папку «wef» на «Папка Word»."
  echo "Жду, дальше всё сделаю сам. Чтобы прервать, закройте это окно."
  open "$READY"
  T=0
  while [ ! -f "$FILE" ]; do
    sleep 1; T=$((T + 1))
    if [ "$T" -ge "${NOMEROK_WAIT:-900}" ]; then echo; echo "НЕ УСТАНОВЛЕНО: папка так и не появилась. Запустите установку ещё раз."; finish 1; fi
  done
  echo
fi

echo "УСТАНОВЛЕНО."
echo
if pgrep -xq "Microsoft Word"; then
  echo "Сохраните документы и закройте Word (Cmd+Q). Дальше всё сделаю сам: Word откроется снова."
  while pgrep -xq "Microsoft Word"; do sleep 1; done
fi
if [ -f "$READY/../Nomerok.docx" ]; then
  echo "Открываю Word с пробным документом. «Номерок» будет справа."
  open -a "Microsoft Word" "$READY/../Nomerok.docx"
fi
echo "В своих документах нажимайте кнопку «Номерок» на вкладке «Главная»."
finish 0
