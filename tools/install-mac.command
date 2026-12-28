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
{{MANIFEST}}
XML
curl -fsSL "https://{{HOST}}/install/start.docx" -o "$READY/../Nomerok.docx" 2>/dev/null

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
