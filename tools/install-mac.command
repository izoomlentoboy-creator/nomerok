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

mkdir -p "$DIR" 2>/dev/null
cp "$READY/wef/nomerok.xml" "$FILE" 2>/dev/null

if grep -q "{{ID}}" "$FILE" 2>/dev/null; then
  echo "УСТАНОВЛЕНО."
  echo
  if pgrep -xq "Microsoft Word"; then
    echo "Осталось перезапустить Word: сохраните документы, нажмите в Word Cmd+Q и откройте его снова."
    echo "Пока Word не перезапущен, «Номерка» в нём не будет."
    echo
  fi
  echo "Потом в Word: «Главная», «Надстройки», «Номерок»."
  finish 0
fi

echo "НУЖЕН ОДИН ШАГ ОТ ВАС: macOS не пускает Терминал в папку Word, но Finder туда пускает."
echo
echo "Сейчас откроются два окна Finder: «Номерок» с папкой wef и «Documents»."
echo "  1. Перетащите папку wef в окно «Documents»."
echo "  2. Сохраните документы, нажмите в Word Cmd+Q и откройте его снова."
echo "  3. В Word: «Главная», «Надстройки», «Номерок»."
open "$(dirname "$DIR")"
sleep 1
open "$READY"
finish 1
